# Run in Windows PowerShell 5.1 or PowerShell 7; project structure from 2026-10-17 ZIP.
[CmdletBinding()]
param(
    [switch]$Legacy,
    [switch]$Wasm,
    [switch]$Js,
    [switch]$Python,
    [string]$PythonExe = $env:PythonExe,
    [ValidateSet('Debug','Release')][string]$Configuration = 'Debug',
    [ValidateSet('2022','2026')][string]$VisualStudio = '2022',
    [string]$TestFilter = '',
    [switch]$NoRestore,
    [string]$ResultsDirectory = '',
    [string[]]$LegacyBuildArguments = @(),
    [string]$LegacyRunSettings = ''
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
Set-Location $root
$results = if ($ResultsDirectory) { $ResultsDirectory } else { Join-Path $root 'TestResults\Codex' }
New-Item -ItemType Directory -Path $results -Force | Out-Null

$results = (Resolve-Path -LiteralPath $results).Path
$ledger = Join-Path $results 'wrapper-children.jsonl'

function Invoke-Checked([string]$Exe,[string[]]$Arguments) {
    Write-Host ('> ' + $Exe + ' ' + ($Arguments -join ' ')) -ForegroundColor Cyan
    $invocation = [Guid]::NewGuid().ToString('N')
    $started = [DateTime]::UtcNow
    [ordered]@{ id = $invocation; event = 'start'; utc = $started.ToString('o')
        cwd = (Get-Location).Path; executable = $Exe; arguments = $Arguments } |
        ConvertTo-Json -Compress -Depth 4 | Add-Content -LiteralPath $ledger -Encoding UTF8
    & $Exe @Arguments
    $exitCode = $LASTEXITCODE
    $ended = [DateTime]::UtcNow
    [ordered]@{ id = $invocation; event = 'exit'; utc = $ended.ToString('o')
        exit = $exitCode; seconds = ($ended - $started).TotalSeconds } |
        ConvertTo-Json -Compress -Depth 4 | Add-Content -LiteralPath $ledger -Encoding UTF8
    if ($exitCode -ne 0) { throw "Command failed with exit code ${exitCode}: $Exe" }
}

function Invoke-NodeSuite([string]$Suite,[string[]]$Files) {
    $reporter = ([uri](Join-Path $PSScriptRoot 'node-test-identity-reporter.mjs')).AbsoluteUri
    $spec = Join-Path $results ("node-$Suite.stdout.log")
    $identities = Join-Path $results ("node-$Suite.events.jsonl")
    Invoke-Checked 'node' (@('--test', '--test-reporter=spec', "--test-reporter-destination=$spec",
        "--test-reporter=$reporter", "--test-reporter-destination=$identities") + $Files)
    if ($Python) {
        Invoke-Checked $resolvedPython @('-B', (Join-Path $PSScriptRoot 'node_test_identities.py'),
            $identities, '--suite', $Suite, '--output', (Join-Path $results "node-$Suite.identities.json"))
    }
}

Write-Host 'BESHStatNG portable regression validation' -ForegroundColor Green
$focusedArguments = @()
if ($TestFilter) { $focusedArguments += @('--filter', $TestFilter) }
if ($NoRestore) { $focusedArguments += '--no-restore' }
Invoke-Checked 'dotnet' (@('test', '.\BESHStat.Core.Tests\BESHStat.Core.Tests.vbproj', '-c', $Configuration, '--logger', 'trx;LogFileName=Core.trx', '--results-directory', $results) + $focusedArguments)
Invoke-Checked 'dotnet' (@('test', '.\BESHStat.Excel.Common.Tests\BESHStat.Excel.Common.Tests.vbproj', '-c', $Configuration, '--logger', 'trx;LogFileName=Common.trx', '--results-directory', $results) + $focusedArguments)

if ($Python) {
    $resolvedPython = & (Join-Path $PSScriptRoot 'resolve-beshstatng-python.ps1') -PythonExe $PythonExe
    Invoke-Checked $resolvedPython @('-B', '.\tools\verify_current_catalog.py')
    Invoke-Checked $resolvedPython @('-B', '.\BESHstatNG\tools\validate_methods_catalog.py')
    Invoke-Checked $resolvedPython @('-B', '.\BESHstatNG\tools\generate_analysis_metadata.py', '--check')
    Invoke-Checked $resolvedPython @('-B', '.\BESHStatNG_Help_MkDocs\generate_help_resolver_routes.py', '--check')
    Invoke-Checked $resolvedPython @('-B', '.\BESHstatNG\tools\generate_help_links.py', '--methods-yml', '.\BESHStatNG_Help_MkDocs\docs\_meta\methods.yml', '--project-dir', '.\BESHstatNG', '--check')
    Invoke-Checked $resolvedPython @('-B', '.\BESHstatNG\tools\audit_transitional_officejs.py')
    Invoke-Checked $resolvedPython @('-B', '-m', 'unittest', 'discover', '-s', '.\BESHstatNG\tools\tests', '-p', 'test_*.py', '-v')
    Invoke-Checked $resolvedPython @('-B', '-m', 'unittest', 'discover', '-s', '.\BESHStatNG_Help_MkDocs\tests', '-p', 'test_*.py', '-v')
    Invoke-Checked $resolvedPython @('-B', '.\scripts\run_python_verification.py', '--results-directory', $results)
}

if ($Wasm) {
    $buildArguments = @()
    if ($NoRestore) { $buildArguments += @('--no-restore') }
    Invoke-Checked 'dotnet' (@('test', '.\BESHStat.OfficeAddin\tests\OfficeAddin.Tests.csproj', '-c', $Configuration, '--logger', 'trx;LogFileName=OfficeAddin.trx', '--results-directory', $results) + $focusedArguments)
    Invoke-Checked 'dotnet' (@('build', '.\BESHStat.OfficeAddin\BESHStat.OfficeAddin.csproj', '-c', $Configuration) + $buildArguments)
    Invoke-Checked 'dotnet' (@('test', '.\tests\office-contracts\Execution\Execution.Tests.csproj', '-c', $Configuration, '--logger', 'trx;LogFileName=OfficeExecution.trx', '--results-directory', $results) + $focusedArguments)
    Write-Host 'Office WASM built and managed execution tests run. Browser and Excel checks run separately.' -ForegroundColor Yellow
}

if ($Js) {
    Push-Location (Join-Path $root 'BESHStat.OfficeAddin')
    try {
        Invoke-Checked 'node' @('--check', 'wwwroot/js/officeHost.mjs')
        Invoke-NodeSuite 'office' @('tests/*.test.mjs')
    }
    finally { Pop-Location }
    Invoke-NodeSuite 'help' @('.\BESHStatNG_Help_MkDocs\tests\help-resolver.test.mjs')
    Push-Location (Join-Path $root 'tests/office-contracts')
    try {
        Invoke-Checked 'node' @('--check', 'js/officeBridge.js')
        Invoke-NodeSuite 'contracts' @()
    }
    finally { Pop-Location }
}

if ($Legacy) {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) { throw 'Legacy tests require Windows.' }
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    if (-not (Test-Path $vswhere)) { throw 'vswhere.exe not found. Install Visual Studio 2022/2026.' }
    $versionRange = if ($VisualStudio -eq '2022') { '[17.0,18.0)' } else { '[18.0,19.0)' }
    $msbuild = (& $vswhere -version $versionRange -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild\Current\Bin\MSBuild.exe' | Select-Object -First 1)
    $vsroot = (& $vswhere -version $versionRange -products '*' -property installationPath | Select-Object -First 1)
    if (-not $msbuild -or -not (Test-Path $msbuild)) { throw "MSBuild not found for VS $VisualStudio" }
    if (-not $vsroot) { throw "Visual Studio $VisualStudio installation not found" }
    $legacyArguments = @('.\BESHStatNG.Test\BESHStatNG.Tests.vbproj', '/t:Build', "/p:Configuration=$Configuration", '/m')
    if (-not $NoRestore) {
        Invoke-Checked $msbuild @('.\BESHStatNG.Test\BESHStatNG.Tests.vbproj', '/t:Restore', '/p:RestorePackagesConfig=true', "/p:SolutionDir=$root/", "/p:Configuration=$Configuration")
    }
    $legacyArguments += $LegacyBuildArguments
    if ($PythonExe) { $legacyArguments += "/p:PythonExe=$PythonExe" }
    Invoke-Checked $msbuild $legacyArguments
    $dll = Join-Path $root "BESHStatNG.Test\bin\$Configuration\BESHStatNG.Test.dll"
    if (-not (Test-Path $dll)) { throw "Expected legacy test assembly missing: $dll" }
    $vstest = Join-Path $vsroot 'Common7\IDE\Extensions\TestPlatform\vstest.console.exe'
    if (-not (Test-Path $vstest)) { throw "vstest.console.exe not found: $vstest" }
    $legacyTestArguments = @($dll, '/Logger:trx;LogFileName=Legacy.trx', "/ResultsDirectory:$results")
    if ($LegacyRunSettings) {
        $legacyTestArguments += @('/Platform:x64', "/Settings:$LegacyRunSettings")
    }
    if ($TestFilter) { $legacyTestArguments += "/TestCaseFilter:$TestFilter" }
    Invoke-Checked $vstest $legacyTestArguments
}

Write-Host "Validation commands completed. TRX reports: $results" -ForegroundColor Green
