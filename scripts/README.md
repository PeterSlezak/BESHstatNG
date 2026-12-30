# Verify a BESHStatNG change

Run from the repository root in a restored checkout. Use the .NET 10 SDK, Node.js 20+, Python 3.10+ and PyYAML. Windows tests also require Visual Studio 2026 and the .NET Framework 4.8 targeting pack. Use a fresh results directory per run. These instructions cover Debug verification. [Installer preparation](../BESHStatNG_Installer/README.md) is a separate release step.

## Start with the wrapper

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 -Configuration Debug -NoRestore -VisualStudio 2026 -Legacy -ResultsDirectory TestResults/CurrentReview
```

[verify-beshstatng.ps1](verify-beshstatng.ps1) runs Core and Common before optional steps. Its switches include `-Legacy`, `-Wasm`, `-Js` and `-Python`. Use [the Python resolver](resolve-beshstatng-python.ps1) or supply `-PythonExe`. Use direct project commands when selecting runsettings.

**If execution stops early**, save the exit code and logs, then run each outstanding suite directly. In the 07.10 review the wrapper encountered a missing historical Stage 3.04 fixture. Successful direct suites do not clear a wrapper failure.

## Python verification

`-Python` runs the Windows tooling and Help discoveries and the Scripts verification plan. The Scripts runner discovers `scripts/tests` once. The [versioned plan](verification/python-scripts-v1.json) records the ownership of each preserved identity. New identities, and archived selections whose assertion or test module has changed, enter the current stream. A duplicate identity or an unexplained missing identity fails verification.

The Scripts runner writes `python-scripts-accounting.json` in the selected results directory. It records current outcomes, subtest events, class setup failures, methods prevented by setup and historical dispositions. An archived reference requires the pinned original result bytes. A replay requires an isolated copy of the exact source and fixture set. To provide these inputs, set `BESHSTAT_PYTHON_ARCHIVE_EVIDENCE` and `BESHSTAT_PYTHON_ARCHIVE_CONTEXTS` to the independently verified directories for that campaign. Unavailable archived inputs remain blocked. Current failures and unresolved current checks retain a nonzero exit.

Replay stdout, stderr and process exits belong to the historical record. The current counts include only the tests that actually ran on the current checkout.

## Managed suites

Run all four commands individually and use the Windows command below for the fifth suite.

```powershell
dotnet test BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj -c Debug --no-restore
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug --no-restore --settings BESHStat.Excel.Common.Tests/test.common.serial.runsettings
dotnet test BESHStat.OfficeAddin/tests/OfficeAddin.Tests.csproj -c Debug --no-restore
dotnet test tests/office-contracts/Execution/Execution.Tests.csproj -c Debug --no-restore
```

[Core](../BESHStat.Core.Tests/README.md) has method-level parallelism with exclusions. [Common](../BESHStat.Excel.Common.Tests/README.md) and [Windows](../BESHStatNG.Test/README.md) have separate serial and selective parallel profiles. Keep each profile with its own assembly.

## Direct Windows tests

Run in PowerShell with a fresh `TestResults/CurrentReview` folder. Save the VSTest exit code and TRX file.

```powershell
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$vsroot = & $vswhere -version '[18.0,19.0)' -products '*' -requires Microsoft.Component.MSBuild -property installationPath | Select-Object -First 1
if (-not $vsroot) { throw 'Visual Studio 2026 not found.' }
$msbuild = Join-Path $vsroot 'MSBuild\Current\Bin\MSBuild.exe'
$vstest = Join-Path $vsroot 'Common7\IDE\Extensions\TestPlatform\vstest.console.exe'
& $msbuild '.\BESHStatNG.Test\BESHStatNG.Tests.vbproj' /t:Build /p:Configuration=Debug /m:1
if ($LASTEXITCODE -ne 0) { throw "Legacy build failed: $LASTEXITCODE" }
$legacyTestDll = '.\BESHStatNG.Test\bin\Debug\BESHStatNG.Test.dll'
if (-not (Test-Path $legacyTestDll)) { throw 'Expected Legacy test DLL missing.' }
New-Item -ItemType Directory -Force TestResults/CurrentReview | Out-Null
& $vstest $legacyTestDll '/Settings:test.serial.runsettings' '/Logger:trx;LogFileName=Legacy.trx' '/ResultsDirectory:TestResults/CurrentReview'
```

## Node, WebAssembly and Help

```powershell
npm test --prefix BESHStat.OfficeAddin
npm test --prefix tests/office-contracts
node --test BESHStatNG_Help_MkDocs/tests/help-resolver.test.mjs
dotnet build BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj -c Debug --no-restore
```

Follow the [Help guide](../BESHStatNG_Help_MkDocs/README.md) for metadata and strict builds of both editions. See the [Office test guide](../BESHStat.OfficeAddin/tests/README.md) for browser and live-session work. The separate [Office foundation wrapper](verify-office-foundation.ps1) can perform a normal restore.

## Record the outcome

Record the source identity, environment, commands, binary hashes and unfiltered pass, fail and skip counts by assembly. Preserve the failing run when a focused retry passes. Distinguish managed probes, real WebAssembly with simulated interop and live workbook results. Record untested hosts explicitly.

For comparison, the **07.10 shared I/O review** recorded 31,919 managed and 2,062 Node passes. These are historical figures. Use the actual build’s logs for release claims.

[Roadmap](../planning/README.md) · [Archived Windows audit](windows-migration-audit/README.md)
