Param(
  [Parameter(Mandatory=$false)][string]$AddinRoot = "..\BESHStatNG",
  [Parameter(Mandatory=$false)][string]$OutputDir = "docs\udf",
  [Parameter(Mandatory=$false)][string]$PythonExe = $env:PythonExe,
  [switch]$Check
)

if (-not [IO.Path]::IsPathRooted($AddinRoot)) { $AddinRoot = Join-Path $PSScriptRoot $AddinRoot }
if (-not [IO.Path]::IsPathRooted($OutputDir)) { $OutputDir = Join-Path $PSScriptRoot $OutputDir }
$udfs = Join-Path $AddinRoot "src\ExcelUDFs"
if (-not (Test-Path $udfs)) {
  throw "UDF folder not found: $udfs"
}

$resolvedPython = & (Join-Path $PSScriptRoot '..\scripts\resolve-beshstatng-python.ps1') -PythonExe $PythonExe
$generatorArguments = @(
  '-B', (Join-Path $PSScriptRoot 'generate_udf_docs_v2.py'),
  '--udfs-dir', $udfs,
  '--output-dir', $OutputDir,
  '--docs-root', (Join-Path $PSScriptRoot 'docs'),
  '--method-links-yaml', (Join-Path $PSScriptRoot 'udf_method_links.yml'),
  '--methods-yml', (Join-Path $PSScriptRoot 'docs\_meta\methods.yml')
)
if ($Check) { $generatorArguments += '--check' }
& $resolvedPython @generatorArguments
if ($LASTEXITCODE -ne 0) { throw "UDF documentation generation/check failed: $LASTEXITCODE" }
