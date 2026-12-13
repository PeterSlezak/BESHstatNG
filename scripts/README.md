# Repository verification and development scripts

This directory contains cross-project verification, generation and Python-toolchain discovery helpers. Run PowerShell commands from the **repository root** on a provisioned development machine. The current review policy uses **Debug / no-restore** with Visual Studio 2026 and the installed .NET 10 SDK. Release, native execution, package/workload installation, signing, publishing and deployment are separate actions.

## Main commands

```powershell
# Standard portable Debug regression checks; use a new results directory per run
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 -Configuration Debug -NoRestore -VisualStudio 2026 -ResultsDirectory TestResults/CurrentReview

# Include Windows Legacy when the earlier fail-fast gates permit it
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 -Configuration Debug -NoRestore -Legacy -VisualStudio 2026 -ResultsDirectory TestResults/CurrentReview

# Current standalone Office and WASM managed execution checks
dotnet test BESHStat.OfficeAddin/tests/OfficeAddin.Tests.csproj -c Debug --no-restore
dotnet test BESHStat.WasmSmoke/tests/Execution/Execution.Tests.csproj -c Debug --no-restore
```

`verify-beshstatng.ps1` runs Core then Common, with optional Windows Legacy,
WASM, JS and Python checks (`-Legacy`, `-Wasm`, `-Js`, `-Python`). Its actual
parameters include `-Configuration`, `-VisualStudio`, `-NoRestore`,
`-ResultsDirectory`, `-TestFilter`, `-PythonExe` and `-LegacyBuildArguments`.
Use an already installed Python 3.10+ with PyYAML; `resolve-beshstatng-python.ps1`
discovers an interpreter or respects an explicit override. Do not install
dependencies implicitly. The wrapper does **not** expose a `-Settings`
parameter for test runsettings; use the direct project/VSTest commands for
profile-specific runs. A filtered run is not a definitive census.

**Fail-fast qualification:** retained Common failures make the wrapper return
nonzero before later steps, including Legacy, can execute. Retain the actual
exit code, logs and TRXs. When required, build/run the remaining projects
separately using the standard tracked projects and the appropriate profile.
Do not relabel exit 1 as success or omit failed identities.

### Project-specific test settings

| Assembly | Current policy / profiles |
|---|---|
| Core (.NET 10) | `BESHStat.Core.Tests/MSTestSettings.vb`: method-level parallelization and explicit serial exclusions. |
| Common (.NET 10) | `BESHStat.Excel.Common.Tests/test.common.serial.runsettings` or opt-in `test.common.parallel.runsettings` in the same folder (five class-level workers; 30 reviewed classes in this snapshot). |
| Legacy (.NET Framework 4.8) | Repository-root `test.serial.runsettings` or opt-in `test.parallel.runsettings` (five class-level workers; 70 reviewed classes in this snapshot). |
| Office / Execution | Their own standalone managed projects, not the Common/Legacy parallel profiles. |

```powershell
# Standalone Common; select serial for reference capture and shared-state work
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug --no-restore --settings BESHStat.Excel.Common.Tests/test.common.serial.runsettings
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug --no-restore --settings BESHStat.Excel.Common.Tests/test.common.parallel.runsettings

# Direct Legacy verification (Windows, VS2026, packages already restored)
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

The direct example follows the repository wrapper's VS2026 and DLL locations.
Adapt only to the actual installed toolchain and built assembly if necessary,
including the approved `PythonExe`/Legacy build arguments used by that
checkout. Keep the final VSTest process exit and raw TRX. The Legacy and Common policy guard tests
must pass before their respective selective-parallel profiles are relied on.
Keep unreviewed classes and shared-state/capture methods explicitly serial.
Never use the Legacy root runsettings solution-wide or link one assembly's
policy class into another. Record profile, workers, environment, commands,
assembly hashes and raw results. For an independent capture or timing
comparison, use a serial configuration; do not overwrite an earlier failed run.

## Office and JavaScript checks

```powershell
# Full Office foundation wrapper: normal build/restore behavior
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-office-foundation.ps1 -Configuration Debug

# In the individual project folders, run npm test separately
```

`verify-office-foundation.ps1` checks the Office development host build,
managed tests, Node tests and static assets. It does not expose `-NoRestore`
or a custom results-directory option. It writes its standard result location;
preserve any prior evidence before running it. For no-restore managed reviews,
use explicit build/test commands instead. The script does not sign/deploy a
manifest or drive an authenticated workbook.

Browser simulations and the opt-in genuine Excel Online Edge runner
(`BESHStat.OfficeAddin/tests/browser/live-edge-workflow.mjs`) require separate
authorized setup and disposable workbooks. Do not conflate synthetic host
tests, WASM builds and genuine Excel observations. See the [Office test
guide](../BESHStat.OfficeAddin/tests/README.md).

## Current evidence and preservation — 13 December 2026

The owner-accepted 05.08 isolated Debug census is **30,061 PASS / 13 retained
FAIL / 30,074 total** (all 13 remaining failures are Common comparisons).
Legacy recorded 15,006 PASS / 0 FAIL. The wrapper exited 1; individual
Legacy, Office and Execution suites exited 0. Earlier owner reference and
parallel-test changes remain separately reconciled. The current reference
profile is `CURRENT_OWNER_AUTHORIZED_437_SUCCESSOR`, not an invitation to
refresh goldens or restore archived historical files.

The accepted 05.08 coordinator tail also returned exit 1 on nine
runtime-generated CSVs; their actual bytes match the authenticated prior
captures. The outer tool-return transcript was unavailable; the individual
command logs/TRXs and original assertion remain recorded. In future runs,
separate known generated test outputs from immutable source/dependency
inventories, capture coordinator streams, and detect unexpected files.
Do not exempt all CSVs or relabel the old assertion. The historical
Stage 3.04 inventory still expects 268 declarations and returns nonzero
against the current 274; preserve this distinction.

Use isolated worktrees and new evidence directories. Preserve raw indexes,
logical staging, source identities, reference hashes, output streams and
original failed attempts. Later owner commits must be independently reconciled
at entry; these reviewed counts do not certify the latest integrated snapshot.
The latest reviewed native Excel-DNA, live Office/Edge and browser WASM are
NOT_RUN; Mac is UNOBSERVED. Debug reviews do not establish Release certification.

See the [master plan](../planning/BESHStatNG_CrossPlatform_MasterPlan.md),
[development-validation notes](../docs/architecture/development-validation.md)
and [historical Windows audit tooling](windows-migration-audit/README.md).
