# BESHStatNG.Test — Windows legacy and host regression tests

This project (`BESHStatNG.Tests.vbproj`) preserves the existing **.NET Framework 4.8** VB.NET/MSTest compatibility and validation suite for the Windows Excel-DNA add-in. It covers legacy statistical and model workflows, host-related transformations, reference outputs and behavior that must not change while code moves to Core/Common.

Its test folders contain historical numeric/model fixtures, NIST/reference data, regression outputs and specialist comparison cases. This project is deliberately separate from the modern `net10.0` Core/Common tests.

## Run

On Windows, open `../BESHStatNG.sln` in **Visual Studio 2026** with the .NET Framework 4.8 developer/targeting tools installed. Restore prerequisites separately, then build/test the Debug configuration. From the repository root, the normal verification wrapper is:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 -Configuration Debug -NoRestore -Legacy -VisualStudio 2026
```

The wrapper is fail-fast: a retained Common failure can prevent the later Legacy step from executing. A complete review therefore records a separate standard Legacy build and unfiltered VSTest execution when necessary, preserving the wrapper's actual exit code. See [scripts/README.md](../scripts/README.md) for a direct command.

### Selective parallel execution

Use the repository-root `test.serial.runsettings` for this Legacy assembly's reference captures, shared-state/timing-sensitive work or repeatable baseline runs. The opt-in `test.parallel.runsettings` enables five class-level workers with `BESHSTAT_WINDOWS_SELECTIVE_PARALLEL=1`. `src/WindowsParallelTestPolicy.vb` lists the reviewed cohort (70 classes in this snapshot), checks that every other test class is explicitly serial and protects specific shared-state methods. Keep that policy in the Windows assembly only; do not select these runsettings for standalone Core or Common. Use a single test assembly/profile per review command and preserve the actual settings and TRX evidence.

The current Common assembly has its own separate serial/parallel profiles. See [Common tests](../BESHStat.Excel.Common.Tests/README.md).

The standard Legacy project compiles the Common categorical preparation fixtures and native categorical adapter fixtures (102 restored executions), the shared agreement protocol tests, the shared scalar framework tests, the native scalar framework tests and the repository resolver/policy tests. All compile items must remain in the tracked project; no verification-only link overlay is a substitute for normal discovery. New unreviewed classes must remain explicitly serial, including the scalar framework class; keep the native scalar tests' own serial exclusion.

The repository-path tests create synthetic checkouts under a unique temporary directory. The fixture checks the same repository markers used by the resolver (the solution and Legacy test project) and rejects any parent inside a qualifying checkout. If process TEMP points into a checkout, the fixture tries the Windows user Temp directory. This works from Test Explorer and VSTest without changing user or machine settings. If neither location is suitable, the test reports how to supply an external process TEMP directory.

## Latest reviewed managed baseline

The owner-accepted 05.08 isolated Debug generation recorded **15,006 PASS / 0 FAIL** in Legacy, including 107 additions (68 linked Common scalar executions and 39 native scalar executions). Twenty-four earlier GEE recoveries and the one Windows parallel-policy guard belong to owner-side entry work. Later parallel-test policy/configuration changes are outside that census. No new test execution of this snapshot is claimed.

The repository-path fixture and 102 restored categorical executions must remain present under ordinary Visual Studio/VSTest discovery; prior omissions and environment-dependent failures are preserved as historical evidence.

## Validation scope

The `src/Charts/Graphics30AdapterTests.vb` through `Graphics35AdapterTests.vb` coverage, together with focused geometry/preparation tests, protects Windows consumption of the new Core/Common chart payloads. These are software-compatibility/adapter checks, not actual Excel COM chart-rendering or GUI automation results. Historical managed failures, concurrent-test timing incidents and source-identity assertions remain documented in the acceptance dossiers; do not relabel them as passing tests. Agreement tests cover contradictory role/value/fit input refusals, correct gapped source capture and native chart/table seams. Scalar tests cover thirteen modes in three cultures, native report accumulation and Save projection. Managed recording controls do not certify actual Excel GUI, COM rendering or workbook writes.

Run this suite alongside Core/Common tests when migrating Windows calculation or UI-adjacent logic. Automated tests do not replace owner-operated Excel GUI, workbook lifecycle, Ribbon callback, UDF, chart-output and MSI checks. Retain historical tolerances and golden data unless a reviewed numerical change requires updating them. Validate cross-host p-value display and ANOVA/post-hoc outputs by keeping statistical numbers numeric; a passed legacy fixture alone does not establish Office native-style readback.
