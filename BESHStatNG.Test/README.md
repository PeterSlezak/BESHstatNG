# BESHStatNG.Test — Windows legacy and host regression tests

This project (`BESHStatNG.Tests.vbproj`) preserves the existing **.NET Framework 4.8** VB.NET/MSTest compatibility and validation suite for the Windows Excel-DNA add-in. It covers legacy statistical and model workflows, host-related transformations, reference outputs and behavior that must not change while code moves to Core/Common.

Its test folders contain historical numeric/model fixtures, NIST/reference data, regression outputs and specialist comparison cases. This project is deliberately separate from the modern `net10.0` Core/Common tests.

## Run

On Windows, open `../BESHStatNG.sln` in **Visual Studio 2026** with the .NET Framework 4.8 developer/targeting tools installed. Restore packages, build the test project and run its tests from Test Explorer or through the repository's legacy validation script:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-beshstatng.ps1 -Legacy -VisualStudio 2026
```

Execute from the repository root. Some older Visual Studio test discovery advisories may remain without implying failure; review the actual results/TRX report.

The standard Legacy project compiles the Common categorical preparation fixtures and the native categorical adapter fixtures. Test Explorer and unfiltered VSTest discovery include both.

The repository-path tests create synthetic checkouts under a unique temporary directory. The fixture checks the same repository markers used by the resolver (the solution and Legacy test project) and rejects any parent inside a qualifying checkout. If process TEMP points into a checkout, the fixture tries the Windows user Temp directory. This works from Test Explorer and VSTest without changing user or machine settings. If neither location is suitable, the test reports how to supply an external process TEMP directory.

## Validation scope

The `src/Charts/Graphics30AdapterTests.vb` through `Graphics35AdapterTests.vb` coverage, together with focused geometry/preparation tests, protects Windows consumption of the new Core/Common chart payloads. These are software-compatibility/adapter checks, not actual Excel COM chart-rendering or GUI automation results. Historical managed failures, concurrent-test timing incidents and source-identity assertions remain documented in the acceptance dossiers; do not relabel them as passing tests.

Run this suite alongside Core/Common tests when migrating Windows calculation or UI-adjacent logic. Automated tests do not replace owner-operated Excel GUI, workbook lifecycle, Ribbon callback, UDF, chart-output and MSI checks. Retain historical tolerances and golden data unless a reviewed numerical change requires updating them. Validate cross-host p-value display and ANOVA/post-hoc outputs by keeping statistical numbers numeric; a passed legacy fixture alone does not establish Office native-style readback.
