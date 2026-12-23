# BESHStat.Core

The shared VB.NET statistical engine targets **.NET Standard 2.0**. Its root namespace is `BESHStatNG.Core`. The same calculation code runs in the Windows Excel-DNA add-in and the Office WebAssembly development host.

## Where to start

| Change | Source |
|---|---|
| Numerical routines and probability calculations | [Linear algebra](src/LinearAlgebra/) and [basic statistics](src/BaseStat/) |
| Statistical tests, survival and competing risks | [Tests](src/StatTests/) and [survival](src/Survival/) |
| Regression, Cox, GEE and mixed models | [Model implementations](src/RegModels/) |
| Chart data and table preparation | [Graphics](src/Graphics/) and [reporting](src/Reporting/) |
| Reusable worksheet calculations | [Worksheet functions](src/WorksheetFunctions/) |

### Statistical contracts

- Cox proportionality diagnostics use risk-set scores and information, with a joint global test. The rank transform uses all fitted times, including censored observations. The Kaplan–Meier transform uses survival just before the event. Keep diagnostic statistics distinct from the centred scaled Schoenfeld residuals supplied for other purposes.
- Aalen–Johansen estimates retain all causes even if only one curve is displayed. Fine–Gray uses the selected cause and censoring distribution. Retain the supported point estimates and explicit inference restrictions.
- MMRM and LMM retain covariance, rank, convergence and inference checks. A fitted coefficient does not, by itself, establish that a requested small-sample test is available.

Keep workbook access, Excel types, UI, file access and chart rendering in the hosts. [Common](../BESHStat.Excel.Common/README.md) maps typed requests to these routines. Use `Option Strict On` in new portable VB code. Preserve finite-value checks, cancellation and reproducible seeds.

## Build and test

Use a provisioned SDK and restored packages. Run from the repository root.

```powershell
dotnet build BESHStat.Core/BESHStat.Core.vbproj -c Debug --no-restore
dotnet test BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj -c Debug --no-restore
```

See the [numerical test guide](../BESHStat.Core.Tests/README.md) for reference comparisons and the [main README](../README.md) for user workflows.
