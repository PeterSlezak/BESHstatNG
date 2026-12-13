# BESHStat.Core.Tests — statistical correctness and portability

This **.NET 10 MSTest** project validates [`BESHStat.Core`](../BESHStat.Core/README.md) independently of Excel. Its tests cover statistical accuracy, edge cases, numerical conditioning, regression models and portable calculations. Reference fixtures include NIST ANOVA/linear-regression cases and model data for GLM, GEE, survival, mixed models, multivariate procedures and other supported algorithms.

## Run

From the repository root, using the .NET 10 SDK with dependencies already restored:

```powershell
dotnet test BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj -c Debug --no-restore
```

`MSTestSettings.vb` enables method-level parallel execution in the standalone Core assembly. It explicitly isolates `GlmFitLifecycleTests`, which temporarily replaces shared regression callbacks; other shared-state/timing-sensitive tests retain their source-level serial exclusions. Do not apply the Common or Windows selective-parallel profiles to Core. For reference capture or repeatable timing comparisons, use an explicitly serial test configuration and record it with the results.

Prefer deterministic input/expected-output fixtures, independent numerical references and explicit tolerances. Exercise singular matrices, invalid/missing observations, convergence warnings, tie handling and boundary cases where relevant. Avoid dependencies on workbook state, native Excel and UI controls. Retain historical goldens and nonpassing evidence; do not replace them without a reviewed scientific reason. Numeric p-values must remain numeric and retain full precision; presentation is tested separately.

## Graphics portability regression coverage

The `src/Graphics/` suites now exercise ROC/Q–Q point and reference contracts, box/histogram/violin summaries, XYZ/scatter-matrix/3D projections, specialty-chart measured geometry and multiple-comparison CI coordinates. Prefer pre-edit compatibility fixtures, independent mathematical invariants and copy/identity assertions; a projection compared with its own output is not an independent statistical oracle. The associated Windows adapter tests reside in `BESHStatNG.Test`, not here. Survival/SPC geometry is also covered by existing portable tests. Reference, compatibility, transport and native chart validation remain distinct evidence classes. Historical failures and source-identity restrictions remain in the owner-review evidence.

## Current regression anchors

- The retained 4,999-point Shapiro–Wilk fixture and its positive p-value are documented in [TestData/ShapiroWilk](TestData/ShapiroWilk/README.md).
- The unequal-group Games–Howell independent reference and work/timing coverage are documented in [TestData/GamesHowellReferences](TestData/GamesHowellReferences/README.md).

## Role in development

This is the portable calculation gate. It works alongside [`BESHStat.Excel.Common.Tests`](../BESHStat.Excel.Common.Tests/README.md), the Windows legacy suite and the browser/Office adapter suites. A passing Core test run does **not** demonstrate that a Ribbon form, chart renderer, Excel writer or Mac/Online host works.
