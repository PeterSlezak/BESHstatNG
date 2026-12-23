# Numerical tests

Run the standalone .NET 10 MSTest project to check [Core](../BESHStat.Core/README.md) independently of Excel. Use a restored checkout and run from the repository root.

```powershell
dotnet test BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj -c Debug --no-restore
```

[MSTestSettings.vb](MSTestSettings.vb) enables method-level parallel execution. Keep tests that replace shared services isolated, including `GlmFitLifecycleTests` and `HsuMcbTests`. Use an isolated serial run for reference capture.

## Checking a scientific change

1. Reproduce the input with its original row order, exclusions, ties, weights and model options. Store the source, version and precision of the independent reference.
2. Compare estimates, diagnostics and availability separately. A refused fit must not publish plausible-looking estimates. A qualified fit can retain estimates when inference is unavailable.
3. Keep the original tolerances. Report the case and field with the largest discrepancy, including the direction and scale of the error.
4. Run the unfiltered suite after the focused checks. Preserve the earlier result if a rerun differs.

For Cox PH diagnostics, match the R time transform, strata, tie method, term mapping and degrees of freedom before comparing global and individual tests. For competing risks, include hidden causes and shifted prediction profiles. For MMRM, retain the original absolute denominator-df tolerance of `0.0005`.

See [test sources](src/), [reference data](TestData/), [Common tests](../BESHStat.Excel.Common.Tests/README.md) and [repository verification](../scripts/README.md).
