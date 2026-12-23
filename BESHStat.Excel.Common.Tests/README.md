# Shared workbook and analysis tests

The .NET 10 MSTest project exercises [Excel.Common](../BESHStat.Excel.Common/README.md) without a running Excel instance. Run from a restored repository root.

```powershell
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug --no-restore --settings BESHStat.Excel.Common.Tests/test.common.serial.runsettings
```

Use the [serial settings](test.common.serial.runsettings) for reference capture and shared state. The [parallel profile](test.common.parallel.runsettings) sets `BESHSTAT_COMMON_SELECTIVE_PARALLEL=1` and uses five class-level workers. Check the [policy](src/CommonParallelTestPolicy.vb) before opting in. Keep shared-state classes such as `SampleSizeScalarFrameworkTests` and `AgreementProtocolTests` isolated.

## What to exercise

- **Acquisition** — headers, blanks, missing values, whole columns, dissimilar range lengths and overlapping roles. Preserve physical row identities and charge each physical input position once.
- **Analysis** — compare the typed request, retained rows, fitted results, contrasts and diagnostics with the corresponding [Core](../BESHStat.Core.Tests/README.md) cases. Validate status maps after source changes.
- **Publication** — verify the ordered extract, roles, units and number formats. A two-column output beginning at D3 with a three-cell allowance writes D3, E3 and D4. E4 must stay unchanged.
- **Lifecycle** — declining reduced input must prevent the fit. Changing only Output must preserve an eligible retained fit. Changing source or model must retire stale results.

Use the [native](../BESHStatNG.Test/README.md) and [Office](../BESHStat.OfficeAddin/tests/README.md) projects for host-specific behaviour. See [all verification commands](../scripts/README.md).
