# BESHStat.Excel.Common

This **.NET Standard 2.0** VB.NET library connects [Core](../BESHStat.Core/README.md) to the [Windows](../BESHstatNG/README.md) and [Office](../BESHStat.OfficeAddin/README.md) hosts. The assembly is `BESHStat.Excel.Common` and the root namespace is `BESHStatNG.Excel.Common`.

## Follow one analysis

1. **Identify the method.** Use [AnalysisIds](src/Analysis/AnalysisIds.vb), the [catalog](src/Analysis/AnalysisCatalog.vb) and the [typed registry](src/Analysis/AnalysisHandlerRegistry.vb). A Help entry alone does not establish that a host can execute a method.
2. **Prepare the input.** [Input](src/Input/) preserves workbook, sheet, physical row and column identities. Keep missing, error, text and numeric cells distinct. Validate required roles, factor levels, pairing, subject and visit keys before fitting.
3. **Run the calculation.** [Analysis services](src/Analysis/) own option compatibility, preparation and orchestration. Core owns the statistics. Preserve the admitted sample, term assignments and fit identity for subsequent requests.
4. **Describe results.** [Results](src/Results/) and [contracts](src/Contracts/) carry typed cells, probability roles, warnings, availability, plot data and model artifacts. A missing inferential value must keep its reason.
5. **Plan publication.** [Output](src/Output/) describes the retained footprint. The host inspects and confirms that plan against the actual workbook before writing.

## Cell limits and reuse

[WorksheetCellPrefix](src/Input/WorksheetCellPrefix.vb) and [WorksheetOutputPrefix](src/Output/WorksheetOutputPrefix.vb) cover different decisions. Input can change an analysis. Output changes the published extract.

A single acquisition counts a physical cell once across overlapping roles. Reading `A1:B3` and then `B2:C3` uses eight distinct cells. A range at those coordinates on another worksheet has its own identity. Keep omitted positions separate from observed blanks and preserve aligned rows. Confirm a reduced sample before fitting.

For publication, count ordered value positions across all output sections. A partially retained row must not authorize writing its remaining columns. Validate required chart data separately. When only Output or destination changes, invalidate the old plan and consent, then project the same result. Revalidate or retire stale sources and analytical options.

[Portable chart documents](../docs/architecture/portable-chart-document.md) describe prepared geometry and assess host-declared routes. Use `ChartDocumentProjection.Prepare` with the existing composite plan and worksheet extract, or use `Capture` for detached plot artifacts. The chart codec and selector are opt-in Common APIs.

## Build and verify

Run from the root with restored packages.

```powershell
dotnet build BESHStat.Excel.Common/BESHStat.Excel.Common.vbproj -c Debug --no-restore
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug --no-restore --settings BESHStat.Excel.Common.Tests/test.common.serial.runsettings
```

Keep COM, WinForms and Office.js calls in the hosts. Check schema changes against [Common tests](../BESHStat.Excel.Common.Tests/README.md) and [independent readers](../tests/office-contracts/README.md).
