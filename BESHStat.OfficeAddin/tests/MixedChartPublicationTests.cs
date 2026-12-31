using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class MixedChartPublicationTests
{
    internal static (OutputDocument Document, OutputPlotArtifact Agreement, OutputPlotArtifact Survival,
        OutputPlotArtifact Legacy) Example(bool reverse, bool includeSurvival = true)
    {
        var pairs = Worksheet(17, 8, [
            ["Reference", "Test"], [1, 5], [2, 7], [3, 9], [4, 11], [5, 13], [6, 15], [7, 17], [8, 19]]);
        var input = AgreementPairPreparation.PreparePassingBablok(SpreadsheetSelectionTransport.Capture(pairs).Data,
            new AgreementPairRoles(0, 1), SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Warn);
        Assert.IsTrue(input.Success);
        var agreement = SharedAnalysisApplicationService.Run(AnalysisIds.PassingBablok, input.Data);
        var fit = ((PassingBablokAnalysisResult)agreement.Detail).PlotArtifact;
        var survival = SurvivalApplicationService.RunRange(Worksheet(2, 4, [
            [0,0,"\u017d"], [0,1,"\u017d"], [0,1,"\u017d"], [4,0,"\u017d"], [5,0,"\u017d"], [6,1,"\u017d"],
            [0,0,"A"], [1,1,"A"], [4,1,"A"], [5,0,"A"], [6,1,"A"]]),
            new SurvivalAnalysisOptions(SurvivalAnalysisMode.KaplanMeier, new SurvivalRoleColumns(0, 1, 2),
                SpreadsheetHeaderMode.None, SpreadsheetIncompleteObservationPolicy.Skip,
                new SurvivalOptions { DisplayTitle = false, XUnits = "weeks", ShowLegend = true }));
        Assert.IsNotNull(survival.PlotArtifact);
        var first = OutputDocument.FromPreparedAnalysis(agreement.Document).Artifacts.OfType<OutputTableArtifact>().First();
        var last = new OutputTableArtifact("survival-table", survival.Document.Tables[0].Model);
        var legacy = new OutputPlotArtifact("plot-deming-fit", "deming-fit", "Method comparison",
            OutputPlotData.FromAgreementPlot(new StatisticalPlotSpec("deming-fit", "Legacy neighbor", "X", "Y",
                0, 10, 2, 0, 20, 4, false,
                [new StatisticalPlotSeries("Pairs", [1d, 6d], [4d, 12d], true, false)])), "Legacy neighbor", "Prepared scatter");
        var warning = new OutputDiagnosticArtifact("input-warning", OutputDiagnosticSeverity.Warning, "input.example", "Synthetic warning", "input");
        var unavailable = new OutputPlotArtifact("unavailable", "passing-bablok-fit", "Scatter",
            OutputPlotData.FromAgreementPlot(StatisticalPlotSpec.Unavailable("missing-fit", "Scatter", "No drawable geometry")), "", "No drawable geometry");
        var reference = new OutputPlotArtifact("legacy-reference", "old-reference", "Reference");
        // Tables keep source order regardless of the order of the plots.
        var artifacts = new List<OutputArtifact> { first, reverse ? survival.PlotArtifact : fit, warning, legacy, last };
        if (includeSurvival) artifacts.Add(reverse ? fit : survival.PlotArtifact);
        artifacts.AddRange([unavailable, reference]);
        return (new OutputDocument(artifacts), fit, survival.PlotArtifact, legacy);
    }

    internal static SpreadsheetRangeData Worksheet(int row, int column, object[][] cells)
    {
        var start = SpreadsheetRangeAddress.ColumnLetters(column);
        var end = SpreadsheetRangeAddress.ColumnLetters(column + cells[0].Length - 1);
        return new()
        {
            StartRow = row, StartColumn = column, RowCount = cells.Length, ColumnCount = cells[0].Length,
            WorksheetName = "Input", WorksheetId = "sheet-1", WorkbookId = "verified-Office-workbook",
            Address = $"{start}{row}:{end}{row + cells.Length - 1}",
            Rows = cells.Select(line => line.Select(cell => cell is string text ? SpreadsheetCellValue.TextCell(text)
                : SpreadsheetCellValue.NumberCell(Convert.ToDouble(cell))).ToList()).ToList()
        };
    }

    internal static (OutputTargetDecision Target, OfficeOutputPlan Wire, WorksheetOutputPrefix Prefix) Output(OutputDocument document,
        SpreadsheetOutputDestination destination = SpreadsheetOutputDestination.NewWorksheet)
    {
        var target = TargetPlanner.Create(new SpreadsheetOutputTarget
        {
            Destination = destination, StartRow = 9, StartColumn = 7, WorksheetName = "M\u00e1ria's \u017e"
        }, HostCapabilityProfiles.WindowsExcelDna());
        var wire = OutputPlanPresentation.Prepare(document, target.ToTarget(), .05, OfficePreferenceTests.Snapshot(), false, out var prefix);
        return (target, wire, prefix);
    }

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public void NC2PlansBothNativeArtifactsInDocumentOrder(bool reverse)
    {
        var (document, fit, survival, legacy) = Example(reverse);
        var (target, wire, prefix) = Output(document);
        var route = PortableWorksheetCharts.Prepare(prefix, target, wire, "mixed", new("workbook.ok", "OfficeOnline", true, true, true),
            10000, false, null, ChartPlacement.Below, default);
        CollectionAssert.AreEqual(reverse ? new[] { survival.Id, legacy.Id, fit.Id } : new[] { fit.Id, legacy.Id, survival.Id },
            route.Plots.Select(p => p.ArtifactId).ToArray());
        Assert.IsTrue(route.Plots.Where(p => p.ArtifactId != legacy.Id).All(p => p.Renderer == "office.xy"));
        Assert.AreEqual("chart.legacy-unavailable", route.Outcomes.Single(item => item.ArtifactId == "legacy-reference").Diagnostic);
        var unavailable = route.Outcomes.Single(item => item.ArtifactId == "unavailable");
        Assert.AreEqual("chart.scientific-unavailable", unavailable.Diagnostic);
        Assert.IsFalse(route.Plots.Any(plot => plot.ArtifactId == unavailable.ArtifactId));
    }

    [TestMethod]
    public void NC2KeepsRenderableLegacyNeighbor()
    {
        var (document, fit, _, legacy) = Example(false, includeSurvival: false);
        var (target, wire, prefix) = Output(new OutputDocument(document.Artifacts.Where(a => a.Id != "unavailable")));
        var rendered = AgreementWorksheetPlots.Preview(legacy);
        Assert.IsNotNull(rendered);
        var route = PortableWorksheetCharts.Prepare(prefix, target, wire, "mixed", new("workbook.ok", "OfficeOnline", true, true, true),
            10000, false, null, ChartPlacement.Below, default);
        CollectionAssert.AreEqual(new[] { fit.Id, legacy.Id }, route.Plots.Select(p => p.ArtifactId).ToArray());
    }
    [DataTestMethod]
    [DataRow(70, true)]
    [DataRow(69, false)]
    [DataRow(0, false)]
    public void PassingBablokChargesExactBackingRectangle(int remaining, bool chartFits)
    {
        var (document, fit, _, legacy) = Example(false, includeSurvival: false);
        var (target, wire, prefix) = Output(new OutputDocument(document.Artifacts.Where(a => a.Id != legacy.Id)));
        var planned = PortableWorksheetCharts.Prepare(prefix, target, wire, "budget", new("workbook.ok", "OfficeOnline", true, true, true),
            remaining, false, null, ChartPlacement.Below, default);
        Assert.AreEqual(chartFits ? 1 : 0, planned.Plots.Count);
        if (chartFits) Assert.AreEqual(70, planned.Plots.Single().Scatter!.HelperPositions);
        else Assert.AreEqual("chart.helper-budget", planned.Outcomes.Single(a => a.ArtifactId == fit.Id).Diagnostic);
        Assert.AreEqual(2, wire.Tables.Count);
        Assert.AreSame(fit, prefix.SourceDocument.Artifacts.Single(a => a.Id == fit.Id));
    }

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public void MixedSelectionKeepsNativeWhenOtherChartNeedsImage(bool permission)
    {
        var (document, fit, survival, legacy) = Example(false);
        var (target, wire, prefix) = Output(new OutputDocument(document.Artifacts.Where(a => a.Id != legacy.Id)));
        var selected = PortableWorksheetCharts.Prepare(prefix, target, wire, "mixed-image",
            new("workbook.ok", "OfficeOnline", true, true, false), 10000, permission, null, ChartPlacement.Below, default);
        Assert.AreEqual("office.xy", selected.Plots.First().Renderer);
        Assert.AreEqual(fit.Id, selected.Plots.First().ArtifactId);
        Assert.AreEqual(permission ? "PortableChartImage" : "PortableChartImageDisabled",
            selected.Outcomes.Single(a => a.ArtifactId == survival.Id).MessageKey);
        Assert.AreEqual(permission ? "office.png" : null, selected.Plots.SingleOrDefault(p => p.ArtifactId == survival.Id)?.Renderer);
        Assert.AreEqual(2, wire.Tables.Count);
    }

    [TestMethod]
    public void ExactSharedAllowanceRetainsBothAndOneShortKeepsFirst()
    {
        var (document, fit, survival, legacy) = Example(false);
        var (target, wire, prefix) = Output(new OutputDocument(document.Artifacts.Where(a => a.Id != legacy.Id)));
        var probe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, false, true);
        PortableWorksheetCharts.Plan Plan(long limit) =>
            PortableWorksheetCharts.Prepare(prefix, target, wire, "mixed-budget", probe, limit,
                false, null, ChartPlacement.Below, default);
        var unlimited = Plan(10000);
        var survivalScatter = unlimited.Plots.Single(item => item.ArtifactId == survival.Id).Scatter!;
        Assert.AreEqual(111, survivalScatter.Series.Sum(series => series.X.Length));
        // Two headers/description rows and an X/Y column pair for every retained run.
        var kmCost = (survivalScatter.Series.Max(series => series.X.Length) + 2) * (2 * survivalScatter.Series.Count);
        var exact = Plan(70 + kmCost);
        CollectionAssert.AreEqual(new[] { fit.Id, survival.Id }, exact.Plots.Select(p => p.ArtifactId).ToArray());
        var shortPlan = Plan(69 + kmCost);
        Assert.AreEqual(fit.Id, shortPlan.Plots.Single().ArtifactId);
        Assert.AreEqual("chart.helper-budget", shortPlan.Outcomes.Single(a => a.ArtifactId == survival.Id).Diagnostic);
        Assert.AreSame(survival, prefix.SourceDocument.Artifacts.Single(a => a.Id == survival.Id));
        CollectionAssert.AreEqual(exact.Plots.Select(p => p.ArtifactId).ToArray(),
            Plan(70 + kmCost).Plots.Select(p => p.ArtifactId).ToArray());
    }

    [DataTestMethod]
    [DataRow(SpreadsheetOutputDestination.CurrentWorksheet, false)]
    [DataRow(SpreadsheetOutputDestination.NewWorksheet, false)]
    [DataRow(SpreadsheetOutputDestination.NewWorksheet, true)]
    public async Task ReinspectionTargetsOnlyRejectedArtifact(SpreadsheetOutputDestination destination, bool imageFails)
    {
        var (document, fit, survival, legacy) = Example(false);
        var (target, wire, prefix) = Output(document, destination);
        var probe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true);
        var calls = new List<(IReadOnlyList<WorksheetPlot> Plots, WriteIntent Intent)>();
        var inspected = await PortableWorksheetCharts.InspectAsync(excluded =>
            PortableWorksheetCharts.Prepare(prefix, target, wire, "mixed", probe, 10000, true, null,
                ChartPlacement.Below, default, excluded),
            plots => new("mixed", Guid.NewGuid().ToString("N"), target.ToTarget(), wire.Tables
                .Select(table => new WriteRegion(table.ArtifactId, table.Bounds))
                .Concat(plots.Select(plot => new WriteRegion(plot.ArtifactId, plot.Bounds))),
                guards: plots.Select(plot => plot.Bounds), workbookIdentity: "recording",
                worksheetIdentity: destination == SpreadsheetOutputDestination.CurrentWorksheet ? "existing" : null),
            (plots, intent) =>
            {
                calls.Add((plots, intent));
                return Task.FromResult<PilotReply?>(calls.Count switch
                {
                    1 => new() { Code = "output.chart-backing-unavailable", ChartArtifactId = survival.Id },
                    2 when imageFails => new() { Code = "output.chart-image-unavailable", ChartArtifactId = survival.Id },
                    _ => new() { Code = "workbook.ok", ObservationIdentity = "new-observation" }
                });
            }, default);
        Assert.AreEqual(imageFails ? 3 : 2, calls.Count);
        Assert.AreEqual(calls.Count, calls.Select(c => c.Intent.TargetIdentity).Distinct().Count());
        CollectionAssert.AreEqual(new[] { fit.Id, legacy.Id, survival.Id }, calls[0].Plots.Select(p => p.ArtifactId).ToArray());
        Assert.AreEqual("office.png", calls[1].Plots.Single(p => p.ArtifactId == survival.Id).Renderer);
        CollectionAssert.AreEqual(imageFails ? new[] { fit.Id, legacy.Id } : new[] { fit.Id, legacy.Id, survival.Id },
            inspected.Charts.Plots.Select(p => p.ArtifactId).ToArray());
        Assert.IsTrue(calls.All(c => c.Plots.First().Renderer == "office.xy"));
        Assert.IsTrue(calls.All(c => c.Intent.Regions.Count == 2 + c.Plots.Count));
        Assert.AreEqual("input.example", prefix.SourceDocument.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
        Assert.AreEqual("new-observation", inspected.Observation!.ObservationIdentity);
        var affected = inspected.Charts.Outcomes.Single(outcome => outcome.ArtifactId == survival.Id);
        Assert.AreEqual("output.chart-backing-unavailable", affected.FallbackReason);
        Assert.AreEqual(imageFails ? "output.chart-image-unavailable" : "chart.renderer-selected", affected.Diagnostic);
        if (Environment.GetEnvironmentVariable("BESH_NC_MIXED_CAPTURE") is { Length: > 0 } dir)
        {
            var json = new JsonSerializerOptions(JsonSerializerDefaults.Web);
            File.WriteAllText(Path.Combine(dir, $"mixed-{(int)destination}-{imageFails}.json"),
                JsonSerializer.Serialize(new { wire, calls = calls.Select(c => new { c.Plots, c.Intent }) }, json));
        }
    }

    [TestMethod]
    public void ClippedPrefixOmitsPlotsButRetainsExactTableCells()
    {
        var (document, _, _, _) = Example(false);
        var (target, wire, _) = Output(document);
        var data = OfficePreferenceTests.Snapshot().ToData();
        data.WorksheetOutputCells = "5";
        var prefs = PreferenceSnapshot.Normalize(data).Snapshot;
        wire = OutputPlanPresentation.Prepare(document, target.ToTarget(), .05, prefs, false, out var prefix);
        Assert.AreEqual(5L, prefix.Retained);
        var route = PortableWorksheetCharts.Prepare(prefix, target, wire, "clipped", new("workbook.ok", "OfficeOnline", true, true, true),
            0, true, null, ChartPlacement.Below, default);
        Assert.AreEqual(0, route.Plots.Count);
        Assert.IsTrue(route.Outcomes.All(item => item.Diagnostic == "chart.extract-omitted"));
        Assert.AreEqual(5, wire.Tables.Sum(table => table.Cells.Count));
    }
    [TestMethod]
    public void MixedCapacityKeepsTablesAndNamesOmittedEligibleChart()
    {
        var (document, _, _, legacy) = Example(false);
        var fourth = new OutputPlotArtifact("plot-fourth", legacy.ReferenceKey, legacy.Purpose, legacy.Data, legacy.Caption, legacy.Description);
        var (target, wire, prefix) = Output(new OutputDocument(document.Artifacts.Append(fourth)));
        var route = PortableWorksheetCharts.Prepare(prefix, target, wire, "capacity", new("workbook.ok", "OfficeOnline", true, true, true),
            10000, true, null, ChartPlacement.Below, default);
        Assert.AreEqual(3, route.Plots.Count);
        Assert.AreEqual("chart.capacity", route.Outcomes.Single(item => item.ArtifactId == fourth.Id).Diagnostic);
        Assert.AreEqual(2, wire.Tables.Count);
    }

    [TestMethod]
    public async Task ReinspectionDoesNotTrustAnUnknownArtifactId()
    {
        var (document, _, _, _) = Example(false);
        var (target, wire, prefix) = Output(document);
        var probe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true);
        var count = 0;
        var inspected = await PortableWorksheetCharts.InspectAsync(excluded =>
            PortableWorksheetCharts.Prepare(prefix, target, wire, "stale", probe, 10000, true,
                null, ChartPlacement.Auto, default, excluded),
            plots => new("stale", "intent", target.ToTarget(), wire.Tables.Select(table => new WriteRegion(table.ArtifactId, table.Bounds))
                .Concat(plots.Select(plot => new WriteRegion(plot.ArtifactId, plot.Bounds))), guards: plots.Select(plot => plot.Bounds)),
            (_, _) =>
            {
                count++;
                return Task.FromResult<PilotReply?>(new() { Code = "output.chart-placement-unavailable", ChartArtifactId = "unknown" });
            }, default);
        Assert.AreEqual(1, count);
        Assert.AreEqual("output.chart-placement-unavailable", inspected.Observation!.Code);
        Assert.IsNull(inspected.Observation.ObservationIdentity);
    }
}
