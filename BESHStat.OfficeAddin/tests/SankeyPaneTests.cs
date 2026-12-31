using System.Text.Json;
using BESHStat.OfficeAddin.Components.OptionEditors;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SankeyPaneTests
{
    [TestMethod]
    public async Task RoutedPictureRequiresFreshReviewAndWithholdsUnfitOrInvalidResults()
    {
        var samples = SankeyCorrectionTests.Skip.Select(row => row.ToArray()).ToArray();
        samples[1][0] = "Žilina & <Sever>";
        var raw = Transport(samples);
        var host = new SankeyHost();
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        using var draft = new SankeyDraft { Bridge = true };
        var appearance = new SankeyAppearance(Order: BESHStatNG.Core.SankeyNodeOrderMode.FirstAppearance, Outline: true);
        draft.UpdateAppearance(appearance);
        using var strings = await SankeyWorkflowTests.Strings("en-US");
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.SankeyPlot), draft, workbook, host, strings: strings);
        state.InputReference.Edit("'Input'!A7:C9");
        state.ValueReference.Edit("'Input'!D7:D9");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var document = state.PreparedDocument;
        var plot = state.Plots.Single();
        var defaultPicture = state.PreviewPlot(plot)!;
        Assert.IsNotNull(defaultPicture);
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "Sankey result");
        state.SetChartPlacement(ChartPlacement.Below);
        await state.InspectAsync();
        Assert.AreEqual(0, host.InspectedCharts.Count);
        state.SetAllowChartImage(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Capture("sk-worksheet-default.json", defaultPicture, host);

        Assert.IsTrue(state.SetChartSize(plot, "932", "437"));
        Assert.IsNull(state.Inspection);
        await state.WriteAsync();
        Assert.AreEqual(0, raw.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        var resized = state.PreviewPlot(plot)!;
        Capture("sk-worksheet-resized.json", resized, host);
        CaptureStraight();
        state.ResetChartSize(plot);
        Assert.AreEqual(defaultPicture.Svg, state.PreviewPlot(plot)!.Svg);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);

        draft.UpdateAppearance(appearance with { NodeWidth = 90 });
        Assert.IsTrue(state.SetChartSize(plot, "420", "224"));
        Assert.IsNull(state.Inspection);
        Assert.IsNull(state.PreviewPlot(plot));
        Assert.AreSame(document, state.PreparedDocument);
        Assert.AreEqual(3, plot.Data.Sankey.LinkCount);
        var inspections = host.InspectedCharts.Count;
        await state.WriteAsync();
        Assert.AreEqual(0, raw.Writes);
        state.SetTablesOnly(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Assert.AreEqual(inspections, host.InspectedCharts.Count);

        draft.UpdateAppearance(appearance);
        state.ResetChartSize(plot);
        Assert.AreEqual(defaultPicture.Svg, state.PreviewPlot(plot)!.Svg);
        state.SetAllowChartImage(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        host.CheckCode = "user.document-changed";
        await state.WriteAsync();
        Assert.AreEqual("output.consent-stale", state.Code);
        Assert.AreEqual(0, raw.Writes);
        Assert.IsNull(state.PreparedDocument);

        host.CheckCode = "workbook.ok";
        samples[1][3] = "1,000";
        await state.RunAsync();
        Assert.AreEqual("sankey.weight", state.Code);
        StringAssert.Contains(state.SankeyFault!, "D8");
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(0, raw.Writes);

        void CaptureStraight()
        {
            draft.UpdateAppearance(appearance with { Curvature = 0 });
            SankeyWorkflowTests.SaveText("sk-managed-straight-resized.svg", state.PreviewPlot(plot)!.Svg);
            draft.UpdateAppearance(appearance);
        }
    }

    [TestMethod]
    public async Task StagedCaptureSharesOverlapsAndStaticReviewRequiresFreshConfirmation()
    {
        var desc = AnalysisCatalog.GetById(AnalysisIds.SankeyPlot);
        Assert.AreEqual("Graphics", desc.Category);
        StringAssert.EndsWith(desc.HelpUrl, "/sankey-plot/");
        Assert.IsTrue(new AnalysisNavigationCatalog().TryGet(desc.Id, out _));
        Assert.AreEqual(typeof(SankeyEditor), new AnalysisEditorRegistry().Create(desc)!.ComponentType);
        var samples = SankeyWorkflowTests.Weighted.Select(row => row.ToArray()).ToArray();
        foreach (var row in samples.Skip(1)) if (Equals(row[0], "A")) row[0] = "Žilina & <Sever>";
        var raw = Transport(samples);
        var host = new SankeyHost();
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        using var draft = new SankeyDraft();
        using var strings = await SankeyWorkflowTests.Strings("en-US");
        await using var state = new AnalysisPilotState(desc, draft, workbook, host, strings: strings);
        state.InputReference.Edit("'Input'!A7:C12");
        state.ValueReference.Edit("'Input'!D7:D12");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(24, raw.PayloadCells);
        Assert.AreEqual(2, host.Pinned.Count);
        var document = state.PreparedDocument;
        var plot = state.Plots.Single();
        var scene = state.PreviewPlot(plot)!;
        Assert.IsNotNull(scene);
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "Sankey result");
        state.SetChartPlacement(ChartPlacement.Below);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Assert.AreEqual(0, host.InspectedCharts.Count);
        state.SetTablesOnly(true);
        await state.InspectAsync();
        Assert.AreEqual(0, host.InspectedCharts.Count);
        Assert.AreEqual(0, raw.Writes);
        state.SetAllowChartImage(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Assert.AreEqual("office.png", host.InspectedCharts.Last().Plots.Single().Renderer);
        Capture("worksheet-default.json", scene, host);
        StateCheck();

        Assert.IsTrue(state.SetChartSize(plot, "932", "437"));
        Assert.IsNull(state.Inspection);
        await state.WriteAsync();
        Assert.AreEqual(0, raw.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        var resized = state.PreviewPlot(plot)!;
        var route = host.InspectedCharts.Last().Plots.Single();
        Assert.AreEqual((699d, 327.75d), ChartViewport.WorksheetPoints(route));
        Assert.AreEqual(0, state.WorksheetChartDecisions.Single().Bindings.Count);
        Capture("worksheet-resized.json", resized, host);
        StateCheck();

        host.InspectPlots = (_, reply, _) =>
        {
            reply!.PlotDimensions = [new(698, 327.75)];
            return Task.FromResult<PilotReply?>(reply);
        };
        await state.InspectAsync();
        Assert.AreEqual("host.invalid-response", state.Code);
        await state.WriteAsync();
        Assert.AreEqual(0, raw.Writes);
        host.InspectPlots = null;
        Assert.AreEqual(24, raw.PayloadCells);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        if (Environment.GetEnvironmentVariable("BESH_1009_EVIDENCE") is { } evidence &&
            File.Exists(Path.Combine(evidence, "worksheet-reply.json")))
        {
            var observed = JsonSerializer.Deserialize<PilotReply>(File.ReadAllText(Path.Combine(evidence, "worksheet-reply.json")),
                new JsonSerializerOptions(JsonSerializerDefaults.Web))!;
            var (measuredIntent, pictures) = host.InspectedCharts.Last();
            observed.ChartInspection = PortableChartTests.InspectionIdentity(measuredIntent, observed.ObservationIdentity!, pictures);
            Assert.IsTrue(WorksheetChartBindings.Matches(pictures, host.InspectedPlan!, measuredIntent, observed, true),
                "The production writer's captured picture observation must pass managed validation.");
        }
        raw.WriteReply = new() { State = OutputWriteState.Completed, Code = "output.completed", MutationMayHaveOccurred = true,
            ConfirmedWrittenIds = host.InspectedCharts.Last().Intent.Regions.Select(item => item.ArtifactId).ToList(),
            ConfirmationRequired = false };
        await state.WriteAsync();
        Assert.AreEqual(1, raw.Writes, state.Code);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome?.State, state.Code);

        // A selected weight range entirely inside the stage block is read once.
        state.ValueReference.Edit("'Input'!C7:C12");
        await state.RunAsync();
        Assert.AreEqual("sankey.weight", state.Code);
        StringAssert.Contains(state.SankeyFault!, "Worksheet row 8");
        Assert.AreEqual(42, raw.PayloadCells);
        Assert.AreEqual(1, host.Pinned.Count);
        await state.WriteAsync(true);
        Assert.AreEqual(1, raw.Writes);
        void StateCheck() => Assert.AreSame(document, state.PreparedDocument);
    }

    [TestMethod]
    public async Task ExplicitCaptureUsesAllFiveRolesAndTruncationWaitsForConsent()
    {
        object?[][] rows =
        [
            ["Source", "Target", "Weight", "Source stage", "Target stage"],
            ["Same", "Same", 2d, 0, 2], ["Same", "End", 1, 2, 3], ["Later", "End", 0, 2, 3], ["Same", "End", 10, 2, 3]
        ];
        var raw = Transport(rows);
        var host = new SankeyHost();
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        using var draft = new SankeyDraft { LinkMode = true };
        using var strings = await SankeyWorkflowTests.Strings("sk-SK");
        var settings = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "21" }).Snapshot;
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.SankeyPlot), draft, workbook, host,
            preferences: settings, strings: strings);
        state.InputReference.Edit("'Input'!A7:A11"); state.CategoryReference.Edit("'Input'!B7:B11");
        state.ValueReference.Edit("'Input'!C7:C11"); state.TestSdReference.Edit("'Input'!D7:D11");
        await state.RunAsync();
        Assert.AreEqual("sankey.stage-pair", state.Code);
        Assert.AreEqual(0, raw.PayloadCells);
        state.PredictionReference.Edit("'Input'!E7:E11");
        await state.RunAsync();
        Assert.IsTrue(state.RequiresInputConsent, state.Code);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(20, raw.PayloadCells);
        Assert.AreEqual(5, host.Pinned.Count);
        Assert.IsTrue(host.Pinned.All(item => item.Snapshot.RowCount == 4));
        StringAssert.Contains(state.InputTruncationNotice!, "prvých 4 z 5");
        await state.ConfirmReducedInputAsync(false);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, raw.Writes);
        await state.RunAsync();
        await state.ConfirmReducedInputAsync(true);
        Assert.AreEqual("analysis.completed", state.Code);
        var plot = state.Plots.Single();
        CollectionAssert.AreEqual(new[] { 2d, 0, 2, 1 }, plot.Data.Sankey.StageTotals);
        Assert.AreEqual(2, plot.Data.Sankey.Nodes.Count(node => node.Label == "Same"));
        Assert.AreEqual(1, plot.Data.Sankey.ExcludedObservationCount);
        Assert.AreEqual(40, raw.PayloadCells);
        host.CheckCode = "user.document-changed";
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(0, raw.Writes);
        Assert.IsNull(state.PreparedDocument);
    }

    private static void Capture(string name, BlockedPlotPreview chart, SankeyHost host)
    {
        var (intent, plots) = host.InspectedCharts.Last();
        SankeyWorkflowTests.Save(name, new
        {
            plan = host.InspectedPlan, intent, plots,
            export = new { chart.Caption, chart.ArtifactId, chart.Description, chart.Svg, chart.Width, chart.Height, chart.SizeInPoints }
        });
    }

    private static WorkbookAdapterTests.Transport Transport(object?[][] source) => new()
    {
        ReadReference = reference => (new RangeMetadata
        {
            WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName, Address = reference.Address,
            StartRow = reference.StartRow, StartColumn = reference.StartColumn,
            RowCount = reference.RowCount, ColumnCount = reference.ColumnCount
        }, Enumerable.Range(reference.StartRow - 7, reference.RowCount).Select(row =>
            Enumerable.Range(reference.StartColumn - 1, reference.ColumnCount).Select(column =>
            {
                var cell = SankeyWorkflowTests.Cell(source[row][column]);
                return new CellReply { Kind = cell.Kind, TextValue = cell.TextValue, NumberValue = cell.NumberValue,
                    NumberFormat = "General", NativeErrorCode = cell.NativeErrorCode };
            }).ToList()).ToList())
    };

    private sealed class SankeyHost : PortableChartTests.ChartHost, IWorksheetPrefixSourceHost
    {
        internal SankeyHost() : base(new("workbook.ok", "OfficeOnline", true, true, true)) { }
        internal IReadOnlyList<PhysicalSource> Pinned { get; private set; } = [];
        public Task<PilotReply?> PinWorksheetPrefixesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token)
        {
            Pinned = sources;
            return Task.FromResult<PilotReply?>(new() { Code = "workbook.ok", SourceToken = "pinned-sankey", SessionIdentity = "session-sankey",
                WorkbookIdentity = "workbook-sankey", WorkbookDisplayName = "Sankey.xlsx" });
        }
    }
}
