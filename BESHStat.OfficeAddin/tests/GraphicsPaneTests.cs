using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GraphicsPaneTests
{
    internal static readonly object?[][] XyzFixture =
    [
        ["X", "Y", "Z"],
        [0d, 0d, 0d],
        [1d, 0d, 0d],
        [0d, 1d, 0d],
        [0d, 0d, 1d],
        [1d, 2d, 3d]
    ];

    [TestMethod]
    public async Task AlignedXyzCaptureRetainsViewsAndRequiresFreshPictureReview()
    {
        var host = new GraphicsHost();
        var raw = new WorkbookAdapterTests.Transport
        {
            ReadReference = reference => (new RangeMetadata
            {
                WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName, Address = reference.Address,
                StartRow = reference.StartRow, StartColumn = reference.StartColumn,
                RowCount = reference.RowCount, ColumnCount = reference.ColumnCount
            }, Enumerable.Range(reference.StartRow - 1, reference.RowCount).Select(row =>
                Enumerable.Range(reference.StartColumn - 1, reference.ColumnCount).Select(column =>
                {
                    var value = XyzFixture[row][column];
                    return value is double number
                        ? new CellReply { Kind = SpreadsheetCellKind.Number, NumberValue = number, TextValue = "", NumberFormat = "General", NativeErrorCode = "" }
                        : new CellReply { Kind = SpreadsheetCellKind.Text, TextValue = (string)value!, NumberFormat = "General", NativeErrorCode = "" };
                }).ToList()).ToList())
        };
        var settings = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "17" }).Snapshot;
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        Assert.IsTrue(new AnalysisNavigationCatalog().TryGet(AnalysisIds.XYZ3DScatterplot, out var descriptor));
        using var draft = (GraphicsDraft)new AnalysisEditorRegistry().Create(descriptor!)!.Draft;
        using var strings = await SankeyWorkflowTests.Strings("en-US");
        await using var state = new AnalysisPilotState(descriptor!, draft, workbook, host, preferences: settings, strings: strings);
        state.GraphicsReferences[0].Edit("'Input'!A1:A6");
        state.GraphicsReferences[1].Edit("'Input'!B1:B6");
        state.GraphicsReferences[2].Edit("'Input'!C1:C6");
        state.GraphicsReferences[3].Edit("'Input'!A1:A6"); // Also use X as the typed identity.
        await state.ValidateAsync();
        Assert.IsTrue(state.RequiresInputConsent, state.Code);
        Assert.AreEqual(0, raw.Writes);
        Assert.AreEqual(15, raw.PayloadCells);
        Assert.AreEqual(3, host.Sources!.Count);
        Assert.IsTrue(host.Sources.All(part => part.Snapshot.RowCount == 5 && part.Snapshot.StartRow == 1));
        StringAssert.Contains(state.InputTruncationNotice!, "5 of 6");
        await state.ConfirmReducedInputAsync(true);
        Assert.IsTrue(state.Preview?.Valid == true, state.Code);
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(15, raw.PayloadCells);
        var retained = state.PreparedDocument;
        var plot = state.Plots.Single();
        var original = state.PreviewPlot(plot);
        Assert.IsNotNull(original, state.VectorLabelNotice(plot));

        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "XYZ result");
        state.SetChartPlacement(ChartPlacement.Below);
        await state.InspectAsync();
        Assert.AreEqual(0, host.InspectedCharts.Count);
        StringAssert.Contains(state.WorksheetChartDecisions.Single().Reason!, "3D");
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);

        state.SetAllowChartImage(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        SaveChart("xyz-default-worksheet.json", original, host);
        draft.Edit(draft.Profile.Settings.Single(setting => setting.Key == "RotationX"), "90");
        draft.Edit(draft.Profile.Settings.Single(setting => setting.Key == "RotationZ"), "90");
        Assert.IsNull(state.Inspection);
        Assert.IsFalse(state.AllowChartImage);
        Assert.AreNotEqual(original.Svg, state.PreviewPlot(plot)!.Svg);
        Assert.AreSame(retained, state.PreparedDocument);

        Assert.IsTrue(state.SetChartSize(plot, "932", "437"));
        state.SetAllowChartImage(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        var resized = state.PreviewPlot(plot)!;
        var planned = host.InspectedCharts.Last().Plots.Single();
        Assert.AreEqual("office.png", planned.Renderer);
        Assert.IsTrue(planned.ExactSize);
        Assert.IsNull(planned.Scatter);
        Assert.AreEqual(resized.Svg, planned.Svg);
        Assert.IsFalse(resized.Svg.Contains("data-role=\"xyz-tick-x\"", StringComparison.Ordinal));
        Assert.IsFalse(resized.Svg.Contains("data-role=\"xyz-tick-label-x\"", StringComparison.Ordinal));
        StringAssert.Contains(resized.Svg, "data-role=\"xyz-tick-label-y\"");
        StringAssert.Contains(resized.Svg, "data-role=\"xyz-tick-label-z\"");
        Assert.AreEqual((699d, 327.75d), ChartViewport.WorksheetPoints(planned));
        SaveChart("xyz-rotated-worksheet.json", resized, host);

        Assert.IsTrue(state.SetChartSize(plot, "420", "224"));
        Assert.IsNull(state.PreviewPlot(plot));
        Assert.AreEqual("GraphicsDrawingFit", state.VectorLabelNotice(plot));
        Assert.AreSame(retained, state.PreparedDocument);
        state.ResetChartSize(plot);
        draft.ResetView();
        Assert.AreEqual(original.Svg, state.PreviewPlot(plot)!.Svg);
        Assert.AreEqual(15, raw.PayloadCells);
        state.SetAllowChartImage(true);
        await state.InspectAsync();
        host.CheckCode = "user.document-changed";
        await state.WriteAsync();
        Assert.AreEqual(0, raw.Writes);
    }

    [TestMethod]
    public void GraphicsTilesCoverTheUnionAndTheTransportRejectsMalformedScenes()
    {
        var left = new GraphicsRangeTile(7, 3, 5, 4);
        var right = new GraphicsRangeTile(9, 5, 8, 3);
        var pieces = right.Without(left).ToArray();
        Assert.AreEqual(18L, pieces.Sum(piece => piece.Positions));
        Assert.IsTrue(pieces.All(piece => piece.Intersection(left) is null));
        for (var i = 0; i < pieces.Length; i++)
            for (var j = i + 1; j < pieces.Length; j++) Assert.IsNull(pieces[i].Intersection(pieces[j]));
        Assert.AreEqual(new GraphicsRangeTile(9, 5, 3, 2), left.Intersection(right));

        var scene = new GraphicsScene(560, 420, [new("line", [10, 20, 100, 120])]);
        Assert.IsNotNull(GraphicsSvg.Unpack(GraphicsSvg.Pack(scene)));
        foreach (var mark in new GraphicsMark[]
        {
            new("ellipse", [1, 2, 3]), new("path", [1, 2, 3]),
            new("line", [1, 2, 3, double.PositiveInfinity]),
            new("rect", [1, 2, -3, 4]), new("circle", [1, 2, 3], Fill: "url(#unsafe)")
        })
            Assert.AreEqual("", GraphicsSvg.Pack(scene with { Marks = [mark] }));
        Assert.IsNull(GraphicsSvg.Unpack("{\"Marks\":[null],\"Width\":600,\"Height\":600}"));
    }

    private static void SaveChart(string name, BlockedPlotPreview chart, GraphicsHost host)
    {
        var (intent, plots) = host.InspectedCharts.Last();
        Save(name, new { plan = host.InspectedPlan, intent, plots, source = XyzFixture[..5],
            export = new { chart.Caption, chart.ArtifactId, chart.Description, chart.Svg, chart.Width, chart.Height, chart.SizeInPoints } });
    }

    internal static void Save(string name, object value)
    {
        if (Environment.GetEnvironmentVariable("BESH_1011_1015_EVIDENCE") is not { Length: > 0 } directory) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, name), JsonSerializer.Serialize(value, new JsonSerializerOptions(JsonSerializerDefaults.Web)
        {
            WriteIndented = true
        }));
    }

    private sealed class GraphicsHost() : PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true)),
        IWorksheetPrefixSourceHost, IGraphicsSourceHost
    {
        public Task<PilotReply?> PinWorksheetPrefixesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token) =>
            throw new AssertFailedException("Graphics requires the graphics lease.");
        public Task<PilotReply?> PinGraphicsSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token)
        {
            Sources = sources;
            return Task.FromResult<PilotReply?>(new() { Code = "workbook.ok", SourceToken = "pinned-xyz", SessionIdentity = "session-xyz",
                WorkbookIdentity = "workbook-xyz", WorkbookDisplayName = "XYZ.xlsx" });
        }
    }
}
