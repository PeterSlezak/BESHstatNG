using System.Buffers;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed partial class JitterPlotTests
{
    private const string Method = AnalysisIds.JitterPlot;
    private static readonly JsonSerializerOptions EvidenceJson = new(JsonSerializerDefaults.Web) { WriteIndented = true };

    [TestMethod]
    public void TutorialStacksKeepMeasurementsAndUseCommonSpacing()
    {
        double[] measurements = [10, 10, 10, 10, 20, 20, 30];
        double[] centers = [.7, .9, 1.1, 1.3, .9, 1.1, 1];
        var single = Read([.. measurements.Select(value => new object?[] { value })]);
        var horizontal = Worker(single, null, Options("en", ("orientation", "horizontal"), ("layout", "CenteredStacks"), ("spread", ".30")));
        var chart = Chart(horizontal);
        CollectionAssert.AreEqual(measurements, chart.Series[0].Points.Select(point => point.X!.Value).ToArray());
        Close(centers, chart.Series[0].Points.Select(point => point.Y!.Value));
        Assert.AreEqual(.5, chart.YAxis.Minimum);
        Assert.AreEqual(1.5, chart.YAxis.Maximum);
        var original = Preview(horizontal);
        var tutorialSvg = XElement.Parse(original.Svg);
        Assert.IsTrue(Number(Role(tutorialSvg, "measurement-title").Single(), "y") >
            Number(Role(tutorialSvg, "x-axis").Single(), "y1"));
        Assert.AreEqual(0, LayoutErrors(original).Count);
        var resized = Preview(horizontal, new(880, 560));
        Assert.AreNotEqual(original.Svg, resized.Svg);
        Assert.AreEqual(original.Svg, Preview(horizontal).Svg);
        Assert.AreEqual(7, Marks(resized).Length);
        SaveText("tutorial-horizontal.svg", original.Svg);
        Save("tutorial-horizontal-export.json", Export(original));
        Save("tutorial-horizontal-control.json", new { measurements, centers, actual = chart.Series[0].Points });

        var grouped = Read([["A", "B"], [10d, 10d], [10d, 10d], [10d, 20d], [10d, null],
            [20d, null], [20d, null], [30d, null]]);
        var vertical = Worker(grouped, null, Options("en", ("layout", "CenteredStacks"), ("spread", ".30")));
        var verticalChart = Chart(vertical);
        Close(centers, verticalChart.Series[0].Points.Select(point => point.X!.Value));
        CollectionAssert.AreEqual(measurements, verticalChart.Series[0].Points.Select(point => point.Y!.Value).ToArray());
        Close([1.9, 2.1, 2.0], verticalChart.Series[1].Points.Select(point => point.X!.Value));
        CollectionAssert.AreEqual(new[] { 10d, 10d, 20d }, verticalChart.Series[1].Points.Select(point => point.Y!.Value).ToArray());
        var comparison = Preview(vertical);
        Assert.AreEqual(10, Marks(comparison).Length);
        SaveText("comparison-vertical.svg", comparison.Svg);
        Save("comparison-vertical-export.json", Export(comparison));

        var zeros = Chart(Worker(Read([[0d], [-0d], [Math.BitIncrement(0d)]]), null,
            Options("en", ("layout", "CenteredStacks"), ("spread", ".30"))));
        Close([.7, 1.3, 1], zeros.Series[0].Points.Select(point => point.X!.Value));
        Assert.AreEqual(Math.BitIncrement(0d), zeros.Series[0].Points[2].Y);
    }

    [TestMethod]
    public void ViolinExamplesAgreeAndKeepSevenPhysicalSourceCells()
    {
        var wide = Csv("violin-connections-wide.csv");
        var longRows = Csv("violin-connections-long.csv");
        var wideDoc = Worker(Read(wide), null, Options("en", ("spread", ".30")));
        var longDoc = Worker(Read(longRows.Select(row => new[] { row[1] }).ToArray(), 1, 2),
            Read(longRows.Select(row => new[] { row[0] }).ToArray()), Options("en", ("spread", ".30"), ("grouping", "id")));
        var wideChart = Chart(wideDoc);
        var longChart = Chart(longDoc);
        CollectionAssert.AreEqual(new[] { "Z", "A", "M" }, wideChart.Series.Select(item => item.Name).ToArray());
        CollectionAssert.AreEqual(new[] { "Z", "A", "M" }, longChart.Series.Select(item => item.Name).ToArray());
        var values = new[] { 1d, 3d, 10d, 12d, 14d, -4d, 0d };
        CollectionAssert.AreEqual(values, wideChart.Series.SelectMany(item => item.Points).Select(point => point.Y!.Value).ToArray());
        CollectionAssert.AreEqual(values, longChart.Series.SelectMany(item => item.Points).Select(point => point.Y!.Value).ToArray());
        CollectionAssert.AreEqual(wideChart.Series.SelectMany(item => item.Points).Select(point => point.X).ToArray(),
            longChart.Series.SelectMany(item => item.Points).Select(point => point.X).ToArray());
        var wideSources = Cells(wideDoc, JitterChartPreparation.PointsId, 1);
        var longSources = Cells(longDoc, JitterChartPreparation.PointsId, 1);
        CollectionAssert.AreEqual(new[] { "'Input'!A2", "'Input'!A3", "'Input'!B2", "'Input'!B3", "'Input'!B4", "'Input'!C2", "'Input'!C3" }, wideSources);
        CollectionAssert.AreEqual(new[] { "'Input'!B2", "'Input'!B3", "'Input'!B4", "'Input'!B5", "'Input'!B6", "'Input'!B7", "'Input'!B8" }, longSources);
        Save("violin-parity.json", new { groups = wideChart.Series.Select(group => group.Name), values, wideSources, longSources,
            coordinates = wideChart.Series.Select(item => item.Points) });
    }

    [TestMethod]
    public void JitterShuffleIsFixedAcrossCulturesAndReset()
    {
        var raw = Read([[4d], ["1,5"], ["3.25"], [2d]], startColumn: 27);
        var englishOptions = Options("en", ("spread", "0.30"));
        var english = Chart(Worker(raw, null, englishOptions));
        var slovak = Chart(Worker(raw, null, Options("sk", ("spread", "0,30"))));
        var offsets = new[] { -.1, .1, -.3, .3 }; // Park–Miller states 1760180303, 1763115096, 1696057166.
        Close(offsets.Select(value => 1 + value), english.Series[0].Points.Select(point => point.X!.Value));
        Assert.AreEqual("AA", english.Series[0].Name);
        CollectionAssert.AreEqual(new[] { 4d, 1.5d, 3.25d, 2d }, english.Series[0].Points.Select(point => point.Y!.Value).ToArray());
        CollectionAssert.AreEqual(english.Series[0].Points.ToArray(), slovak.Series[0].Points.ToArray());
        CollectionAssert.AreEqual(english.Series[0].Points.ToArray(), Chart(Worker(raw, null, englishOptions)).Series[0].Points.ToArray());
        var strip = Chart(Worker(raw, null, Options("en", ("spread", "0"))));
        Close([1, 1, 1, 1], strip.Series[0].Points.Select(point => point.X!.Value));
        var singleton = Chart(Worker(Read([[0d]]), null, Options("en")));
        Assert.AreEqual(1d, singleton.Series[0].Points[0].X);
        Assert.AreEqual(0d, singleton.Series[0].Points[0].Y);
        Assert.AreEqual(-1d, singleton.YAxis.Minimum);
        Assert.AreEqual(1d, singleton.YAxis.Maximum);
        var constant = Chart(Worker(Read([[2d], [2d], [2d], [2d]]), null, englishOptions));
        Close(offsets.Select(value => 1 + value), constant.Series[0].Points.Select(point => point.X!.Value));
        using var draft = new GraphicsDraft(Method);
        draft.Edit(draft.Profile.Settings.Single(setting => setting.Key == "spread"), ".46");
        Assert.IsFalse(draft.IsValid);
        var invalid = GraphicsWorkerContract.Compute(Method, new([raw, null]), Options("en", ("spread", "-.01")));
        Assert.AreEqual("graphics.jitter-spread", invalid.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
        draft.Reset();
        Assert.IsTrue(draft.IsValid);
        Assert.AreEqual("0.25", draft.Get("spread"));
        Assert.AreEqual("vertical", draft.Get("orientation"));
        Save("jitter-fixed-control.json", new { expectedOffsets = offsets, points = english.Series[0].Points, slovak = slovak.Series[0].Points });
    }

    [TestMethod]
    public void AcquisitionKeepsTypedCaptionsGapsAndLiteralAddresses()
    {
        var wide = Worker(Read([["1", 0d, "1", "1 [2]", "Empty"], [10d, null, 20d, 30d, null],
            [null, 9d, null, 31d, null], [11d, null, 20d, null, null]], 4, 3, "O'Brien & East"), null, Options("en"));
        var wideChart = Chart(wide);
        CollectionAssert.AreEqual(new[] { "1", "D", "1 [3]", "1 [2]" }, wideChart.Series.Select(group => group.Name).ToArray());
        CollectionAssert.AreEqual(new[] { 0d, 9d }, wideChart.Series[1].Points.Select(point => point.Y!.Value).ToArray());
        CollectionAssert.AreEqual(new[] { "'O''Brien & East'!C5", "'O''Brien & East'!C7", "'O''Brien & East'!D4", "'O''Brien & East'!D6",
            "'O''Brien & East'!E5", "'O''Brien & East'!E7", "'O''Brien & East'!F5", "'O''Brien & East'!F6" },
            Cells(wide, JitterChartPreparation.PointsId, 1), string.Join(", ", Cells(wide, JitterChartPreparation.PointsId, 1)));
        StringAssert.Contains(wide.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Message, "Omitted empty groups: 1");
        object?[][] ids = [["ID"], ["A"], [1d], ["1"], ["1 (number)"], ["a"], ["=<b>&'"], ["A"],
            [1.000000000000002], ["Empty"], [null]];
        object?[][] values = [["Value"], [null], [0d], [-2d], [3d], [4d], [5d], [6d], [7d], [null], [9d]];
        var byId = Options("en", ("grouping", "id"), ("layout", "CenteredStacks"));
        var doc = Worker(Read(values, 19, 3), Read(ids, 19, 2), byId);
        var groups = Chart(doc).Series.Select(s => s.Name).ToArray();
        CollectionAssert.AreEqual(new[] { "1 (number) [2]", "1 (text)", "1 (number)", "a", "=<b>&'", "A", "1.000000000000002 (number)" }, groups);
        StringAssert.Contains(Preview(doc).Svg, "=&lt;b&gt;&amp;'");
        CollectionAssert.AreEqual(new[] { "'Input'!C21", "'Input'!C22", "'Input'!C23", "'Input'!C24", "'Input'!C25", "'Input'!C26", "'Input'!C27" },
            Cells(doc, JitterChartPreparation.PointsId, 1));
        var shifted = GraphicsWorkerContract.Compute(Method, new([Read(values, 19, 3), Read(ids, 20, 2)]), byId);
        Assert.AreEqual(1, shifted.Artifacts.OfType<OutputDiagnosticArtifact>().Count(item => item.Severity == OutputDiagnosticSeverity.Fault));
        Assert.AreEqual(1, shifted.Artifacts.Count);
        var empty = Worker(Read([["Value"], [null], ["NaN"]]), null, Options("en"));
        Assert.AreEqual(1, empty.Artifacts.Count);
        StringAssert.Contains(empty.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Message, "no usable observations");
        Save("typed-captions.json", new { names = groups, cells = Cells(doc, JitterChartPreparation.PointsId, 1) });
    }

    [TestMethod]
    public void NativePlanUsesPointTableAndRetainsChartWithoutTextLabelCapability()
    {
        var document = Worker(Read([["First", "=SUM(1,2)"], [10d, 10d], [10d, null], [20d, null], [30d, null]]), null,
            Options("en", ("layout", "CenteredStacks"), ("spread", ".30"), ("size", "7")));
        var (target, plan, prefix) = MixedChartPublicationTests.Output(document);
        var probe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, false);
        var charts = PortableWorksheetCharts.Prepare(prefix, target, plan, "jitter-native", probe, 0,
            false, null, ChartPlacement.Below, default);
        var plot = charts.Plots.Single();
        Assert.AreEqual("office.xy", plot.Renderer);
        Assert.IsFalse(plot.AllowStaticImage);
        Assert.AreEqual(0, plot.Scatter!.HelperPositions);
        Assert.AreEqual("x", plot.Scatter.JitterGroupAxis);
        Assert.AreEqual(1d, plot.Scatter.XMajor);
        Assert.AreEqual(7, plot.Scatter.JitterMarkerSize);
        Assert.IsTrue(plot.Scatter.Series.All(series => series.Markers && !series.Connect));
        CollectionAssert.AreEqual(new[] { "1 | First", "2 | =SUM(1,2)" }, plot.Scatter.Series.Select(series => series.Name).ToArray());
        Close([.7, 1.3, 1, 1], plot.Scatter.Series[0].X);
        CollectionAssert.AreEqual(new[] { 2d }, plot.Scatter.Series[1].X);
        var omitted = PortableWorksheetCharts.Prepare(prefix, target, plan, "jitter-without-native",
            probe with { Native = false }, 0, false, null, ChartPlacement.Below, default);
        Assert.AreEqual(0, omitted.Plots.Count);
        Assert.AreSame(document, prefix.SourceDocument);
        Assert.IsTrue(plan.Tables.Any(table => table.ArtifactId == JitterChartPreparation.PointsId));
        var regions = plan.Tables.Select(table => new WriteRegion(table.ArtifactId, table.Bounds))
            .Concat(charts.Plots.Select(chart => new WriteRegion(chart.ArtifactId, chart.Bounds)));
        var intent = new WriteIntent("jitter-native", "jitter-choice", target.ToTarget(), regions,
            guards: charts.Plots.Select(chart => chart.Bounds), workbookIdentity: "recording");
        Save("jitter-native-worksheet.json", new { plan, intent, plots = charts.Plots });

        var required = plan.Tables.Where(table => table.ArtifactId is JitterChartPreparation.GroupsId or JitterChartPreparation.PointsId)
            .Sum(table => table.RowCount * table.ColumnCount);
        foreach (var allowance in new[] { required - 1, required })
        {
            var settings = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetOutputCells = allowance.ToString(CultureInfo.InvariantCulture) }).Snapshot;
            var bounded = OutputPlanPresentation.Prepare(document, target.ToTarget(), .05, settings, false, out var extract);
            var outcome = PortableWorksheetCharts.Prepare(extract, target, bounded, "jitter-budget", probe, 0,
                false, null, ChartPlacement.Below, default);
            Assert.AreEqual(allowance == required ? 1 : 0, outcome.Plots.Count, $"Allowance {allowance}");
            Assert.AreSame(document, extract.SourceDocument);
        }
    }

    [TestMethod]
    public async Task OffsetPreviewAndBoundChartRequireFreshConsentAfterResizeAndSourceChanges()
    {
        var cells = new object?[][] { ["Group", "Value"], ["A", 10d], ["A", null], ["A", 10d], ["B", -2d], ["B", 3d] };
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
                    var value = cells[row][column];
                    return new CellReply
                    {
                        Kind = value is double ? SpreadsheetCellKind.Number :
                            value is string ? SpreadsheetCellKind.Text : SpreadsheetCellKind.Blank,
                        TextValue = value as string ?? "", NumberValue = value is double number ? number : 0,
                        NumberFormat = "General", NativeErrorCode = ""
                    };
                }).ToList()).ToList())
        };
        var host = new JitterHost();
        var preferences = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "10" }).Snapshot;
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        Assert.IsTrue(new AnalysisNavigationCatalog().TryGet(Method, out var descriptor));
        using var draft = (GraphicsDraft)new AnalysisEditorRegistry().Create(descriptor!)!.Draft;
        draft.Edit(draft.Profile.Settings.Single(setting => setting.Key == "grouping"), "id");
        using var strings = await SankeyWorkflowTests.Strings("en-US");
        await using var state = new AnalysisPilotState(descriptor!, draft, workbook, host, preferences: preferences, strings: strings);
        state.GraphicsReferences[0].Edit("'Input'!B1:B6");
        state.GraphicsReferences[1].Edit("'Input'!A2:A6");
        await state.ValidateAsync();
        Assert.AreEqual("graphics.alignment", state.Code);
        Assert.AreEqual(0, raw.PayloadCells);
        state.GraphicsReferences[1].Edit("'Input'!A1:A6");
        await state.ValidateAsync();
        Assert.IsTrue(state.RequiresInputConsent, state.Code);
        Assert.IsNull(state.PreparedDocument);
        await state.ConfirmReducedInputAsync(false);
        Assert.AreEqual("input.truncation-declined", state.Code);
        Assert.AreEqual(0, raw.Writes);
        await state.ValidateAsync();
        StringAssert.Contains(state.InputTruncationNotice!, "5 of 6");
        await state.ConfirmReducedInputAsync(true);
        Assert.IsTrue(state.Preview?.Valid == true, state.Code);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var report = state.PreparedDocument!;
        var plot = state.Plots.Single();
        CollectionAssert.AreEqual(new[] { "'[Jitter.xlsx]Input'!B2", "'[Jitter.xlsx]Input'!B4", "'[Jitter.xlsx]Input'!B5" }, Cells(report, JitterChartPreparation.PointsId, 1));
        var original = state.PreviewPlot(plot)!;
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "Jitter result");
        state.SetChartPlacement(ChartPlacement.Below);
        await state.InspectAsync();
        Assert.AreEqual("office.xy", host.InspectedCharts.Last().Plots.Single().Renderer);
        Assert.IsNotNull(state.Inspection, state.Code);
        Assert.IsTrue(state.SetChartSize(plot, "880", "560"));
        Assert.IsNull(state.Inspection);
        Assert.AreSame(report, state.PreparedDocument);
        Assert.AreNotEqual(original.Svg, state.PreviewPlot(plot)!.Svg);
        await state.InspectAsync();
        var size = host.InspectedCharts.Last().Plots.Single();
        Assert.AreEqual(880d, size.Width);
        Assert.AreEqual(560d, size.Height);
        Assert.AreEqual(3, size.Scatter!.Series.Sum(series => series.X.Length));
        state.ResetChartSize(plot);
        Assert.IsNull(state.Inspection);
        Assert.AreEqual(original.Svg, state.PreviewPlot(plot)!.Svg);
        state.SetTablesOnly(true);
        await state.InspectAsync();
        Assert.IsNotNull(state.Inspection, state.Code);
        Assert.IsTrue(state.TablesOnly);
        Assert.AreSame(report, state.PreparedDocument);
        state.SetTablesOnly(false);
        await state.InspectAsync();
        host.CheckCode = "user.document-changed";
        await state.WriteAsync();
        Assert.AreEqual(0, raw.Writes);
    }

    private sealed class JitterHost() : PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true)),
        IWorksheetPrefixSourceHost, IGraphicsSourceHost
    {
        public Task<PilotReply?> PinWorksheetPrefixesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token) =>
            throw new AssertFailedException("Expected a graphics snapshot.");
        public Task<PilotReply?> PinGraphicsSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token)
        {
            Sources = sources;
            return Task.FromResult<PilotReply?>(new() { Code = "workbook.ok", SourceToken = "pinned-jitter",
                SessionIdentity = "session-jitter", WorkbookIdentity = "workbook-jitter", WorkbookDisplayName = "Jitter.xlsx" });
        }
    }

    private static GraphicsOptions Options(string culture, params (string Key, string Value)[] edits)
    {
        var values = GraphicsWorkflow.Defaults(Method).Values;
        foreach (var (key, value) in edits) values[key] = value;
        return new(true, culture, values);
    }

    private static SpreadsheetRangeData Read(object?[][] rows, int startRow = 1, int startColumn = 1, string sheet = "Input")
    {
        var cols = rows[0].Length;
        return new()
        {
            StartRow = startRow, StartColumn = startColumn, RowCount = rows.Length, ColumnCount = cols,
            WorkbookId = "test-workbook", WorksheetId = "test-sheet", WorksheetName = sheet,
            Address = SpreadsheetRangeAddress.ColumnLetters(startColumn) + startRow + ":" +
                SpreadsheetRangeAddress.ColumnLetters(startColumn + cols - 1) + (startRow + rows.Length - 1),
            Rows = rows.Select(row => row.Select(value => value switch
            {
                double number => SpreadsheetCellValue.NumberCell(number),
                string text => SpreadsheetCellValue.TextCell(text),
                _ => SpreadsheetCellValue.BlankCell()
            }).ToList()).ToList()
        };
    }

    private static object?[][] Csv(string name)
    {
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (!Directory.Exists(Path.Combine(root.FullName, "BESHStatNG_Help_MkDocs"))) root = root.Parent!;
        return File.ReadLines(Path.Combine(root.FullName, "BESHStatNG_Help_MkDocs/docs/assets/data/114violinplot", name))
            .Select(line => line.Split(',').Select<string, object?>(part =>
                double.TryParse(part, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value
                : part.Length == 0 ? null : part).ToArray()).ToArray();
    }

    private static OutputDocument Worker(SpreadsheetRangeData measurements, SpreadsheetRangeData? ids, GraphicsOptions options)
    {
        var request = GraphicsWorkerContract.Prepare(Method, new([measurements, ids]), options);
        var decoded = GraphicsWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
        return PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(GraphicsWorkerContract.Compute(decoded)));
    }

    private static OutputPlotArtifact Plot(OutputDocument document) => document.Artifacts.OfType<OutputPlotArtifact>().Single();
    private static ChartDescription Chart(OutputDocument document) => Plot(document).Data.PreparedXY;
    private static object?[] Cells(OutputDocument document, string id, int column)
    {
        var table = document.Artifacts.OfType<OutputTableArtifact>().Single(item => item.Id == id);
        return Enumerable.Range(1, table.RowCount - 1).Select(row => table.ValueAt(row, column)).ToArray();
    }

    private static BlockedPlotPreview Preview(OutputDocument document, ChartViewport? size = null)
    {
        var preview = GraphicsSvg.Preview(Plot(document), null, size, default, out var notice);
        Assert.IsNotNull(preview, notice);
        return preview;
    }

    private static XElement[] Marks(BlockedPlotPreview preview) => XElement.Parse(preview.Svg).Elements()
        .Where(element => (string?)element.Attribute("data-role") == "observation").ToArray();

    private static object Export(BlockedPlotPreview preview) => new
    {
        preview.Caption, preview.ArtifactId, preview.Description, preview.Svg, preview.Width, preview.Height, preview.SizeInPoints
    };

    private static void Close(IEnumerable<double> expected, IEnumerable<double> actual)
    {
        var left = expected.ToArray();
        var right = actual.ToArray();
        Assert.AreEqual(left.Length, right.Length);
        for (var index = 0; index < left.Length; index++) Assert.AreEqual(left[index], right[index], 1e-12);
    }

    private static void Save(string name, object value) => SaveText(name, JsonSerializer.Serialize(value, EvidenceJson));

    private static void SaveText(string name, string content)
    {
        if (Environment.GetEnvironmentVariable("BESH_JITTER_EVIDENCE") is not { Length: > 0 } directory) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, name), content);
    }
}
