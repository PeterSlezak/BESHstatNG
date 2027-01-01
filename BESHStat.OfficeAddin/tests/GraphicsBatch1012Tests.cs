using System.Buffers;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GraphicsBatch1012Tests
{
    private const double NumericTolerance = 1e-12, SvgTolerance = 1e-8;
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private static readonly JsonSerializerOptions EvidenceJson = new(JsonSerializerDefaults.Web);

    [TestMethod]
    public void DumbbellPreservesEndpointsEventsDatesAndNativeBindings()
    {
        const string method = AnalysisIds.DumbbellPlot;
        object?[][] source =
        [
            ["Category", "Before", "After"], ["A", 2d, 5d], ["B", 5d, 2d],
            ["Missing", null, 6d], ["C", 3d, 3d], ["D", 0d, 4d]
        ];
        object?[][] observations =
        [
            ["Observation category", "Events"],
            ["A", 2.5d], ["B", 3d], ["A", 4d], [null, null]
        ];
        var input = new GraphicsInput([
            .. Columns(source, 10, 1, 3),
            .. Columns(observations, 30, 7, 2)
        ]);
        var options = Options(method, ("omit", "true"), ("min", "0"), ("max", "6"), ("step", "2"));
        var result = Worker(method, input, options, "dumbbell");
        var pairs = Table(result, "dumbbell-pairs");
        CollectionAssert.AreEqual(new[] { 11, 12, 13, 14, 15 }, Rows(pairs, 0).Select(Convert.ToInt32).ToArray());
        var positions = new[] { 1, 2, 4, 5 };
        var differences = new[] { 3d, -3d, 0d, 4d };
        for (var i = 0; i < positions.Length; i++)
            Close(differences[i], pairs[positions[i], 8]);
        Assert.IsNull(pairs[3, 8]);
        Assert.AreEqual("Incomplete pair", pairs[3, 11]);
        Assert.AreEqual("Source!B12", pairs[2, 4]);
        Assert.AreEqual("Source!C12", pairs[2, 6]);
        var events = Table(result, "dumbbell-events");
        CollectionAssert.AreEqual(new[] { 31, 32, 33, 34 }, Rows(events, 0).Select(Convert.ToInt32).ToArray());
        CollectionAssert.AreEqual(new int?[] { 11, 12, 11, null }, Rows(events, 5)
            .Select(value => value is null ? (int?)null : Convert.ToInt32(value)).ToArray());
        Close(2.5, events[1, 4]);

        var plot = Plot(result);
        var original = Preview(plot, null);
        var svg = XElement.Parse(original.Svg);
        var connectors = Marks(svg, "connector");
        CollectionAssert.AreEqual(new[] { 11, 12, 14, 15 }, connectors.Select(SourceRow).ToArray());
        double X(double value) => 58 + value * (884 - 58) / 6;
        Nearly(X(2), At(connectors[0], "x1"));
        Nearly(X(5), At(connectors[0], "x2"));
        Nearly(X(5), At(connectors[1], "x1"));
        Nearly(X(2), At(connectors[1], "x2"));
        Nearly(X(3), At(connectors[2], "x1"));
        Nearly(X(3), At(connectors[2], "x2"));
        Nearly(X(0), At(connectors[3], "x1"));
        var eventMark = Marks(svg, "observation").Single(item => SourceRow(item) == 31);
        Nearly(X(2.5), At(eventMark, "cx"));
        Nearly(At(connectors[0], "y1"), At(eventMark, "cy"));
        Assert.AreEqual("A", Marks(svg, "category").Single(item => SourceRow(item) == 11).Value);
        CheckSizeAndRestore(plot, original, "dumbbell");
        CaptureStaticWorksheet(result, "dumbbell");

        var nativeInput = new GraphicsInput(input.Ranges[..3].Select(range =>
        {
            var r = range!;
            return new SpreadsheetRangeData
            {
                StartRow = r.StartRow, StartColumn = r.StartColumn, ColumnCount = 1, RowCount = 3,
                WorksheetName = r.WorksheetName, WorkbookId = r.WorkbookId, WorksheetId = r.WorksheetId,
                Address = r.Address.Split(':')[0] + ":" + SpreadsheetRangeAddress.ColumnLetters(r.StartColumn) + "12",
                Rows = r.Rows.Take(3).ToList()
            };
        }).Concat(input.Ranges[3..]).ToArray());
        var nativeResult = Worker(method, nativeInput, Options(method, ("categoryLabels", "false"),
            ("horizontalGrid", "false"), ("min", "0"), ("max", "6"), ("step", "2")), "dumbbell-native");
        var prepared = Plot(nativeResult).Data.PreparedXY;
        Assert.IsNotNull(prepared);
        var native = PortableWorksheetCharts.Compose(prepared, legendEntries: true);
        Assert.IsNotNull(native);
        CollectionAssert.AreEqual(new[] { 2d, 5d }, native.Series.Single(series => series.SeriesId == "connector-11").X);
        CollectionAssert.AreEqual(new[] { 5d, 2d }, native.Series.Single(series => series.SeriesId == "connector-12").X);
        CollectionAssert.AreEqual(new[] { 2d, 5d }, native.Series.Single(series => series.SeriesId == "first").X);
        CollectionAssert.AreEqual(new[] { 5d, 2d }, native.Series.Single(series => series.SeriesId == "second").X);
        CollectionAssert.AreEqual(new[] { 2.5, 3d, 4d }, native.Series.Single(series => series.SeriesId == "observations").X);
        CollectionAssert.AreEqual(new[] { 2d, 1d, 2d }, native.Series.Single(series => series.SeriesId == "observations").Y);
        SaveJson("dumbbell-native-scatter.json", native);
        CaptureNativeWorksheet(nativeResult);

        var dateSource = new GraphicsInput([.. Columns([
            ["Category", "Before", "After"], ["A", DateCell(1.25), DateCell(1.75)]
        ], 2, 1, 3, SpreadsheetDateSystem.Excel1904), null, null]);
        var dateOptions = Options(method, ("basis", "auto"), ("dateLabel", "iso"), ("min", "0"), ("max", "3"),
            ("step", "1"), ("endpointLabels", "true"));
        var dateResult = Worker(method, dateSource, dateOptions, "dumbbell-date");
        var dateAudit = Table(dateResult, "dumbbell-pairs");
        Close(1.25, dateAudit[1, 5]);
        Close(1.75, dateAudit[1, 7]);
        Close(.5, dateAudit[1, 8]);
        var dateSvg = XElement.Parse(Preview(Plot(dateResult), null).Svg);
        Assert.AreEqual("1904-01-02 06:00", Marks(dateSvg, "first-label").Single().Value);
        Assert.AreEqual("1904-01-02 18:00", Marks(dateSvg, "second-label").Single().Value);
        Save("dumbbell-date.svg", dateSvg.ToString(SaveOptions.DisableFormatting));

        var mismatch = Worker(method, dateSource, Options(method, ("basis", "1900")), null);
        Assert.AreEqual("graphics.dumbbell.date-system", mismatch.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
        var originalBasis = dateSource.Ranges[1]!.DateSystem;
        foreach (var range in dateSource.Ranges.OfType<SpreadsheetRangeData>()) range.DateSystem = SpreadsheetDateSystem.Unknown;
        var unknown = Worker(method, dateSource, dateOptions, null);
        Assert.AreEqual("graphics.dumbbell.date-system", unknown.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
        Assert.AreEqual("1904-01-02 06:00", Marks(XElement.Parse(Preview(Plot(Worker(method, dateSource,
            Options(method, ("basis", "1904"), ("dateLabel", "iso"), ("min", "0"), ("max", "3"),
                ("step", "1"), ("endpointLabels", "true")), null)), null).Svg), "first-label").Single().Value);
        foreach (var range in dateSource.Ranges.OfType<SpreadsheetRangeData>()) range.DateSystem = originalBasis;

        var duplicate = Worker(method, new([.. Columns([["A", 2d, 5d], ["A", 3d, 4d]], 2, 1, 3), null, null]),
            Options(method, [], headings: false), null);
        Assert.AreEqual("graphics.dumbbell.invalid-data", duplicate.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
        SaveJson("dumbbell-independent-controls.json", new { source, observations, differences, expectedRows = new[] { 11, 12, 14, 15 },
            expectedEventPrimaryRows = new int?[] { 11, 12, 11, null }, expectedDateIntervalDays = .5,
            expectedDateLabels = new[] { "1904-01-02 06:00", "1904-01-02 18:00" }, actualPairs = RowsAsArrays(pairs),
            actualEvents = RowsAsArrays(events), expectedEventX = X(2.5), actualEventX = At(eventMark, "cx") });
    }

    [TestMethod]
    public void LadderKeepsSourceRowsAndJitterSeparateFromMeasurements()
    {
        const string method = AnalysisIds.LadderPlot;
        object?[][] fixture =
        [
            ["First score", "Second score", "Record", "Group"],
            [2d, 5d, "repeat", 1d], [5d, 2d, "repeat", "1"], [null, 2d, "excluded", "1"],
            [3d, 3d, "tie", "A"], [0d, 4d, "zero", "a"], [2d, 4d, "repeat", 1d]
        ];
        var input = new GraphicsInput(Columns(fixture, 20, 1, 4));
        (string, string)[] selected = [("omit", "true"), ("min", "0"), ("max", "6"), ("step", "2"), ("colors", "ByGroup")];
        var options = Options(method, selected, culture: "sk");
        var result = Worker(method, input, options, "ladder");
        var table = Table(result, "ladder-pairs");
        var positions = new[] { 1, 2, 4, 5, 6 };
        var difference = new[] { 3d, -3d, 0d, 4d, 2d };
        for (var i = 0; i < positions.Length; i++) Close(difference[i], table[positions[i], 5]);
        CollectionAssert.AreEqual(Enumerable.Range(21, 6).ToArray(), Rows(table, 0).Select(Convert.ToInt32).ToArray());
        Assert.IsNull(table[3, 5]);
        Assert.AreEqual("Neúplný pár alebo skupina", table[3, 15]);
        Assert.AreEqual("repeat", table[1, 6]);
        Assert.AreEqual("repeat", table[2, 6]);
        Assert.AreEqual("N:1", table[1, 8]);
        Assert.AreEqual("S:1", table[2, 8]);
        Assert.AreEqual("1 (číslo)", table[1, 9]);
        Assert.AreEqual("1 (text)", table[2, 9]);
        Assert.AreEqual("A", table[4, 9]);
        Assert.AreEqual("a", table[5, 9]);
        Assert.AreEqual(table[1, 14], table[6, 14]);
        Assert.AreNotEqual(table[1, 14], table[2, 14]);
        var legacy = LadderPlotCore.Compute(new[] { 2d, 5d }, new[] { 5d, 2d },
            new[] { "repeat", "repeat" }, new object[] { 1d, "1" });
        Assert.AreEqual(1, legacy.GroupCount);
        Assert.AreEqual("N:1", legacy.GroupLevels.Single().GroupKey);
        Close(.92, table[1, 10]);
        Close(1.08, table[6, 10]);
        Close(1, table[2, 10]);
        Close(1.92, table[5, 11]);
        Close(2.08, table[6, 11]);

        var plot = Plot(result);
        var original = Preview(plot, null);
        Assert.AreEqual(932d, original.Width);
        Assert.AreEqual(437d, original.Height);
        var scene = XElement.Parse(original.Svg);
        var connectors = Marks(scene, "connector");
        CollectionAssert.AreEqual(new[] { 21, 22, 24, 25, 26 }, connectors.Select(SourceRow).ToArray());
        Assert.IsTrue(At(connectors[0], "y1") > At(connectors[0], "y2"));
        Assert.IsTrue(At(connectors[1], "y1") < At(connectors[1], "y2"));
        Nearly(At(connectors[2], "y1"), At(connectors[2], "y2"));
        Nearly(At(connectors[0], "y1"), At(connectors[4], "y1"));
        Assert.AreEqual("repeat, 2", Marks(scene, "first-label").Single(item => SourceRow(item) == 26).Value);
        Assert.AreEqual("zero, 4", Marks(scene, "second-label").Single(item => SourceRow(item) == 25).Value);
        CollectionAssert.AreEqual(new[] { "1 (číslo)", "1 (text)", "A", "a" }, Marks(scene, "legend-label").Select(item => item.Value).ToArray());
        Assert.IsTrue(Marks(scene, "first-leader").Any(item => SourceRow(item) == 26));
        CheckSizeAndRestore(plot, original, "ladder");
        CaptureStaticWorksheet(result, "ladder");

        var repeat = Worker(method, input, options, null);
        Assert.AreEqual(original.Svg, Preview(Plot(repeat), null).Svg);
        var unjittered = Worker(method, input, Options(method, [.. selected, ("jitter", "0")], culture: "sk"), null);
        var unjitteredTable = Table(unjittered, "ladder-pairs");
        var unjitteredScene = XElement.Parse(Preview(Plot(unjittered), null).Svg);
        foreach (var position in positions)
        {
            Close(Convert.ToDouble(table[position, 2]), unjitteredTable[position, 2]);
            Close(Convert.ToDouble(table[position, 4]), unjitteredTable[position, 4]);
            Close(1, unjitteredTable[position, 10]);
            Close(2, unjitteredTable[position, 11]);
        }
        var originalBase = Marks(unjitteredScene, "first").Select(item => At(item, "cx")).Distinct().Single();
        var jittered = Marks(scene, "first").Where(item => SourceRow(item) is 21 or 26).Select(item => At(item, "cx")).ToArray();
        Nearly(originalBase, (jittered[0] + jittered[1]) / 2);
        Assert.IsTrue(jittered[0] < originalBase && jittered[1] > originalBase);
        SaveJson("ladder-independent-controls.json", new { fixture, expectedDifferences = difference,
            expectedJitterX = new[] { .92, 1.08 }, actual = RowsAsArrays(table), actualJitteredCss = jittered });

        var nativeError = SpreadsheetCellValue.ErrorCell("#N/A", "NotAvailable");
        var badInput = new GraphicsInput(Columns([[nativeError, 2d, "bad", "group"]], 78, 4, 4));
        var error = Worker(method, badInput, Options(method, [("omit", "true")], headings: false), null)
            .Artifacts.OfType<OutputDiagnosticArtifact>().Single();
        Assert.AreEqual("graphics.pair.cell-error", error.Code);
        StringAssert.Contains(error.Message, "Source!D78");
        StringAssert.Contains(error.Message, "NotAvailable");
    }

    [TestMethod]
    public void BundledExamplesReconcileWithPreparedRows()
    {
        var dumbbell = LoadCsv("118dumbbellplot", "118dumbbellplot.csv", [1, 2, 4]);
        var ladder = LoadCsv("119ladderplot", "119ladderplot.csv", [2, 3]);
        Assert.AreEqual(50, dumbbell.Length);
        Assert.AreEqual(21, ladder.Length);
        const string dumbbellMethod = AnalysisIds.DumbbellPlot, ladderMethod = AnalysisIds.LadderPlot;
        var dumbbellInput = new GraphicsInput([
            .. Columns(dumbbell.Take(19).Select(row => row[..3]).ToArray(), 1, 1, 3),
            .. Columns(dumbbell.Select(row => row[3..]).ToArray(), 1, 4, 2)
        ]);
        var dumbbellDocument = Worker(dumbbellMethod, dumbbellInput, Options(dumbbellMethod), "dumbbell-csv");
        var pairs = Table(dumbbellDocument, "dumbbell-pairs");
        var events = Table(dumbbellDocument, "dumbbell-events");
        Assert.AreEqual(19, pairs.GetLength(0));
        Assert.AreEqual(50, events.GetLength(0));
        Close(7.7, pairs[1, 8]);
        Close(-1.3, pairs[2, 8]);
        Close(0, pairs[18, 8]);
        Assert.AreEqual(2, Convert.ToInt32(events[3, 5]));
        Assert.AreEqual(19, Convert.ToInt32(events[49, 5]));
        Close(26.8, events[49, 4]);
        Assert.AreEqual(18, Marks(XElement.Parse(Preview(Plot(dumbbellDocument), null).Svg), "connector").Length);

        var ladderInput = new GraphicsInput(Columns(ladder.Select(row => new[] { row[2], row[3], row[0], row[1] }).ToArray(),
            1, 1, 4, columns: [3, 4, 1, 2]));
        var ladderDocument = Worker(ladderMethod, ladderInput, Options(ladderMethod, ("colors", "ByGroup")), "ladder-csv");
        var ladderRows = Table(ladderDocument, "ladder-pairs");
        Assert.AreEqual(21, ladderRows.GetLength(0));
        Close(4, ladderRows[1, 5]);
        Close(0, ladderRows[4, 5]);
        Close(-3, ladderRows[7, 5]);
        Close(6, ladderRows[20, 5]);
        Assert.AreEqual("Source!C2", ladderRows[1, 1]);
        Assert.AreEqual("Source!D2", ladderRows[1, 3]);
        Assert.AreEqual(10, Rows(ladderRows, 7).Count(item => Equals(item, "Control")));
        Assert.AreEqual(10, Rows(ladderRows, 7).Count(item => Equals(item, "Treatment")));
        Close(.92, ladderRows[1, 10]);
        Close(1, ladderRows[2, 10]);
        Close(1.08, ladderRows[3, 10]);
        SaveJson("paired-csv-reconciliation.json", new { dumbbell = new { rows = 49, expectedPairs = 18, expectedEvents = 49,
            actualPairs = RowsAsArrays(pairs), actualEvents = RowsAsArrays(events) }, ladder = new {
            expectedPairs = 20, expectedGroups = new[] { "Control", "Treatment" }, actualRows = RowsAsArrays(ladderRows) } });
    }

    private static GraphicsOptions Options(string method, params (string Key, string Value)[] edits) =>
        Options(method, edits, true);

    private static void CaptureNativeWorksheet(OutputDocument document)
    {
        var (target, plan, prefix) = MixedChartPublicationTests.Output(document);
        const string resultId = "dumbbell-native-proof";
        const long allowance = 10000;
        var probe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true);
        var charts = PortableWorksheetCharts.Prepare(prefix, target, plan, resultId, probe,
            allowance, false, null, ChartPlacement.Below, default);
        var plot = charts.Plots.Single();
        Assert.AreEqual("office.xy", plot.Renderer);
        Assert.IsTrue(plot.ExactSize);
        Assert.IsTrue(plot.Scatter?.HideY == true);
        Assert.IsTrue(plot.Scatter?.VerticalGridlines == true);
        Assert.IsTrue(plot.Scatter?.HorizontalGridlines == false);
        var plots = charts.Plots;
        var regions = plan.Tables.Select(table => new WriteRegion(table.ArtifactId, table.Bounds))
            .Concat(plots.Select(chart => new WriteRegion(chart.ArtifactId, chart.Bounds)));
        var intent = new WriteIntent(resultId, "dumbbell-native-choice", target.ToTarget(), regions,
            guards: plots.Select(chart => chart.Bounds), workbookIdentity: "recording");
        SaveJson("dumbbell-native-worksheet.json", new { plan, intent, plots });
    }

    private static void CaptureStaticWorksheet(OutputDocument document, string name)
    {
        var (target, plan, prefix) = MixedChartPublicationTests.Output(document);
        var resultId = name + "-static-proof";
        var probe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true);
        var denied = PortableWorksheetCharts.Prepare(prefix, target, plan, resultId, probe,
            10000, false, null, ChartPlacement.Below, default);
        Assert.AreEqual(0, denied.Plots.Count);
        Assert.AreEqual("chart.fallback-disabled", denied.Outcomes.Single().Diagnostic);
        Assert.IsTrue(plan.Tables.Count >= 2);
        Assert.AreSame(document, prefix.SourceDocument);
        var accepted = PortableWorksheetCharts.Prepare(prefix, target, plan, resultId, probe,
            10000, true, null, ChartPlacement.Below, default);
        var plot = accepted.Plots.Single();
        Assert.AreEqual("office.png", plot.Renderer);
        Assert.IsTrue(plot.ExactSize);
        Assert.IsTrue(plot.AllowStaticImage);
        Assert.IsNull(plot.Scatter);
        Assert.AreEqual((699d, 327.75d), ChartViewport.WorksheetPoints(plot));
        Assert.AreEqual(Preview(Plot(document), null).Svg, plot.Svg);
        var regions = plan.Tables.Select(table => new WriteRegion(table.ArtifactId, table.Bounds))
            .Append(new WriteRegion(plot.ArtifactId, plot.Bounds));
        var intent = new WriteIntent(resultId, name + "-static-choice", target.ToTarget(), regions,
            guards: accepted.Plots.Select(chart => chart.Bounds), workbookIdentity: "recording");
        SaveJson(name + "-static-worksheet.json", new { plan, intent, plots = accepted.Plots });
    }

    private static GraphicsOptions Options(string method, (string Key, string Value)[] edits, bool headings = true, string culture = "en")
    {
        var values = GraphicsWorkflow.Defaults(method).Values;
        foreach (var (key, value) in edits) values[key] = value;
        return new(headings, culture, values);
    }

    private static OutputDocument Worker(string method, GraphicsInput input, GraphicsOptions options, string? evidence)
    {
        var request = GraphicsWorkerContract.Prepare(method, input, options);
        var wire = request.EncodeStandalone();
        var decoded = GraphicsWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(wire)));
        var output = GraphicsWorkerContract.Compute(decoded);
        var result = PortableOutputCodec.WriteDocument(output);
        if (evidence is not null)
        {
            Save(evidence + "-worker.json", wire);
            Save(evidence + "-result.json", result);
        }
        return PortableOutputCodec.ReadDocument(result);
    }

    private static OutputPlotArtifact Plot(OutputDocument document)
    {
        Assert.IsFalse(document.Artifacts.OfType<OutputDiagnosticArtifact>()
            .Any(artifact => artifact.Severity == OutputDiagnosticSeverity.Fault),
            string.Join("; ", document.Artifacts.OfType<OutputDiagnosticArtifact>().Select(artifact => artifact.Message)));
        return document.Artifacts.OfType<OutputPlotArtifact>().Single();
    }

    private static BlockedPlotPreview Preview(OutputPlotArtifact plot, ChartViewport? viewport)
    {
        var preview = GraphicsSvg.Preview(plot, null, viewport, default, out _);
        Assert.IsNotNull(preview);
        return preview;
    }

    private static void CheckSizeAndRestore(OutputPlotArtifact plot, BlockedPlotPreview original, string name)
    {
        Assert.AreEqual(932d, original.Width);
        Assert.AreEqual(437d, original.Height);
        var larger = Preview(plot, new ChartViewport(1000, 500));
        Assert.AreEqual(1000d, larger.Width);
        Assert.AreEqual(500d, larger.Height);
        Assert.IsNull(GraphicsSvg.Preview(plot, null, new ChartViewport(420, 224), default, out var notice));
        Assert.AreEqual("GraphicsDrawingFit", notice);
        Assert.AreEqual(original.Svg, Preview(plot, null).Svg);
        Save(name + "-default.svg", original.Svg);
        Save(name + "-resized.svg", larger.Svg);
    }

    private static object[,] Table(OutputDocument document, string key) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == key).Model.Values;

    private static object?[] Rows(object[,] table, int column) => Enumerable.Range(1, table.GetLength(0) - 1)
        .Select(row => table[row, column]).ToArray();

    private static object?[][] RowsAsArrays(object[,] table) => Enumerable.Range(0, table.GetLength(0))
        .Select(row => Enumerable.Range(0, table.GetLength(1)).Select(column => table[row, column]).ToArray()).ToArray();

    private static XElement[] Marks(XElement root, string role) => root.Elements()
        .Where(element => element.Name.Namespace == Svg && (string?)element.Attribute("data-role") == role).ToArray();

    private static int SourceRow(XElement element) => (int)element.Attribute("data-source")!;
    private static double At(XElement element, string attribute) => (double)element.Attribute(attribute)!;
    private static void Close(double expected, object? actual) =>
        Assert.AreEqual(expected, Convert.ToDouble(actual, CultureInfo.InvariantCulture), NumericTolerance);
    private static void Nearly(double expected, double actual) => Assert.AreEqual(expected, actual, SvgTolerance);

    private static SpreadsheetRangeData[] Columns(object?[][] rows, int firstRow, int firstColumn, int width,
        SpreadsheetDateSystem dateSystem = SpreadsheetDateSystem.Unknown, int[]? columns = null)
    {
        return Enumerable.Range(0, width).Select(index =>
        {
            var col = columns?[index] ?? firstColumn + index;
            var letters = SpreadsheetRangeAddress.ColumnLetters(col);
            return new SpreadsheetRangeData
            {
                StartRow = firstRow, StartColumn = col, ColumnCount = 1, RowCount = rows.Length,
                WorksheetName = "Source", WorkbookId = "fixture-book", WorksheetId = "fixture-sheet",
                Address = $"{letters}{firstRow}:{letters}{firstRow + rows.Length - 1}", DateSystem = dateSystem,
                Rows = rows.Select(row => new List<SpreadsheetCellValue> { Cell(row[index]) }).ToList()
            };
        }).ToArray();
    }

    private static SpreadsheetCellValue Cell(object? value) => value switch
    {
        SpreadsheetCellValue cell => cell,
        double number => SpreadsheetCellValue.NumberCell(number),
        string text => SpreadsheetCellValue.TextCell(text),
        null => SpreadsheetCellValue.BlankCell(),
        _ => throw new ArgumentException("Unexpected fixture value.")
    };

    private static SpreadsheetCellValue DateCell(double number) =>
        new() { Kind = SpreadsheetCellKind.Number, NumberValue = number, NumberFormat = "yyyy-mm-dd hh:mm" };

    private static object?[][] LoadCsv(string directory, string name, int[] numericColumns)
    {
        DirectoryInfo? folder = new DirectoryInfo(AppContext.BaseDirectory);
        string? path = null;
        while (folder is not null)
        {
            var candidate = Path.Combine(folder.FullName, "BESHStatNG_Help_MkDocs", "docs", "assets", "data", directory, name);
            if (File.Exists(candidate)) { path = candidate; break; }
            folder = folder.Parent;
        }
        Assert.IsNotNull(path);
        return File.ReadLines(path).Select((line, row) => line.Split(',').Select((value, col) =>
            value.Length == 0 ? null : row > 0 && numericColumns.Contains(col)
                ? (object)double.Parse(value, CultureInfo.InvariantCulture) : value).ToArray()).ToArray();
    }

    private static void SaveJson(string name, object value) => Save(name, JsonSerializer.Serialize(value, EvidenceJson));
    private static void Save(string name, string content)
    {
        if (Environment.GetEnvironmentVariable("BESH_1012_EVIDENCE") is { } folder)
            File.WriteAllText(Path.Combine(folder, name), content, new UTF8Encoding(false));
    }
}
