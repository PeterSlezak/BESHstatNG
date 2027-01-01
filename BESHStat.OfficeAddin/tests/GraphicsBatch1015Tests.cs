using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GraphicsBatch1015Tests
{
    private const double NumericTolerance = 1e-12, GeometryTolerance = 1e-8;
    private static readonly JsonSerializerOptions EvidenceJson = new(JsonSerializerDefaults.Web);

    [TestMethod]
    public async Task WorksheetOrderWidthsAndGapsSurviveTheProductionWorker()
    {
        object?[][] rows = [["Quarter", "S1", "S2"], ["Q3", 0, 1], ["Q1", 2, null], ["Q4", 4, 2], ["Q2", 2, 1]];
        var request = GraphicsWorkerContract.Prepare(AnalysisIds.KiteChart, Input(rows, start: 9, column: 2), Options());
        var requestText = request.EncodeStandalone();
        var frames = new List<string>();
        await request.SendAsync((frame, _) => { frames.Add(frame); return Task.CompletedTask; }, default);
        var operation = Guid.NewGuid().ToString("N");
#pragma warning disable CA1416
        for (var i = 0; i < frames.Count; i++) Assert.IsTrue(GeeWorkerEntry.AppendGeeInput(i, frames[i]));
        var pages = GeeWorkerEntry.FinishWorksheetInput(frames.Count, operation, request.Workflow);
        Assert.IsTrue(pages > 0);
        var output = await CompetingRiskResultPages.ReadAsync(pages,
            i => ValueTask.FromResult(GeeWorkerEntry.TakeWorksheetResultPage(i)),
            CompetingRiskResultPages.WorksheetReceiptId, operation, workflow: request.Workflow);
#pragma warning restore CA1416

        var source = Table(output.Artifacts, "kite-positions");
        CollectionAssert.AreEqual(new[] { "Q3", "Q1", "Q4", "Q2" },
            Enumerable.Range(1, 4).Select(row => (string)source[row, 3]!).ToArray());
        var audit = Table(output.Artifacts, "kite-audit");
        double?[] expectedHalfWidths = [0, .1, .2, null, .4, .2, .2, .1];
        Assert.AreEqual(9, audit.GetLength(0));
        for (var i = 0; i < expectedHalfWidths.Length; i++)
        {
            var row = i + 1;
            Assert.AreEqual(10 + i / 2, Convert.ToInt32(audit[row, 0]));
            Assert.AreEqual(i % 2 == 0 ? "C" : "D", audit[row, 1]);
            if (expectedHalfWidths[i] is not { } expected)
            {
                Assert.IsNull(audit[row, 4]);
                Assert.IsNull(audit[row, 6]);
                Assert.AreEqual("Gap: blank", audit[row, 5]);
                continue;
            }

            var center = i % 2 == 0 ? 2 : 1;
            Assert.AreEqual("Admitted", audit[row, 5]);
            Close(expected, Number(audit[row, 6]));
            Close(expected, Number(audit[row, 7]) - center);
            Close(expected, center - Number(audit[row, 8]));
        }
        Close(0, Number(audit[1, 4]));
        Close(2, Number(audit[5, 6]) / Number(audit[6, 6]));
        Close(Number(audit[3, 6]), Number(audit[6, 6]));
        var endpoints = Table(output.Artifacts, "kite-endpoints");
        Assert.AreEqual(5, endpoints.GetLength(0));
        for (var row = 1; row < endpoints.GetLength(0); row++)
        {
            Close(0, Number(endpoints[row, 4]));
            Close(Number(endpoints[row, 2]), Number(endpoints[row, 3]));
        }

        var plot = output.Artifacts.OfType<OutputPlotArtifact>().Single();
        Assert.IsFalse(GraphicsSvg.IsNative(plot));
        var scene = Scene(plot);
        CollectionAssert.AreEqual(new[] { "Q3", "Q1", "Q4", "Q2" }, Marks(scene, "kite-position").Select(label => label.Value).ToArray());
        Assert.AreEqual("Quarter", Marks(scene, "kite-axis-title").Single().Value);
        Assert.AreEqual("S1", Marks(scene, "kite-series-1").Single().Value);
        Assert.AreEqual("S2", Marks(scene, "kite-series-2").Single().Value);

        var center1 = Marks(scene, "kite-center-1").Single();
        var center2 = Marks(scene, "kite-center-2").Single();
        var x = Attribute(center2, "x1");
        var step = (Attribute(center2, "x2") - x) / 5;
        var s1 = Coordinates(Marks(scene, "kite-band-1").Single());
        var s2 = Marks(scene, "kite-band-2").Select(Coordinates).ToArray();
        Assert.AreEqual(2, s2.Length);
        Close(x + step, s2[0].Max(p => p.X), GeometryTolerance);
        Close(x + 3 * step, s2[1].Min(p => p.X), GeometryTolerance);
        Assert.IsFalse(s2.SelectMany(points => points).Any(p => Math.Abs(p.X - (x + 2 * step)) <= GeometryTolerance));

        double WidthAt((double X, double Y)[] coordinates, double abscissa, double center)
        {
            var y = coordinates.Where(point => Math.Abs(point.X - abscissa) <= GeometryTolerance).Select(point => point.Y).ToArray();
            Assert.AreEqual(2, y.Length);
            Close(center - y.Min(), y.Max() - center, GeometryTolerance);
            return y.Max() - y.Min();
        }

        var y1 = Attribute(center1, "y1");
        var y2 = Attribute(center2, "y1");
        var width1 = WidthAt(s1, x + 3 * step, y1);
        var width2 = WidthAt(s2[1], x + 3 * step, y2);
        Close(0, WidthAt(s1, x + step, y1), GeometryTolerance);
        Close(2, width1 / width2);
        Close(width2, WidthAt(s1, x + 2 * step, y1), GeometryTolerance);

        var resized = Scene(plot, new(932, 437));
        Assert.AreEqual("0 0 932 437", (string?)resized.Attribute("viewBox"));
        CollectionAssert.AreEqual(new[] { "Q3", "Q1", "Q4", "Q2" }, Marks(resized, "kite-position").Select(label => label.Value).ToArray());
        Assert.IsNull(GraphicsSvg.Preview(plot, null, new(420, 224), default, out _));
        Assert.AreEqual(scene.ToString(), Scene(plot).ToString());
        Save("control-input.json", JsonSerializer.Serialize(new { Rows = rows, HeadingRow = 9, FirstColumn = "B" }, EvidenceJson));
        Save("worker-request.json", requestText);
        Save("retained-document.json", PortableOutputCodec.WriteDocument(output));
        Save("control-default.svg", scene.ToString(SaveOptions.DisableFormatting));
        Save("control-932x437.svg", resized.ToString(SaveOptions.DisableFormatting));
        Save("control-audit.json", JsonSerializer.Serialize(new
        {
            ExpectedHalfWidths = expectedHalfWidths, ActualHalfWidths = Enumerable.Range(1, 8).Select(i => audit[i, 6]),
            ExpectedWidthRatioAtQ4 = 2, ActualWidthRatioAtQ4 = width1 / width2, Positions = Matrix(source),
            Observations = Matrix(audit), Endpoints = Matrix(endpoints)
        }, EvidenceJson));
    }

    [TestMethod]
    public void InvalidAndOversizedSourcesPreserveTheAuditContract()
    {
        var zero = Run([[0, 0], [0, 0]], Options(headings: false));
        Assert.AreEqual("kite.no-positive-values", Fault(zero).Code);
        Assert.AreEqual(5, Table(zero.Artifacts, "kite-audit").GetLength(0));
        var negative = Run([["Position", "S1"], ["first", 1], ["second", -1]], Options(), 9, 2);
        Assert.AreEqual("kite.invalid-value", Fault(negative).Code);
        StringAssert.Contains(Fault(negative).Message, "Transect!C11");
        Assert.AreEqual("Invalid: negative", Table(negative.Artifacts, "kite-audit")[2, 5]);

        object?[][] mixed =
        [
            ["Position", "A", "B"], [1, 2, SpreadsheetCellValue.ErrorCell("#N/A", "NotAvailable")],
            ["1", null, 2], ["a", "missing", 4], ["A", 0, 1]
        ];
        var typed = Run(mixed, Options(locale: "sk"));
        var labels = Table(typed.Artifacts, "kite-positions");
        Assert.IsInstanceOfType<double>(labels[1, 1]);
        Assert.IsInstanceOfType<string>(labels[2, 1]);
        CollectionAssert.AreEqual(new[] { "1 (číslo)", "1 (text)", "a", "A" },
            Enumerable.Range(1, 4).Select(index => (string)labels[index, 3]!).ToArray());
        var audit = Table(typed.Artifacts, "kite-audit");
        Assert.AreEqual("#N/A (NotAvailable)", audit[2, 3]);
        Assert.IsNull(audit[2, 6]);
        Assert.IsNull(audit[5, 6]);
        Close(0, Number(audit[7, 6]));

        var wide = Run(Enumerable.Repeat(Enumerable.Repeat<object?>(1, GraphicsBatch1015.MaximumDrawingSeries + 1)
            .ToArray(), 2).ToArray(), Options(headings: false));
        Assert.IsNull(wide.Scene);
        Assert.IsNotNull(wide.Notice);
        Assert.AreEqual(1 + 2 * (GraphicsBatch1015.MaximumDrawingSeries + 1), Table(wide.Artifacts, "kite-audit").GetLength(0));
        var over = Run(Enumerable.Repeat<object?[]>([1], GraphicsBatch1015.MaximumObservations + 1).ToArray(), Options(headings: false));
        Assert.AreEqual("kite.report-limit", Fault(over).Code);
        Save("cases-audit.json", JsonSerializer.Serialize(new { Typed = Matrix(labels), Observations = Matrix(audit),
            Negative = Fault(negative).Message, CapacityNotice = wide.Notice }, EvidenceJson));
    }

    [TestMethod]
    public void BundledTransectPreservesPositionsAndSharedMaxima()
    {
        var path = Path.Combine(AppContext.BaseDirectory, "KiteExamples", "112kitechart.csv");
        var fields = File.ReadLines(path).Select(line => line.Split(',')).ToArray();
        Assert.IsTrue(fields.All(row => row.Length == 6));
        object?[][] rows = [fields[0], .. fields.Skip(1).Select(row => row.Select(value =>
            (object?)double.Parse(value, CultureInfo.InvariantCulture)).ToArray())];
        Assert.AreEqual(17, rows.Length);

        var result = Run(rows, Options());
        Assert.IsNotNull(result.Scene);
        var positions = Table(result.Artifacts, "kite-positions");
        CollectionAssert.AreEqual(Enumerable.Range(0, 16).Select(index => index * 10d).ToArray(),
            Enumerable.Range(1, 16).Select(index => Number(positions[index, 1])).ToArray());
        var series = Table(result.Artifacts, "kite-series");
        string[] names = ["Heather", "Grass", "Sedge", "Bracken", "Bilberry"];
        double[] maxima = [38, 38, 40, 40, 23];
        int[] positionsOfMaxima = [40, 80, 70, 100, 50];
        var audit = Table(result.Artifacts, "kite-audit");
        Assert.AreEqual(81, audit.GetLength(0));
        for (var column = 0; column < maxima.Length; column++)
        {
            Assert.AreEqual(names[column], series[column + 1, 2]);
            Close(maxima[column], Number(series[column + 1, 4]));
            var row = positionsOfMaxima[column] / 10 * 5 + column + 1;
            Close(maxima[column], Number(audit[row, 4]));
            Close(.4 * maxima[column] / 40, Number(audit[row, 6]));
            Assert.AreEqual(16, Convert.ToInt32(series[column + 1, 5]));
        }
        Close(.22, Number(audit[12 * 5 + 5, 6]));
        var output = GraphicsWorkerContract.Compute(AnalysisIds.KiteChart, Input(rows), Options());
        Save("bundled-transect.svg", Scene(output.Artifacts.OfType<OutputPlotArtifact>().Single()).ToString(SaveOptions.DisableFormatting));
        Save("bundled-transect.json", JsonSerializer.Serialize(new { ExpectedMaxima = maxima, ExpectedPositions = positionsOfMaxima,
            Positions = Matrix(positions), Series = Matrix(series) }, EvidenceJson));
    }

    private static GraphicsOptions Options(bool headings = true, string locale = "en") =>
        new(headings, locale, GraphicsBatch1015.Profile(AnalysisIds.KiteChart).Settings.ToDictionary(setting => setting.Key, setting => setting.Default));

    private static GraphicsResult Run(object?[][] rows, GraphicsOptions options, int start = 1, int column = 1) =>
        GraphicsBatch1015.Run(AnalysisIds.KiteChart, Input(rows, start, column), options, default);

    private static GraphicsInput Input(object?[][] rows, int start = 1, int column = 1) =>
        new([new SpreadsheetRangeData
        {
            WorkbookName = "Kite example.xlsx", WorkbookId = "kite-book", WorksheetName = "Transect", WorksheetId = "transect",
            Address = $"{SpreadsheetRangeAddress.ColumnLetters(column)}{start}:{SpreadsheetRangeAddress.ColumnLetters(column + rows[0].Length - 1)}{start + rows.Length - 1}",
            StartRow = start, StartColumn = column, RowCount = rows.Length, ColumnCount = rows[0].Length,
            Rows = rows.Select(row => row.Select(Cell).ToList()).ToList()
        }]);

    private static SpreadsheetCellValue Cell(object? value) => value switch
    {
        null => SpreadsheetCellValue.BlankCell(),
        SpreadsheetCellValue cell => cell,
        string text => SpreadsheetCellValue.TextCell(text),
        _ => SpreadsheetCellValue.NumberCell(Number(value))
    };

    private static OutputDiagnosticArtifact Fault(GraphicsResult result) =>
        result.Artifacts.OfType<OutputDiagnosticArtifact>().Single(issue => issue.Severity == OutputDiagnosticSeverity.Fault);
    private static object?[,] Table(IEnumerable<OutputArtifact> artifacts, string id) =>
        artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == id).Model.Values;
    private static XElement Scene(OutputPlotArtifact plot, ChartViewport? viewport = null) =>
        XElement.Parse(GraphicsSvg.Preview(plot, null, viewport, default, out _)?.Svg
            ?? throw new AssertFailedException("Expected a complete kite drawing."));
    private static XElement[] Marks(XElement scene, string role) => scene.Elements()
        .Where(element => (string?)element.Attribute("data-role") == role).ToArray();

    private static (double X, double Y)[] Coordinates(XElement polygon)
    {
        var xy = ((string)polygon.Attribute("points")!).Split(' ')
            .Select(value => double.Parse(value, CultureInfo.InvariantCulture)).ToArray();
        return Enumerable.Range(0, xy.Length / 2).Select(i => (xy[i * 2], xy[i * 2 + 1])).ToArray();
    }

    private static double Attribute(XElement element, string attribute) => (double)element.Attribute(attribute)!;
    private static double Number(object? value) => Convert.ToDouble(value, CultureInfo.InvariantCulture);
    private static void Close(double expected, double actual, double tolerance = NumericTolerance) =>
        Assert.AreEqual(expected, actual, tolerance);
    private static object?[][] Matrix(object?[,] value) => Enumerable.Range(0, value.GetLength(0))
        .Select(row => Enumerable.Range(0, value.GetLength(1)).Select(column => value[row, column]).ToArray()).ToArray();

    private static void Save(string fileName, string contents)
    {
        if (Environment.GetEnvironmentVariable("BESH_1011_1015_EVIDENCE") is not { } root) return;
        var path = Directory.CreateDirectory(Path.Combine(root, "10.15")).FullName;
        File.WriteAllText(Path.Combine(path, fileName), contents, new UTF8Encoding(false));
    }
}
