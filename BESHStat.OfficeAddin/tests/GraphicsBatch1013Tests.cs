using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualBasic.FileIO;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GraphicsBatch1013Tests
{
    private const double NumericTolerance = 1e-12, GeometryTolerance = 1e-8;
    private static readonly JsonSerializerOptions EvidenceJson = new(JsonSerializerDefaults.Web);
    private static readonly object?[] Headers =
        ["Measure", "Subtitle", "Actual", "Target", "Boundary 1", "Boundary 2", "Boundary 3", "Direction", "Scale maximum", "Major interval"];

    [TestMethod]
    public async Task BandsTargetsAndCaptionsUseTheSharedGeometry()
    {
        object?[][] rows =
        [
            Headers, ["Revenue", "points", 65, 80, 40, 70, 100, null, 100, 20],
            ["Unequal label length", "units", 40, 40, 40, 70, 100, "Lower is better", 100, 20],
            ["Zero", "count", 0, 0, 40, 70, 100, null, 100, 20]
        ];
        var options = Options(actual: true, target: true);
        var request = GraphicsWorkerContract.Prepare(AnalysisIds.BulletChart, Input(rows, start: 12), options);
        var requestText = request.EncodeStandalone();
        var frames = new List<string>();
        await request.SendAsync((frame, _) => { frames.Add(frame); return Task.CompletedTask; }, default);
        var operation = Guid.NewGuid().ToString("N");
#pragma warning disable CA1416
        for (var i = 0; i < frames.Count; i++) Assert.IsTrue(GeeWorkerEntry.AppendGeeInput(i, frames[i]));
        var pages = GeeWorkerEntry.FinishWorksheetInput(frames.Count, operation, request.Workflow);
        Assert.IsTrue(pages > 0);
        var document = await CompetingRiskResultPages.ReadAsync(pages,
            i => ValueTask.FromResult(GeeWorkerEntry.TakeWorksheetResultPage(i)),
            CompetingRiskResultPages.WorksheetReceiptId, operation, workflow: request.Workflow);
#pragma warning restore CA1416
        var plot = document.Artifacts.OfType<OutputPlotArtifact>().Single();
        Assert.IsFalse(GraphicsSvg.IsNative(plot));
        Assert.IsTrue(plot.Data.Available);
        var svg = Scene(plot);
        var part1 = Elements(svg, "bullet-band", 13);
        Assert.AreEqual(3, part1.Length);
        var plotLeft = Attribute(part1[0], "x");
        var plotWidth = part1.Sum(element => Attribute(element, "width"));
        double[] expectedWidths = [.4, .3, .3];
        for (var i = 0; i < part1.Length; i++)
            Close(plotWidth * expectedWidths[i], Attribute(part1[i], "width"), GeometryTolerance);
        Close(plotWidth * .65, Attribute(Elements(svg, "bullet-actual", 13).Single(), "width"), GeometryTolerance);
        Close(plotLeft + plotWidth * .8, Attribute(Elements(svg, "bullet-target", 13).Single(), "x1"), GeometryTolerance);

        var low = Elements(svg, "bullet-band", 14);
        Assert.AreEqual((string?)part1[0].Attribute("fill"), (string?)low[2].Attribute("fill"));
        Assert.AreEqual((string?)part1[2].Attribute("fill"), (string?)low[0].Attribute("fill"));
        var actual = Elements(svg, "bullet-actual", 14).Single();
        var target = Elements(svg, "bullet-target", 14).Single();
        Close(Attribute(low[1], "x"), Attribute(target, "x1"), GeometryTolerance);
        Close(Attribute(actual, "x") + Attribute(actual, "width"), Attribute(target, "x1"), GeometryTolerance);
        Assert.IsTrue(Attribute(target, "y1") < Attribute(actual, "y"));
        Assert.IsTrue(Attribute(target, "y2") > Attribute(actual, "y") + Attribute(actual, "height"));
        Assert.IsTrue(XNode.CompareDocumentOrder(actual, target) < 0);
        Assert.AreEqual("Unequal label length", Elements(svg, "bullet-measure", 14).Single().Value);
        Assert.AreEqual("units", Elements(svg, "bullet-subtitle", 14).Single().Value);
        Assert.AreEqual("Revenue", Elements(svg, "bullet-measure", 13).Single().Value);
        Assert.AreEqual("65.00", Elements(svg, "bullet-actual-label", 13).Single().Value);
        Assert.AreEqual("80.00", Elements(svg, "bullet-target-label", 13).Single().Value);
        Assert.AreEqual(0, Elements(svg, "bullet-actual", 15).Length);
        Close(plotLeft, Attribute(Elements(svg, "bullet-target", 15).Single(), "x1"), GeometryTolerance);
        Assert.AreEqual("0.00", Elements(svg, "bullet-actual-label", 15).Single().Value);

        var measures = Table(document.Artifacts, "bullet-measures");
        Close(.65, Number(measures[1, 12]));
        Close(.8, Number(measures[1, 13]));
        Close(0, Number(measures[3, 3]));
        Close(0, Number(measures[3, 4]));
        var resized = Scene(plot, new(932, 437));
        Assert.AreEqual("0 0 932 437", (string?)resized.Attribute("viewBox"));
        var fitScale = 437d / 460;
        var horizontalMargin = (932 - 760 * fitScale) / 2;
        Close(horizontalMargin + fitScale * (plotLeft + plotWidth * .8),
            Attribute(Elements(resized, "bullet-target", 13).Single(), "x1"), GeometryTolerance);
        Assert.IsNull(GraphicsSvg.Preview(plot, null, new(420, 224), default, out _));
        Assert.AreEqual(svg.ToString(), Scene(plot).ToString());
        Save("control-input.json", JsonSerializer.Serialize(new { Rows = rows, FirstWorksheetRow = 12 }, EvidenceJson));
        Save("worker-request.json", requestText);
        Save("retained-document.json", PortableOutputCodec.WriteDocument(document));
        Save("control-default.svg", svg.ToString(SaveOptions.DisableFormatting));
        Save("control-932x437.svg", resized.ToString(SaveOptions.DisableFormatting));
        Save("control-geometry.json", JsonSerializer.Serialize(new
        {
            Expected = new { Widths = expectedWidths, Actual = .65, Target = .8, Coincident = .4, Zero = 0 },
            Actual = new
            {
                Widths = part1.Select(element => Attribute(element, "width") / plotWidth).ToArray(),
                Actual = Attribute(Elements(svg, "bullet-actual", 13).Single(), "width") / plotWidth,
                Target = (Attribute(Elements(svg, "bullet-target", 13).Single(), "x1") - plotLeft) / plotWidth,
                Coincident = (Attribute(target, "x1") - plotLeft) / plotWidth,
                Zero = (Attribute(Elements(svg, "bullet-target", 15).Single(), "x1") - plotLeft) / plotWidth
            }
        }, EvidenceJson));
    }

    [TestMethod]
    public void IncompleteMalformedAndOversizedInputsPreserveTheContract()
    {
        object?[] first = ["First", null, 5, 6, 10, 20, null, null, null, null];
        object?[] incomplete = ["Incomplete", null, null, 6, 10, 20, 30, null, null, null];
        object?[] last = ["Last", null, 470, 430, 250, 350, 450, null, null, null];
        var retained = Run([Headers, first, incomplete, last], Options(omit: true), start: 7);
        var omitted = Table(retained.Artifacts, "bullet-audit");
        Assert.AreEqual(8, Convert.ToInt32(omitted[1, 0]));
        Assert.AreEqual("Admitted", omitted[1, 1]);
        Assert.AreEqual(9, Convert.ToInt32(omitted[2, 0]));
        Assert.AreEqual("Omitted: incomplete", omitted[2, 1]);
        Assert.AreEqual(10, Convert.ToInt32(omitted[3, 0]));
        Assert.AreEqual("Admitted", omitted[3, 1]);
        Assert.IsTrue(retained.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Code == "bullet.omitted"));
        var measures = Table(retained.Artifacts, "bullet-measures");
        Assert.AreEqual(10, Convert.ToInt32(measures[2, 0]));
        Close(500, Number(measures[2, 7]));
        Close(100, Number(measures[2, 8]));
        Close(450, Number(measures[2, 9]));
        Close(470d / 500, Number(measures[2, 12]));
        var extended = Table(retained.Artifacts, "bullet-bands");
        Close(500, Number(extended[5, 3]));
        Assert.AreEqual(true, extended[5, 7]);

        var rejected = Run([Headers, first, incomplete, last], Options(), start: 7);
        StringAssert.Contains(Fault(rejected).Message, "Metrics!A9");
        object?[] malformed = ["Invalid bands", null, 7, 9, 20, 10, 30, null, null, null];
        var badBounds = Run([Headers, first, incomplete, malformed], Options(omit: true, locale: "sk"), start: 7);
        Assert.AreEqual("bullet.invalid-row", Fault(badBounds).Code);
        StringAssert.Contains(Fault(badBounds).Message, "Metrics!E10");
        StringAssert.Contains(Fault(badBounds).Message, "prísne rastúce");
        Assert.AreEqual("Neplatný", Table(badBounds.Artifacts, "bullet-audit")[3, 1]);

        var invalidMaximum = last.ToArray();
        invalidMaximum[8] = 450;
        var clipped = Run([Headers, invalidMaximum], Options(), start: 7);
        StringAssert.Contains(Fault(clipped).Message, "Metrics!I8");
        var broken = first.ToArray();
        broken[2] = SpreadsheetCellValue.ErrorCell("#N/A", "NotAvailable");
        var cellError = Run([Headers, broken], Options(omit: true), start: 7);
        Assert.AreEqual("bullet.cell-error", Fault(cellError).Code);
        StringAssert.Contains(Fault(cellError).Message, "Metrics!C8 #N/A [NotAvailable]");
        Assert.AreEqual("#N/A [NotAvailable]", Table(cellError.Artifacts, "bullet-audit")[1, 3]);

        var retainedOnly = Run([Headers, .. Enumerable.Repeat(first, GraphicsBatch1013.MaximumSceneRows + 1)], Options());
        Assert.IsNull(retainedOnly.Scene);
        Assert.AreEqual(GraphicsBatch1013.MaximumSceneRows + 2, Table(retainedOnly.Artifacts, "bullet-measures").GetLength(0));
        Assert.IsNotNull(retainedOnly.Notice);
        var oversized = Run([Headers, .. Enumerable.Repeat(first, GraphicsBatch1013.MaximumRows + 1)], Options());
        Assert.AreEqual("bullet.report-limit", Fault(oversized).Code);
        Save("row-audit.json", JsonSerializer.Serialize(new
        {
            Admitted = Matrix(omitted),
            Invalid = Matrix(Table(badBounds.Artifacts, "bullet-audit")),
            Error = Matrix(Table(cellError.Artifacts, "bullet-audit")),
            CapacityNotice = retainedOnly.Notice
        }, EvidenceJson));
    }

    [TestMethod]
    public void BundledDashboardHasEightMeasuresAndIndependentScales()
    {
        var path = Path.Combine(AppContext.BaseDirectory, "BulletExamples", "120bulletchart.csv");
        using var csv = new TextFieldParser(path) { HasFieldsEnclosedInQuotes = true, TrimWhiteSpace = false };
        csv.SetDelimiters(",");
        var names = csv.ReadFields();
        CollectionAssert.AreEqual(Headers, names!);
        var rows = new List<object?[]> { Headers };
        while (!csv.EndOfData)
        {
            var fields = csv.ReadFields()!;
            Assert.AreEqual(10, fields.Length);
            rows.Add(fields.Select((field, column) => field.Length == 0 ? null : column is 0 or 1 or 7
                ? (object)field : double.Parse(field, CultureInfo.InvariantCulture)).ToArray());
        }
        Assert.AreEqual(9, rows.Count);
        var result = Run(rows.ToArray(), Options());
        Assert.IsNotNull(result.Scene);
        var table = Table(result.Artifacts, "bullet-measures");
        Assert.AreEqual(9, table.GetLength(0));
        double[] maxima = [400, 40, 500, 1500, 5, 8, 7, 5];
        double[] intervals = [50, 5, 100, 250, .5, 1, 1, 1];
        for (var i = 0; i < maxima.Length; i++)
        {
            Assert.AreEqual(i + 2, Convert.ToInt32(table[i + 1, 0]));
            Close(maxima[i], Number(table[i + 1, 7]));
            Close(intervals[i], Number(table[i + 1, 8]));
        }
        Assert.AreEqual("Revenue", table[1, 1]);
        Assert.AreEqual("EUR, thousands", table[1, 2]);
        Close(335, Number(table[1, 3]));
        Close(338, Number(table[1, 4]));
        Close(.8375, Number(table[1, 12]));
        Close(.845, Number(table[1, 13]));
        Assert.AreEqual("Lower is better", table[6, 5]);
        Assert.AreEqual(8, result.Scene.Marks.Count(mark => mark.Role == "bullet-target"));
        Save("bundled-dashboard.json", JsonSerializer.Serialize(new
        {
            WorksheetRows = rows, ExpectedMaxima = maxima, ExpectedIntervals = intervals,
            Measures = Matrix(table), Bands = Matrix(Table(result.Artifacts, "bullet-bands"))
        }, EvidenceJson));
        var worksheetDocument = GraphicsWorkerContract.Compute(AnalysisIds.BulletChart, Input(rows.ToArray()), Options());
        Save("bundled-dashboard.svg", Scene(worksheetDocument.Artifacts.OfType<OutputPlotArtifact>().Single()).ToString(SaveOptions.DisableFormatting));
    }

    [TestMethod]
    public void InteriorTargetsRemainVisibleInPreviewAndConsentedWorksheetScene()
    {
        var cases = new (string Name, string Palette, int Actual, int Target, int TargetHeight, bool Compensated)[]
        {
            ("short-gray", "gray", 80, 40, 20, true),
            ("short-blue", "blue", 80, 40, 20, true),
            ("short-green", "green", 80, 40, 20, true),
            ("short-warm", "warm", 80, 40, 20, true),
            ("equal", "gray", 80, 40, 36, true),
            ("tall", "gray", 80, 40, 78, true),
            ("default", "gray", 65, 80, 78, false),
            ("short-outside", "gray", 65, 80, 20, false),
            ("coincident", "gray", 40, 40, 20, true),
            ("zero", "gray", 0, 0, 20, false)
        };
        var observations = new List<(string Name, int VisibleIntervals, bool Compensated, int ContrastMarks)>();
        foreach (var item in cases)
        {
            var options = Options();
            options.Values["palette"] = item.Palette;
            options.Values["actual-height"] = "36";
            options.Values["target-height"] = item.TargetHeight.ToString(CultureInfo.InvariantCulture);
            options.Values["target-labels"] = "false";
            object?[][] rows = [Headers, ["Measure", "units", item.Actual, item.Target, 40, 70, 100, null, 100, 20]];
            var document = GraphicsWorkerContract.Compute(AnalysisIds.BulletChart, Input(rows, start: 12), options);
            var plot = document.Artifacts.OfType<OutputPlotArtifact>().Single();
            var size = new ChartViewport(932, 437);
            var preview = GraphicsSvg.Preview(plot, null, size, default, out _)!;
            var svg = Scene(plot, size);
            var bands = Elements(svg, "bullet-band", 13);
            var target = Elements(svg, "bullet-target", 13).Single();
            var left = Attribute(bands[0], "x");
            var width = bands.Sum(band => Attribute(band, "width"));
            var top = Attribute(bands[0], "y");
            var height = Attribute(bands[0], "height");
            var x = Attribute(target, "x1");
            var y1 = Attribute(target, "y1");
            var y2 = Attribute(target, "y2");
            Close(left + width * item.Target / 100, x, GeometryTolerance);
            Close(x, Attribute(target, "x2"), GeometryTolerance);
            Close(height * item.TargetHeight / 100, y2 - y1, GeometryTolerance);
            Close(top + height / 2, (y1 + y2) / 2, GeometryTolerance);
            Close(.4, Attribute(bands[0], "width") / width);
            Close(.3, Attribute(bands[1], "width") / width);
            Close(.3, Attribute(bands[2], "width") / width);
            Assert.AreEqual(0, Elements(svg, "bullet-target-label", 13).Length);
            var actual = Elements(svg, "bullet-actual", 13).SingleOrDefault();
            if (item.Actual == 0) Assert.IsNull(actual);
            else
            {
                Assert.IsNotNull(actual);
                Close(width * item.Actual / 100, Attribute(actual, "width"), GeometryTolerance);
                Close(height * .36, Attribute(actual, "height"), GeometryTolerance);
            }

            // Composite opaque rect fills and vertical SVG butt-cap strokes at
            // interior sample sites that stay off antialiasing boundaries.
            const double requiredContrast = 3;
            var drawable = svg.Elements().Where(element =>
                (string?)element.Attribute("data-role") is "bullet-band" or "bullet-actual" ||
                ((string?)element.Attribute("data-role"))?.StartsWith("bullet-target", StringComparison.Ordinal) == true)
                .ToArray();
            var background = drawable.Where(element =>
                ((string?)element.Attribute("data-role"))?.StartsWith("bullet-target", StringComparison.Ordinal) != true).ToArray();
            var visible = new[] { .1, .5, .9 }.Count(fraction =>
            {
                var y = y1 + fraction * (y2 - y1);
                return Enumerable.Range(-12, 25).Select(n => x + n * .2)
                    .Any(at => Contrast(CompositedAt(drawable, at, y), CompositedAt(background, at, y)) >= requiredContrast);
            });
            var contrastMarks = drawable.Length - background.Length - 1;
            observations.Add((item.Name, visible, item.Compensated, contrastMarks));
            if (item.Name == "short-gray")
            {
                SaveCorrection("GC4", "interior-target.svg", preview.Svg);
                SaveCorrection("GC4", "control.json", JsonSerializer.Serialize(new
                {
                    expected = new { axis = new[] { 0, 100 }, bands = new[] { 40, 70, 100 }, actual = 80, target = 40,
                        actualHeightPercent = 36, targetHeightPercent = 20, contrastMinimum = requiredContrast, visibleIntervals = 3 },
                    actual = new { targetX = x, targetY1 = y1, targetY2 = y2, bandHeight = height, visibleIntervals = visible,
                        targetInk = (string?)target.Attribute("stroke"), actualInk = (string?)actual?.Attribute("fill") }
                }));
                var (destination, plan, prefix) = MixedChartPublicationTests.Output(document);
                var probe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true);
                var denied = PortableWorksheetCharts.Prepare(prefix, destination, plan, "gc4-bullet", probe,
                    10000, false, null, ChartPlacement.Below, default, chartSize: _ => size);
                Assert.AreEqual(0, denied.Plots.Count);
                Assert.IsTrue(plan.Tables.Count >= 2);
                var allowed = PortableWorksheetCharts.Prepare(prefix, destination, plan, "gc4-bullet", probe,
                    10000, true, null, ChartPlacement.Below, default, chartSize: _ => size);
                var picture = allowed.Plots.Single();
                Assert.AreEqual("office.png", picture.Renderer);
                Assert.AreEqual(preview.Svg, picture.Svg);
                Assert.AreEqual((699d, 327.75d), ChartViewport.WorksheetPoints(picture));
                SaveCorrection("GC4", "worksheet-picture.json", JsonSerializer.Serialize(new { picture }, EvidenceJson));
            }
        }
        SaveCorrection("GC4", "compositing-checks.json", JsonSerializer.Serialize(observations.Select(item => new
            { item.Name, item.VisibleIntervals, item.Compensated, item.ContrastMarks })));
        foreach (var item in observations)
        {
            Assert.AreEqual(3, item.VisibleIntervals, item.Name);
            Assert.AreEqual(item.Compensated ? 1 : 0, item.ContrastMarks, item.Name);
        }
    }

    private static string CompositedAt(IEnumerable<XElement> layers, double x, double y)
    {
        var painted = "#ffffff";
        foreach (var mark in layers)
        {
            if (mark.Name.LocalName == "rect")
            {
                var (left, top) = (Attribute(mark, "x"), Attribute(mark, "y"));
                if (x > left && x < left + Attribute(mark, "width") && y > top && y < top + Attribute(mark, "height"))
                    painted = (string)mark.Attribute("fill")!;
            }
            else if (mark.Name.LocalName == "line" && y > Attribute(mark, "y1") && y < Attribute(mark, "y2") &&
                     Math.Abs(x - Attribute(mark, "x1")) < Attribute(mark, "stroke-width") / 2)
                painted = (string)mark.Attribute("stroke")!;
        }
        return painted;
    }

    private static double Contrast(string first, string second)
    {
        static double Luminance(string color)
        {
            double Linear(int start)
            {
                var value = int.Parse(color.AsSpan(start, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture) / 255d;
                return value <= .04045 ? value / 12.92 : Math.Pow((value + .055) / 1.055, 2.4);
            }
            return .2126 * Linear(1) + .7152 * Linear(3) + .0722 * Linear(5);
        }
        var a = Luminance(first);
        var b = Luminance(second);
        return (Math.Max(a, b) + .05) / (Math.Min(a, b) + .05);
    }

    internal static void SaveCorrection(string correction, string name, string content)
    {
        if (Environment.GetEnvironmentVariable("BESH_GC_EVIDENCE") is not { Length: > 0 } evidence) return;
        var folder = Directory.CreateDirectory(Path.Combine(evidence, correction)).FullName;
        File.WriteAllText(Path.Combine(folder, name), content, new UTF8Encoding(false));
    }

    private static GraphicsOptions Options(bool omit = false, bool actual = false, bool target = false, string locale = "en")
    {
        var values = GraphicsBatch1013.Profile(AnalysisIds.BulletChart).Settings.ToDictionary(setting => setting.Key, setting => setting.Default);
        if (omit) values["omit"] = "true";
        if (actual || target) values["value-format"] = "0.00";
        if (actual) values["actual-labels"] = "true";
        if (target) values["target-labels"] = "true";
        return new(true, locale, values);
    }

    private static GraphicsResult Run(object?[][] rows, GraphicsOptions options, int start = 1) =>
        GraphicsBatch1013.Run(AnalysisIds.BulletChart, Input(rows, start), options, default);

    private static GraphicsInput Input(object?[][] rows, int start = 1) =>
        new([Range(rows, 0, 1, start), Range(rows, 2, 1, start), Range(rows, 3, 1, start),
            Range(rows, 4, 3, start), Range(rows, 1, 1, start), Range(rows, 7, 1, start),
            Range(rows, 8, 1, start), Range(rows, 9, 1, start)]);

    private static SpreadsheetRangeData Range(object?[][] rows, int column, int width, int start) => new()
    {
        WorkbookName = "Bullet example.xlsx", WorkbookId = "bullet-book", WorksheetName = "Metrics", WorksheetId = "metrics",
        Address = $"{SpreadsheetRangeAddress.ColumnLetters(column + 1)}{start}:{SpreadsheetRangeAddress.ColumnLetters(column + width)}{start + rows.Length - 1}",
        StartRow = start, StartColumn = column + 1, RowCount = rows.Length, ColumnCount = width,
        Rows = rows.Select(row => row.Skip(column).Take(width).Select(Cell).ToList()).ToList()
    };

    private static SpreadsheetCellValue Cell(object? value) => value switch
    {
        null => SpreadsheetCellValue.BlankCell(),
        SpreadsheetCellValue cell => cell,
        string text => SpreadsheetCellValue.TextCell(text),
        bool logical => SpreadsheetCellValue.BooleanCell(logical),
        _ => SpreadsheetCellValue.NumberCell(Number(value))
    };

    private static OutputDiagnosticArtifact Fault(GraphicsResult result) =>
        result.Artifacts.OfType<OutputDiagnosticArtifact>().Single(issue => issue.Severity == OutputDiagnosticSeverity.Fault);

    private static object?[,] Table(IEnumerable<OutputArtifact> artifacts, string id) =>
        artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == id).Model.Values;

    private static XElement Scene(OutputPlotArtifact plot, ChartViewport? viewport = null) =>
        XElement.Parse(GraphicsSvg.Preview(plot, null, viewport, default, out _)?.Svg
            ?? throw new AssertFailedException("Expected a complete bullet drawing."));

    private static XElement[] Elements(XElement scene, string role, int row) => scene.Elements()
        .Where(element => (string?)element.Attribute("data-role") == role && (int?)element.Attribute("data-source") == row)
        .ToArray();

    private static double Attribute(XElement element, string attribute) => (double)element.Attribute(attribute)!;
    private static double Number(object? value) => Convert.ToDouble(value, CultureInfo.InvariantCulture);
    private static void Close(double expected, double actual, double tolerance = NumericTolerance) =>
        Assert.AreEqual(expected, actual, tolerance);
    private static object?[][] Matrix(object?[,] value) => Enumerable.Range(0, value.GetLength(0))
        .Select(row => Enumerable.Range(0, value.GetLength(1)).Select(column => value[row, column]).ToArray()).ToArray();

    private static void Save(string fileName, string contents)
    {
        if (Environment.GetEnvironmentVariable("BESH_1011_1015_EVIDENCE") is not { } root) return;
        var path = Directory.CreateDirectory(Path.Combine(root, "10.13")).FullName;
        File.WriteAllText(Path.Combine(path, fileName), contents, new UTF8Encoding(false));
    }
}
