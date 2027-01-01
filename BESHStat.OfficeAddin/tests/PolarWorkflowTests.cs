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
public sealed class PolarWorkflowTests
{
    private const double CoordinateTolerance = 1e-12, SvgTolerance = 1e-8;
    private static readonly JsonSerializerOptions Wire = new(JsonSerializerDefaults.Web);
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    internal static readonly object?[][] Worked =
    [
        ["Radius", "Angle", "Group"], [2, 0, "A"], [1, 90, "B"], [2, 180, "A"], [1, 270, "B"],
        [2, 45, "A"], [0, 123, "B"], [2, 360, "A"]
    ];
    private static readonly (double X, double Y)[] Expected =
        [(2, 0), (0, 1), (-2, 0), (0, -1), (Math.Sqrt(2), Math.Sqrt(2)), (0, 0), (2, 0)];

    [TestMethod]
    public async Task WorkedRowsAndGapsSurviveTheProductionWorkerPages()
    {
        var options = RightCounterclockwise();
        var plain = PolarWorkerContract.Compute(Input(Worked, grouped: false), options);
        CheckWorked(plain);
        Assert.IsTrue(Plot(plain).Data.Polar.Groups.Single().Rows.SequenceEqual(Enumerable.Range(2, 7)));

        var request = PolarWorkerContract.Prepare(Input(Worked), options);
        Assert.IsTrue(WorksheetWorkerRequest.Supports(request.Workflow));
        var raw = request.EncodeStandalone();
        var roundTrip = PolarWorkerContract.Compute(PolarWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(raw))));
        var serialized = PortableOutputCodec.WriteDocument(roundTrip);
        CheckWorked(PortableOutputCodec.ReadDocument(serialized));
        var frames = new List<string>();
        await request.SendAsync((frame, _) => { frames.Add(frame); return Task.CompletedTask; }, default);
        var operation = Guid.NewGuid().ToString("N");
#pragma warning disable CA1416
        for (int i = 0; i < frames.Count; i++) Assert.IsTrue(GeeWorkerEntry.AppendGeeInput(i, frames[i]));
        var pages = GeeWorkerEntry.FinishWorksheetInput(frames.Count, operation, request.Workflow);
        Assert.IsTrue(pages > 3);
        var replay = await CompetingRiskResultPages.ReadAsync(pages,
            i => ValueTask.FromResult(GeeWorkerEntry.TakeWorksheetResultPage(i)),
            CompetingRiskResultPages.WorksheetReceiptId, operation, workflow: request.Workflow);
#pragma warning restore CA1416
        CheckWorked(replay);
        var drawing = Plot(replay).Data.Polar;
        CollectionAssert.AreEqual(new[] { 2, 4, 6, 8 }, drawing.Groups[0].Rows);
        CollectionAssert.AreEqual(new[] { 3, 5, 7 }, drawing.Groups[1].Rows);
        Assert.AreEqual(4, drawing.Groups[0].Paths.Single().Length);
        Assert.AreEqual(3, drawing.Groups[1].Paths.Single().Length);
        var source = Worked.Concat(new object?[][] {
            [null, 10, "A"], [2, 30, " A "], [1, 20, null], [null, null, null],
            [2, 12, "A"], [2, SpreadsheetCellValue.ErrorCell("#N/A", "NotAvailable"), "B"],
            [1, 9, 1], [1, 9, "1"], [true, 23, "A"], [2, 31, "a"]
        }).ToArray();
        var gapRequest = PolarWorkerContract.Prepare(Input(source), options);
        var gapInput = PolarWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(
            Encoding.UTF8.GetBytes(gapRequest.EncodeStandalone())));
        var gaps = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(PolarWorkerContract.Compute(gapInput)));
        var groups = Plot(gaps).Data.Polar.Groups;
        CollectionAssert.AreEqual(new[] { 2, 4, 6, 8, 10, 13 }, groups[0].Rows);
        CollectionAssert.AreEqual(new[] { 4 }, groups[0].Paths.Select(path => path.Length).ToArray());
        CollectionAssert.AreEqual(new[] { 3, 5, 7 }, groups[1].Rows);
        CollectionAssert.AreEqual(new[] { 15 }, groups[2].Rows);
        CollectionAssert.AreEqual(new[] { 16 }, groups[3].Rows);
        CollectionAssert.AreEqual(new[] { 18 }, groups[4].Rows);
        var scene = Scene(Plot(gaps), null);
        var captions = LegendCaptions(scene);
        Close(groups[2].Markers[0].X, groups[3].Markers[0].X);
        Close(groups[2].Markers[0].Y, groups[3].Markers[0].Y);
        Save("worker-legend.json", new { typed = new[] {
            new { row = 15, type = "number", value = source[14][2] },
            new { row = 16, type = "text", value = source[15][2] } },
            groups = groups.Select(g => new { g.Name, g.Rows, g.Markers }), captions });
        SaveText("worker-legend.svg", scene.ToString(SaveOptions.DisableFormatting));
        CollectionAssert.AreEqual(new[] { "A", "B", "1 (number)", "1 (text)", "a" }, captions);
        var audit = Audit(gaps);
        Assert.AreEqual("#N/A [NotAvailable]", audit[14, 2]);
        StringAssert.Contains((string)audit[14, 7], "B14");
        StringAssert.Contains((string)audit[17, 7], "A17");
        Assert.IsNull(audit[9, 5]);
        Assert.AreEqual(5, audit.GetLength(0) - 2 - groups.Sum(group => group.Rows.Length));

        SaveText("worker-request.json", raw);
        SaveText("retained-document.json", serialized);
        Save("worked-rows.json", new { source = Worked, expected = Expected.Select(p => new { p.X, p.Y }),
            audit = Flat(Audit(replay)), grouped = drawing.Groups.Select(g => new { g.Name, g.Rows, g.Paths }),
            exclusions = Flat(audit).Skip(9) });
    }

    [DataTestMethod]
    [DataRow("en-US", "number", "1.0000000000000002")]
    [DataRow("sk-SK", "číslo", "1,0000000000000002")]
    public async Task CollidingLegendCaptionsKeepTypedIdentityAndMarkers(string locale, string numberQualifier, string precise)
    {
        using var strings = await SankeyWorkflowTests.Strings(locale);
        var primary = $"1 ({numberQualifier})";
        object?[][] source =
        [
            ["Radius", "Angle", "Group"], [2, 0, 1d], [2, 90, "1"],
            [2, 180, primary], [2, 270, Math.BitIncrement(1d)], [2, 45, "A"], [2, 135, "a"],
            [2, 225, primary + " [2]"], [2, 315, "1 (text)"]
        ];
        string[] expected = [primary + " [3]", "1 (text) [2]", primary, $"{precise} ({numberQualifier})", "A", "a",
            primary + " [2]", "1 (text)"];
        var options = RightCounterclockwise();
        options.Culture = locale[..2];
        // The reviewed renderer used these Core names directly as captions.
        var previousCulture = CultureInfo.CurrentCulture;
        string[] reviewedNames;
        try
        {
            CultureInfo.CurrentCulture = strings.Culture;
            var rows = source.Skip(1).ToArray();
            reviewedNames = PolarPlotCore.CreateGrouped(rows.Select(row => Number(row[0])).ToArray(),
                rows.Select(row => Number(row[1])).ToArray(), rows.Select(row => row[2]).ToArray()).Compute()
                .GroupSeries.Select(group => group.Name).ToArray();
        }
        finally { CultureInfo.CurrentCulture = previousCulture; }
        CollectionAssert.AreEqual(new[] { "1", "1", primary, "1", "A", "a", primary + " [2]", "1 (text)" }, reviewedNames);
        var request = PolarWorkerContract.Prepare(Input(source), options);
        var wire = request.EncodeStandalone();
        var decoded = PolarWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(wire)));
        var document = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(PolarWorkerContract.Compute(decoded)));
        var plot = Plot(document);
        var groups = plot.Data.Polar.Groups;
        CollectionAssert.AreEqual(expected, groups.Select(group => group.Name).ToArray());
        var audit = Audit(document);
        for (var i = 0; i < expected.Length; i++)
        {
            CollectionAssert.AreEqual(new[] { i + 2 }, groups[i].Rows);
            Assert.AreEqual(source[i + 1][2], audit[i + 2, 8]);
            var phase = Number(source[i + 1][1]) * Math.PI / 180;
            Close(2 * Math.Cos(phase), Number(audit[i + 2, 5]));
            Close(2 * Math.Sin(phase), Number(audit[i + 2, 6]));
        }
        Assert.AreEqual(Math.BitIncrement(1d), (double)audit[5, 8]);
        Assert.AreEqual(4, plot.Data.Polar.Rings.Length);
        Assert.AreEqual(8, plot.Data.Polar.Spokes.Length);
        Close(2, Number(Summary(document)[16, 1]));

        var draft = new PolarDraft();
        var original = Preview();
        var resized = Preview(new(932, 437));
        var witnesses = new[] { original, resized }.Select(preview =>
        {
            var xml = XElement.Parse(preview.Svg);
            var legend = Layer(xml, "polar-legend").Elements().ToArray();
            CollectionAssert.AreEqual(expected, LegendCaptions(xml));
            var marks = Layer(xml, "polar-observations").Elements().ToArray();
            return legend.Select((item, index) =>
            {
                var point = marks.Single(mark => (int?)mark.Attribute("data-source") == index + 2);
                Assert.AreEqual((int?)point.Attribute("data-id"), (int?)item.Attribute("data-id"));
                var symbol = item.Elements().Where(e => e.Name != Svg + "text");
                var styles = symbol.Select(e => Color(e)).ToArray();
                CollectionAssert.AreEqual(point.Elements().Select(e => Color(e)).ToArray(), styles);
                return new { row = index + 2, caption = Caption(item), styles };
            }).ToArray();
        }).ToArray();

        Assert.IsNull(PolarSvg.Preview(plot, draft, strings, new(420, 224), default, out var notice));
        Assert.AreEqual("PolarDrawingFit", notice);
        draft.ShowLegend = false;
        Assert.IsFalse(XElement.Parse(Preview().Svg).Elements().Any(e => (string?)e.Attribute("data-role") == "polar-legend"));
        draft.ShowLegend = true;
        Assert.AreEqual(original.Svg, Preview().Svg);
        Assert.AreEqual(resized.Svg, Preview(new(932, 437)).Svg);
        Save($"legend-map-{locale}.json", new { locale, source, reviewedNames, expected, witnesses });
        SaveText($"legend-{locale}-default.svg", original.Svg);
        SaveText($"legend-{locale}-resized.svg", resized.Svg);
        SaveText($"legend-{locale}-worker.json", wire);

        BlockedPlotPreview Preview(ChartViewport? size = null)
        {
            var result = PolarSvg.Preview(plot, draft, strings, size, default, out var reason);
            Assert.IsNotNull(result, reason);
            return result;
        }

        static string Color(XElement element) =>
            $"{element.Name.LocalName}:{(string?)element.Attribute("fill") ?? (string?)element.Attribute("stroke")}";
    }

    [TestMethod]
    [DataRow(PolarZeroAngle.East, PolarRotation.Counterclockwise, 30d)]
    [DataRow(PolarZeroAngle.East, PolarRotation.Clockwise, -30d)]
    [DataRow(PolarZeroAngle.North, PolarRotation.Counterclockwise, 120d)]
    [DataRow(PolarZeroAngle.North, PolarRotation.Clockwise, 60d)]
    [DataRow(PolarZeroAngle.West, PolarRotation.Counterclockwise, 210d)]
    [DataRow(PolarZeroAngle.West, PolarRotation.Clockwise, 150d)]
    [DataRow(PolarZeroAngle.South, PolarRotation.Counterclockwise, 300d)]
    [DataRow(PolarZeroAngle.South, PolarRotation.Clockwise, 240d)]
    public void EmittedObliqueMarksRespectAllOriginsAndDirections(PolarZeroAngle zero, PolarRotation rotation, double phase)
    {
        var options = RightCounterclockwise();
        options.ZeroAngle = zero; options.Rotation = rotation;
        var document = PolarWorkerContract.Compute(Input([["Radius", "Angle"], [2, 30]], false), options);
        var audit = Audit(document);
        var expected = (X: 2 * Math.Cos(phase * Math.PI / 180), Y: 2 * Math.Sin(phase * Math.PI / 180));
        Close(expected.X, Number(audit[2, 5]));
        Close(expected.Y, Number(audit[2, 6]));
        var xml = Scene(Plot(document), null);
        var (cx, cy, r) = Circle(xml);
        var mark = Mark(xml, 2);
        Near(cx + r * expected.X / 2, mark.X);
        Near(cy - r * expected.Y / 2, mark.Y);
    }

    [TestMethod]
    public async Task UnitsSeamAndAutomaticBoundsFollowStoredNumbersInBothLocales()
    {
        var options = RightCounterclockwise();
        var results = new List<object>();
        foreach (var culture in new[] { "en", "sk" })
        {
            using var strings = await SankeyWorkflowTests.Strings(culture == "en" ? "en-US" : "sk-SK");
            options.Culture = culture;
            foreach (var (unit, quarter, oblique, turn) in new[] {
                (PolarAngleUnit.Degrees, 90d, 30d, 360d), (PolarAngleUnit.Radians, Math.PI/2, Math.PI/6, 2*Math.PI),
                (PolarAngleUnit.Percentage, 25d, 100d/12, 100d) })
            {
                options.AngleUnit = unit;
                var storedFraction = SpreadsheetCellValue.NumberCell(.25);
                storedFraction.NumberFormat = "0%";
                object?[][] source = [["Radius", "Angle"], [2, quarter], [2, oblique], [2, -quarter],
                    [2, turn + quarter], [2, turn], [2, storedFraction]];
                var document = PolarWorkerContract.Compute(Input(source, false), options);
                var audit = Audit(document);
                foreach (var (i, x, y) in new[] { (2, 0d, 2d), (3, Math.Sqrt(3), 1d), (4, 0d, -2d), (5, 0d, 2d), (6, 2d, 0d) })
                { Close(x, Number(audit[i, 5])); Close(y, Number(audit[i, 6])); }
                if (unit == PolarAngleUnit.Percentage)
                {
                    Close(2 * Math.Cos(Math.PI / 200), Number(audit[7, 5]));
                    Close(2 * Math.Sin(Math.PI / 200), Number(audit[7, 6]));
                    Assert.AreEqual(.25, Number(audit[7, 2]));
                }
                var artifact = Plot(document);
                var xml = Scene(artifact, null, strings);
                var (cx, cy, scale) = Circle(xml);
                var mark = Mark(xml, 2);
                Near(cx, mark.X); Near(cy - scale, mark.Y);
                Assert.AreEqual(8, artifact.Data.Polar.Spokes.Length);
                var labels = Layer(xml, "polar-angle-labels").Elements().Select(e => e.Value).ToArray();
                Assert.AreEqual(8, labels.Distinct().Count());
                if (unit == PolarAngleUnit.Percentage)
                    Assert.AreEqual(culture == "en" ? "12.5%" : "12,5%", labels[1]);
                results.Add(new { culture, unit, source = Flat(audit), labels });
            }
        }
        options = RightCounterclockwise();
        options.ZeroAngle = PolarZeroAngle.North;
        options.Rotation = PolarRotation.Clockwise;
        var top = Audit(PolarWorkerContract.Compute(Input([["r", "a"], [2, 0], [2, 90], [2, 45]], false), options));
        foreach (var (i, x, y) in new[] { (2, 0d, 2d), (3, 2d, 0d), (4, Math.Sqrt(2), Math.Sqrt(2)) })
        { Close(x, Number(top[i, 5])); Close(y, Number(top[i, 6])); }
        options = RightCounterclockwise();
        options.AngularTickInterval = 100;
        options.RadialTickInterval = .5;
        var artifactBeyond = Plot(PolarWorkerContract.Compute(Input([["r", "a"], [2.00001, 30]], false), options));
        CollectionAssert.AreEqual(new[] { "0°", "100°", "200°", "300°" }, artifactBeyond.Data.Polar.Angular.Select(x => x.Text).ToArray());
        CollectionAssert.AreEqual(new[] { .2, .4, .6, .8, 1d }, artifactBeyond.Data.Polar.Rings);
        options.RadialTickInterval = null;
        var allZero = PolarWorkerContract.Compute(Input([["r", "a"], [0, 30]], false), options);
        Close(1, Number(Summary(allZero)[16, 1]));
        Close(0, Number(Audit(allZero)[2, 5])); Close(0, Number(Audit(allZero)[2, 6]));
        options.RadialTickInterval = 0;
        var fault = PolarWorkerContract.Compute(Input(Worked), options).Artifacts.OfType<OutputDiagnosticArtifact>().Single();
        Assert.AreEqual("polar.radial-tick", fault.Code);
        options.RadialTickInterval = double.Epsilon;
        fault = PolarWorkerContract.Compute(Input(Worked), options).Artifacts.OfType<OutputDiagnosticArtifact>().Single();
        Assert.AreEqual("polar.radial-tick", fault.Code);
        options = RightCounterclockwise();
        options.RadialTickInterval = null;
        var large = PolarWorkerContract.Compute(Input([["r", "a"], [1e300, 0], [2e300, 180]], false), options);
        Assert.IsTrue(Plot(large).Data.Available);
        Close(1, Number(Audit(large)[2, 5]) / 1e300);
        Save("angle-units-and-scales.json", new { results, top = Flat(top), allZero = Flat(Summary(allZero)),
            beyond = artifactBeyond.Data.Polar.Radial.Select(l => l.Text), refused = fault.Code });
    }

    [TestMethod]
    public void BundledCsvReproducesBothDocumentedAxesAndAll37Rows()
    {
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "PolarExamples", "110polarplot.csv"));
        Assert.AreEqual("Angle,Distance", lines[0]);
        var source = lines.Skip(1).Select(line => line.Split(',').Select(x => double.Parse(x, CultureInfo.InvariantCulture)).ToArray()).ToArray();
        Assert.AreEqual(37, source.Length);
        Close(-2.5, source.Min(row => row[1]));
        Close(2.5, source.Max(row => row[1]));
        var data = new object?[][] { ["Distance", "Angle"] }.Concat(source.Select(row => new object?[] {row[1], row[0]})).ToArray();
        var outcomes = new List<object>();
        foreach (var custom in new[] { false, true })
        {
            var options = new PolarWorksheetOptions { ConnectPoints = custom };
            if (custom)
            {
                options.ZeroAngle = PolarZeroAngle.North; options.Rotation = PolarRotation.Counterclockwise;
                options.RadialTickInterval = 2; options.AngularTickInterval = 30;
            }
            var output = PolarWorkerContract.Compute(Input(data, false), options);
            var (minimum, maximum) = custom ? (-4d, 4d) : (-3d, 3d);
            var audit = Audit(output);
            var artifact = Plot(output);
            Assert.AreEqual(37, artifact.Data.Polar.Groups.Single().Rows.Length);
            Assert.AreEqual("", artifact.Data.Polar.Groups.Single().Name);
            Assert.AreEqual(custom ? 1 : 0, artifact.Data.Polar.Groups.Single().Paths.Length);
            Assert.AreEqual(custom ? 12 : 8, artifact.Data.Polar.Spokes.Length);
            var expected = source.Select((row, i) =>
            {
                Close(i * 20d, row[0]);
                var phase = (custom ? 90 + row[0] : -row[0]) * Math.PI / 180;
                return new { row = i + 2, X = (row[1] - minimum) * Math.Cos(phase), Y = (row[1] - minimum) * Math.Sin(phase) };
            }).ToArray();
            foreach (var point in expected)
            {
                Assert.AreEqual(point.row, Convert.ToInt32(audit[point.row, 0]));
                Close(point.X, Number(audit[point.row, 5])); Close(point.Y, Number(audit[point.row, 6]));
            }
            Close(minimum, Number(Summary(output)[15, 1]));
            Close(maximum, Number(Summary(output)[16, 1]));
            var xml = Scene(artifact, null);
            var (cx, cy, r) = Circle(xml);
            var zero = Layer(xml, "polar-angle-labels").Elements().First();
            Assert.AreEqual("0°", zero.Value);
            Assert.IsTrue(custom ? Attribute(zero, "y") < cy - r : Attribute(zero, "x") > cx + r);
            outcomes.Add(new { custom, minimum, maximum, expected, actual = Flat(audit), cx, cy, r,
                zero = new[] { Attribute(zero, "x"), Attribute(zero, "y") } });
        }
        Save("bundled-csv.json", new { source, outcomes });
    }

    internal static PolarWorksheetOptions RightCounterclockwise() => new()
        { Rotation = PolarRotation.Counterclockwise, RadialTickInterval = .5 };

    private static void CheckWorked(OutputDocument document)
    {
        var audit = Audit(document);
        Assert.AreEqual(9, audit.GetLength(0));
        for (var i = 0; i < Expected.Length; i++)
        {
            Assert.AreEqual(i + 2, Convert.ToInt32(audit[i + 2, 0]));
            Assert.AreEqual(Number(Worked[i + 1][0]), Number(audit[i + 2, 1]));
            Assert.AreEqual(Number(Worked[i + 1][1]), Number(audit[i + 2, 2]));
            Close(Expected[i].X, Number(audit[i + 2, 5])); Close(Expected[i].Y, Number(audit[i + 2, 6]));
        }
    }

    private static PolarWorksheetInput Input(object?[][] source, bool grouped = true) => new(
        Enumerable.Range(1, grouped ? 3 : 2).Select(column => new SpreadsheetRangeData
        {
            StartColumn = column, StartRow = 1, ColumnCount = 1, RowCount = source.Length, WorksheetId = "sheet-1",
            WorksheetName = "Input", WorkbookId = "workbook-1", Address = $"{(char)('A' + column - 1)}1:{(char)('A' + column - 1)}{source.Length}",
            Rows = source.Select(row => new List<SpreadsheetCellValue> { Cell(row[column - 1]) }).ToList()
        }).ToArray(), 1, 2, grouped ? 3 : 0);

    internal static SpreadsheetCellValue Cell(object? value) => value switch
    {
        null => SpreadsheetCellValue.BlankCell(),
        SpreadsheetCellValue cell => cell,
        string text => SpreadsheetCellValue.TextCell(text),
        bool logical => SpreadsheetCellValue.BooleanCell(logical),
        _ => SpreadsheetCellValue.NumberCell(Number(value))
    };

    internal static OutputPlotArtifact Plot(OutputDocument document)
    {
        Assert.IsFalse(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Severity == OutputDiagnosticSeverity.Fault),
            string.Join("; ", document.Artifacts.OfType<OutputDiagnosticArtifact>().Select(a => a.Message)));
        return document.Artifacts.OfType<OutputPlotArtifact>().Single();
    }
    internal static object[,] Audit(OutputDocument document) => document.Artifacts.OfType<OutputTableArtifact>().ElementAt(1).Model.Values;
    private static object[,] Summary(OutputDocument document) => document.Artifacts.OfType<OutputTableArtifact>().First().Model.Values;
    private static IEnumerable<object?[]> Flat(object[,] values) => Enumerable.Range(0, values.GetLength(0))
        .Select(row => Enumerable.Range(0, values.GetLength(1)).Select(column => values[row, column]).ToArray());

    internal static XElement Scene(OutputPlotArtifact plot, ChartViewport? viewport, OfficeStrings? strings = null)
    {
        var preview = PolarSvg.Preview(plot, null, strings, viewport, default, out var notice);
        Assert.IsNotNull(preview, notice);
        return XElement.Parse(preview.Svg);
    }
    internal static string[] LegendCaptions(XElement scene) =>
        Layer(scene, "polar-legend").Elements(Svg + "g").Select(Caption).ToArray();

    private static string Caption(XElement item) =>
        string.Concat(item.Elements(Svg + "text").Select(label => label.Value));

    internal static XElement Layer(XElement scene, string role) => scene.Elements(Svg + "g").Single(x => (string?)x.Attribute("data-role") == role);
    internal static (double X, double Y, double Radius) Circle(XElement scene)
    {
        var ring = Layer(scene, "polar-rings").Elements().Last();
        return (Attribute(ring, "cx"), Attribute(ring, "cy"), Attribute(ring, "r"));
    }
    internal static (double X, double Y) Mark(XElement scene, int row)
    {
        var mark = Layer(scene, "polar-observations").Elements().Single(x => (int?)x.Attribute("data-source") == row).Elements().Single();
        return mark.Name.LocalName == "circle" ? (Attribute(mark, "cx"), Attribute(mark, "cy")) :
            (Attribute(mark, "x") + Attribute(mark, "width") / 2, Attribute(mark, "y") + Attribute(mark, "height") / 2);
    }
    internal static double Number(object? value) => Convert.ToDouble(value, CultureInfo.InvariantCulture);
    internal static double Attribute(XElement e, string key) => (double)e.Attribute(key)!;
    internal static void Close(double expected, double actual) => Assert.AreEqual(expected, actual, CoordinateTolerance);
    internal static void Near(double expected, double actual) => Assert.AreEqual(expected, actual, SvgTolerance);
    internal static void Save(string name, object value) => SaveText(name, JsonSerializer.Serialize(value, Wire));
    internal static void SaveText(string name, string content)
    {
        if (Environment.GetEnvironmentVariable("BESH_1010_EVIDENCE") is { } folder)
            File.WriteAllText(Path.Combine(folder, name), content, new UTF8Encoding(false));
    }
}
