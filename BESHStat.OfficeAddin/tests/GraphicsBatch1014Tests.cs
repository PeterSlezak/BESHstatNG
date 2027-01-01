using System.Buffers;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GraphicsBatch1014Tests
{
    private const string Method = AnalysisIds.ConvexHull;
    private const double NumericTolerance = 1e-12, GeometryTolerance = 1e-8;

    [TestMethod]
    public void HullGeometryPreservesTypedGroupsAndEqualUnits()
    {
        (double X, double Y)[] coordinates = [(0, 0), (4, 0), (4, 3), (0, 3), (2, 1), (2, 0), (0, 0)];
        object?[][] source = [.. coordinates.Select(p => new object?[] { p.X, p.Y, 1d }),
            .. coordinates.Select(p => new object?[] { p.X + 10, p.Y + 2, "1" }),
            [0, 8, "Line"], [1, 8, "Line"], [2, 8, "Line"], [3, 10, "Two"], [5, 10, "Two"], [8, 8, "One"], [8, 8, "One"],
            [0, SpreadsheetCellValue.ErrorCell("#N/A", "NotAvailable"), 1d], [0, 0, null]];
        var options = new GraphicsOptions(true, "sk", GraphicsWorkflow.Defaults(Method).Values);
        var document = Run(source, true, options, firstRow: 10, evidence: "hull");
        var audit = Table(document, "hull-rows");
        Assert.AreEqual(source.Length + 1, audit.GetLength(0));
        Assert.AreEqual(11, Convert.ToInt32(audit[1, 0]));
        Assert.AreEqual(true, audit[7, 1]);
        Assert.AreEqual(false, audit[source.Length, 1]);
        Assert.AreEqual("#N/A [NotAvailable]", audit[source.Length - 1, 3]);
        StringAssert.Contains((string)audit[source.Length - 1, 6]!, "F32");
        Assert.AreEqual("1 (číslo)", audit[1, 5]);
        Assert.AreEqual("1 (text)", audit[8, 5]);

        var summary = Table(document, "hull-summary");
        Assert.AreEqual(6, summary.GetLength(0));
        CollectionAssert.AreEqual(new[] { "1 (číslo)", "1 (text)", "Line", "Two", "One" },
            Enumerable.Range(1, 5).Select(i => (string)summary[i, 0]!).ToArray());
        Close(12, Number(summary[1, 4]));
        Close(12, Number(summary[1, 5]));
        Close(14, Number(summary[1, 6]));
        Close(12, Number(summary[2, 5]));
        Close(14, Number(summary[2, 6]));
        foreach (var group in new[] { 3, 4, 5 })
        {
            Assert.IsNull(summary[group, 5]);
            Assert.IsNull(summary[group, 6]);
            StringAssert.Contains((string)summary[group, 7]!, "nedostupný");
        }

        var boundary = Table(document, "hull-boundary");
        (double X, double Y)[] expected = [(0, 0), (2, 0), (4, 0), (4, 3), (0, 3), (0, 0)];
        CollectionAssert.AreEqual(expected, Coordinates(boundary, "1 (číslo)"));
        CollectionAssert.AreEqual(expected.Select(p => (p.X + 10, p.Y + 2)).ToArray(), Coordinates(boundary, "1 (text)"));
        Close(12, SignedArea(Coordinates(boundary, "1 (číslo)")));
        CollectionAssert.AreEqual(new[] { (0d, 8d), (1d, 8d), (2d, 8d) }, Coordinates(boundary, "Line"));
        CollectionAssert.AreEqual(new[] { (3d, 10d), (5d, 10d) }, Coordinates(boundary, "Two"));
        CollectionAssert.AreEqual(new[] { (8d, 8d) }, Coordinates(boundary, "One"));
        Assert.AreEqual(2, Enumerable.Range(1, boundary.GetLength(0) - 1).Count(i => Equals(true, boundary[i, 7])));
        Assert.AreEqual(11, Convert.ToInt32(boundary[1, 5]));
        var coreCorners = expected.Take(expected.Length - 1).ToArray();
        foreach (var p in coordinates)
            for (var edge = 0; edge < coreCorners.Length; ++edge)
            {
                var a = coreCorners[edge];
                var b = coreCorners[(edge + 1) % coreCorners.Length];
                Assert.IsTrue((b.X - a.X) * (p.Y - a.Y) - (b.Y - a.Y) * (p.X - a.X) >= 0);
            }

        var permuted = Run(source.Reverse().ToArray(), true, options);
        var permutedBoundary = Table(permuted, "hull-boundary");
        CollectionAssert.AreEqual(expected, Coordinates(permutedBoundary, "1 (číslo)"));
        CollectionAssert.AreEqual(expected.Select(p => (p.X + 10, p.Y + 2)).ToArray(), Coordinates(permutedBoundary, "1 (text)"));

        var tight = new GraphicsOptions(true, "en", new(options.Values) { ["collinear"] = "false" });
        var pooled = Run(source.Take(7).ToArray(), false, tight);
        CollectionAssert.AreEqual(new[] { (0d, 0d), (4d, 0d), (4d, 3d), (0d, 3d), (0d, 0d) },
            Coordinates(Table(pooled, "hull-boundary"), "Data"));
        var padded = Run(source.Take(7).ToArray(), false,
            new(true, "en", new(tight.Values) { ["paddingX"] = "25" }));
        Close(18, Number(Table(padded, "hull-summary")[1, 5]));
        var paddedBounds = Table(padded, "hull-boundary");
        Assert.IsTrue(Enumerable.Range(1, paddedBounds.GetLength(0) - 1).Any(i => Equals(true, paddedBounds[i, 6]) && paddedBounds[i, 5] is null));
        Assert.AreEqual(8, Table(padded, "hull-rows").GetLength(0));

        var plot = Plot(document);
        var scene = Scene(plot);
        Assert.AreEqual(7, scene.Marks.Count(mark => mark.Role == "hull-point-1"));
        Assert.AreEqual(7, scene.Marks.Count(mark => mark.Role == "hull-point-2"));
        Assert.AreEqual(2, scene.Marks.Count(mark => mark.Role?.StartsWith("hull-degenerate-", StringComparison.Ordinal) == true));
        Assert.IsFalse(scene.Marks.Any(mark => mark.Role == "hull-polygon-5" || mark.Role == "hull-degenerate-5"));
        Assert.IsTrue(scene.Marks.Where(mark => mark.Role == "hull-point-1").All(mark => mark.Kind == "circle"));
        Assert.IsTrue(scene.Marks.Where(mark => mark.Role == "hull-point-2").All(mark => mark.Kind == "rect"));
        Assert.IsTrue(scene.Marks.Single(mark => mark.Role == "hull-polygon-1").Coordinates.Length == 12);

        var normal = GraphicsSvg.Preview(plot, null, null, default, out _);
        var resized = GraphicsSvg.Preview(plot, null, new(932, 437), default, out _);
        Assert.IsNotNull(normal);
        Assert.IsNotNull(resized);
        MeasureAspect(normal.Svg);
        MeasureAspect(resized.Svg);
        Assert.IsNull(GraphicsSvg.Preview(plot, null, new(420, 224), default, out var notice));
        Assert.AreEqual("GraphicsDrawingFit", notice);
        Assert.AreEqual(normal.Svg, GraphicsSvg.Preview(plot, null, null, default, out _)?.Svg);

        Save("hull-independent-controls.json", new { source, expected = expected.Select(p => new { p.X, p.Y }),
            orderedBoundary = Flatten(boundary), groupSummaries = Flatten(summary), audit = Flatten(audit),
            resized = new { resized.Width, resized.Height } });
        SaveText("hull-default.svg", normal.Svg);
        SaveText("hull-932x437.svg", resized.Svg);
    }

    [TestMethod]
    public void HullCsvMatchesSourceAndBoundaryCounts()
    {
        var path = "BESHStatNG_Help_MkDocs/docs/assets/data/111convexhull/111convexhull.csv";
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (root is not null && !File.Exists(Path.Combine(root.FullName, path))) root = root.Parent;
        Assert.IsNotNull(root, "Find the bundled CSV in the candidate checkout");
        var csv = File.ReadAllLines(Path.Combine(root.FullName, path)).Where(line => line.Length > 0).ToArray();
        Assert.AreEqual("X,Y,Group", csv[0]);
        Assert.AreEqual(103, csv.Length);
        var data = csv.Skip(1).Select(line => line.Split(',')).Select(fields => new object?[] {
            double.Parse(fields[0], CultureInfo.InvariantCulture), double.Parse(fields[1], CultureInfo.InvariantCulture), fields[2]
        }).ToArray();
        var result = Run(data, true, GraphicsWorkflow.Defaults(Method), firstRow: 1);
        var summary = Table(result, "hull-summary");
        var rows = Table(result, "hull-rows");
        var hull = Table(result, "hull-boundary");
        var pointsA = Coordinates(hull, "A");
        var pointsB = Coordinates(hull, "B");
        Assert.AreEqual(103, rows.GetLength(0));
        Assert.AreEqual(24d, Number(rows[1, 2]));
        Assert.AreEqual(78d, Number(rows[1, 3]));
        Assert.AreEqual("A", rows[1, 4]);
        Assert.AreEqual(94, Convert.ToInt32(summary[1, 2]));
        Assert.AreEqual(14, Convert.ToInt32(summary[1, 3]));
        Assert.AreEqual(8, Convert.ToInt32(summary[2, 2]));
        Assert.AreEqual(6, Convert.ToInt32(summary[2, 3]));
        // Enumerating supporting lines independently identifies these two complete sets
        // of integer vertices. Shoelace areas are 2955 and 682 square input units.
        (double, double)[] boundaryA = [(11, 51), (32, 41), (37, 40), (46, 40), (90, 40), (90, 48),
            (90, 50), (90, 71), (89, 74), (87, 79), (35, 80), (17, 79), (11, 72), (11, 59)];
        (double, double)[] boundaryB = [(53, 22), (56, 11), (60, 18), (59, 72), (50, 80), (43, 73)];
        CollectionAssert.AreEquivalent(boundaryA, pointsA.Take(14).ToArray());
        CollectionAssert.AreEquivalent(boundaryB, pointsB.Take(6).ToArray());
        Assert.AreEqual(pointsA[0], pointsA[^1]);
        Assert.AreEqual(pointsB[0], pointsB[^1]);
        Close(2955, SignedArea(pointsA));
        Close(682, SignedArea(pointsB));
        Close(2955, Number(summary[1, 5]));
        Close(682, Number(summary[2, 5]));
        Close(221.162784010518, Number(summary[1, 6]));
        Close(147.385505821002, Number(summary[2, 6]));
        Save("hull-csv.json", new { observations = 102, a = new { rows = 94, vertices = 14, area = 2955 },
            b = new { rows = 8, vertices = 6, area = 682 }, summary = Flatten(summary), hull = Flatten(hull) });
    }

    private static void MeasureAspect(string svg)
    {
        var path = XDocument.Parse(svg).Descendants().Single(element => (string?)element.Attribute("data-role") == "hull-polygon-1");
        var coordinates = ((string?)path.Attribute("d") ?? "").Split(' ').Where(part => part is not "M" and not "L")
            .Select(value => double.Parse(value, CultureInfo.InvariantCulture)).ToArray();
        Assert.AreEqual(12, coordinates.Length);
        Near((coordinates[4] - coordinates[0]) / 4, (coordinates[1] - coordinates[7]) / 3);
        Near(coordinates[0], coordinates[^2]);
        Near(coordinates[1], coordinates[^1]);
        var points = Enumerable.Range(0, coordinates.Length / 2).Select(i => (coordinates[2 * i], coordinates[2 * i + 1])).ToArray();
        Assert.IsTrue(SignedArea(points) < 0, "One screen-Y inversion reverses mathematical orientation.");
    }

    [TestMethod]
    public void HullStylesAreDistinctOrRefusedWithRecoverableTables()
    {
        var cases = new (string Mode, int Groups, string Locale, int ExpectedDistinct, bool CanDraw)[]
        {
            ("marker", 4, "en", 4, true), ("marker", 5, "en", 0, false),
            ("color", 10, "sk", 10, true), ("color", 11, "sk", 0, false),
            ("color-marker", 5, "en", 5, true), ("color-marker", 11, "sk", 11, true),
            ("color-marker", 16, "en", 16, true), ("same", 16, "en", 1, true)
        };
        var observations = new List<(string Mode, int Groups, string Locale, int ExpectedDistinct, bool CanDraw, bool Available,
            string[] PointStyles, string[] LegendStyles, string[] Names, string? Message, string? Diagnostic)>();
        foreach (var item in cases)
        {
            object?[][] source = Enumerable.Range(1, item.Groups).SelectMany(group =>
            {
                object groupId = group switch { 1 => 1d, 2 => "1", _ => $"G{group}" };
                return new object?[][]
                {
                    [7 * group, 0, groupId], [7 * group + 4, 0, groupId],
                    [7 * group + 4, 3, groupId], [7 * group, 3, groupId]
                };
            }).ToArray();
            var defaults = GraphicsWorkflow.Defaults(Method);
            defaults.Values["styles"] = item.Mode;
            var document = Run(source, true, new(true, item.Locale, defaults.Values), firstRow: 10);
            var plot = Plot(document);
            var size = new ChartViewport(932, 437);
            var chart = GraphicsSvg.Preview(plot, null, size, default, out _);
            string Style(XElement marker) => $"{marker.Name.LocalName}/{(string?)marker.Attribute("fill")}/{VertexCount(marker)}";
            if (chart is not null)
                GraphicsBatch1013Tests.SaveCorrection("GC5", $"{item.Mode}-{item.Groups}.svg", chart.Svg);

            var root = chart is null ? null : XElement.Parse(chart.Svg);
            var points = root is null ? [] : Enumerable.Range(1, item.Groups).Select(group => root.Elements()
                .Where(e => (string?)e.Attribute("data-role") == "hull-point-" + group).Select(Style).Distinct().Single()).ToArray();
            var legend = root?.Elements().Where(e => (string?)e.Attribute("data-role") == "hull-legend-marker").Select(Style).ToArray() ?? [];
            var names = root?.Elements().Where(e => (string?)e.Attribute("data-role") == "hull-legend").Select(e => e.Value).ToArray() ?? [];
            var notice = document.Artifacts.OfType<OutputDiagnosticArtifact>().SingleOrDefault();
            observations.Add((item.Mode, item.Groups, item.Locale, item.ExpectedDistinct, item.CanDraw, chart is not null,
                points, legend, names, notice?.Message, notice?.Code));

            var table = Table(document, "hull-summary");
            Assert.AreEqual(item.Groups + 1, table.GetLength(0));
            Assert.AreEqual(1 + item.Groups * 4, Table(document, "hull-rows").GetLength(0));
            for (var group = 1; group <= item.Groups; group++)
            {
                Assert.AreEqual(GroupCaption(group, item.Locale == "sk"), table[group, 0]);
                Close(12, Number(table[group, 4]));
                Close(12, Number(table[group, 5]));
                Close(14, Number(table[group, 6]));
            }
            var (destination, plan, prefix) = MixedChartPublicationTests.Output(document);
            Assert.IsTrue(plan.Tables.Count >= 3);
            var planned = PortableWorksheetCharts.Prepare(prefix, destination, plan, "gc5-hull",
                new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true), 10000, true, null,
                ChartPlacement.Below, default, chartSize: _ => size);
            Assert.AreEqual(chart is null ? 0 : 1, planned.Plots.Count);
        }
        GraphicsBatch1013Tests.SaveCorrection("GC5", "style-controls.json", JsonSerializer.Serialize(observations.Select(result => new
        {
            result.Mode, result.Groups, result.Locale, result.ExpectedDistinct, result.CanDraw, result.Available,
            result.PointStyles, result.LegendStyles, result.Names, result.Message, result.Diagnostic
        })));
        foreach (var item in observations)
        {
            Assert.AreEqual(item.CanDraw, item.Available, $"{item.Mode}/{item.Groups}");
            if (item.CanDraw)
            {
                Assert.AreEqual(item.ExpectedDistinct, item.PointStyles.Distinct().Count());
                CollectionAssert.AreEqual(item.PointStyles, item.LegendStyles);
                CollectionAssert.AreEqual(Enumerable.Range(1, item.Groups)
                    .Select(n => GroupCaption(n, item.Locale == "sk")).ToArray(), item.Names);
            }
            else
            {
                Assert.AreEqual("hull.style-capacity", item.Diagnostic);
                StringAssert.Contains(item.Message!, item.Mode == "marker" ? "4" : "10");
                StringAssert.Contains(item.Message!, item.Mode == "marker" ? "Color and marker" : "Farba a značka");
            }
        }
    }

    private static string GroupCaption(int group, bool slovak) => group switch
    {
        1 => slovak ? "1 (číslo)" : "1 (number)", 2 => "1 (text)", _ => $"G{group}"
    };

    private static int VertexCount(XElement marker) => ((string?)marker.Attribute("points"))?
        .Split(' ', StringSplitOptions.RemoveEmptyEntries).Length / 2 ?? 0;

    private static (double X, double Y)[] Coordinates(object?[,] audit, string caption) =>
        Enumerable.Range(1, audit.GetLength(0) - 1).Where(i => Equals(audit[i, 0], caption))
            .Select(i => (Number(audit[i, 3]), Number(audit[i, 4]))).ToArray();

    private static double SignedArea((double X, double Y)[] points) => Enumerable.Range(0, points.Length - 1)
        .Sum(i => points[i].X * points[i + 1].Y - points[i + 1].X * points[i].Y) / 2;

    private static OutputDocument Run(object?[][] input, bool groups, GraphicsOptions options, int firstRow = 1, string? evidence = null)
    {
        var ranges = Enumerable.Range(0, 3).Select(i => i == 2 && !groups ? null : Range(input, i, firstRow)).ToArray();
        var request = GraphicsWorkerContract.Prepare(Method, new(ranges), options);
        var raw = request.EncodeStandalone();
        var decoded = GraphicsWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(raw)));
        var output = GraphicsWorkerContract.Compute(decoded);
        var serialized = PortableOutputCodec.WriteDocument(output);
        if (evidence is not null)
        {
            SaveText(evidence + "-worker-request.json", raw);
            SaveText(evidence + "-retained-document.json", serialized);
        }
        return PortableOutputCodec.ReadDocument(serialized);
    }

    private static SpreadsheetRangeData Range(object?[][] source, int index, int row)
    {
        var col = index + 5;
        var letter = SpreadsheetRangeAddress.ColumnLetters(col);
        return new() { WorksheetName = "Hull audit", WorksheetId = "hull-audit", WorkbookId = "review-1014",
            WorkbookName = "Hull control", StartRow = row, StartColumn = col, RowCount = source.Length + 1, ColumnCount = 1,
            Address = $"{letter}{row}:{letter}{row + source.Length}",
            Rows = [new() { SpreadsheetCellValue.TextCell(new[] { "X", "Y", "Group" }[index]) },
                .. source.Select(cells => new List<SpreadsheetCellValue> { cells[index] switch
                {
                    null => SpreadsheetCellValue.BlankCell(),
                    SpreadsheetCellValue cell => cell,
                    string text => SpreadsheetCellValue.TextCell(text),
                    _ => SpreadsheetCellValue.NumberCell(Convert.ToDouble(cells[index], CultureInfo.InvariantCulture))
                } })]
        };
    }

    private static OutputPlotArtifact Plot(OutputDocument document) => document.Artifacts.OfType<OutputPlotArtifact>().Single();
    private static GraphicsScene Scene(OutputPlotArtifact plot) => GraphicsSvg.Unpack(plot.Data.Payload)
        ?? throw new AssertFailedException("Expected a complete retained scene.");
    private static object?[,] Table(OutputDocument document, string key) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == key).Model.Values;

    private static double Number(object? value) => value is not null ? Convert.ToDouble(value, CultureInfo.InvariantCulture)
        : throw new AssertFailedException("Expected a number in the retained table.");

    private static void Close(double expected, double actual) => Assert.AreEqual(expected, actual, NumericTolerance);
    private static void Near(double expected, double actual) => Assert.AreEqual(expected, actual, GeometryTolerance);
    private static object?[][] Flatten(object?[,] cells) => Enumerable.Range(0, cells.GetLength(0))
        .Select(row => Enumerable.Range(0, cells.GetLength(1)).Select(column => cells[row, column]).ToArray()).ToArray();

    private static void Save(string name, object value) => SaveText(name, JsonSerializer.Serialize(value));
    private static void SaveText(string name, string content)
    {
        var folder = Environment.GetEnvironmentVariable("BESH_1011_1015_EVIDENCE");
        if (string.IsNullOrEmpty(folder)) return;
        var batch = Path.Combine(folder, "10.14");
        Directory.CreateDirectory(batch);
        File.WriteAllText(Path.Combine(batch, name), content, new UTF8Encoding(false));
    }
}
