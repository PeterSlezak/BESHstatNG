using System.Buffers;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GraphicsBatch1011Tests
{
    private const string Matrix = AnalysisIds.ScatterPlotMatrix, Xyz = AnalysisIds.XYZ3DScatterplot;
    private const double NumericTolerance = 1e-12, GeometryTolerance = 1e-8;

    [TestMethod]
    public void MatrixCompleteRowsAndDirectionalFits()
    {
        object?[][] source = [["X", "Y", "Z"], [1, 2, 1], [2, 4, -1], [3, 4, -1], [4, 6, 1]];
        var options = GraphicsWorkflow.Defaults(Matrix);
        var document = Worker(Matrix, new([Range(source, 10, 3)]), options, "matrix");
        var pairs = Table(document, "matrix-pairs");
        var rowXY = Pair(pairs, "X", "Y");
        var rowYX = Pair(pairs, "Y", "X");
        Close(3 / Math.Sqrt(10), Number(pairs[rowXY, 3]));
        Close(0, Number(pairs[Pair(pairs, "X", "Z"), 3]));
        Close(0, Number(pairs[Pair(pairs, "Y", "Z"), 3]));
        Close(1, Number(pairs[rowXY, 5]));
        Close(1.2, Number(pairs[rowXY, 6]));
        Close(-.5, Number(pairs[rowYX, 5]));
        Close(.75, Number(pairs[rowYX, 6]));
        Close(2.2, Number(pairs[rowXY, 9]));
        Close(5.8, Number(pairs[rowXY, 10]));
        Close(1, Number(pairs[rowYX, 9]));
        Close(4, Number(pairs[rowYX, 10]));
        Assert.AreEqual(4, Convert.ToInt32(pairs[rowXY, 2]));

        var plot = Plot(document);
        var scene = Scene(plot);
        Assert.AreEqual(24, scene.Marks.Count(mark => mark.Role?.EndsWith("-point", StringComparison.Ordinal) == true));
        // A 128px panel uses a 12.8px inset. The pane counts rows from the
        // bottom: variable Y occupies the second row, while X occupies the bottom row.
        var xy = scene.Marks.Single(mark => mark.Role == "matrix-1-2-fit");
        Near(24.8, xy.Coordinates[0]);
        Near(250.08, xy.Coordinates[1]);
        Near(127.2, xy.Coordinates[2]);
        Near(157.92, xy.Coordinates[3]);
        var yx = scene.Marks.Single(mark => mark.Role == "matrix-2-1-fit");
        Near(152.8, yx.Coordinates[0]);
        Near(383.2, yx.Coordinates[1]);
        Near(255.2, yx.Coordinates[2]);
        Near(280.8, yx.Coordinates[3]);
        CollectionAssert.AreEqual(new[] { 11, 12, 13, 14 }, scene.Marks
            .Where(mark => mark.Role == "matrix-1-2-point").Select(mark => mark.Row).ToArray());

        object?[][] withError =
        [
            source[0], source[1], [2, SpreadsheetCellValue.ErrorCell("#N/A", "NotAvailable"), -1], source[3], source[4],
            [5, 6, null]
        ];
        var missing = Worker(Matrix, new([Range(withError, 10, 3)]), options);
        var missingPairs = Table(missing, "matrix-pairs");
        Assert.AreEqual(3, Convert.ToInt32(missingPairs[Pair(missingPairs, "X", "Y"), 2]));
        foreach (var group in Scene(Plot(missing)).Marks.Where(mark => mark.Role?.EndsWith("-point", StringComparison.Ordinal) == true)
                     .GroupBy(mark => mark.Role))
            CollectionAssert.AreEqual(new[] { 11, 13, 14 }, group.Select(mark => mark.Row).ToArray());
        var audit = Table(missing, "matrix-rows");
        Assert.AreEqual(false, audit[2, 1]);
        Assert.AreEqual("#N/A [NotAvailable]", audit[2, 3]);
        StringAssert.Contains((string)audit[2, 5]!, "D12");
        StringAssert.Contains((string)audit[5, 5]!, "E15");

        object?[][] withConstant = [["X", "Y", "Z", "C"], .. source.Skip(1).Select(cells => cells.Append(7).ToArray())];
        var constant = Worker(Matrix, new([Range(withConstant, 10, 3)]), options);
        var constantPairs = Table(constant, "matrix-pairs");
        var cX = Pair(constantPairs, "C", "X");
        var xC = Pair(constantPairs, "X", "C");
        Assert.IsNull(constantPairs[cX, 3]);
        Assert.IsNull(constantPairs[cX, 6]);
        StringAssert.Contains((string)constantPairs[cX, 13]!, "Constant horizontal variable");
        Close(7, Number(constantPairs[xC, 5]));
        Close(0, Number(constantPairs[xC, 6]));
        foreach (var marker in Scene(Plot(constant)).Marks.Where(mark => mark.Role == "matrix-4-1-point"))
            Near(460, marker.Coordinates[0]);

        var single = Worker(Matrix, new([Range(source.Take(2).ToArray())]), options);
        var singlePairs = Table(single, "matrix-pairs");
        Assert.AreEqual(1, Convert.ToInt32(singlePairs[1, 2]));
        Assert.IsNull(singlePairs[1, 3]);
        Assert.IsNull(singlePairs[1, 6]);

        var defaultSvg = GraphicsSvg.Preview(plot, null, null, default, out _);
        var expanded = GraphicsSvg.Preview(plot, null, new(932, 437), default, out _);
        Assert.IsNotNull(defaultSvg);
        Assert.IsNotNull(expanded);
        Assert.AreEqual(932d, expanded.Width);
        Assert.AreEqual(437d, expanded.Height);
        Assert.IsNull(GraphicsSvg.Preview(plot, null, new(420, 224), default, out var fit));
        Assert.AreEqual("GraphicsDrawingFit", fit);
        Assert.AreEqual(defaultSvg.Svg, GraphicsSvg.Preview(plot, null, null, default, out _)?.Svg);
        SaveText("matrix-default.svg", defaultSvg.Svg);
        SaveText("matrix-932x437.svg", expanded.Svg);
        Save("matrix-rows-pairs.json", new { source, expected = new { rXY = 3 / Math.Sqrt(10), yOnX = new[] { 1, 1.2 }, xOnY = new[] { -.5, .75 } },
            pairs = Flatten(pairs), missingAudit = Flatten(audit), constantPairs = Flatten(constantPairs) });
    }

    [TestMethod]
    public void MatrixCsvAndWorkloadPreserveBounds()
    {
        var csv = Csv("012scatterplotmatrix", "012scatterplotmatrix.csv");
        Assert.AreEqual(121, csv.Length);
        var sample = csv.Select((row, i) => row.Take(5).Select(cell =>
            i == 0 ? (object?)cell : double.Parse(cell, CultureInfo.InvariantCulture)).ToArray()).ToArray();
        var result = Worker(Matrix, new([Range(sample)]), GraphicsWorkflow.Defaults(Matrix));
        var scales = Table(result, "matrix-scales");
        Assert.AreEqual("Expect", scales[1, 0]);
        Close(1, Number(scales[1, 2]));
        Close(7, Number(scales[1, 3]));
        Close(7, Number(scales[2, 2]));
        Close(10, Number(scales[2, 3]));
        var pairs = Table(result, "matrix-pairs");
        var expectEntertain = Pair(pairs, "Expect", "Entertain");
        // The published worksheet rows give sums x=445, y=980, xy=3619, x²=1841, y²=8042.
        const int n = 120;
        const double xx = 1841 - 445d * 445 / n, yy = 8042 - 980d * 980 / n, xy = 3619 - 445d * 980 / n;
        Close(xy / Math.Sqrt(xx * yy), Number(pairs[expectEntertain, 3]));
        Close(xy / xx, Number(pairs[expectEntertain, 6]));
        Assert.AreEqual(121, Table(result, "matrix-rows").GetLength(0));
        Assert.AreEqual(2400, Scene(Plot(result)).Marks.Count(mark => mark.Role?.EndsWith("-point", StringComparison.Ordinal) == true));

        var workloads = new List<object>();
        foreach (var (rows, cols) in new[] { (20, 2), (40, 3), (80, 5), (334, 6) })
        {
            var input = new GraphicsInput([Range(Workload(rows, cols))]);
            var options = GraphicsWorkflow.Defaults(Matrix);
            var expectedPoints = rows * cols * (cols - 1);
            var clock = Stopwatch.StartNew();
            var prepared = GraphicsWorkerContract.Compute(Matrix, input, options);
            clock.Stop();
            var plot = Plot(prepared);
            var payload = PortableOutputCodec.WriteDocument(prepared);
            var plotted = GraphicsSvg.Unpack(plot.Data.Payload)?.Marks.Count(mark =>
                mark.Role?.EndsWith("-point", StringComparison.Ordinal) == true) ?? 0;
            Assert.AreEqual(expectedPoints > 10000 ? 0 : expectedPoints, plotted);
            Assert.AreEqual(rows + 1, Table(prepared, "matrix-rows").GetLength(0));
            Assert.AreEqual(cols * (cols - 1) + 1, Table(prepared, "matrix-pairs").GetLength(0));
            if (expectedPoints > 10000)
            {
                Assert.IsFalse(plot.Data.Available);
                Assert.IsTrue(prepared.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Message.Contains("10,000", StringComparison.Ordinal)));
            }
            else
                Assert.IsTrue(plot.Data.Available);

            workloads.Add(new { rows, variables = cols, pairs = cols * (cols - 1), panels = cols * cols,
                generatedPoints = plotted, expectedPoints, retainedBytes = Encoding.UTF8.GetByteCount(payload),
                sceneBytes = Encoding.UTF8.GetByteCount(plot.Data.Payload), preparationMs = clock.Elapsed.TotalMilliseconds });
        }

        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.ThrowsException<OperationCanceledException>(() =>
            GraphicsWorkerContract.Compute(Matrix, new([Range(Workload(80, 5))]), GraphicsWorkflow.Defaults(Matrix), cancelled.Token));
        Save("matrix-workload.json", new { workloads, cancelledBeforePreparation = true, shipped = new
        {
            worksheetRows = 120, columns = csv[0].Length, selectedColumns = 5, generatedPoints = 2400
        }});
    }

    [TestMethod]
    public void XyzRetainedViewProjectsAlignedRowsAndRestores()
    {
        object?[][] source = [["X", "Y", "Z", "Group", "Label"], [0, 0, 0, 1, "origin"], [1, 0, 0, "1", "x"],
            [0, 1, 0, "A", "y"], [0, 0, 1, "a", "z"], [1, 2, 3, 1, "asymmetric"]];
        var options = GraphicsWorkflow.Defaults(Xyz);
        var plain = XyzInput(source, group: false, label: false, firstRow: 8);
        var document = Worker(Xyz, plain, options, "xyz");
        var plot = Plot(document);
        var scene = Scene(plot);

        var camera0 = CopyOptions(options, "en", ("RotationX", "0"), ("RotationZ", "0"), ("ShowLabels", "false"));
        var result0 = GraphicsBatch1011.ReviewXyz(scene, camera0, default);
        // Normalization uses ranges (1, 2, 3). At (0°, 0°) use (nx, ny + 1).
        // The projected domain [-1,1] × [0,2] maps to the 480px Windows-convention plot.
        (double X, double Y)[] projection0 = [(-.5, .5), (.5, .5), (-.5, 1), (-.5, .5), (.5, 1.5)];
        for (var i = 0; i < projection0.Length; ++i)
            CheckProjected(result0, "xyz-point", 9 + i, projection0[i].X, projection0[i].Y);
        CollectionAssert.AreEqual(new[] { 9, 10, 11, 12, 13 },
            result0.Marks.Where(mark => mark.Role == "xyz-point").Select(mark => mark.Row).ToArray());

        var camera90 = CopyOptions(options, "en", ("RotationX", "90"), ("RotationZ", "90"));
        var result90 = GraphicsBatch1011.ReviewXyz(scene, camera90, default);
        // The same points now map to (-ny, 1 - nz), independent of X.
        (double X, double Y)[] projection90 = [(.5, 1.5), (.5, 1.5), (0, 1.5), (.5, 7d / 6), (-.5, .5)];
        for (var i = 0; i < projection90.Length; ++i)
            CheckProjected(result90, "xyz-point", 9 + i, projection90[i].X, projection90[i].Y);
        CheckProjected(result90, "xyz-plane-z", 13, -.5, 1.5);
        var zoom = GraphicsBatch1011.ReviewXyz(scene, CopyOptions(camera90, "en", ("Zoom", "10")), default);
        CheckProjected(zoom, "xyz-point", 13, -.72, .72);
        var reverse = GraphicsBatch1011.ReviewXyz(scene, CopyOptions(camera90, "en", ("ReverseZ", "true")), default);
        CheckProjected(reverse, "xyz-point", 13, -.5, 1.5);
        var clipped = GraphicsBatch1011.ReviewXyz(scene, CopyOptions(camera90, "en", ("MaximumZ", "2"), ("MinimumZ", "0")), default);
        Assert.IsFalse(clipped.Marks.Any(mark => mark.Role == "xyz-point" && mark.Row == 13));
        Assert.AreEqual(GraphicsSvg.Pack(scene), GraphicsSvg.Pack(GraphicsBatch1011.ReviewXyz(scene, options, default)));
        Assert.AreEqual(6, Table(document, "xyz-rows").GetLength(0));

        object?[][] typedAndExcluded = [.. source, [0, SpreadsheetCellValue.ErrorCell("#VALUE!", "Value"), 0, "a", "error"],
            [1, 2, null, "A", "missing Z"], [1, 2, 3, null, "missing group"], [1, 2, 3, "A", null]];
        var bilingual = CopyOptions(camera90, "sk", ("ShowLabels", "true"));
        var grouped = Worker(Xyz, XyzInput(typedAndExcluded, true, true, firstRow: 8), bilingual);
        var groupedScene = Scene(Plot(grouped));
        CollectionAssert.AreEqual(new[] { "1 (číslo)", "1 (text)", "A", "a" },
            groupedScene.Marks.Where(mark => mark.Role == "xyz-legend").Select(mark => mark.Text).ToArray());
        var groupedAudit = Table(grouped, "xyz-rows");
        Assert.AreEqual(1d, Number(groupedAudit[1, 5]));
        Assert.AreEqual("1", groupedAudit[2, 5]);
        Assert.AreEqual("#VALUE! [Value]", groupedAudit[6, 3]);
        StringAssert.Contains((string)groupedAudit[6, 8]!, "C14");
        Assert.AreEqual(false, groupedAudit[9, 1]);

        object?[][] flat = [source[0], .. source.Skip(1).Select(row => new object?[] { row[0], row[1], 4, row[3], row[4] })];
        var constant = Worker(Xyz, XyzInput(flat, false, false, firstRow: 8), camera90);
        CheckProjected(Scene(Plot(constant)), "xyz-point", 13, -.5, 1.5);

        var resized = GraphicsSvg.Preview(plot, camera90, new(932, 437), default, out _);
        Assert.IsNotNull(resized);
        Assert.IsNull(GraphicsSvg.Preview(plot, camera90, new(420, 224), default, out var notice));
        Assert.AreEqual("GraphicsDrawingFit", notice);
        SaveText("xyz-932x437.svg", resized.Svg);
        SaveText("xyz-default.svg", GraphicsSvg.Preview(plot, null, null, default, out _)!.Svg);
        Save("xyz-projections.json", new { source, projection0, projection90, originalRows = Flatten(Table(document, "xyz-rows")),
            groupedRows = Flatten(groupedAudit), actual0 = result0.Marks.Where(m => m.Role == "xyz-point"),
            actual90 = result90.Marks.Where(m => m.Role is "xyz-point" or "xyz-plane-z") });
    }

    [TestMethod]
    public void XyzCsvSeparatesObservationsFromAnimationRows()
    {
        var csv = Csv("011xyzscatterplot", "011xyzscatterplot_gif.csv");
        Assert.AreEqual(110, csv.Length);
        var population = csv.Skip(1).TakeWhile(row => row[0].Length > 0).ToArray();
        Assert.AreEqual(25, population.Length);
        Assert.AreEqual(84, csv.Skip(26).Count(row => row[0].Length == 0 && row[12].Length > 0));
        var data = new List<object?[]> { new object?[] { "RedMeat", "WhiteMeat", "Eggs", "Group", "Country" } };
        data.AddRange(population.Select(row => new object?[] { double.Parse(row[1], CultureInfo.InvariantCulture),
            double.Parse(row[2], CultureInfo.InvariantCulture), double.Parse(row[3], CultureInfo.InvariantCulture), row[10], row[0] }));
        var document = Worker(Xyz, XyzInput(data.ToArray(), true, true, firstRow: 1), GraphicsWorkflow.Defaults(Xyz));
        var audit = Table(document, "xyz-rows");
        var axes = Table(document, "xyz-axis-bounds");
        Assert.AreEqual(26, audit.GetLength(0));
        Assert.AreEqual("Albania", audit[1, 6]);
        Assert.AreEqual("Yugoslavia", audit[25, 6]);
        Close(10.1, Number(audit[1, 2]));
        Close(1.4, Number(audit[1, 3]));
        Close(.5, Number(audit[1, 4]));
        Close(4.4, Number(axes[1, 2]));
        Close(18, Number(axes[1, 3]));
        Close(1.4, Number(axes[2, 2]));
        Close(14, Number(axes[2, 3]));
        Close(.5, Number(axes[3, 2]));
        Close(4.7, Number(axes[3, 3]));
        Assert.AreEqual(25, Scene(Plot(document)).Marks.Count(mark => mark.Role == "xyz-point"));
        Save("xyz-csv-rows.json", new { dataRows = population.Length, frameOnlyRows = 84, audit = Flatten(audit), scales = Flatten(axes) });
    }

    private static void CheckProjected(GraphicsScene scene, string role, int row, double x, double y)
    {
        var mark = scene.Marks.Single(item => item.Role == role && item.Row == row);
        Near(34 + 240 * (x + 1), mark.Coordinates[0]);
        Near(76 + 240 * (2 - y), mark.Coordinates[1]);
    }

    private static GraphicsOptions CopyOptions(GraphicsOptions current, string culture, params (string Key, string Value)[] edits)
    {
        var values = new Dictionary<string, string>(current.Values, StringComparer.Ordinal);
        foreach (var (key, value) in edits) values[key] = value;
        return new(current.Headings, culture, values);
    }

    private static OutputDocument Worker(string method, GraphicsInput input, GraphicsOptions options, string? evidence = null)
    {
        var request = GraphicsWorkerContract.Prepare(method, input, options);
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

    private static GraphicsInput XyzInput(object?[][] data, bool group, bool label, int firstRow) => new(
        Enumerable.Range(0, 5).Select(i => (i != 3 || group) && (i != 4 || label)
            ? Range(data.Select(row => new[] { row[i] }).ToArray(), firstRow, i + 2) : null).ToArray());

    private static SpreadsheetRangeData Range(object?[][] source, int firstRow = 1, int firstColumn = 1)
    {
        var start = SpreadsheetRangeAddress.ColumnLetters(firstColumn);
        var end = SpreadsheetRangeAddress.ColumnLetters(firstColumn + source[0].Length - 1);
        return new() { WorksheetName = "Audit", WorksheetId = "audit", WorkbookName = "BESHStat control",
            WorkbookId = "review-1011", StartRow = firstRow, StartColumn = firstColumn, RowCount = source.Length,
            ColumnCount = source[0].Length, Address = $"{start}{firstRow}:{end}{firstRow + source.Length - 1}",
            Rows = source.Select(row => row.Select(value => value switch
            {
                null => SpreadsheetCellValue.BlankCell(),
                SpreadsheetCellValue cell => cell,
                string text => SpreadsheetCellValue.TextCell(text),
                _ => SpreadsheetCellValue.NumberCell(Convert.ToDouble(value, CultureInfo.InvariantCulture))
            }).ToList()).ToList()
        };
    }

    private static object?[][] Workload(int rows, int columns) =>
        [Enumerable.Range(1, columns).Select(col => (object?)$"Variable {col}").ToArray(),
         .. Enumerable.Range(0, rows).Select(row => Enumerable.Range(1, columns)
             .Select(col => (object?)((row * (col + 2) + row % (col + 3)) % 101)).ToArray())];

    private static string[][] Csv(string folder, string name)
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null && !File.Exists(Path.Combine(directory.FullName, "BESHStatNG.sln"))) directory = directory.Parent;
        Assert.IsNotNull(directory, "Repository root for the shipped CSV");
        return File.ReadAllLines(Path.Combine(directory.FullName, "BESHStatNG_Help_MkDocs", "docs", "assets", "data", folder, name))
            .Where(line => line.Length > 0).Select(line => line.Split(',').Select(cell => cell.Trim()).ToArray()).ToArray();
    }

    private static object?[,] Table(OutputDocument document, string key) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == key).Model.Values;

    private static int Pair(object?[,] audit, string independent, string dependent) =>
        Enumerable.Range(1, audit.GetLength(0) - 1).Single(i => Equals(audit[i, 0], independent) && Equals(audit[i, 1], dependent));

    private static object?[][] Flatten(object?[,] cells) => Enumerable.Range(0, cells.GetLength(0))
        .Select(row => Enumerable.Range(0, cells.GetLength(1)).Select(column => cells[row, column]).ToArray()).ToArray();

    private static OutputPlotArtifact Plot(OutputDocument document) => document.Artifacts.OfType<OutputPlotArtifact>().Single();
    private static GraphicsScene Scene(OutputPlotArtifact plot) => GraphicsSvg.Unpack(plot.Data.Payload)
        ?? throw new AssertFailedException("Expected a complete retained scene.");

    private static double Number(object? value) => value is not null ? Convert.ToDouble(value, CultureInfo.InvariantCulture)
        : throw new AssertFailedException("Expected a number in the retained table.");

    private static void Close(double expected, double actual) => Assert.AreEqual(expected, actual, NumericTolerance);
    private static void Near(double expected, double actual) => Assert.AreEqual(expected, actual, GeometryTolerance);

    private static void Save(string name, object value) => SaveText(name, JsonSerializer.Serialize(value, new JsonSerializerOptions
    {
        IncludeFields = true
    }));

    private static void SaveText(string name, string content)
    {
        if (Environment.GetEnvironmentVariable("BESH_1011_EVIDENCE") is { Length: > 0 } folder)
            File.WriteAllText(Path.Combine(folder, name), content, new UTF8Encoding(false));
    }
}
