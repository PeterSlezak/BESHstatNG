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
public sealed class Gc1PearsonMatrixTests
{
    private const double NumericTolerance = 1e-12;
    private const double SmallProbabilityRelativeTolerance = 1e-7;
    private const string Method = AnalysisIds.ScatterPlotMatrix;

    [TestMethod]
    [DataRow("en-US", "p = 0.0513")]
    [DataRow("sk-SK", "p = 0,0513")]
    public void WorkerKeepsOrientedPairsAndRendersTwoSidedPearsonProbability(string culture, string expectedLabel)
    {
        object?[][] rows = [["X", "Y", "Z"], [1, 2, 1], [2, 4, -1], [3, 4, -1], [4, 6, 1], [null, 999, 999]];
        var document = Run(rows, culture, out var request, out var serialized);
        var pairs = Table(document, "matrix-pairs");
        var xy = Pair(pairs, "X", "Y");
        var yx = Pair(pairs, "Y", "X");
        var xz = Pair(pairs, "X", "Z");
        var yz = Pair(pairs, "Y", "Z");
        var chart = Chart(document);
        var labels = Labels(chart);
        var rawCore = ScatterMatrixSeriesCore.Correlations(new double[,] { { 1, 2, 1 }, { 2, 4, -1 }, { 3, 4, -1 }, { 4, 6, 1 } });
        var r = 3 / Math.Sqrt(10);
        var p = 1 - r;

        Save($"matrix-{culture}-worker-request.json", request);
        Save($"matrix-{culture}-worker-document.json", serialized);
        Save($"matrix-{culture}.svg", chart.ToString(SaveOptions.DisableFormatting));
        Save($"matrix-{culture}-pairs.json", JsonSerializer.Serialize(new
        {
            expected = new { n = 4, r, df = 2, t = Math.Sqrt(18), p, expectedLabel },
            actual = new
            {
                coreR = rawCore[0, 1], coreP = rawCore[1, 0],
                pairRows = Enumerable.Range(0, pairs.GetLength(0)).Select(row =>
                    Enumerable.Range(0, pairs.GetLength(1)).Select(column => pairs[row, column]).ToArray()).ToArray(),
                labels
            }
        }));
        Console.WriteLine(FormattableString.Invariant($"GC1 {culture}, Core p={rawCore[1, 0]:R}, worksheet p={Number(pairs[yx, 4]):R}, SVG {labels["matrix-2-1-stat"]}"));

        Close(r, rawCore[0, 1]);
        Close(p, rawCore[1, 0]);
        Assert.AreEqual(4, Convert.ToInt32(pairs[xy, 2]));
        Assert.AreEqual(4, Convert.ToInt32(pairs[yx, 2]));
        var audit = Table(document, "matrix-rows");
        Assert.AreEqual(25, Convert.ToInt32(audit[5, 0]));
        Assert.AreEqual(false, audit[5, 1]);
        Close(r, Number(pairs[xy, 3]));
        Close(r, Number(pairs[yx, 3]));
        Close(p, Number(pairs[xy, 4]));
        Close(p, Number(pairs[yx, 4]));
        Assert.IsTrue(Number(pairs[xy, 4]) > .05, "The 5% two-sided test does not reject.");
        Close(1, Number(pairs[xy, 5]));
        Close(1.2, Number(pairs[xy, 6]));
        Close(-.5, Number(pairs[yx, 5]));
        Close(.75, Number(pairs[yx, 6]));
        foreach (var pair in new[] { xz, yz })
        {
            Close(0, Number(pairs[pair, 3]));
            Close(1, Number(pairs[pair, 4]));
        }
        Assert.AreEqual(expectedLabel, labels["matrix-2-1-stat"]);
        Assert.AreEqual(culture == "sk-SK" ? "r = 0,95" : "r = 0.95", labels["matrix-1-2-stat"]);
        Assert.AreEqual(culture == "sk-SK" ? "Obojstranné p" : "Two-sided p", pairs[0, 4]);
    }

    [TestMethod]
    public void WorkerUsesFourDegreesOfFreedomForSixAdmittedRows()
    {
        object?[][] rows = [["X", "Y", "Negated Y"], [1, 1, -1], [2, 2, -2], [3, 3, -3],
            [4, 4, -4], [5, 6, -6], [6, 5, -5]];
        var document = Run(rows, "en-US", out _, out _);
        var pairs = Table(document, "matrix-pairs");
        double r = 33d / 35d;
        double p = 206d / 42875d;
        foreach (var (name, coefficient) in new[] { ("Y", r), ("Negated Y", -r) })
        {
            foreach (var pair in new[] { Pair(pairs, "X", name), Pair(pairs, name, "X") })
            {
                Assert.AreEqual(6, Convert.ToInt32(pairs[pair, 2]));
                Close(coefficient, Number(pairs[pair, 3]));
                Close(p, Number(pairs[pair, 4]));
            }
        }
        Save("matrix-six-df-four.json", JsonSerializer.Serialize(new
        {
            expectedR = r, expectedP = p, n = 6, df = 4,
            actualR = pairs[Pair(pairs, "X", "Y"), 3], actualP = pairs[Pair(pairs, "X", "Y"), 4],
            negatedR = pairs[Pair(pairs, "X", "Negated Y"), 3], negatedP = pairs[Pair(pairs, "X", "Negated Y"), 4]
        }));
    }

    [TestMethod]
    public void WorkerSeparatesUnavailablePerfectAndNearPerfectInference()
    {
        var twoDocument = Run([["X", "Y"], [1, 4], [2, 2]], "en-US", out _, out _);
        var two = Table(twoDocument, "matrix-pairs");
        var twoPair = Pair(two, "X", "Y");
        Close(-1, Number(two[twoPair, 3]));
        Assert.IsNull(two[twoPair, 4]);
        Close(6, Number(two[twoPair, 5]));
        Close(-2, Number(two[twoPair, 6]));
        Assert.AreEqual("p = —", Labels(Chart(twoDocument))["matrix-2-1-stat"]);

        const double delta = 1d / 4096;
        object?[][] rows = [["X", "Perfect", "Near", "Constant"], [1, -1, 1, 7], [2, -2, 2 + delta, 7],
            [3, -3, 3 - delta, 7], [4, -4, 4, 7]];
        var document = Run(rows, "en-US", out _, out _);
        var pairs = Table(document, "matrix-pairs");
        var perfect = Pair(pairs, "X", "Perfect");
        var near = Pair(pairs, "X", "Near");
        var constant = Pair(pairs, "X", "Constant");
        var reverseConstant = Pair(pairs, "Constant", "X");
        var labels = Labels(Chart(document));

        // For four rows the two-sided probability is 1-|r|. For this perturbation,
        // n=4, Sxx=5, Sxy=5-delta and Syy=5-2*delta+2*delta^2.
        // Rationalize the numerator instead of subtracting a rounded r from one.
        var numerator = 5 - delta;
        var denominator = Math.Sqrt(5 * (5 - 2 * delta + 2 * delta * delta));
        var expectedNear = 9 * delta * delta / (denominator * (denominator + numerator));
        var actualNear = Number(pairs[near, 4]);
        Save("matrix-inference-edges.json", JsonSerializer.Serialize(new
        {
            expectedNear, actualNear, nearR = pairs[near, 3], perfectP = pairs[perfect, 4],
            constantP = pairs[constant, 4], n2P = two[twoPair, 4], labels
        }));
        Close(-1, Number(pairs[perfect, 3]));
        Assert.AreEqual(0d, Number(pairs[perfect, 4]));
        Assert.IsTrue(Number(pairs[near, 3]) < 1d);
        Close(numerator / denominator, Number(pairs[near, 3]));
        Assert.IsTrue(actualNear > 0);
        Assert.AreEqual(expectedNear, actualNear, expectedNear * SmallProbabilityRelativeTolerance);
        var shownNear = labels["matrix-3-1-stat"];
        Assert.IsTrue(shownNear.Contains('E'));
        Assert.IsTrue(double.Parse(shownNear[4..], NumberStyles.Float, CultureInfo.InvariantCulture) > 0);
        Assert.IsNull(pairs[constant, 3]);
        Assert.IsNull(pairs[constant, 4]);
        Close(7, Number(pairs[constant, 5]));
        Close(0, Number(pairs[constant, 6]));
        Assert.IsNull(pairs[reverseConstant, 5]);
        Assert.IsNull(pairs[reverseConstant, 6]);
        Assert.AreEqual("p = —", labels["matrix-4-1-stat"]);
    }

    private static OutputDocument Run(object?[][] rows, string culture, out string requestText, out string serialized)
    {
        var range = new SpreadsheetRangeData
        {
            WorksheetName = "Audit", WorksheetId = "audit", WorkbookName = "Pearson control", WorkbookId = "gc1-review",
            StartRow = 20, StartColumn = 3, RowCount = rows.Length, ColumnCount = rows[0].Length,
            Address = $"C20:{SpreadsheetRangeAddress.ColumnLetters(2 + rows[0].Length)}{19 + rows.Length}",
            Rows = rows.Select(row => row.Select(value => value switch
            {
                null => SpreadsheetCellValue.BlankCell(),
                string text => SpreadsheetCellValue.TextCell(text),
                _ => SpreadsheetCellValue.NumberCell(Convert.ToDouble(value, CultureInfo.InvariantCulture))
            }).ToList()).ToList()
        };
        var options = new GraphicsOptions(true, culture[..2], GraphicsWorkflow.Defaults(Method).Values);
        var request = GraphicsWorkerContract.Prepare(Method, new([range]), options);
        requestText = request.EncodeStandalone();
        var decoded = GraphicsWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(requestText)));
        serialized = PortableOutputCodec.WriteDocument(GraphicsWorkerContract.Compute(decoded));
        return PortableOutputCodec.ReadDocument(serialized);
    }

    private static XElement Chart(OutputDocument document)
    {
        var plot = document.Artifacts.OfType<OutputPlotArtifact>().Single();
        var preview = GraphicsSvg.Preview(plot, null, null, default, out _);
        Assert.IsNotNull(preview);
        return XElement.Parse(preview.Svg);
    }

    private static Dictionary<string, string> Labels(XElement svg) => svg.Descendants()
        .Where(element => ((string?)element.Attribute("data-role"))?.EndsWith("-stat", StringComparison.Ordinal) == true)
        .ToDictionary(element => (string)element.Attribute("data-role")!, element => element.Value);

    private static object?[,] Table(OutputDocument document, string id) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == id).Model.Values;

    private static int Pair(object?[,] audit, string independent, string dependent) =>
        Enumerable.Range(1, audit.GetLength(0) - 1).Single(row => Equals(independent, audit[row, 0]) && Equals(dependent, audit[row, 1]));

    private static double Number(object? value) => value is double number
        ? number : throw new AssertFailedException("Expected a numeric table cell.");

    private static void Close(double expected, double actual) => Assert.AreEqual(expected, actual, NumericTolerance);

    private static void Save(string name, string content)
    {
        if (Environment.GetEnvironmentVariable("BESH_GC_EVIDENCE") is not { Length: > 0 } path) return;
        var folder = Path.Combine(path, "GC1");
        Directory.CreateDirectory(folder);
        File.WriteAllText(Path.Combine(folder, name), content, new UTF8Encoding(false));
    }
}
