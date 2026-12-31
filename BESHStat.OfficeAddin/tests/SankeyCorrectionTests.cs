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
public sealed class SankeyCorrectionTests
{
    private const double WeightTolerance = 1e-12, SvgTolerance = 1e-8;
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    internal static readonly object?[][] Skip =
        [["Stage 1", "Stage 2", "Stage 3", "Weight"], ["A", null, "C", 8], ["D", "B", "E", 2]];
    internal static readonly object?[][] Forward =
        [["Source", "Target", "Weight", "Source stage", "Target stage"], ["A", "C", 8, 1, 3],
         ["D", "B", 2, 1, 2], ["B", "E", 2, 2, 3]];
    private static readonly SankeyAppearance Appearance = new(Order: SankeyNodeOrderMode.FirstAppearance, Outline: true);

    [TestMethod]
    public void SkippedStageClearsTheWholeUnrelatedNode()
    {
        var staged = SankeyWorkflowTests.Result(Skip, 3, 4, bridge: true);
        var explicitLinks = SankeyWorkflowTests.Result(Forward, 0, 3, 4, 5);
        var unbridged = SankeyWorkflowTests.Result(Skip, 3, 4);
        Assert.AreEqual(2, unbridged.Flow.LinkCount);
        Assert.AreEqual(1, unbridged.Flow.UsableObservationCount);
        CheckFlow(staged.Flow);
        CheckFlow(explicitLinks.Flow);
        CollectionAssert.AreEqual(new[] { 0 }, staged.Flow.Links.Single(l => l.Value == 8).SourceRows.ToArray());
        var graph = SankeyPlotCore.Relayout(staged.Flow, new() { NodeOrder = SankeyNodeOrderMode.FirstAppearance });
        var b = graph.Nodes.Single(n => n.Label == "B");
        var direct = graph.Links.Single(l => l.Value == 8);
        Assert.AreEqual(2, staged.Flow.UsableObservationCount);
        Assert.AreEqual(3, explicitLinks.Flow.UsableObservationCount);
        var first = Scene(staged, Appearance, 1013, 613);
        var resized = Scene(staged, Appearance, 932, 437);
        var straight = Scene(staged, Appearance with { Curvature = 0 }, 932, 437);
        Assert.AreEqual(first.Svg, Scene(staged, Appearance, 1013, 613).Svg);
        var witnesses = new[] { first, resized, straight, Scene(explicitLinks, Appearance, 1013, 613) }
            .Select(s => Measure(s, b.Id)).ToArray();
        Save("sk1-geometry.json", new { graph.WeightScale, direct.SourceTop, direct.TargetTop, direct.Thickness,
            b.Y, b.Height, witnesses, stages = graph.StageTotals, graph.ReferenceTotal,
            nodes = graph.Nodes.Select(n => new { n.Id, n.Label, n.StageIndex, n.IncomingWeight, n.OutgoingWeight, n.Value }),
            links = graph.Links.Select(l => new { l.SourceNodeId, l.TargetNodeId, l.Value, l.SourceRows }) });
        SaveText("sk1-witness.svg", first.Svg);
        SaveText("sk1-straight.svg", straight.Svg);
        Console.WriteLine(JsonSerializer.Serialize(witnesses));
        foreach (var witness in witnesses)
        {
            Assert.AreEqual(0d, witness.Overlap, SvgTolerance, "An unrelated node covers the band across the node rectangle.");
            Assert.IsTrue(witness.Clearance > 1, "The band and visible outlines need positive separation.");
        }

        var auto = SankeyWorkflowTests.Result([["S", "T", "Weight"], ["A", "B", 2], ["B", "C", 2], ["A", "C", 8]], 0, 3);
        Assert.AreEqual(3, auto.Flow.StageCount);
        Assert.IsTrue(Measure(Scene(auto, Appearance, 1013, 613), auto.Flow.Nodes.Single(n => n.Label == "B").Id).Clearance > 1);
        var multi = SankeyWorkflowTests.Result([Forward[0], ["A", "C", 8, 1, 5], ["X", "Y", 2, 1, 5],
            ["D", "B", 2, 1, 2], ["B", "E", 2, 2, 5]], 0, 3, 4, 5);
        CollectionAssert.AreEqual(new[] { 12d, 2d, 0d, 0d, 12d }, multi.Flow.StageTotals);
        Assert.AreEqual(7, RibbonEdges(XElement.Parse(Scene(multi, Appearance, 1013, 613).Svg)
            .Descendants(Svg + "path").Single(x => Number(x, "data-value") == 8)).Top.Length);
    }

    [TestMethod]
    [DataRow("en-US", "en")]
    [DataRow("sk-SK", "sk")]
    public async Task NumericTextDoesNotDependOnHostOrPaneCulture(string locale, string pane)
    {
        var previous = CultureInfo.CurrentCulture;
        using var strings = await SankeyWorkflowTests.Strings(locale);
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(locale);
        try
        {
            Assert.AreEqual(pane, strings.Culture.TwoLetterISOLanguageName);
            var measured = new
            {
                host = CultureInfo.CurrentCulture.Name, pane = strings.Culture.Name,
                comma = Observe([["S", "T", "1,5"]], pane, 3),
                small = Observe([["S", "T", "0,5"]], pane, 3),
                ambiguous = Observe([["S", "T", "1,000"]], pane, 3),
                ambiguousDot = Observe([["S", "T", "1.000"]], pane, 3),
                malformed = Observe([["S", "T", "1,2,3"]], pane, 3),
                stage = Observe([["S", "T", "1,5", 20]], pane, 0, 3, 4),
                category = Observe([["1,5", "T"], [15, "T"], [1.5, "T"]], pane, 0),
                ambiguousCategory = Observe([["1,000", "T"], [1000, "T"]], pane, 0),
                underflow = Observe([["S", "T", "1e-400"]], pane, 3),
                nearInteger = Observe([["S", "T", "1.00000000000000001", 20]], pane, 0, 3, 4),
                numbers = Observe([["S", "T", 1000], ["S", "T", 1], ["S", "T", "1,000.5"],
                    ["S", "T", "1.000,5"], ["S", "T", " +5e-1 "], ["S", "T", 0], ["S", "T", null]], pane, 3),
                identifiers = Observe([["  A1,2 ", "T"], ["a1,2", "T"], [1, "T"], ["1", "T"]], pane, 0),
                otherPane = Observe([["1,5", "T"], [15, "T"], [1.5, "T"]], pane == "en" ? "sk" : "en", 0)
            };
            Save("sk2-" + locale + ".json", measured);
            Console.WriteLine(JsonSerializer.Serialize(measured));
            Assert.AreEqual(1.5, measured.comma.Total!.Value, WeightTolerance);
            Assert.AreEqual(.5, measured.small.Total!.Value, WeightTolerance);
            foreach (var invalid in new[] { measured.ambiguous, measured.ambiguousDot, measured.malformed, measured.underflow })
                Assert.AreEqual("sankey.weight", invalid.Fault);
            Assert.AreEqual("sankey.stage", measured.stage.Fault);
            Assert.AreEqual("sankey.stage", measured.nearInteger.Fault);
            Assert.AreEqual("sankey.category", measured.ambiguousCategory.Fault);
            CollectionAssert.AreEquivalent(new[] { 1d, 2d }, measured.category.Links);
            CollectionAssert.AreEqual(measured.category.Links, measured.otherPane.Links);
            Assert.AreEqual(3002.5, measured.numbers.Total!.Value, WeightTolerance);
            CollectionAssert.AreEquivalent(new[] { 1d, 1d, 2d }, measured.identifiers.Links);
            CollectionAssert.Contains(measured.identifiers.Nodes, "A1,2");
            CollectionAssert.Contains(measured.identifiers.Nodes, "a1,2");
            Assert.AreEqual(3, measured.category.Nodes.Length);
            foreach (var ok in new[] { measured.comma, measured.small, measured.category, measured.numbers, measured.identifiers, measured.otherPane })
                Assert.IsNull(ok.TransportFailure);
            foreach (var bad in new[] { measured.ambiguous, measured.stage, measured.malformed, measured.ambiguousCategory })
                StringAssert.Contains(bad.Message!, bad == measured.ambiguousCategory ? "A7" : "C7");
        }
        finally { CultureInfo.CurrentCulture = previous; }
    }

    private sealed record Observation(double? Total, string[] Nodes, double[] Links, string? Fault, string? Message,
        string[]? Stages = null, string? TransportFailure = null);
    private static Observation Observe(object?[][] rows, string pane, int weight, int sourceStage = 0, int targetStage = 0)
    {
        var input = new SankeyWorksheetInput([new SpreadsheetRangeData
        {
            StartRow = 7, StartColumn = 1, RowCount = rows.Length, ColumnCount = rows[0].Length,
            WorksheetName = "Input", WorksheetId = "sheet-1", WorkbookId = "example",
            Address = $"A7:{SpreadsheetRangeAddress.ColumnLetters(rows[0].Length)}{rows.Length + 6}",
            Rows = rows.Select(row => row.Select(SankeyWorkflowTests.Cell).ToList()).ToList()
        }], 1, 0, 2, weight, sourceStage, targetStage);
        var request = SankeyWorkerContract.Prepare(input, new() { Headings = false, Culture = pane });
        var frame = request.EncodeStandalone();
        var worker = SankeyWorkerContract.Compute(SankeyWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(frame))));
        OutputDocument decoded;
        try { decoded = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(worker)); }
        catch (FormatException error)
        {
            // Record the baseline's actual worker audit even if its plot fails
            // transport. The corrected test still requires a valid round trip.
            var tables = worker.Artifacts.OfType<OutputTableArtifact>().Select(table => table.Model.Values).ToArray();
            return new(Convert.ToDouble(tables[0][2, 1]), Column(tables[1], 3).Select(Convert.ToString).ToArray()!,
                Column(tables[2], 7).Select(Convert.ToDouble).ToArray(), null, null,
                Column(tables[1], 2).Select(Convert.ToString).ToArray()!, error.Message);
        }
        var fault = decoded.Artifacts.OfType<OutputDiagnosticArtifact>().FirstOrDefault(d => d.Severity == OutputDiagnosticSeverity.Fault);
        var flow = decoded.Artifacts.OfType<OutputPlotArtifact>().SingleOrDefault()?.Data.Sankey;
        return new(flow?.ReferenceTotal, flow?.Nodes.Select(n => n.Label).ToArray() ?? [],
            flow?.Links.Select(link => link.Value).ToArray() ?? [], fault?.Code, fault?.Message, flow?.StageNames);
    }

    private static IEnumerable<object> Column(object[,] rows, int column) =>
        Enumerable.Range(2, rows.GetLength(0) - 2).Select(row => rows[row, column]);

    private static void CheckFlow(SankeyPlotResult flow)
    {
        CollectionAssert.AreEqual(new[] { 10d, 2d, 10d }, flow.StageTotals);
        Assert.AreEqual(5, flow.NodeCount);
        Assert.AreEqual(3, flow.LinkCount);
        Assert.AreEqual(10d, flow.ReferenceTotal);
        Assert.AreEqual(12d, flow.Links.Sum(l => l.Value));
        var node = flow.Nodes.Single(n => n.Label == "B");
        Assert.AreEqual(2d, node.IncomingWeight);
        Assert.AreEqual(2d, node.OutgoingWeight);
    }

    private sealed record Witness(double Left, double Right, double NodeTop, double NodeBottom, double RibbonTop,
        double RibbonBottom, double Overlap, double Clearance);
    private static BlockedPlotPreview Scene(SankeyWorksheetResult result, SankeyAppearance appearance, int width, int height)
    {
        Assert.IsTrue(ChartViewport.TryCreate(width, height, out var size));
        var scene = SankeySvg.Preview(result.Plot, appearance, null, size, default, out var notice);
        Assert.IsNotNull(scene, notice);
        return scene;
    }

    private static Witness Measure(BlockedPlotPreview scene, string nodeId)
    {
        var xml = XElement.Parse(scene.Svg);
        var box = xml.Descendants(Svg + "rect").Single(n => (string?)n.Attribute("data-id") == nodeId);
        var path = xml.Descendants(Svg + "path").Single(n => Number(n, "data-value") == 8);
        var edges = RibbonEdges(path);
        var small = RibbonEdges(xml.Descendants(Svg + "path").First(n => Number(n, "data-value") == 2));
        Assert.AreEqual(4 * (small.Bottom[0].StartY - small.Top[0].StartY), edges.Bottom[0].StartY - edges.Top[0].StartY, SvgTolerance);
        Assert.AreEqual(4 * (small.Bottom[^1].EndY - small.Top[^1].EndY), edges.Bottom[^1].EndY - edges.Top[^1].EndY, SvgTolerance);
        var ns = Number(box, "stroke-width") / 2;
        var rs = Number(path, "stroke-width") / 2;
        var nx = Number(box, "x") - ns - rs;
        var right = Number(box, "x") + Number(box, "width") + ns + rs;
        var top = Number(box, "y") - ns;
        var bottom = Number(box, "y") + Number(box, "height") + ns;
        // A Bézier stays inside the convex hull of its controls. Bound the full
        // stroked band by those hulls wherever their x range intersects the
        // expanded node rectangle. The ordinary fixture is exactly horizontal there.
        Assert.IsTrue(edges.Top[0].StartX < nx && right < edges.Top[^1].EndX);
        var intersecting = edges.Top.Select((segment, i) => (segment, i))
            .Where(item => item.segment.StartX <= right && item.segment.EndX >= nx).Select(item => item.i).ToArray();
        Assert.IsTrue(intersecting.Length > 0);
        var upper = intersecting.Min(i => Math.Min(edges.Top[i].StartY, edges.Top[i].EndY)) - rs;
        var lower = intersecting.Max(i => Math.Max(edges.Bottom[i].StartY, edges.Bottom[i].EndY)) + rs;
        var overlap = Math.Max(0, Math.Min(bottom, lower) - Math.Max(top, upper));
        return new(nx, right, top, bottom, upper, lower, overlap, Math.Max(top - lower, upper - bottom));
    }

    private sealed record Segment(double StartX, double StartY, double EndX, double EndY);
    private static (Segment[] Top, Segment[] Bottom) RibbonEdges(XElement path)
    {
        var tokens = ((string)path.Attribute("d")!).Split(' ');
        int index = 0;
        string Next() => tokens[index++];
        double Value() => double.Parse(Next(), CultureInfo.InvariantCulture);
        Assert.AreEqual("M", Next());
        var startX = Value();
        var startY = Value();
        var x = startX;
        var y = startY;
        List<Segment> lower = [], upper = [];
        var collecting = upper;
        while (tokens[index] != "Z")
        {
            var command = Next();
            if (command == "C")
            {
                var c1x = Value();
                Assert.AreEqual(y, Value(), SvgTolerance);
                var c2x = Value();
                var c2y = Value();
                var endX = Value();
                var endY = Value();
                Assert.AreEqual(c2y, endY, SvgTolerance);
                Assert.IsTrue(c1x >= Math.Min(x, endX) && c1x <= Math.Max(x, endX));
                Assert.IsTrue(c2x >= Math.Min(x, endX) && c2x <= Math.Max(x, endX));
                collecting.Add(new(x, y, endX, endY));
                (x, y) = (endX, endY);
                continue;
            }
            Assert.AreEqual("L", command);
            var px = Value();
            var py = Value();
            if (px == x)
            {
                Assert.AreSame(upper, collecting);
                Assert.IsTrue(py > y);
                collecting = lower;
            }
            else collecting.Add(new(x, y, px, py));
            (x, y) = (px, py);
        }
        Assert.AreEqual(tokens.Length - 1, index);
        Assert.AreEqual(startX, x, SvgTolerance);
        var bottom = lower.AsEnumerable().Reverse().Select(s => new Segment(s.EndX, s.EndY, s.StartX, s.StartY)).ToArray();
        Assert.AreEqual(upper.Count, bottom.Length);
        var thickness = y - startY;
        Assert.IsTrue(thickness > 0);
        for (int i = 0; i < upper.Count; i++)
        {
            Assert.IsTrue(upper[i].EndX > upper[i].StartX);
            Assert.AreEqual(upper[i].StartX, bottom[i].StartX, SvgTolerance);
            Assert.AreEqual(upper[i].EndX, bottom[i].EndX, SvgTolerance);
            Assert.AreEqual(thickness, bottom[i].StartY - upper[i].StartY, SvgTolerance);
            Assert.AreEqual(thickness, bottom[i].EndY - upper[i].EndY, SvgTolerance);
        }
        return (upper.ToArray(), bottom);
    }
    private static double Number(XElement e, string key) => (double?)e.Attribute(key) ?? 0;
    private static void Save(string name, object value) => SaveText(name, JsonSerializer.Serialize(value, new JsonSerializerOptions { WriteIndented = true }));
    private static void SaveText(string name, string value)
    {
        if (Environment.GetEnvironmentVariable("BESH_1009_SK_EVIDENCE") is { } p)
            File.WriteAllText(Path.Combine(p, name), value);
    }
}
