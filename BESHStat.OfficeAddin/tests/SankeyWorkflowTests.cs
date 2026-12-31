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
public sealed class SankeyWorkflowTests
{
    private const double WeightTolerance = 1e-12, GeometryTolerance = 1e-8;
    private static readonly JsonSerializerOptions Wire = new(JsonSerializerDefaults.Web);
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    internal static readonly object?[][] Weighted =
    [
        ["Stage 1", "Stage 2", "Stage 3", "Weight"],
        ["A", "B", "D", 2.5], ["A", "B", "D", 1.5], ["A", "C", "D", 2],
        ["E", "C", "F", 3], [null, "B", "F", 1]
    ];
    private static readonly object?[][] Explicit =
    [
        ["Source", "Target", "Weight", "Source stage", "Target stage"],
        ["A","B",4,1,2], ["A","C",2,1,2], ["E","C",3,1,2], ["B","D",4,2,3],
        ["B","F",1,2,3], ["C","D",2,2,3], ["C","F",3,2,3]
    ];

    [TestMethod]
    public void CompleteBundledExamplesResolveTheSameScientificFlows()
    {
        var staged = ReadCsv("117sankey-staged.csv", 4);
        var links = ReadCsv("117sankey-source-target.csv", 2);
        Assert.AreEqual(22, staged.Length);
        Assert.AreEqual(26, links.Length);
        string[] expected =
        [
            "0:Clinic>1:Control=12", "0:Clinic>1:Treatment A=20", "0:Clinic>1:Treatment B=14",
            "0:Referral>1:Control=10", "0:Referral>1:Treatment A=7", "0:Referral>1:Treatment B=5",
            "0:Web>1:Control=13", "0:Web>1:Treatment A=32", "0:Web>1:Treatment B=17",
            "1:Control>2:Low=16", "1:Control>2:Moderate=19", "1:Late entry>2:High=10", "1:Late entry>2:Low=3",
            "1:Late entry>2:Moderate=5", "1:Treatment A>2:High=37", "1:Treatment A>2:Low=4",
            "1:Treatment A>2:Moderate=18", "1:Treatment B>2:High=18", "1:Treatment B>2:Low=3",
            "1:Treatment B>2:Moderate=15", "2:High>3:Completed=65", "2:Low>3:Completed=11",
            "2:Low>3:Withdrawn=15", "2:Moderate>3:Completed=53", "2:Moderate>3:Withdrawn=4"
        ];
        var independent = new Dictionary<string, double>(StringComparer.Ordinal);
        foreach (var row in staged.Skip(1))
            for (int column = 0; column < 3; column++)
                if (row[column] is string a && row[column + 1] is string b)
                {
                    var key = $"{column}:{a}>{column + 1}:{b}";
                    independent[key] = independent.GetValueOrDefault(key) + (double)row[4]!;
                }
        CollectionAssert.AreEquivalent(expected, independent.Select(item => $"{item.Key}={item.Value:R}").ToArray());
        CollectionAssert.AreEquivalent(expected, links.Skip(1)
            .Select(row => $"{(int)(double)row[3]! - 1}:{row[0]}>{(int)(double)row[4]! - 1}:{row[1]}={row[2]}").ToArray());
        var flows = new[] { Result(staged, 4, 5).Flow, Result(links, 0, 3, 4, 5).Flow };
        foreach (var flow in flows)
        {
            CollectionAssert.AreEquivalent(expected, LinkSignatures(flow));
            CollectionAssert.AreEqual(new[] { 130d, 148, 148, 148 }, flow.StageTotals);
            Assert.AreEqual(148d, flow.ReferenceTotal);
            foreach (var (label, amount) in new[] { ("Web", 62), ("Late entry", 18), ("Treatment A", 59), ("High", 65), ("Completed", 129) })
                Assert.AreEqual((double)amount, flow.Nodes.Single(node => node.Label == label).Value);
            Assert.AreEqual(41.89, Math.Round(100 * 62d / flow.ReferenceTotal, 2), WeightTolerance);
            Assert.AreEqual(47.69, Math.Round(100 * 62d / flow.StageTotals[0], 2), WeightTolerance);
        }
        CollectionAssert.AreEquivalent(NodeSignatures(flows[0]), NodeSignatures(flows[1]));
        Save("bundled-resolution.json", flows.Select(flow => new { flow.StageTotals, flow.ReferenceTotal, nodes = NodeSignatures(flow), links = LinkSignatures(flow) }));
        Console.WriteLine("Both CSVs: 25 links, stages 130/148/148/148, Web 62 (41.89%, 47.69%).");
    }

    [TestMethod]
    public async Task WeightedRepresentationsAndWorkerRoundTripPreserveAuditAndThickness()
    {
        var staged = Result(Weighted, 3, 4);
        var links = Result(Explicit, 0, 3, 4, 5);
        string[] expectedLinks = ["0:A>1:B=4", "0:A>1:C=2", "0:E>1:C=3", "1:B>2:D=4", "1:B>2:F=1", "1:C>2:D=2", "1:C>2:F=3"];
        string[] expectedNodes = ["0:A=0/6/6", "0:E=0/3/3", "1:B=4/5/5", "1:C=5/5/5", "2:D=6/0/6", "2:F=4/0/4"];
        foreach (var prepared in new[] { staged, links })
        {
            var flow = prepared.Flow;
            CollectionAssert.AreEquivalent(expectedLinks, LinkSignatures(flow));
            CollectionAssert.AreEquivalent(expectedNodes, NodeSignatures(flow));
            CollectionAssert.AreEqual(new[] { 9d, 10, 10 }, flow.StageTotals);
            Assert.AreEqual(10d, flow.ReferenceTotal);
            Assert.AreEqual(19d, flow.Links.Sum(link => link.Value));
            var nodeTable = prepared.Tables[1].Values;
            Assert.AreEqual(.6, Convert.ToDouble(nodeTable[2, 9]), WeightTolerance);
            Assert.AreEqual(2d / 3, Convert.ToDouble(nodeTable[2, 8]), WeightTolerance);
            AssertThickness(SankeyPlotCore.Relayout(flow, new()));
        }
        var svgA = SankeySvg.Preview(staged.Plot, new(), null, null, default, out _)!;
        var svgB = SankeySvg.Preview(links.Plot, new(), null, null, default, out _)!;
        var comparison = Bands(svgA).Select(item => ((string?)item.Attribute("data-value"), (string?)item.Attribute("d"))).ToArray();
        CollectionAssert.AreEquivalent(comparison, Bands(svgB).Select(item => ((string?)item.Attribute("data-value"), (string?)item.Attribute("d"))).ToArray());
        var request = SankeyWorkerContract.Prepare(Input(Weighted, 3, 4), new());
        Assert.IsTrue(WorksheetWorkerRequest.Supports(request.Workflow));
        var raw = request.EncodeStandalone();
        var worker = SankeyWorkerContract.Compute(SankeyWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(raw))));
        var serialized = PortableOutputCodec.WriteDocument(worker);
        var frames = new List<string>();
        await request.SendAsync((frame, _) => { frames.Add(frame); return Task.CompletedTask; }, default);
        var operation = Guid.NewGuid().ToString("N");
        // The shipping paged entry points use browser imports only inside a browser.
#pragma warning disable CA1416
        for (int i = 0; i < frames.Count; i++) Assert.IsTrue(GeeWorkerEntry.AppendGeeInput(i, frames[i]));
        var pages = GeeWorkerEntry.FinishWorksheetInput(frames.Count, operation, request.Workflow);
        Assert.IsTrue(pages > 3);
        var replay = await CompetingRiskResultPages.ReadAsync(pages,
            i => ValueTask.FromResult(GeeWorkerEntry.TakeWorksheetResultPage(i)),
            CompetingRiskResultPages.WorksheetReceiptId, operation, workflow: request.Workflow);
#pragma warning restore CA1416
        CollectionAssert.AreEqual(worker.Artifacts.Select(item => item.Id).ToArray(),
            replay.Artifacts.Where(item => item.Id != CompetingRiskResultPages.WorksheetReceiptId).Select(item => item.Id).ToArray());
        var artifact = replay.Artifacts.OfType<OutputPlotArtifact>().Single();
        CollectionAssert.AreEquivalent(expectedNodes, NodeSignatures(artifact.Data.Sankey));
        CollectionAssert.AreEquivalent(expectedLinks, LinkSignatures(artifact.Data.Sankey));
        var audit = replay.Artifacts.OfType<OutputTableArtifact>().ElementAt(4).Model.Values;
        CollectionAssert.AreEqual(new[] { 8, 9 }, Enumerable.Range(2, audit.GetLength(0) - 2)
            .Where(i => Equals(audit[i, 1], "L1")).Select(i => Convert.ToInt32(audit[i, 0])).ToArray());
        Save("weighted-control.json", new { staged = Weighted, explicitLinks = Explicit, expectedNodes, expectedLinks,
            actualNodes = NodeSignatures(artifact.Data.Sankey), actualLinks = LinkSignatures(artifact.Data.Sankey), artifact.Data.Sankey.StageTotals });
        SaveText("worker-request.json", raw);
        SaveText("retained-document.json", serialized);
    }

    [TestMethod]
    public void IdentityExclusionsGapCycleAndOverflowAreExplicit()
    {
        var unit = Result([["Same", "Same", 0, 2], [" X ", "Same", 0, 2]], 0, 0, 3, 4, headings: false);
        Assert.AreEqual(2, unit.Flow.Nodes.Count(node => node.Label == "Same"));
        Assert.AreEqual(2, unit.Flow.Nodes.Where(node => node.Label == "Same").Select(node => node.Id).Distinct().Count());
        CollectionAssert.AreEqual(new[] { 2d, 0, 2 }, unit.Flow.StageTotals);
        Assert.IsTrue(unit.Flow.Links.All(link => link.Value == 1));
        var admitted = Result([[1, "X", 2], ["1", "X", 1], ["Z", "Q", 0], ["Y", null, 2],
            ["Y", "X", null], ["Y", "X", SpreadsheetCellValue.ErrorCell("#N/A", "NotAvailable")]], 0, 3, headings: false);
        Assert.AreEqual(3d, admitted.Flow.Links.Single().Value);
        Assert.AreEqual(4, admitted.Flow.ExcludedObservationCount);
        Assert.AreEqual(1, Convert.ToInt32(admitted.Tables[3].Values[7, 4]));
        var invalid = Fault([["A", "B", 1], ["B", "C", "bogus"]], 3);
        Assert.AreEqual("sankey.weight", invalid.Code);
        StringAssert.Contains(invalid.Message, "Worksheet row 8");
        Assert.AreEqual("sankey.weight", Fault([["A", "B", -1]], 3).Code);
        Assert.AreEqual("sankey.weight", Fault([["A", "B", double.PositiveInfinity]], 3).Code);
        Assert.AreEqual("sankey.stage-pair", Fault([["A", "B", 0]], 0, 3).Code);
        Assert.AreEqual("sankey.backward", Fault([["A", "B", 1, 0]], 0, 3, 4).Code);
        Assert.AreEqual("sankey.cycle", Fault([["A", "B"], ["B", "C"], ["C", "A"]], 0).Code);
        Assert.AreEqual("sankey.total", Fault([["A", "B", 1e308], ["C", "D", 1e308]], 3).Code);
        var tiny = Result([["A", "B", double.Epsilon]], 0, 3, headings: false);
        Assert.AreEqual(double.Epsilon, tiny.Flow.ReferenceTotal);
        Assert.AreEqual(double.Epsilon, tiny.Flow.Links.Single().Value);
        Assert.IsFalse(tiny.Plot.Data.Available);
        Assert.AreEqual(6, tiny.Tables.Count);
        var gap = new object?[][] { ["A", null, "C", "D"], [null, "B", "C", "D"] };
        var off = Result(gap, 4, 0, headings: false);
        var on = Result(gap, 4, 0, headings: false, bridge: true);
        Assert.AreEqual(3, off.Flow.RawLinkCount);
        Assert.AreEqual(4, on.Flow.RawLinkCount);
        Assert.IsTrue(LinkSignatures(on.Flow).Contains("0:A>2:C=1"));
        AssertThickness(SankeyPlotCore.Relayout(on.Flow, new()));
        var scene = SankeySvg.Preview(on.Plot, new(Labels: false), null, null, default, out _)!;
        Assert.AreEqual(3, Bands(scene).Length);

        static OutputDiagnosticArtifact Fault(object?[][] rows, int weight, int sourceStage = 0, int targetStage = 0) =>
            SankeyWorkerContract.Compute(Input(rows, 0, weight, sourceStage, targetStage), new() { Headings = false })
                .Artifacts.OfType<OutputDiagnosticArtifact>().Single();
    }

    [TestMethod]
    [DataRow("en-US")]
    [DataRow("sk-SK")]
    public async Task MeasuredSceneReflowsWithBilingualLabelsWithoutChangingFlow(string locale)
    {
        using var strings = await Strings(locale);
        var data = Weighted.Select(row => row.ToArray()).ToArray();
        data[0] = locale == "sk-SK" ? ["Vstup", "Liečba", "Výsledok", "Váha"] : ["Entry", "Treatment", "Outcome", "Weight"];
        foreach (var row in data.Skip(1)) if (Equals(row[0], "A")) row[0] = "Žilina & <Sever>";
        var prepared = Result(data, 3, 4, culture: locale[..2]);
        var appearance = new SankeyAppearance(Outline: true, Legend: true);
        var original = SankeySvg.Preview(prepared.Plot, appearance, strings, null, default, out var error);
        Assert.IsNotNull(original, error);
        var resized = SankeySvg.Preview(prepared.Plot, appearance, strings, new(932, 437), default, out error);
        Assert.IsNotNull(resized, error);
        var restored = SankeySvg.Preview(prepared.Plot, appearance, strings, null, default, out _)!;
        Assert.AreEqual(original.Svg, restored.Svg);
        Assert.AreNotEqual(original.Svg, resized.Svg);
        var straight = SankeySvg.Preview(prepared.Plot, appearance with { Curvature = 0 }, strings, new(932, 437), default, out _)!;
        StringAssert.Contains(original.Svg, "&amp; &lt;Sever&gt;");
        Assert.IsNull(SankeySvg.Preview(prepared.Plot, appearance, strings, new(420, 224), default, out error));
        Assert.AreEqual("SankeyDrawingFit", error);
        var measures = new List<object>();
        foreach (var chart in new[] { original, resized, straight })
        {
            var xml = XElement.Parse(chart.Svg);
            var boxes = xml.Descendants(Svg + "rect").Where(x => x.Attribute("data-id") is not null).ToDictionary(x => (string)x.Attribute("data-id")!);
            var bands = Bands(chart);
            Assert.AreEqual(7, bands.Length);
            double? scale = null;
            foreach (var band in bands)
            {
                var tokens = ((string)band.Attribute("d")!).Split(' ');
                var curve = chart != straight;
                Assert.AreEqual(curve ? "C" : "L", tokens[3]);
                Assert.AreEqual("Z", tokens[^1]);
                var left = boxes[(string)band.Attribute("data-source")!];
                var right = boxes[(string)band.Attribute("data-endpoint")!];
                double sx = At(1), tx = At(curve ? 8 : 4), sy = At(2), ty = At(curve ? 9 : 5);
                double sb = At(curve ? 19 : 11), tb = At(curve ? 12 : 8);
                var value = Num(band, "data-value");
                Assert.AreEqual(Num(left, "x") + Num(left, "width"), sx, GeometryTolerance);
                Assert.AreEqual(Num(right, "x"), tx, GeometryTolerance);
                Assert.IsTrue(tx > sx);
                Assert.AreEqual(sb - sy, tb - ty, GeometryTolerance);
                Assert.IsTrue(sb > sy && sy >= Num(left, "y") - GeometryTolerance && sb <= Num(left, "y") + Num(left, "height") + GeometryTolerance);
                Assert.IsTrue(tb > ty && ty >= Num(right, "y") - GeometryTolerance && tb <= Num(right, "y") + Num(right, "height") + GeometryTolerance);
                scale ??= (sb - sy) / value;
                Assert.AreEqual(scale.Value * value, sb - sy, GeometryTolerance);
                measures.Add(new { chart.Width, chart.Height, curve, value, sx, tx, sy, ty, sb, tb, scale });
                double At(int token) => double.Parse(tokens[token], CultureInfo.InvariantCulture);
            }
            foreach (var label in xml.Descendants(Svg + "text"))
            {
                var x = Num(label, "x");
                var font = (int)Num(label, "font-size");
                var extent = PortableChartLabelText.Measure(label.Value, font, font + 3, default, 6000).Width;
                if ((string?)label.Attribute("text-anchor") == "middle") x -= extent / 2;
                Assert.IsTrue(x >= 0 && x + extent <= chart.Width && Num(label, "y") + 4 <= chart.Height);
            }
        }
        Save($"geometry-{locale}.json", measures);
    }

    internal static SankeyWorksheetResult Result(object?[][] rows, int width, int weight, int sourceStage = 0,
        int targetStage = 0, bool headings = true, bool bridge = false, string culture = "en") =>
        SankeyWorksheetApplication.Run(Input(rows, width, weight, sourceStage, targetStage),
            new() { Headings = headings, BridgeGaps = bridge, Culture = culture }, default);

    private static SankeyWorksheetInput Input(object?[][] rows, int width, int weight, int sourceStage = 0, int targetStage = 0) =>
        new([new SpreadsheetRangeData
        {
            StartRow = 7, StartColumn = 1, RowCount = rows.Length, ColumnCount = rows[0].Length,
            WorksheetName = "Input", WorksheetId = "sheet-1", WorkbookId = "synthetic",
            Address = $"A7:{SpreadsheetRangeAddress.ColumnLetters(rows[0].Length)}{rows.Length + 6}",
            Rows = rows.Select(row => row.Select(Cell).ToList()).ToList()
        }], 1, width, width == 0 ? 2 : 0, weight, sourceStage, targetStage);

    internal static SpreadsheetCellValue Cell(object? value) => value switch
    {
        null => SpreadsheetCellValue.BlankCell(),
        SpreadsheetCellValue typed => typed,
        string text => SpreadsheetCellValue.TextCell(text),
        _ => SpreadsheetCellValue.NumberCell(Convert.ToDouble(value, CultureInfo.InvariantCulture))
    };

    internal static async Task<OfficeStrings> Strings(string locale)
    {
        var text = new OfficeStrings(new OfficePreferenceTests.Browser(locale), new OfficePreferenceSession(
            new OfficePreferenceStore(new OfficePreferenceTests.Storage
            {
                SavedForceEnglish = false, Saved = PreferenceSnapshot.Normalize(new PreferenceData()).Snapshot.ToData()
            })));
        await text.InitializeAsync();
        return text;
    }

    private static object?[][] ReadCsv(string name, int firstNumber) => File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "SankeyExamples", name))
        .Select((line, index) => line.Split(',').Select((field, col) => index > 0 && col >= firstNumber
            ? (object)double.Parse(field, CultureInfo.InvariantCulture) : field.Length == 0 ? null : field).ToArray()).ToArray();

    private static string[] LinkSignatures(SankeyPlotResult flow)
    {
        var byId = flow.Nodes.ToDictionary(n => n.Id);
        string Key(string id) => $"{byId[id].StageIndex}:{byId[id].Label}";
        return flow.Links.Select(l => $"{Key(l.SourceNodeId)}>{Key(l.TargetNodeId)}={l.Value.ToString("R", CultureInfo.InvariantCulture)}").ToArray();
    }

    private static string[] NodeSignatures(SankeyPlotResult flow) => flow.Nodes.Select(n => FormattableString.Invariant(
        $"{n.StageIndex}:{n.Label}={n.IncomingWeight:R}/{n.OutgoingWeight:R}/{n.Value:R}")).ToArray();
    private static XElement[] Bands(BlockedPlotPreview plot) => XElement.Parse(plot.Svg).Descendants(Svg + "path").ToArray();
    private static double Num(XElement element, string name) => (double)element.Attribute(name)!;

    private static void AssertThickness(SankeyPlotResult flow)
    {
        foreach (var node in flow.Nodes)
        {
            CheckStack(flow.Links.Where(link => link.SourceNodeId == node.Id), link => link.SourceTop, node);
            CheckStack(flow.Links.Where(link => link.TargetNodeId == node.Id), link => link.TargetTop, node);
        }
        void CheckStack(IEnumerable<SankeyLink> links, Func<SankeyLink, double> top, SankeyNode node)
        {
            double bottom = node.Y;
            foreach (var link in links.OrderBy(top))
            {
                Assert.AreEqual(link.Value * flow.WeightScale, link.Thickness, WeightTolerance);
                Assert.IsTrue(top(link) >= bottom - WeightTolerance);
                bottom = top(link) + link.Thickness;
                Assert.IsTrue(bottom <= node.Y + node.Height + WeightTolerance);
            }
        }
    }

    internal static void Save(string name, object value) => SaveText(name, JsonSerializer.Serialize(value, Wire));
    internal static void SaveText(string name, string value)
    {
        if (Environment.GetEnvironmentVariable("BESH_1009_EVIDENCE") is { } path)
            File.WriteAllText(Path.Combine(path, name), value, new UTF8Encoding(false));
    }
}
