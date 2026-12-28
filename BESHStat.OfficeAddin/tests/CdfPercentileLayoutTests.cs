using System.Globalization;
using System.Xml.Linq;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CdfPercentileLayoutTests
{
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private static readonly CdfWorksheetAppearance WorksheetSize = new(640, 360);

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public void CoincidentGroupsHaveDisjointLabelsAndTheSamePreparedAnchor(bool reversed)
    {
        string[] names = ["Group A", "Group B"];
        double[][] samples = [[1, 1, 2, 4], [1, 1, 3, 5]];
        if (reversed)
        {
            Array.Reverse(names);
            Array.Reverse(samples);
        }
        var chart = Charts(names, samples, "50").Single();
        var points = PercentilePoints(chart);
        CollectionAssert.AreEqual(new[] { 1d, 1d }, points.Select(point => point.X!.Value).ToArray());
        CollectionAssert.AreEqual(new[] { .5, .5 }, points.Select(point => point.Y!.Value).ToArray());

        var preview = PortableChartSvg.Render(chart, WorksheetSize);
        Assert.IsNotNull(preview);
        Assert.AreEqual((640d, 360d), (preview.Width, preview.Height));
        var drawing = XDocument.Parse(preview.Svg);
        Assert.AreEqual("0 0 640 360", (string?)drawing.Root!.Attribute("viewBox"));
        var labels = Labels(drawing);
        CollectionAssert.AreEqual(names.Select(name => $"{name}: 50% = 1").ToArray(),
            labels.Select(label => label.Element(Svg + "text")!.Value).ToArray());
        HasDisjointBoxes(labels);
        var leaders = Leaders(drawing);
        Assert.AreEqual(2, leaders.Length);
        Assert.AreEqual(Number(leaders[0], "x1"), Number(leaders[1], "x1"));
        Assert.AreEqual(Number(leaders[0], "y1"), Number(leaders[1], "y1"));
        Assert.AreEqual(190d, Number(leaders[0], "y1"), .001);
        Assert.IsNull(PortableWorksheetCharts.Compose(chart, true));
        ProtectsStaircase(drawing, labels, leaders);
    }

    [TestMethod]
    public void NearCoincidentLabelsWrapLongAccentedNamesWithoutLosingText()
    {
        string[] names = ["Žofia — dlhý názov meranej skupiny v prvej kohorte",
            "Ónix — dlhý názov meranej skupiny v druhej kohorte", "Čerešňa"];
        var chart = Charts(names, [[1, 1, 2, 4], [1.01, 1.01, 3, 5], [1.02, 1.02, 3, 5]], "50").Single();
        var preview = PortableChartSvg.Render(chart, WorksheetSize);
        Assert.IsNotNull(preview);
        var drawing = XDocument.Parse(preview.Svg);
        var labels = Labels(drawing);
        CollectionAssert.AreEqual(PercentilePoints(chart).Select(point => point.Label).ToArray(),
            labels.Select(label => label.Element(Svg + "text")!.Value).ToArray());
        Assert.IsTrue(labels[0].Descendants(Svg + "tspan").Count() > 1);
        Assert.IsTrue(labels[1].Descendants(Svg + "tspan").Count() > 1);
        HasDisjointBoxes(labels);
        var leaders = Leaders(drawing);
        Assert.AreEqual(3, leaders.Select(leader => Number(leader, "x1")).Distinct().Count());
        Assert.IsTrue(Number(leaders[^1], "x1") - Number(leaders[0], "x1") < 10);
        ProtectsStaircase(drawing, labels, leaders);
    }

    [TestMethod]
    public void SeparateChartsKeepEdgeLabelsAndLabelsOffKeepsNativeRoute()
    {
        string[] names = ["A", "B"];
        double[][] samples = [[0, 0, 2, 4], [1, 1, 3, 5]];
        var charts = Charts(names, samples, "0.0001; 50; 99.9999", separate: true);
        Assert.AreEqual(2, charts.Length);
        foreach (var chart in charts)
        {
            var preview = PortableChartSvg.Render(chart, WorksheetSize);
            Assert.IsNotNull(preview);
            var labels = Labels(XDocument.Parse(preview.Svg));
            Assert.AreEqual(3, labels.Length);
            HasDisjointBoxes(labels);
        }
        var unlabelled = Charts(names, samples, "0.0001; 50; 99.9999", labels: false).Single();
        Assert.IsNotNull(PortableWorksheetCharts.Compose(unlabelled, true));
        Assert.AreEqual(0, Labels(XDocument.Parse(PortableChartSvg.Render(unlabelled)!.Svg)).Length);
        Assert.AreEqual(6, unlabelled.Series.Count(series => series.Role == ChartSeriesRole.Reference));
    }

    [TestMethod]
    public void TooSmallOrCrowdedLabelLayoutUsesRetainedPercentileTable()
    {
        string[] names = ["Group A", "Group B"];
        double[][] samples = [[1, 1, 2, 4], [1, 1, 3, 5]];
        var output = Document(names, samples, "50");
        var plot = output.Artifacts.OfType<OutputPlotArtifact>().Single();
        var chart = ChartDocumentProjection.Capture("layout", [plot]).Charts.Single();
        var small = new CdfWorksheetAppearance(160, 90);
        Assert.IsFalse(PortableChartSvg.CdfLabelsFit(chart, small));
        Assert.IsNull(PortableChartSvg.Render(chart, small));
        var crowded = Charts([new string('W', 450), new string('M', 450)], samples, "50").Single();
        Assert.IsFalse(PortableChartSvg.CdfLabelsFit(crowded, WorksheetSize));
        Assert.IsNull(PortableChartSvg.Render(crowded, WorksheetSize));
        var result = output.Artifacts.OfType<OutputTableArtifact>().Last().Model;
        var first = result.TitleRows + result.HeaderTopRows;
        Assert.AreEqual(2, result.RowCount - first);
        for (int i = 0; i < names.Length; i++)
        {
            Assert.AreEqual(names[i], result.Values[first + i, 0]);
            Assert.AreEqual(50d, result.Values[first + i, 1]);
            Assert.AreEqual(1d, result.Values[first + i, 2]);
        }
    }

    private static ChartDescription[] Charts(string[] names, double[][] samples, string percentiles,
        bool separate = false, bool labels = true) => ChartDocumentProjection.Capture("layout",
            Document(names, samples, percentiles, separate, labels).Artifacts.OfType<OutputPlotArtifact>()).Charts.ToArray();

    private static OutputDocument Document(string[] names, double[][] samples, string percentiles,
        bool separate = false, bool labels = true) => OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(
            AnalysisIds.CumulativeDistributionPlot, new GroupedNumericData(names, samples),
            new DistributionCurveOptions(SpreadsheetAnalysisKind.CumulativeDistributionPlot)
            {
                Mode = CumulativeDistributionPlotMode.EmpiricalOnly,
                YScale = CumulativeDistributionYScale.Probability,
                ExtendEmpirical = false,
                PercentilesText = percentiles,
                ShowPercentileLines = true,
                ShowPercentileLabels = labels,
                SeparateCharts = separate
            }));

    private static ChartPoint[] PercentilePoints(ChartDescription chart) => chart.Series
        .Where(series => series.Role == ChartSeriesRole.Reference).SelectMany(series => series.Points)
        .Where(point => point.Label is not null).ToArray();

    private static XElement[] Labels(XDocument drawing) => drawing.Descendants(Svg + "g")
        .Where(item => (string?)item.Attribute("data-role") == "percentile-label").ToArray();

    private static XElement[] Leaders(XDocument drawing) => drawing.Descendants(Svg + "g")
        .Single(item => (string?)item.Attribute("data-role") == "percentile-leaders").Elements(Svg + "line").ToArray();

    private static double Number(XElement item, string attribute) =>
        double.Parse(item.Attribute(attribute)!.Value, CultureInfo.InvariantCulture);

    [TestMethod]
    public void NoncoincidentGroupsKeepProtectedCalloutsOutsideTheirSteps()
    {
        var chart = Charts(["First", "Second"], [[0, 2, 2, 5, 8], [0, 0, 3, 7, 9]], "50").Single();
        var drawing = PortableChartSvg.Render(chart, new(820, 390));
        Assert.IsNotNull(drawing);
        var xml = XDocument.Parse(drawing.Svg);
        Assert.AreEqual(2, Labels(xml).Length);
        ProtectsStaircase(xml, Labels(xml), Leaders(xml));
        Assert.AreEqual(drawing.Svg, PortableChartSvg.Render(chart, new(820, 390))!.Svg);
    }

    private static void ProtectsStaircase(XDocument drawing, XElement[] labels, XElement[] leaders)
    {
        var layer = leaders[0].Parent!;
        var marks = drawing.Descendants(Svg + "g").Single(node => node.Attribute("clip-path") is not null);
        Assert.IsTrue(XNode.DocumentOrderComparer.Compare(layer, marks) < 0);
        CollectionAssert.AreEqual(labels.Select(label => label.Attribute("data-id")!.Value).ToArray(),
            leaders.Select(leader => leader.Attribute("data-id")!.Value).ToArray());
        foreach (var leader in leaders)
        {
            var dx = Math.Abs(Number(leader, "x2") - Number(leader, "x1"));
            var dy = Math.Abs(Number(leader, "y2") - Number(leader, "y1"));
            Assert.IsTrue(Math.Min(dx, dy) >= Math.Max(5.99, .15 * Math.Max(dx, dy)));
            Assert.AreEqual("2 3", (string?)leader.Attribute("stroke-dasharray"));
        }
        foreach (var path in marks.Descendants(Svg + "path"))
        {
            var tokens = path.Attribute("d")!.Value.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            var vertices = tokens.Chunk(3).Select(c =>
                (X: double.Parse(c[1], CultureInfo.InvariantCulture), Y: double.Parse(c[2], CultureInfo.InvariantCulture))).ToArray();
            foreach (var rectangle in labels.Select(label => label.Element(Svg + "rect")!))
            {
                var left = Number(rectangle, "x");
                var top = Number(rectangle, "y");
                var right = left + Number(rectangle, "width");
                var bottom = top + Number(rectangle, "height");
                foreach (var (a, b) in vertices.Zip(vertices.Skip(1)))
                {
                    Assert.IsTrue(a.X == b.X || a.Y == b.Y, "Prepared ECDF and guides use orthogonal steps.");
                    Assert.IsFalse(a.X == b.X && a.X >= left && a.X <= right &&
                                   Math.Min(a.Y, b.Y) < bottom && Math.Max(a.Y, b.Y) > top);
                    Assert.IsFalse(a.Y == b.Y && a.Y >= top && a.Y <= bottom &&
                                   Math.Min(a.X, b.X) < right && Math.Max(a.X, b.X) > left);
                }
            }
        }
    }

    private static void HasDisjointBoxes(XElement[] labels)
    {
        var boxes = labels.Select(label => label.Element(Svg + "rect")!).Select(rectangle =>
            (X: Number(rectangle, "x"), Y: Number(rectangle, "y"),
                Width: Number(rectangle, "width"), Height: Number(rectangle, "height"))).ToArray();
        for (int i = 0; i < boxes.Length; i++)
        {
            var box = boxes[i];
            Assert.IsTrue(box.X >= 108 && box.Y >= 45 && box.X + box.Width <= 744 && box.Y + box.Height <= 335);
            foreach (var other in boxes[..i])
                Assert.IsTrue(box.X >= other.X + other.Width || other.X >= box.X + box.Width ||
                    box.Y >= other.Y + other.Height || other.Y >= box.Y + box.Height);
        }
    }
}
