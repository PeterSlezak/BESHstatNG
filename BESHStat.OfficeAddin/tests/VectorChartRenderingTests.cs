using System.Xml.Linq;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class VectorChartRenderingTests
{
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";

    [TestMethod]
    public void OpenRunsUseReversedLogXAndKeepOnlyPreparedMarkers()
    {
        var series = new ChartSeries("open", "", ChartSeriesRole.Observation, ChartConnection.RightContinuousStep,
            ChartMarker.Point, [new(1, 0), new(10, 0), new(10, 3), new(20, null), new(100, 4), new(1000, 4)]);
        var chart = Chart([series], new(ChartScale.Logarithmic, minimum: 1, maximum: 1000, order: ChartAxisOrder.Reverse),
            new(ChartScale.Linear, minimum: 0, maximum: 5));
        var svg = Render(chart);
        CollectionAssert.AreEqual(new[] { "M 744 335 L 532 335 L 532 161", "M 320 103 L 108 103" },
            Paths(svg).Select(item => (string)item.Attribute("d")!).ToArray());
        Assert.AreEqual(5, svg.Descendants(Svg + "circle").Count());
        Capture("open-gap", svg);
    }

    [TestMethod]
    public void ConcaveRingsKeepWindingAndProjectOutsideTheClip()
    {
        ChartPoint[] ring = [new(0, 0), new(4, 0), new(4, 1), new(1, 1), new(1, 3), new(0, 3), new(0, 0)];
        var forward = new ChartSeries("A", "", ChartSeriesRole.Observation, ChartConnection.FilledPolygon, ChartMarker.NoMarker,
            ring, groupKey: "group-a", color: 0x123456);
        var reverse = new ChartSeries("B", "", ChartSeriesRole.Observation, ChartConnection.FilledPolygon, ChartMarker.NoMarker,
            ring.Reverse().Select(p => new ChartPoint(p.X + 5, p.Y)), groupKey: "group-b", color: 0xA33536);
        var chart = Chart([forward, reverse], new(ChartScale.Linear, minimum: 0, maximum: 2), new(ChartScale.Linear, minimum: 0, maximum: 2));
        var svg = Render(chart);
        var paths = Paths(svg);
        Assert.AreEqual(2, paths.Length);
        Assert.AreEqual("M 108 335 L 1380 335 L 1380 190 L 426 190 L 426 -100 L 108 -100 L 108 335 Z", (string?)paths[0].Attribute("d"));
        Assert.AreEqual("M 1698 335 L 1698 -100 L 2016 -100 L 2016 190 L 2970 190 L 2970 335 L 1698 335 Z", (string?)paths[1].Attribute("d"));
        Assert.IsTrue(paths.All(path => (string?)path.Attribute("fill-rule") == "nonzero"));
        Assert.IsTrue(paths.All(path => path.Ancestors().Any(g => g.Attribute("clip-path") is not null)));
        Capture("concave-rings", svg);
    }

    [TestMethod]
    public void LegendWrapKeepsLiteralDuplicatesAndStableSeriesBindings()
    {
        const string text = "  =Žofia & <vzorka> — dlhý názov meranej skupiny  ";
        var series = new[] {
            new ChartSeries("line-a", "A", ChartSeriesRole.Observation, ChartConnection.Straight, ChartMarker.NoMarker, [new(0, 0), new(1, 1)]),
            new ChartSeries("line-b", "B", ChartSeriesRole.Observation, ChartConnection.Straight, ChartMarker.NoMarker, [new(0, 1), new(1, 0)])
        };
        var chart = Chart(series, new(ChartScale.Linear), new(ChartScale.Linear), [new("line-a", text), new("line-b", text)]);
        var svg = Render(chart);
        var labels = svg.Descendants(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "legend-label").ToArray();
        CollectionAssert.AreEqual(new[] { "legend:line-a", "legend:line-b" }, labels.Select(node => (string?)node.Attribute("data-id")).ToArray());
        foreach (var label in labels)
        {
            var element = label.Element(Svg + "text")!;
            Assert.AreEqual(text, element.Value);
            Assert.IsTrue(element.Elements(Svg + "tspan").Count() > 1);
            Assert.IsNull(element.Attribute("textLength"));
        }
        Assert.IsFalse(svg.Descendants().Any(node => node.Name.LocalName == "vzorka"));
        var image = PortableChartSvg.Render(chart, null, System.Globalization.CultureInfo.GetCultureInfo("sk"), default, out _)!;
        Assert.IsTrue(XDocument.Parse(image.Svg).Descendants(Svg + "text").Any(node => node.Value == "0,2"));
        Assert.IsNotNull(PortableWorksheetCharts.Compose(Chart(series, new(ChartScale.Linear), new(ChartScale.Linear)), true));
    }

    [DataTestMethod]
    [DataRow("synthetic", 5000)]
    [DataRow("violin-plot", 10000)]
    public void DrawingPointBudgetsStayIndependent(string reference, int limit)
    {
        ChartDescription Make(int count) => Chart([new ChartSeries("line", "", ChartSeriesRole.Observation,
            ChartConnection.Straight, ChartMarker.NoMarker, Enumerable.Range(0, count).Select(i => new ChartPoint(i, i % 2)))],
            new(ChartScale.Linear), new(ChartScale.Linear), reference: reference);
        var start = System.Diagnostics.Stopwatch.StartNew();
        var allocation = GC.GetAllocatedBytesForCurrentThread();
        var drawing = PortableChartSvg.Render(Make(limit));
        Assert.IsNotNull(drawing);
        Assert.IsNull(PortableChartSvg.Render(Make(limit + 1)));
        Console.WriteLine($"{reference}: {start.ElapsedMilliseconds} ms, {GC.GetAllocatedBytesForCurrentThread() - allocation} bytes allocated, {drawing.Svg.Length} SVG characters");
    }

    private static ChartDescription Chart(ChartSeries[] series, ChartAxis x, ChartAxis y, ChartLabel[]? legend = null,
        string reference = "synthetic") =>
        new("vector", "vector-artifact", reference, "Vector", "X", "Y", "Vector rendering fixture",
            ChartKind.XY, ChartAvailability.Available, x, y, series, showLegend: legend is not null, legend: legend);

    private static XDocument Render(ChartDescription chart)
    {
        var drawing = PortableChartSvg.Render(chart);
        Assert.IsNotNull(drawing);
        return XDocument.Parse(drawing.Svg, LoadOptions.PreserveWhitespace);
    }

    private static XElement[] Paths(XDocument chart) => chart.Descendants(Svg + "path").ToArray();

    private static void Capture(string name, XDocument svg)
    {
        if (Environment.GetEnvironmentVariable("BESH_VECTOR_FIXTURES") is { Length: > 0 } directory)
            File.WriteAllText(Path.Combine(directory, name + ".svg"), svg.ToString(SaveOptions.DisableFormatting));
    }
}
