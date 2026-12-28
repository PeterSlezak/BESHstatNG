using System.Globalization;
using System.Xml.Linq;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CorrespondenceChartRenderingTests
{
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";

    [DataTestMethod]
    [DataRow("ca-map", 420, 224, 6, 4)]
    [DataRow("ca-map", 820, 310, 4, 6)]
    [DataRow("mca-map", 820, 437, 4, 4)]
    [DataRow("mca-map", 360, 520, 6, 4)]
    public void RenderedMarkerDisplacementsAndDiagonalsUseOnePhysicalScale(string id, int width, int height, int xSpan, int ySpan)
    {
        const double pixelTolerance = .002; // Vector SVG marker coordinates are rounded to .001.
        var points = new ChartSeries("points", "Columns", ChartSeriesRole.Observation,
            ChartConnection.Disconnected, ChartMarker.Point,
            [new(0, 0, label: "Origin", observationKey: "p0"),
             new(1, 0, label: "Horizontal", observationKey: "p1"),
             new(0, 1, label: "Vertical", observationKey: "p2"),
             new(1, 1, label: "Diagonal", observationKey: "p3")]);
        var x = new ChartAxis(ChartScale.Linear, "Axis 1 (75%)", minimum: -xSpan / 2d, maximum: xSpan / 2d, majorUnit: 1);
        var y = new ChartAxis(ChartScale.Linear, "Axis 2 (25%)", minimum: -ySpan / 2d, maximum: ySpan / 2d, majorUnit: 1);
        var chart = new ChartDescription(id, id, id, "Map", "Map", "Map", "Correspondence profiles", ChartKind.XY,
            ChartAvailability.Available, x, y, [points]);
        var rendered = PortableChartSvg.Render(chart, new(width, height));
        Assert.IsNotNull(rendered);
        var xml = XDocument.Parse(rendered.Svg);
        var markers = xml.Descendants(Svg + "circle").ToArray();
        Assert.AreEqual(4, markers.Length);
        var transform = xml.Descendants(Svg + "g").Attributes("transform").Single(attr => attr.Value.StartsWith("scale(", StringComparison.Ordinal));
        var scale = double.Parse(transform.Value[6..^1], CultureInfo.InvariantCulture);
        var dx = (Number(markers[1], "cx") - Number(markers[0], "cx")) * scale;
        var dy = (Number(markers[0], "cy") - Number(markers[2], "cy")) * scale;
        Assert.IsTrue(dx > 10 && dy > 10);
        Assert.AreEqual(dx, dy, pixelTolerance);
        var diagonalX = (Number(markers[3], "cx") - Number(markers[0], "cx")) * scale;
        var diagonalY = (Number(markers[3], "cy") - Number(markers[0], "cy")) * scale;
        Assert.AreEqual(Math.Sqrt(2) * dx, Math.Sqrt(diagonalX * diagonalX + diagonalY * diagonalY), pixelTolerance);
        var clip = xml.Descendants(Svg + "clipPath").Single().Element(Svg + "rect")!;
        Assert.AreEqual(dx, (Number(clip, "width") - 8) * scale / xSpan, pixelTolerance);
        Assert.AreEqual(dy, (Number(clip, "height") - 8) * scale / ySpan, pixelTolerance);
        Assert.IsTrue(Math.Abs((636.0 / xSpan - 290.0 / ySpan) * scale) > pixelTolerance);
        CollectionAssert.AreEqual(new[] { "Origin", "Horizontal", "Vertical", "Diagonal" },
            markers.Select(marker => marker.Element(Svg + "title")!.Value).ToArray());
    }

    [DataTestMethod]
    [DataRow("ca-row-contribution-1", "en", 5)]
    [DataRow("ca-column-contribution-2", "sk", 24)]
    [DataRow("mca-category-contribution-1", "sk", 24)]
    [DataRow("mca-category-contribution-2", "en", 5)]
    public void ContributionKeepsOnlyCategoryAxisTextAndPreservesNativeValues(string id, string language, int count)
    {
        const string names = "Žilina — veľmi dlhá kategória";
        var categories = Enumerable.Range(1, count).Select(i => new ChartLabel($"key{i}", names)).ToArray();
        var values = Enumerable.Range(0, count).Select(i => i == 0 ? 1d : i == 1 ? 0d : 1e-8).ToArray();
        // A retained description from the predecessor may still contain redundant point labels.
        var points = categories.Select((category, i) =>
            new ChartPoint(null, values[i], categoryKey: category.Key, label: names, observationKey: category.Key));
        var bars = new ChartSeries("contribution", "Contribution", ChartSeriesRole.Unspecified,
            ChartConnection.CategoryColumns, ChartMarker.NoMarker, points);
        var chart = new ChartDescription(id, id, id, "Contributions", "Contributions", "Contributions", "Category shares",
            ChartKind.Categorical, ChartAvailability.Available, new(ChartScale.Categories, categories: categories),
            new(ChartScale.Linear, minimum: 0), [bars]);
        var rendered = PortableChartSvg.Render(chart, new(420, 224), CultureInfo.GetCultureInfo(language), default, out _);
        Assert.IsNotNull(rendered);
        var xml = XDocument.Parse(rendered.Svg);
        Assert.AreEqual(count, xml.Descendants(Svg + "text").Count(label => label.Value == names));
        Assert.IsFalse(xml.Descendants(Svg + "g").Attributes("data-role")
            .Any(role => role.Value is "point-label" or "point-leaders"));
        var native = PortableWorksheetCharts.ComposeColumns(chart);
        Assert.IsNotNull(native);
        CollectionAssert.AreEqual(values, native.Series.Single().Y.ToArray());
        CollectionAssert.AreEqual(categories.Select(category => category.Key).ToArray(), native.Columns!.PointKeys!.ToArray());
        CollectionAssert.AreEqual(categories.Select(category => category.Text).ToArray(), native.Columns.Labels.ToArray());
    }

    private static double Number(XElement element, string property) =>
        double.Parse(element.Attribute(property)!.Value, CultureInfo.InvariantCulture);
}
