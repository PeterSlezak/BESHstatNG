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
    public TestContext TestContext { get; set; } = null!;

    [DataTestMethod]
    [DataRow("ca-map", 420, 224, 6, 4)]
    [DataRow("ca-map", 820, 310, 4, 6)]
    [DataRow("mca-map", 820, 437, 4, 4)]
    [DataRow("mca-map", 360, 640, 6, 4)]
    [DataRow("ca-map", 640, 640, 6, 4)]
    [DataRow("pca-scores", 420, 224, 6, 4)]
    [DataRow("pca-loadings", 820, 437, 4, 4)]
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
        var xml = XDocument.Parse(rendered.Svg, LoadOptions.PreserveWhitespace);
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
        var nominalScale = Math.Min(width / 780d, height / 416d);
        var expected = Math.Min(636d / xSpan, 290d / ySpan) * nominalScale;
        Assert.AreEqual(expected, dx, pixelTolerance);
        TestContext.WriteLine(FormattableString.Invariant(
            $"{id} {width}x{height}, span {xSpan}x{ySpan}, expected {expected:G9} and observed {dx:G9}/{dy:G9} pixels per unit"));
        CollectionAssert.AreEqual(new[] { "Origin", "Horizontal", "Vertical", "Diagonal" },
            markers.Select(marker => marker.Element(Svg + "title")!.Value).ToArray());
    }

    [DataTestMethod]
    [DataRow(39)]
    [DataRow(40)]
    [DataRow(41)]
    public void CrowdedMapKeepsEveryPointAndPlacesStableNonOverlappingCallouts(int count)
    {
        var points = Enumerable.Range(0, count).Select(i =>
        {
            double x = i switch { 0 or 2 => -3, 1 or 3 => 3, 6 => .02, _ => 0 };
            double y = i switch { 0 or 1 => 2, 2 or 3 => -2, 6 => -.02, _ => 0 };
            string label = i switch
            {
                0 => "Žilina", 1 => "001", 2 => "Ľavý roh", 3 => "Pravý roh", 7 => " ",
                8 => new string('W', 300), _ => "dup"
            };
            return new ChartPoint(x, y, label: label, observationKey: $"category:{i}");
        }).ToArray();
        var observations = new ChartSeries("observations", "Kategórie", ChartSeriesRole.Observation,
            ChartConnection.Disconnected, ChartMarker.Point, points);
        var chart = new ChartDescription("mca-map", "mca-map", "mca-map", "Map", "Map", "Map", "Correspondence profiles",
            ChartKind.XY, ChartAvailability.Available, new(ChartScale.Linear, minimum: -3, maximum: 3),
            new(ChartScale.Linear, minimum: -2, maximum: 2), [observations], showLegend: true, legend: [new(observations.Id, observations.Name)]);
        var appearance = new CdfWorksheetAppearance(420, 224);
        var culture = CultureInfo.GetCultureInfo("sk");
        var rendered = PortableChartSvg.Render(chart, appearance, culture, default, out var notice);
        Assert.IsNotNull(rendered);
        Assert.AreEqual(PortableChartSvg.MultivariateLabelNotice, notice);
        Assert.AreEqual(rendered.Svg, PortableChartSvg.Render(chart, appearance, culture, default, out _)!.Svg);
        var xml = XDocument.Parse(rendered.Svg, LoadOptions.PreserveWhitespace);
        var markers = xml.Descendants(Svg + "circle").Where(marker => marker.Attribute("data-source") is not null).ToArray();
        var labels = xml.Descendants(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "multivariate-point-label").ToArray();
        Assert.AreEqual(count, markers.Length);
        Assert.IsTrue(labels.Length > 0 && labels.Length < count);
        TestContext.WriteLine($"420x224, {count} analytical marks, {labels.Length} callouts, {notice}");
        Assert.IsTrue(xml.Descendants(Svg + "text").Any(node => node.Value == observations.Name));
        for (int i = 0; i < count; i++)
        {
            // The 636 × 290 inner region is height-limited: 290/4 = 72.5 units
            // in the unscaled drawing. Marker serialization contributes at most .0005.
            Assert.AreEqual(426 + 72.5 * points[i].X!.Value, Number(markers[i], "cx"), .0005);
            Assert.AreEqual(190 - 72.5 * points[i].Y!.Value, Number(markers[i], "cy"), .0005);
            Assert.AreEqual(points[i].ObservationKey, (string?)markers[i].Attribute("data-source"));
            Assert.AreEqual(points[i].Label, markers[i].Element(Svg + "title")!.Value);
        }

        var boxes = labels.Select(label => label.Element(Svg + "rect")!).ToArray();
        for (int i = 0; i < labels.Length; i++)
        {
            var box = boxes[i];
            var x = Number(box, "x");
            var y = Number(box, "y");
            var right = x + Number(box, "width");
            var bottom = y + Number(box, "height");
            Assert.IsTrue(x >= 208.5 && right <= 643.5 && y >= 45 && bottom <= 335);
            TestContext.WriteLine(FormattableString.Invariant($"label {(string?)labels[i].Attribute("data-id")}: bounds {x:G9},{y:G9},{right:G9},{bottom:G9}"));
            var marker = markers.Single(node => (string?)node.Attribute("data-id") == (string?)labels[i].Attribute("data-id"));
            var leader = labels[i].Element(Svg + "line")!;
            Assert.AreEqual(Number(marker, "cx"), Number(leader, "x1"));
            Assert.AreEqual(Number(marker, "cy"), Number(leader, "y1"));
            var finishX = Number(leader, "x2");
            var finishY = Number(leader, "y2");
            Assert.IsTrue(finishX >= x - .002 && finishX <= right + .002 &&
                finishY >= y - .002 && finishY <= bottom + .002);
            Assert.IsFalse(markers.Any(node => Number(node, "cx") > x - 3 && Number(node, "cx") < right + 3 &&
                Number(node, "cy") > y - 3 && Number(node, "cy") < bottom + 3));
            for (int j = 0; j < i; j++)
                Assert.IsFalse(x < Number(boxes[j], "x") + Number(boxes[j], "width") &&
                    Number(boxes[j], "x") < right && y < Number(boxes[j], "y") + Number(boxes[j], "height") &&
                    Number(boxes[j], "y") < bottom);
        }
    }

    [DataTestMethod]
    [DataRow("ca-map")]
    [DataRow("pca-loadings")]
    [DataRow("hierarchical-dendrogram-top")]
    public void LongNativePointLabelsKeepTheOriginalCoordinatesAndBackingShape(string id)
    {
        var longName = string.Concat(Enumerable.Repeat("Z\u030Clť", 110));
        var points = new[] { new ChartPoint(0, 0, label: longName, observationKey: "original:4"),
            new ChartPoint(1, 0, label: "001", observationKey: "original:8"),
            new ChartPoint(1, 1, label: "a\tb", observationKey: "original:12") };
        var observations = new ChartSeries(id.StartsWith("hierarchical", StringComparison.Ordinal) ? "leaves" : "points",
            "Observations", ChartSeriesRole.Observation, ChartConnection.Disconnected, ChartMarker.Point, points);
        var chart = new ChartDescription(id, id, id, "Map", "Map", "Map", "Point identities",
            ChartKind.XY, ChartAvailability.Available, new(ChartScale.Linear, minimum: 0, maximum: 2),
            new(ChartScale.Linear, minimum: 0, maximum: 2), [observations]);

        var native = PortableWorksheetCharts.Compose(chart, true);
        Assert.IsNotNull(native);
        Assert.AreEqual(id == "pca-loadings" ? 15 : 20, native.HelperPositions);
        var series = native.Series.Single();
        CollectionAssert.AreEqual(new[] { 0d, 1, 1 }, series.X);
        CollectionAssert.AreEqual(new[] { 0d, 0, 1 }, series.Y);
        Assert.IsTrue(series.Provenance![0].Length <= 256);
        StringAssert.EndsWith(series.Provenance[0], " … [original:4]");
        StringAssert.StartsWith(longName, series.Provenance[0].Split(" …", StringSplitOptions.None)[0]);
        Assert.AreEqual("001", series.Provenance[1]);
        Assert.AreEqual("a b", series.Provenance[2]);
        Assert.AreEqual(longName, chart.Series.Single().Points[0].Label);
        if (id != "pca-loadings") CollectionAssert.AreEqual(points.Select(point => point.ObservationKey).ToArray(), series.PointKeys);
    }

    [TestMethod]
    public void OptionalLayoutCancelsWhileCollectingMarksAndCanRetry()
    {
        using var cancellation = new CancellationTokenSource();
        var area = new ChartLabelBounds(0, 0, 100, 100);
        var anchor = new ChartVectorPoint(40, 40);
        var request = new ChartLabelRequest("selected-row:4", anchor, 22, 12, area, ChartLabelPosition.Callout);
        var mark = new ChartLabelStroke(anchor, anchor, 3);
        Assert.ThrowsException<OperationCanceledException>(() =>
            ChartLabelPlacement.PlaceOptionalPoints([request], new CancellingMarks(mark, cancellation), area, cancellation.Token));
        var retried = ChartLabelPlacement.PlaceOptionalPoints([request], [mark], area);
        Assert.AreEqual(request.Id, retried.Single().Id);
        Assert.AreEqual(anchor, retried.Single().Leader!.Value.Start);
    }

    private sealed class CancellingMarks(ChartLabelStroke mark, CancellationTokenSource cancellation) : IReadOnlyList<ChartLabelStroke>
    {
        public int Count => 2;
        public ChartLabelStroke this[int index] => index is 0 or 1 ? mark : throw new ArgumentOutOfRangeException(nameof(index));

        public IEnumerator<ChartLabelStroke> GetEnumerator()
        {
            yield return mark;
            cancellation.Cancel();
            yield return mark;
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }

    [DataTestMethod]
    [DataRow("ca-row-contribution-1", "en", 5, false)]
    [DataRow("ca-column-contribution-2", "sk", 24, false)]
    [DataRow("mca-category-contribution-1", "sk", 24, false)]
    [DataRow("mca-category-contribution-2", "en", 5, false)]
    [DataRow("mca-category-contribution-2", "sk", 5, true)]
    public void ContributionKeepsOnlyCategoryAxisTextAndPreservesNativeValues(string id, string language, int count, bool overlong)
    {
        var names = overlong ? new string('Ž', 300) : "Žilina — veľmi dlhá kategória";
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
        var rendered = PortableChartSvg.Render(chart, new(420, 224), CultureInfo.GetCultureInfo(language), default, out var notice);
        Assert.IsNotNull(rendered);
        Assert.AreEqual(PortableChartSvg.MultivariateLabelNotice, notice);
        var xml = XDocument.Parse(rendered.Svg);
        var categoryLabels = xml.Descendants(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "correspondence-category-label").ToArray();
        Assert.AreEqual(count, categoryLabels.Length);
        CollectionAssert.AreEqual(categories.Select(category => category.Key).ToArray(),
            categoryLabels.Select(group => (string?)group.Attribute("data-source")).ToArray());
        Assert.IsTrue(categoryLabels.All(group => group.Element(Svg + "title")!.Value == names));
        var visible = categoryLabels.Select(group => group.Element(Svg + "text")).OfType<XElement>().ToArray();
        // The 636-unit inner width gives 26.5 units per category. A 48-unit
        // minimum label slot therefore displays every second category.
        Assert.AreEqual(count == 24 ? 12 : count, visible.Length);
        Assert.IsTrue(visible.All(label => label.Value.EndsWith("…", StringComparison.Ordinal)));
        Assert.IsFalse(xml.Descendants(Svg + "g").Attributes("data-role")
            .Any(role => role.Value is "point-label" or "point-leaders"));
        var native = PortableWorksheetCharts.ComposeColumns(chart);
        Assert.IsNotNull(native);
        CollectionAssert.AreEqual(values, native.Series.Single().Y.ToArray());
        CollectionAssert.AreEqual(categories.Select(category => category.Key).ToArray(), native.Columns!.PointKeys!.ToArray());
        if (overlong)
        {
            Assert.AreEqual(count, native.Columns.Labels.Distinct(StringComparer.Ordinal).Count());
            for (int i = 0; i < count; i++)
            {
                Assert.IsTrue(native.Columns.Labels[i].Length <= 256);
                StringAssert.EndsWith(native.Columns.Labels[i], $" … [{categories[i].Key}]");
            }
        }
        else CollectionAssert.AreEqual(categories.Select(category => category.Text).ToArray(), native.Columns.Labels.ToArray());
    }

    private static double Number(XElement element, string property) =>
        double.Parse(element.Attribute(property)!.Value, CultureInfo.InvariantCulture);
}
