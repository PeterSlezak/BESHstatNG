using System.Globalization;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class PcaReadableAxesTests
{
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";

    [TestMethod]
    public void ScoreTickLabelsKeepRoomAt420By224()
    {
        var chart = ScoreChart();
        var points = chart.Series.Single().Points;
        // The centered variables have zero covariance. Eigenvector signs are arbitrary.
        Assert.AreEqual(200d, points.Max(p => p.X!.Value) - points.Min(p => p.X!.Value), 1e-10);
        Assert.AreEqual(2d, points.Max(p => p.Y!.Value) - points.Min(p => p.Y!.Value), 1e-10);
        Assert.IsNull(chart.XAxis.Minimum);
        Assert.IsNull(chart.YAxis.Minimum);

        var rendered = PortableChartSvg.Render(chart, new(420, 224));
        Assert.IsNotNull(rendered);
        var svg = XDocument.Parse(rendered.Svg);
        var labels = svg.Descendants(Svg + "text").Where(node => (string?)node.Attribute("text-anchor") == "end")
            .OrderBy(node => Number(node, "y")).ToArray();
        Assert.IsTrue(labels.Length >= 2, "The Y axis needs numeric references.");
        var baselines = labels.Select(node => Number(node, "y")).ToArray();
        var minimumSeparation = baselines.Zip(baselines.Skip(1), (a, b) => b - a).Min();
        var clip = svg.Descendants(Svg + "clipPath").Single().Element(Svg + "rect")!;
        Console.WriteLine(FormattableString.Invariant(
            $"420 × 224 inner area {Number(clip, "width") - 8:R} × {Number(clip, "height") - 8:R}; Y tick count {labels.Length}; baseline separation {minimumSeparation:R}; strings {string.Join(", ", labels.Select(node => node.Value))}"));
        Assert.IsTrue(minimumSeparation >= labels.Max(node => Number(node, "font-size")),
            "Adjacent Y tick baselines must be at least one full font size apart.");
    }

    [DataTestMethod]
    [DataRow(false, 820, 437)]
    [DataRow(true, 420, 224)]
    [DataRow(true, 360, 640)]
    public void ScoreProjectionKeepsSourceMarksAndEqualUnitsWhenShortAxisExpands(bool reverse, int width, int height)
    {
        var chart = ScoreChart(reverse);
        var points = chart.Series.Single().Points;
        var preview = PortableChartSvg.Render(chart, new(width, height));
        Assert.IsNotNull(preview);
        var svg = XDocument.Parse(preview.Svg);
        Assert.AreEqual(preview.Svg, PortableChartSvg.Render(chart, new(width, height))!.Svg);
        var plot = InnerPlot(svg);
        var markers = svg.Descendants(Svg + "circle").ToArray();
        Assert.AreEqual(4, markers.Length);
        var x = markers.Select(marker => Number(marker, "cx")).ToArray();
        var y = markers.Select(marker => Number(marker, "cy")).ToArray();
        var expectedScale = reverse ? 290d / 200 : 636d / 200;
        // The serialized SVG rounds each endpoint to .001 design unit. The shorter
        // data span is 2 units, so its scale estimate can move by at most .001/2.
        Assert.AreEqual(expectedScale, (x.Max() - x.Min()) / (reverse ? 2 : 200), .0005);
        Assert.AreEqual(expectedScale, (y.Max() - y.Min()) / (reverse ? 200 : 2), .0005);
        Assert.AreEqual(636d, plot.Width, .001);
        Assert.AreEqual(290d, plot.Height, .001);
        for (int i = 0; i < points.Count; i++)
        {
            Assert.AreEqual(points[i].ObservationKey, (string?)markers[i].Attribute("data-source"));
            Assert.AreEqual(plot.X + plot.Width / 2 + points[i].X!.Value * expectedScale, x[i], .001);
            Assert.AreEqual(plot.Y + plot.Height / 2 - points[i].Y!.Value * expectedScale, y[i], .001);
        }
        var xTicks = NumericTicks(svg, "middle", CultureInfo.InvariantCulture);
        var yTicks = NumericTicks(svg, "end", CultureInfo.InvariantCulture);
        AssertReadableTicks(xTicks, horizontal: true);
        AssertReadableTicks(yTicks, horizontal: false);
        Assert.IsTrue(xTicks.Any(node => node.Value == "0"));
        Assert.IsTrue(yTicks.Any(node => node.Value == "0"));
        Console.WriteLine(FormattableString.Invariant(
            $"{width} × {height}, reversed {reverse}: inner {plot.Width} × {plot.Height}, display X ±{plot.Width / 2 / expectedScale:R} Y ±{plot.Height / 2 / expectedScale:R}"));
        Console.WriteLine($"X ticks [{string.Join(", ", xTicks.Select(node => node.Value))}]; Y ticks [{string.Join(", ", yTicks.Select(node => node.Value))}]");
    }

    [TestMethod]
    public void ScoreNativeRequestDistinguishesAutomaticAndExplicitBounds()
    {
        var original = ScoreChart();
        var planned = PortableWorksheetCharts.Compose(original, true);
        Assert.IsNotNull(planned);
        Assert.AreEqual(true, planned.AutomaticXRange);
        Assert.AreEqual(true, planned.AutomaticYRange);
        Assert.AreEqual(-100d, planned.XMinimum, 1e-10);
        Assert.AreEqual(100d, planned.XMaximum, 1e-10);
        Assert.AreEqual(-1d, planned.YMinimum, 1e-10);
        Assert.AreEqual(1d, planned.YMaximum, 1e-10);
        CollectionAssert.AreEqual(original.Series[0].Points.Select(point => point.Y!.Value).ToArray(), planned.Series[0].Y);
        Assert.AreEqual(18, planned.HelperPositions);

        var explicitY = new ChartAxis(ChartScale.Linear, "PC2", minimum: -40, maximum: 40, majorUnit: 20);
        var limited = WithAxes(original, original.XAxis, explicitY);
        var native = PortableWorksheetCharts.Compose(limited, true);
        Assert.IsNotNull(native);
        Assert.IsNull(native.AutomaticYRange);
        Assert.AreEqual(-40d, native.YMinimum);
        Assert.AreEqual(40d, native.YMaximum);
        Assert.AreEqual(20d, native.YMajor);
        Assert.AreEqual(planned.HelperPositions, native.HelperPositions);
        CollectionAssert.AreEqual(planned.Series[0].Y, native.Series[0].Y);
        var rendered = PortableChartSvg.Render(limited, new(420, 224));
        Assert.IsNotNull(rendered);
        CollectionAssert.AreEqual(new[] { "-40", "-20", "0", "20", "40" },
            NumericTicks(XDocument.Parse(rendered.Svg), "end", CultureInfo.InvariantCulture)
                .OrderByDescending(node => Number(node, "y")).Select(node => node.Value).ToArray());
    }

    [TestMethod]
    public void UnreadableFixedScoresLeaveExplicitLimitationAndRecoverableData()
    {
        var original = ScoreChart();
        var limited = WithAxes(original, new(ChartScale.Linear, "PC1", minimum: -100, maximum: 100),
            new(ChartScale.Linear, "PC2", minimum: -1, maximum: 1, majorUnit: 1));
        var rendered = PortableChartSvg.Render(limited, new(420, 224), CultureInfo.GetCultureInfo("sk"), default, out var notice);
        Assert.IsNull(rendered);
        Assert.AreEqual("PortableChartLabelCapacity", notice);
        CollectionAssert.AreEqual(original.Series[0].Points.ToArray(), limited.Series[0].Points.ToArray());
    }

    [DataTestMethod]
    [DataRow("en")]
    [DataRow("sk")]
    public void ScientificTicksKeepDistinctFullTextWithinTheDrawing(string language)
    {
        var culture = CultureInfo.GetCultureInfo(language);
        // Every horizontal coordinate rounds to the same G6 scientific string. The candidate must
        // either space distinguishable full-precision values or use a coarser, bounded tick step.
        var points = new ChartSeries("observations", "Observations", ChartSeriesRole.Observation,
            ChartConnection.Disconnected, ChartMarker.Point,
            [new(1.23e100, -1.5e90), new(1.23e100, 1.5e90), new(1.23000001e100, -1.5e90), new(1.23000001e100, 1.5e90)]);
        var source = new ChartDescription(PcaReport.ScorePlotId, PcaReport.ScorePlotId, PcaReport.ScorePlotId,
            "PCA scores", "PCA scores", "PCA", "Synthetic finite score axes",
            ChartKind.XY, ChartAvailability.Available, new(ChartScale.Linear, "PC1"), new(ChartScale.Linear, "PC2"), [points]);
        var result = PortableChartSvg.Render(source, new(820, 437), culture, default, out _);
        Assert.IsNotNull(result);
        var svg = XDocument.Parse(result.Svg);
        var ticks = NumericTicks(svg, "middle", culture);
        AssertReadableTicks(ticks, horizontal: true);
        AssertReadableTicks(NumericTicks(svg, "end", culture), horizontal: false);
        Assert.IsTrue(ticks.Any(tick => tick.Value.Contains(language == "sk" ? ',' : '.')));
        Assert.IsTrue(ticks.Any(tick => tick.Value.Contains("E+", StringComparison.Ordinal)));
        foreach (var tick in ticks)
        {
            // A rounded Arial estimate using .64 em for digits and a wider exponent symbol.
            var halfWidth = Width(tick) / 2;
            Assert.IsTrue(Number(tick, "x") - halfWidth >= 0);
            Assert.IsTrue(Number(tick, "x") + halfWidth <= 780);
        }
        Console.WriteLine($"{language} scientific ticks [{string.Join(", ", ticks.Select(node => node.Value))}]");
    }

    [TestMethod]
    public void SubnormalScoreExtentsRetainFiniteEqualUnitBounds()
    {
        var points = new ChartSeries("observations", "Observations", ChartSeriesRole.Observation,
            ChartConnection.Disconnected, ChartMarker.Point,
            [new(-1e-310, -1e-312), new(-1e-310, 1e-312), new(1e-310, -1e-312), new(1e-310, 1e-312)]);
        var source = new ChartDescription(PcaReport.ScorePlotId, PcaReport.ScorePlotId, PcaReport.ScorePlotId,
            "PCA scores", "PCA scores", "PCA", "Synthetic finite score axes",
            ChartKind.XY, ChartAvailability.Available, new(ChartScale.Linear, "PC1"), new(ChartScale.Linear, "PC2"), [points]);
        var result = PortableChartSvg.Render(source, new(420, 224));
        Assert.IsNotNull(result);
        var svg = XDocument.Parse(result.Svg);
        var observed = svg.Descendants(Svg + "circle").ToArray();
        Assert.AreEqual(4, observed.Length);
        var x = observed.Select(marker => Number(marker, "cx")).ToArray();
        var y = observed.Select(marker => Number(marker, "cy")).ToArray();
        // The fit preserves the 100:1 dimensional ratio. SVG endpoint rounding
        // permits .001 along either axis before scaling the X displacement by 1/100.
        Assert.AreEqual((x.Max() - x.Min()) / 100, y.Max() - y.Min(), .0011);
        AssertReadableTicks(NumericTicks(svg, "middle", CultureInfo.InvariantCulture), horizontal: true);
        AssertReadableTicks(NumericTicks(svg, "end", CultureInfo.InvariantCulture), horizontal: false);
    }

    [TestMethod]
    public void PermittedScoreImageUsesTheSameAxisLayoutAsPreview()
    {
        var document = ScoreDocument(reverse: false);
        var scorePlot = document.Artifacts.OfType<OutputPlotArtifact>().Single(artifact => artifact.Id == PcaReport.ScorePlotId);
        var preview = PortableWorksheetCharts.Preview(scorePlot, strings: null);
        Assert.IsNotNull(preview);
        var (target, wire, prefix) = MixedChartPublicationTests.Output(document);
        var plan = PortableWorksheetCharts.Prepare(prefix, target, wire, "dl1-score-layout",
            new OfficeChartProbe("workbook.ok", "OfficeOnline", false, true, true),
            10000, true, null, ChartPlacement.Below, default);
        var image = plan.Plots.Single(plot => plot.ArtifactId == PcaReport.ScorePlotId);
        Assert.AreEqual(PortableWorksheetCharts.ImageId, image.Renderer);
        Assert.AreEqual(preview.Svg, image.Svg);
        Assert.IsNull(image.Scatter);
    }

    private static ChartDescription WithAxes(ChartDescription chart, ChartAxis x, ChartAxis y) =>
        new(chart.Id, chart.ArtifactId, chart.ReferenceKey, chart.Title, chart.Caption, chart.Purpose, chart.Description,
            chart.Kind, chart.Availability, x, y, chart.Series);

    private static ChartLabelBounds InnerPlot(XDocument svg)
    {
        var clip = svg.Descendants(Svg + "clipPath").Single().Element(Svg + "rect")!;
        return new ChartLabelBounds(Number(clip, "x") + 4, Number(clip, "y") + 4,
            Number(clip, "width") - 8, Number(clip, "height") - 8);
    }

    private static XElement[] NumericTicks(XDocument svg, string anchor, CultureInfo culture) =>
        svg.Descendants(Svg + "text").Where(node => (string?)node.Attribute("text-anchor") == anchor &&
            double.TryParse(node.Value, NumberStyles.Float, culture, out _)).ToArray();

    private static void AssertReadableTicks(XElement[] ticks, bool horizontal)
    {
        Assert.IsTrue(ticks.Length >= 2);
        Assert.AreEqual(ticks.Length, ticks.Select(node => node.Value).Distinct(StringComparer.Ordinal).Count());
        var coordinate = horizontal ? "x" : "y";
        var ordered = ticks.OrderBy(tick => Number(tick, coordinate)).ToArray();
        for (int i = 0; i < ordered.Length; i++)
        {
            Assert.IsNull(ordered[i].Attribute("textLength"));
            if (i == 0) continue;
            var footprint = horizontal ? (Width(ordered[i - 1]) + Width(ordered[i])) / 2 : Number(ordered[i], "font-size");
            Assert.IsTrue(Number(ordered[i], coordinate) - Number(ordered[i - 1], coordinate) > footprint);
        }
    }

    private static double Width(XElement node) => node.Value.Sum(character => character switch
    {
        '.' or ',' => .36, '-' => .47, '+' => .67, 'E' => .76, _ => .64
    }) * Number(node, "font-size");

    private static ChartDescription ScoreChart(bool reverse = false)
    {
        var document = ScoreDocument(reverse);
        return ChartDocumentProjection.Capture("dl1-scores", document.Artifacts.OfType<OutputPlotArtifact>())
            .Charts.Single(chart => chart.ReferenceKey == PcaReport.ScorePlotId);
    }

    private static OutputDocument ScoreDocument(bool reverse)
    {
        var input = MixedChartPublicationTests.Worksheet(1, 1, [["X", "Y"], [-100, -1], [-100, 1], [100, -1], [100, 1]]);
        var document = PcaApplicationService.Run(input, new PcaAnalysisOptions
        {
            Correlation = false, Retention = MultivariatePcaRetention.Fixed, FixedCount = 2
        }).Output;
        return reverse ? PcaReport.ReprojectPlots(document, 2, 1) : document;
    }

    private static double Number(XElement node, string name) =>
        double.Parse(node.Attribute(name)!.Value, CultureInfo.InvariantCulture);
}
