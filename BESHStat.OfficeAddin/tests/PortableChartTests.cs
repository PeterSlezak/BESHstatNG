using System.Globalization;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class PortableChartTests
{
    internal sealed class ChartHost(OfficeChartProbe probe) : AnalysisPilotTests.Host, IOfficeChartHost
    {
        public OfficeChartProbe Probe { get; set; } = probe;
        public int Probes { get; private set; }

        public Task<OfficeChartProbe?> ProbeChartsAsync(string sourceToken, SpreadsheetOutputDestination destination,
            string worksheetId, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            Probes++;
            return Task.FromResult<OfficeChartProbe?>(Probe);
        }
    }

    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private static ChartDocument Read(string name) => PortableOutputCodec.ReadChartDocument(
        File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "ChartDocuments", name + ".jsonl")));

    [TestMethod]
    public void PreparedAgreementKeepsXYRolesAndRowProvenance()
    {
        var chart = Read("prepared-results").Charts[0];
        var scatter = PortableWorksheetCharts.Compose(chart, true)!;
        Assert.IsNotNull(scatter);
        CollectionAssert.AreEqual(new[] { ChartSeriesRole.Observation, ChartSeriesRole.Fit, ChartSeriesRole.Reference },
            scatter.Series.Select(item => item.Role!.Value).ToArray());
        CollectionAssert.AreEqual(new[] { 1d, 8d }, scatter.Series[1].X);
        CollectionAssert.AreEqual(new[] { 5d, 19d }, scatter.Series[1].Y);
        CollectionAssert.AreEqual(new[] { 1d, 8d }, scatter.Series[2].Y);
        CollectionAssert.AreEqual(Enumerable.Range(18, 8).ToArray(),
            chart.Series[0].Points.Select(point => point.SourceRow!.Value).ToArray());
        var xml = Snapshot("passing-bablok", chart);
        var observations = xml.Descendants(Svg + "g").Single(group => (string?)group.Attribute("data-role") == "Observation");
        Assert.AreEqual(8, observations.Elements(Svg + "circle").Count());
        var marker = observations.Elements(Svg + "circle").First();
        StringAssert.Contains(marker.Element(Svg + "title")!.Value, "Row 18");
        Assert.IsFalse(xml.Descendants(Svg + "text").Any(label => label.Value.StartsWith("Row ", StringComparison.Ordinal)));
        Assert.AreEqual(2, xml.Descendants(Svg + "path").Count());
    }

    [TestMethod]
    public void TypedAgreementRetainsIrregularSpacingAndCoincidentObservationRows()
    {
        double[] x = [1, 2, 4, 4, 6, 8, 11, 13];
        var source = MixedChartPublicationTests.Worksheet(17, 8,
            new object[][] { ["Reference", "Test"] }.Concat(x.Select(value => new object[] { value, 2 * value + 3 })).ToArray());
        var prepared = AgreementPairPreparation.PreparePassingBablok(SpreadsheetSelectionTransport.Capture(source).Data,
            new AgreementPairRoles(0, 1), SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Warn);
        Assert.IsTrue(prepared.Success);
        var fit = (PassingBablokAnalysisResult)SharedAnalysisApplicationService.Run(AnalysisIds.PassingBablok, prepared.Data).Detail;
        var chart = ChartDocumentProjection.Capture("irregular-pairs", [fit.PlotArtifact]).Charts.Single();
        var scatter = PortableWorksheetCharts.Compose(chart, true)!;
        CollectionAssert.AreEqual(x, scatter.Series[0].X);
        CollectionAssert.AreEqual(new[] { 5d, 7d, 11d, 11d, 15d, 19d, 25d, 29d }, scatter.Series[0].Y);
        CollectionAssert.AreEqual(new[] { 1d, 13d }, scatter.Series[1].X);
        CollectionAssert.AreEqual(new[] { 5d, 29d }, scatter.Series[1].Y);
        CollectionAssert.AreEqual(new[] { 1d, 13d }, scatter.Series[2].X);
        CollectionAssert.AreEqual(new[] { 1d, 13d }, scatter.Series[2].Y);
        Assert.IsTrue(scatter.Series[2].Dashed);
        Assert.IsTrue(scatter.Series[0].Markers && !scatter.Series[0].Connect);
        CollectionAssert.AreEqual(Enumerable.Range(18, 8).ToArray(),
            chart.Series[0].Points.Select(point => point.SourceRow!.Value).ToArray());
        Assert.AreEqual(70, scatter.HelperPositions);
    }

    [TestMethod]
    public void PreparedSurvivalKeepsAllSourceVerticesAndSplitsConfidenceGaps()
    {
        var chart = Read("prepared-results").Charts[1];
        Assert.AreEqual(143, chart.Series.Sum(series => series.Points.Count));
        var scatter = PortableWorksheetCharts.Compose(chart, true)!;
        Assert.IsNotNull(scatter);
        Assert.IsNull(PortableWorksheetCharts.Compose(chart, false));
        Assert.AreEqual(false, scatter.DisplayTitle);
        Assert.AreEqual(true, scatter.ShowLegend);
        CollectionAssert.AreEqual(new[] { "\u017d", "A" },
            scatter.Series.Where(item => item.Legend == true).Select(item => item.Name).ToArray());
        Assert.AreEqual(111, scatter.Series.Sum(series => series.X.Length));
        var censors = scatter.Series.Where(item => item.Plus).ToArray();
        CollectionAssert.AreEqual(new[] { 0d, 4d, 5d }, censors[0].X);
        CollectionAssert.AreEqual(new[] { 0d, 5d }, censors[1].X);
        Assert.IsTrue(censors[0].Y.All(y => Math.Abs(y - 2d / 3d) < 1e-14));
        CollectionAssert.AreEqual(new[] { 1d, .5d }, censors[1].Y);
        Assert.IsTrue(chart.Series.Any(series => series.Points.Any(point => !point.Y.HasValue)));
        var first = scatter.Series.First();
        CollectionAssert.AreEqual(new[] { 0d, 0d }, first.X.Take(2).ToArray());
        Assert.AreEqual(1d, first.Y[0]);
        Assert.AreEqual(1d, first.Y[1]);
        Assert.AreEqual(5d / 6d, first.Y[2], 1e-14);
        Assert.AreEqual(2d / 3d, first.Y[4], 1e-14);

        foreach (var source in chart.Series)
        {
            List<List<(double X, double Y)>> runs = [[]];
            foreach (var p in source.Points)
                if (p.Y.HasValue) runs[^1].Add((p.X!.Value, p.Y.Value));
                else runs.Add([]);
            var composed = scatter.Series.Where(item => item.SeriesId == source.Id).ToArray();
            if (source.Role == ChartSeriesRole.Censor)
            {
                var marks = runs.SelectMany(run => run).ToArray();
                if (marks.Length > 0) CollectionAssert.AreEqual(marks, composed.Single().X.Zip(composed.Single().Y).ToArray());
                continue;
            }
            var drawable = runs.Where(run => run.Count > 1).ToArray();
            Assert.AreEqual(drawable.Length, composed.Length, source.Id);
            for (int i = 0; i < drawable.Length; i++)
            {
                var actual = composed[i].X.Zip(composed[i].Y).ToArray();
                var expected = drawable[i];
                // Prepared geometry contains repeated-X steps already.
                CollectionAssert.AreEqual(expected.ToArray(), actual, source.Id);
            }
        }

        var xml = Snapshot("kaplan-meier", chart);
        Assert.IsFalse(xml.Descendants(Svg + "text").Any(e => e.Value == chart.Title));
        Assert.AreEqual(2, xml.Descendants(Svg + "text").Count(e => e.Value is "\u017d" or "A"));
        var firstPath = xml.Descendants(Svg + "path").First().Attribute("d")!.Value;
        // The probability axis spans 0..1. At time zero two failures occur among six subjects.
        var vertex = 335 - (335 - 45) * (2d / 3d) / chart.YAxis.Maximum!.Value;
        var origin = F(335 - 290 / chart.YAxis.Maximum.Value);
        var firstEvent = F(335 - 290 * (5d / 6d) / chart.YAxis.Maximum.Value);
        StringAssert.StartsWith(firstPath,
            $"M 108 {origin} L 108 {origin} L 108 {firstEvent} L 108 {firstEvent} L 108 {F(vertex)}");
    }

    [TestMethod]
    public void CategoricalLogIntervalsUseKeysAndKeepTextInert()
    {
        var chart = Read("contract-examples").Charts[0];
        Assert.IsNull(PortableWorksheetCharts.Compose(chart, true));
        var xml = Snapshot("categorical-log-intervals", chart);
        var root = xml.Root!;
        Assert.AreEqual("img", (string?)root.Attribute("role"));
        Assert.AreEqual(chart.Description, root.Element(Svg + "desc")!.Value);
        Assert.IsFalse(xml.Descendants().Any(e => e.Name.LocalName is "script" or "foreignObject"));
        var labels = xml.Descendants(Svg + "text").Where(e => e.Value is "\u017d" or "A").ToArray();
        CollectionAssert.AreEqual(new[] { "\u017d", "A", "A" }, labels.Select(e => e.Value).ToArray());
        CollectionAssert.AreEqual(new[] { "214", "426", "638" }, labels.Select(e => e.Attribute("x")!.Value).ToArray());
        var markers = xml.Descendants(Svg + "g").Single(e => (string?)e.Attribute("data-role") == "Observation");
        var first = markers.Elements(Svg + "circle").First();
        Assert.AreEqual("214", (string?)first.Attribute("cx"));
        Assert.AreEqual("238.333", (string?)first.Attribute("cy"));
        var interval = markers.Elements(Svg + "line").First();
        Assert.AreEqual("286.667", (string?)interval.Attribute("y1"));
        Assert.AreEqual("210.06", (string?)interval.Attribute("y2"));
        var reference = xml.Descendants(Svg + "path").Single();
        Assert.AreEqual("M 214 190 L 426 190 L 638 190", (string?)reference.Attribute("d"));
        var ratioOne = xml.Descendants(Svg + "text").Single(label => label.Value == "1");
        Assert.AreEqual("194", (string?)ratioOne.Attribute("y"));
    }

    [TestMethod]
    public void ImplicitStepsSplitAtGapsAndGenericPointLabelsRequireFallback()
    {
        var curve = new ChartSeries("curve", "Curve", ChartSeriesRole.Survival,
            ChartConnection.RightContinuousStep, ChartMarker.NoMarker,
            [new(0, 1), new(1, .9), new(2, null), new(3, .7), new(5, .4)]);
        var chart = new ChartDescription("curve", "plot", "synthetic", "Curve", "", "Survival", "Prepared curve",
            ChartKind.XY, ChartAvailability.Available, new(ChartScale.Linear, minimum: 0, maximum: 5),
            new(ChartScale.Linear, minimum: 0, maximum: 1), [curve]);
        var scatter = PortableWorksheetCharts.Compose(chart, true)!;
        Assert.AreEqual(2, scatter.Series.Count);
        CollectionAssert.AreEqual(new[] { 0d, 1d, 1d }, scatter.Series[0].X);
        CollectionAssert.AreEqual(new[] { 1d, 1d, .9d }, scatter.Series[0].Y);
        CollectionAssert.AreEqual(new[] { 3d, 5d, 5d }, scatter.Series[1].X);
        var xml = XDocument.Parse(PortableChartSvg.Render(chart)!.Svg);
        CollectionAssert.AreEqual(new[] { "M 108 45 L 235.2 45 L 235.2 74", "M 489.6 132 L 744 132 L 744 219" },
            xml.Descendants(Svg + "path").Select(e => e.Attribute("d")!.Value).ToArray());
        var pca = Read("contract-examples").Charts[1];
        Assert.IsNull(PortableWorksheetCharts.Compose(pca, true));
        var label = pca.Series[0].Points[0].Label;
        var pcaSvg = XDocument.Parse(PortableChartSvg.Render(pca)!.Svg);
        Assert.IsTrue(pcaSvg.Descendants(Svg + "text").Any(text => text.Value == label));
    }

    internal static void Capture(string name, ChartDocument document)
    {
        if (Environment.GetEnvironmentVariable("BESH_PORTABLE_CHART_SNAPSHOTS") is { Length: > 0 } directory)
            File.WriteAllLines(Path.Combine(directory, name + ".jsonl"), PortableOutputCodec.WriteChartDocument(document));
    }

    private static string F(double value) => value.ToString("0.###", CultureInfo.InvariantCulture);

    private static XDocument Snapshot(string name, ChartDescription chart)
    {
        var plot = PortableChartSvg.Render(chart)!;
        Assert.IsNotNull(plot);
        Assert.AreEqual(plot.Svg, PortableChartSvg.Render(chart)!.Svg);
        if (Environment.GetEnvironmentVariable("BESH_PORTABLE_CHART_SNAPSHOTS") is { Length: > 0 } directory)
            File.WriteAllText(Path.Combine(directory, name + ".svg"), plot.Svg);
        var file = Path.Combine(AppContext.BaseDirectory, "ChartSnapshots", name + ".svg");
        Assert.AreEqual(File.ReadAllText(file), plot.Svg);
        return XDocument.Parse(plot.Svg);
    }
}
