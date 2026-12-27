using System.Text;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SurvivalCurveChartTests
{
    [TestMethod]
    public void KaplanMeierHandsOffEveryTiedVertexPostEventCensorAndPointwiseLimit()
    {
        var source = MixedChartPublicationTests.Worksheet(1, 1,
            [["Time", "Status"], [1, 1], [1, 0], [3, 1], [3, 1], [5, 0]]);
        var options = new SurvivalAnalysisOptions(SurvivalAnalysisMode.KaplanMeier, new(0, 1),
            SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip,
            new SurvivalOptions { DetailedTable = false, XUnits = "weeks" });
        var request = SurvivalWorkerContract.Decode(SurvivalWorkerContract.Capture(AnalysisIds.KaplanMeier, source, options));
        var document = RoundTrip(SurvivalWorkerContract.Compute(request));
        var chart = Chart(document);
        var fit = chart.Series.Single(series => series.Role == ChartSeriesRole.Survival);
        double[] x = [0, 1, 1, 1, 1, 3, 3, 3, 3, 5, 5];
        double[] expected = [1, 1, .8, .8, .8, .8, 8d/15, 8d/15, 4d/15, 4d/15, 4d/15];
        CollectionAssert.AreEqual(x, fit.Points.Select(point => point.X!.Value).ToArray());
        for (var index = 0; index < x.Length; index++)
            Assert.AreEqual(expected[index], fit.Points[index].Y!.Value, 1e-14);
        var lower = chart.Series.Single(series => series.Role == ChartSeriesRole.LowerConfidence);
        var upper = chart.Series.Single(series => series.Role == ChartSeriesRole.UpperConfidence);
        Assert.IsNull(lower.Points[0].Y);
        Assert.IsNull(upper.Points[1].Y);
        const double z = 1.959963984540054;
        foreach (var (index, survival, greenwood) in new[] { (2, .8, 1d/20), (8, 4d/15, 1d/20 + 2d/3) })
        {
            var logSe = Math.Sqrt(greenwood) / Math.Abs(Math.Log(survival));
            Assert.AreEqual(Math.Pow(survival, Math.Exp(z * logSe)), lower.Points[index].Y!.Value, 1e-8);
            Assert.AreEqual(Math.Pow(survival, Math.Exp(-z * logSe)), upper.Points[index].Y!.Value, 1e-8);
        }

        var native = PortableWorksheetCharts.Compose(chart, true)!;
        Assert.IsNotNull(native);
        CollectionAssert.AreEqual(x, native.Series.Single(series => series.Role == ChartSeriesRole.Survival).X);
        var censors = native.Series.Single(series => series.Role == ChartSeriesRole.Censor);
        Assert.IsTrue(censors.Plus);
        Assert.IsFalse(censors.Connect);
        CollectionAssert.AreEqual(new[] { 1d, 5 }, censors.X);
        Assert.AreEqual(.8, censors.Y[0], 1e-14);
        Assert.AreEqual(4d/15, censors.Y[1], 1e-14);
        Assert.AreEqual("weeks", chart.XAxis.Units);
        Assert.IsNotNull(PortableChartSvg.Render(chart));
    }

    [TestMethod]
    public void KaplanMeierKeepsRepeatedCensorsNoEventsAndUndefinedLimitsAtFullFailure()
    {
        var source = MixedChartPublicationTests.Worksheet(1, 1,
            [["Time", "Status", "Group"], [2, 0, "=never"], [2, 0, "=never"], [7, 0, "=never"], [1, 1, "all"], [4, 1, "all"]]);
        var options = new SurvivalAnalysisOptions(SurvivalAnalysisMode.KaplanMeier, new(0, 1, 2),
            SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip, new SurvivalOptions { Alpha = .1 });
        var request = SurvivalWorkerContract.Decode(SurvivalWorkerContract.Capture(AnalysisIds.KaplanMeier, source, options));
        var chart = Chart(RoundTrip(SurvivalWorkerContract.Compute(request)));
        var first = chart.Series.First();
        Assert.AreEqual("=never", first.GroupLabel);
        Assert.IsTrue(first.Points.All(point => point.Y == 1));
        Assert.AreEqual(7d, first.Points[^1].X);
        var failures = chart.Series.Single(series => series.Role == ChartSeriesRole.Survival && series.GroupLabel == "all");
        Assert.AreEqual(4d, failures.Points[^1].X);
        Assert.AreEqual(0d, failures.Points[^1].Y);
        var marks = chart.Series.Single(series => series.Role == ChartSeriesRole.Censor);
        CollectionAssert.AreEqual(new[] { 2d, 2d, 7d }, marks.Points.Select(p => p.X!.Value).ToArray());
        var bounds = chart.Series.Where(series => series.Role is ChartSeriesRole.LowerConfidence or ChartSeriesRole.UpperConfidence).ToArray();
        Assert.IsTrue(bounds.Where(series => series.GroupLabel == "=never").All(series => series.Points.All(point => point.Y is null)));
        Assert.IsTrue(bounds.Where(series => series.GroupLabel == "all").All(series => series.Points[^2].Y is not null && series.Points[^1].Y is null));
    }

    [TestMethod]
    public void CoxUsesUncenteredBaselineFullProfileGridsAndVerifiedXYRoutes()
    {
        var source = MixedChartPublicationTests.Worksheet(1, 1, [["Time", "Status", "X", "Stratum"],
            [1, 1, 1, "A"], [2, 0, 0, "A"], [3, 1, 1, "B"], [4, 0, 0, "B"], [5, 1, 0, "C"], [6, 0, 1, "C"]]);
        var profiles = MixedChartPublicationTests.Worksheet(80, 8, [["X", "Stratum"], [1, "A"], [0, "A"]]);
        var options = new CoxAnalysisOptions(new SpreadsheetModelParseOptions
        {
            IncludeIntercept = false, Header = SpreadsheetHeaderMode.Required, ResponseColumnIndex = 0, PredictorColumnIndices = [2]
        }, 1, 3, new CoxOptions());
        var prediction = new CoxPredictionRequest(new RegressionPredictionRequest(profiles), [2d]);
        var request = CoxWorkerContract.Decode(CoxWorkerContract.Capture(source, options, prediction: prediction));
        var document = RoundTrip(CoxWorkerContract.Compute(request));
        var chart = Chart(document);
        CollectionAssert.AreEqual(new[] { "baseline-stratum-0", "baseline-stratum-1", "baseline-stratum-2", "profile-81", "profile-82" },
            chart.Series.Select(series => series.Id).ToArray());
        var seriesA = chart.Series.Where(series => series.GroupLabel == "A").ToArray();
        var expected = new[] { Math.Exp(-1d/3), Math.Exp(-2d/3), Math.Exp(-1d/3) };
        double[] times = [0, 1, 1, 2, 2];
        for (var index = 0; index < seriesA.Length; index++)
        {
            var series = seriesA[index];
            CollectionAssert.AreEqual(times, series.Points.Select(point => point.X!.Value).ToArray());
            Assert.AreEqual(1d, series.Points[1].Y);
            Assert.AreEqual(expected[index], series.Points[2].Y!.Value, 1e-6);
            Assert.AreEqual(series.Points[2].Y, series.Points[^1].Y);
            Assert.AreEqual(index != 0, series.Dashed);
        }
        var (target, wire, prefix) = MixedChartPublicationTests.Output(document);
        PortableWorksheetCharts.Plan Plan(bool native, bool image) => PortableWorksheetCharts.Prepare(prefix, target, wire,
            "cox-chart", new("workbook.ok", "OfficeOnline", native, true, true), 10000, image, null, ChartPlacement.Below, default);
        var composed = Plan(true, false).Plots.Single();
        Assert.AreEqual("office.xy", composed.Renderer);
        CollectionAssert.AreEqual(times, composed.Scatter!.Series.Single(series => series.SeriesId == "profile-81").X);
        Assert.AreEqual("office.png", Plan(false, true).Plots.Single().Renderer);
        Assert.AreEqual("PortableChartImageDisabled", Plan(false, false).Outcomes.Single().MessageKey);

        var prepared = CoxApplicationService.Prepare(source, options);
        Assert.IsTrue(CoxApplicationService.ValidateArtifactReceipt(prepared.Data, prediction, document));
        var packet = JsonNode.Parse(PortableOutputCodec.WriteDocument(document))!;
        var data = packet["artifacts"]!.AsArray().Single(item => item!["kind"]!.GetValue<string>() == "plot")!["reference"]!["data"]!;
        var frame = JsonNode.Parse(Encoding.Unicode.GetString(Convert.FromBase64String(data["payload"]!.GetValue<string>())))!;
        // A wrong finite profile survival fits the generic XY contract but must fail its fit receipt.
        var values = frame["chart"]!["series"]![3]!["y"]!.AsArray();
        for (var index = 2; index < values.Count; index++)
            values[index] = BitConverter.DoubleToInt64Bits(.6).ToString("X16", System.Globalization.CultureInfo.InvariantCulture);
        data["payload"] = Convert.ToBase64String(Encoding.Unicode.GetBytes(frame.ToJsonString()));
        var mutated = PortableOutputCodec.ReadDocument(packet.ToJsonString());
        Assert.IsFalse(CoxApplicationService.ValidateArtifactReceipt(prepared.Data, prediction, mutated));
    }

    private static OutputDocument RoundTrip(OutputDocument document) =>
        PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document));

    private static ChartDescription Chart(OutputDocument document)
    {
        var detached = ChartDocumentProjection.Capture("survival-curve", document.Artifacts.OfType<OutputPlotArtifact>());
        return PortableOutputCodec.ReadChartDocument(PortableOutputCodec.WriteChartDocument(detached)).Charts.Single();
    }
}
