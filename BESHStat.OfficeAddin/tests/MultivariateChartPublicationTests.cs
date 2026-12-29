using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Services;
using System.Globalization;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class MultivariateChartPublicationTests
{
    [TestMethod]
    public void BudgetFailureOmitsIntactPcaBackingAndRepublishesTheSameCoordinates()
    {
        var result = FitPca([["X", "Y"], [1, 9], [3, 8], [5, 10], [7, 12], [9, 11]]);
        var shortPlan = Plan(result, 218, 178);
        CollectionAssert.AreEqual(new[] { PcaReport.ScorePlotId, PcaReport.LoadingPlotId },
            shortPlan.Plots.Select(plot => plot.ArtifactId).ToArray());
        Assert.AreEqual("PortableChartBudget", shortPlan.Outcomes.Single(item => item.ArtifactId == PcaReport.ScreePlotId).MessageKey);

        var fullPlan = Plan(result, 219, 178);
        CollectionAssert.AreEqual(new[] { 21, 12, 8 }, fullPlan.Plots.Select(plot => plot.Scatter!.HelperPositions!.Value).ToArray());
        Assert.IsTrue(fullPlan.Plots.All(plot => plot.Renderer == PortableWorksheetCharts.NativeId));
        var scores = fullPlan.Plots[0].Scatter!;
        Assert.AreEqual("PC1 (90%)", scores.XTitle);
        Assert.AreEqual("PC2 (10%)", scores.YTitle);
        var scoreSeries = scores.Series.Single();
        var loadingSeries = fullPlan.Plots[1].Scatter!.Series.Single();
        var sign1 = Math.Sign(loadingSeries.X[0]);
        var sign2 = Math.Sign(loadingSeries.Y[0]);
        // The sample correlation is .8. The two unit eigenvectors are (1,1) and (1,-1)
        // divided by sqrt(2), up to a coherent sign choice for each component.
        AssertNear([sign1 / Math.Sqrt(2), sign1 / Math.Sqrt(2)], loadingSeries.X);
        AssertNear([sign2 / Math.Sqrt(2), -sign2 / Math.Sqrt(2)], loadingSeries.Y);
        AssertNear(new[] { -6, -6, 0, 6, 6 }.Select(value => value * sign1 / Math.Sqrt(20)).ToArray(), scoreSeries.X);
        AssertNear(new[] { -2, 2, 0, -2, 2 }.Select(value => value * sign2 / Math.Sqrt(20)).ToArray(), scoreSeries.Y);
        CollectionAssert.AreEqual(Enumerable.Range(2, 5).Select(row => $"Worksheet row {row}").ToArray(), scoreSeries.Provenance);
        CollectionAssert.AreEqual(scoreSeries.X, shortPlan.Plots[0].Scatter!.Series.Single().X);
        CollectionAssert.AreEqual(scoreSeries.Y, shortPlan.Plots[0].Scatter!.Series.Single().Y);
        var scree = fullPlan.Plots[2].Scatter!.Series.Single();
        CollectionAssert.AreEqual(new[] { 1d, 2 }, scree.X);
        AssertNear([90d, 10d], scree.Y);
        Console.WriteLine($"PCA score X [{Numbers(scoreSeries.X)}] Y [{Numbers(scoreSeries.Y)}]");
        Console.WriteLine($"PCA loading X [{Numbers(loadingSeries.X)}] Y [{Numbers(loadingSeries.Y)}]");
        Console.WriteLine($"PCA scree X [{Numbers(scree.X)}] Y [{Numbers(scree.Y)}]");
    }

    [DataTestMethod]
    [DataRow("en-US", "numerical rank", "timed out", "cancelled", "transfer limit")]
    [DataRow("sk-SK", "numerickej hodnosti", "časový limit", "zrušená", "limit prenosu")]
    public async Task ResolvedAxisWorkerAndCancellationDiagnosticsAreDistinct(
        string locale, string rank, string timeout, string cancel, string transfer)
    {
        using var session = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser(locale), session);
        await strings.InitializeAsync();
        var document = FitPca([["X", "Y"], [1, 2], [2, 4], [3, 6], [4, 8]]);
        var unavailable = document.Artifacts.OfType<OutputPlotArtifact>().Single(plot => plot.ReferenceKey == PcaReport.ScorePlotId);
        Assert.IsNull(PortableWorksheetCharts.Preview(unavailable, strings));
        StringAssert.Contains(PortableWorksheetCharts.PcaUnavailableDescription(unavailable, strings), rank);
        StringAssert.Contains(AnalysisPilot.MultivariateOperationNotice("analysis.worker.timeout", strings), timeout);
        StringAssert.Contains(AnalysisPilot.MultivariateOperationNotice("user.cancelled", strings), cancel);
        StringAssert.Contains(AnalysisPilot.MultivariateOperationNotice("analysis.worker.input-budget", strings), transfer);
        Assert.IsNull(AnalysisPilot.MultivariateOperationNotice("clustering.sample", strings));
    }

    [TestMethod]
    public void CorrespondenceCapturePlansCompleteRowsBeforeWorksheetTransfer()
    {
        var caShort = AnalysisPilotState.PlanCorrespondenceCapture(6, 4, 23, false, false);
        Assert.AreEqual("multivariate.ca.input-truncated", caShort.Refusal);
        var mcaShort = AnalysisPilotState.PlanCorrespondenceCapture(6, 4, 23, true, false);
        Assert.IsNull(mcaShort.Refusal);
        Assert.AreEqual(5, mcaShort.Prefix.CompleteRows);
        Assert.AreEqual(20L, mcaShort.Prefix.Retained);
        Assert.AreEqual(0, mcaShort.Prefix.PartialColumns);
        Assert.AreEqual("mca.input-budget", AnalysisPilotState.PlanCorrespondenceCapture(6, 4, 3, true, false).Refusal);
        Assert.AreEqual("correspondence.source-capacity",
            AnalysisPilotState.PlanCorrespondenceCapture(250001, 2, 500002, true, false).Refusal);
        Assert.IsNull(AnalysisPilotState.PlanCorrespondenceCapture(250001, 2, 500001, true, false).Refusal);
        Assert.IsNull(AnalysisPilotState.PlanCorrespondenceCapture(3, 257, 771, false, true).Refusal);
        Assert.AreEqual("correspondence.column-capacity",
            AnalysisPilotState.PlanCorrespondenceCapture(3, 257, 771, true, false).Refusal);
    }

    [TestMethod]
    public void DendrogramBudgetKeepsTheWholeDrawingAndReusesTheRetainedFit()
    {
        var source = MixedChartPublicationTests.Worksheet(12, 6,
            [["x", "x"], [0, 0], [0, 1], [2, 0], [10, 10], [10, 12], [13, 10]]);
        var labels = MixedChartPublicationTests.Worksheet(13, 4, [["A"], ["B"], ["C"], ["D"], ["E"], ["F"]]);
        var input = new SpreadsheetRangeSetData { Ranges = [source, labels] };
        var options = new ClusteringAnalysisOptions
        {
            Hierarchical = true, HasLabels = true, Clusters = 2,
            Linkage = HierarchicalLinkageMethod.Complete, Distance = HierarchicalDistanceMetric.Euclidean
        };
        var result = MultivariateWorkerContract.Run(AnalysisIds.HierarchicalClustering, input, options, default);
        var shortPlan = Plan(result, 668, 285);
        Assert.AreEqual(0, shortPlan.Plots.Count);
        Assert.AreEqual("PortableChartBudget", shortPlan.Outcomes.Single().MessageKey);
        var restored = Plan(result, 669, 285).Plots.Single();
        Assert.AreEqual(PortableWorksheetCharts.NativeId, restored.Renderer);
        Assert.AreEqual(384, restored.Scatter!.HelperPositions);
        var leaves = restored.Scatter.Series.Single(series => series.SeriesId == "leaves");
        CollectionAssert.AreEquivalent(new[] { "A", "B", "C", "D", "E", "F" }, leaves.Provenance);
        Assert.IsTrue(leaves.Y.All(value => value == 0));
        Console.WriteLine($"Dendrogram leaf X [{Numbers(leaves.X)}] Y [{Numbers(leaves.Y)}] keys [{string.Join(", ", leaves.PointKeys!)}]");
    }

    private static OutputDocument FitPca(object[][] values) =>
        PcaApplicationService.Run(MixedChartPublicationTests.Worksheet(1, 1, values),
            new PcaAnalysisOptions { Retention = MultivariatePcaRetention.Fixed, FixedCount = 2 }).Output;

    private static PortableWorksheetCharts.Plan Plan(OutputDocument document, int output, int tablePositions)
    {
        var (target, _, _) = MixedChartPublicationTests.Output(document);
        var settings = OfficePreferenceTests.Snapshot().ToData();
        settings.WorksheetInputCells = "12";
        settings.WorksheetOutputCells = output.ToString(CultureInfo.InvariantCulture);
        var preferences = PreferenceSnapshot.Normalize(settings).Snapshot;
        var wire = OutputPlanPresentation.Prepare(document, target.ToTarget(), .05, preferences, false, out var prefix);
        Assert.AreEqual(tablePositions, prefix.Retained);
        Assert.IsNull(prefix.FirstOmittedTable);
        return PortableWorksheetCharts.Prepare(prefix, target, wire, "budget-check",
            new("workbook.ok", "OfficeOnline", true, true, true), WorksheetCellPolicy.Office(preferences).Output.Remaining - prefix.Retained,
            allowImage: true, strings: null, ChartPlacement.Below, default);
    }

    private static void AssertNear(double[] expected, double[] actual)
    {
        Assert.AreEqual(expected.Length, actual.Length);
        for (int i = 0; i < expected.Length; i++)
            Assert.AreEqual(expected[i], actual[i], 1e-10);
    }

    private static string Numbers(IEnumerable<double> points) =>
        string.Join(", ", points.Select(value => value.ToString("R", CultureInfo.InvariantCulture)));
}
