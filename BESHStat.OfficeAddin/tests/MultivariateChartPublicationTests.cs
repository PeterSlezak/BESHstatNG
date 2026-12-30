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
    public async Task RetainedIndicatorMapInspectsItsLinkedDependencies()
    {
        const int rows = 2500, levels = 200, allowance = 250000;
        var source = new SpreadsheetRangeData { Address = "B12:B2511", WorksheetName = "Data", RowCount = rows, ColumnCount = 1 };
        for (int row = 0; row < rows; row++)
            source.Rows.Add([SpreadsheetCellValue.TextCell("L" + (row % levels).ToString("000", CultureInfo.InvariantCulture))]);
        var result = MultivariateWorkerContract.Run(AnalysisIds.MultipleCorrespondenceAnalysis, source,
            new CorrespondenceAnalysisOptions { Multiple = true }, default);
        var plot = result.Artifacts.OfType<OutputPlotArtifact>().First();
        Assert.AreEqual("mca-map", plot.Id);

        var (plan, prefix, wire) = await PlanRetainedChart(result, plot, allowance);
        Assert.IsNull(prefix.FirstOmittedTable);
        Assert.AreEqual(2L, prefix.Retained);
        Assert.IsTrue(wire.Tables.All(table => table.RowCount == 1 && table.ColumnCount == 1));
        Assert.AreEqual(1, plan.Plots.Count, plan.Diagnostic);
        Assert.AreEqual(PortableWorksheetCharts.NativeId, plan.Plots.Single().Renderer);
        var scatter = plan.Plots.Single().Scatter!;
        Assert.AreEqual(1616, scatter.HelperPositions);
        CollectionAssert.AreEqual(new[] { 200, 2, 2 }, scatter.Series.Select(series => series.X.Length).ToArray());

        var (refused, shortPrefix, _) = await PlanRetainedChart(result, plot, 1617);
        Assert.AreEqual(2L, shortPrefix.Retained);
        Assert.AreEqual(0, refused.Plots.Count);
        Assert.AreEqual("chart.helper-budget", refused.Diagnostic);
    }

    [TestMethod]
    public async Task RetainedSimpleMapUsesBoundedNativeHelpers()
    {
        const int rows = 2000, columns = 250;
        var source = new SpreadsheetRangeData
        {
            Address = $"B12:{SpreadsheetRangeAddress.ColumnLetters(columns + 1)}{rows + 11}",
            WorksheetName = "Data", RowCount = rows, ColumnCount = columns
        };
        for (int row = 0; row < rows; row++)
            source.Rows.Add(Enumerable.Range(0, columns).Select(column => SpreadsheetCellValue.NumberCell(
                (row % 6 + column) % 13 == 0 ? 0 : (row % 6 + 1) * (column + 3) % 11 + 1)).ToList());
        var result = MultivariateWorkerContract.Run(AnalysisIds.CorrespondenceAnalysis, source,
            new CorrespondenceAnalysisOptions(), default);
        var first = result.Artifacts.OfType<OutputPlotArtifact>().First();
        Assert.AreEqual("ca-row-contribution-1", first.Id);
        var (offered, offeredPrefix, _) = await PlanRetainedChart(result, first, 250000, columns: true);
        Assert.AreEqual(1L, offeredPrefix.Retained);
        Assert.AreEqual(1, offered.Plots.Count, offered.Diagnostic);
        Assert.AreEqual(PortableWorksheetCharts.ColumnsId, offered.Plots.Single().Renderer);
        var contribution = offered.Plots.Single().Scatter!;
        Assert.AreEqual(6006, contribution.HelperPositions);
        Assert.AreEqual(2000, contribution.Columns!.Labels.Length);
        CollectionAssert.AreEqual(first.Data!.PreparedCategorical.Series.Single().Points.Select(point => point.Y!.Value).ToArray(),
            contribution.Series.Single().Y);
        var (unavailable, _, _) = await PlanRetainedChart(result, first, 250000);
        Assert.AreEqual("chart.native-columns-unavailable", unavailable.Diagnostic);

        var plot = result.Artifacts.OfType<OutputPlotArtifact>().Single(item => item.Id == "ca-map");
        var (plan, prefix, wire) = await PlanRetainedChart(result, plot, 250000);
        Assert.AreEqual(4L, prefix.Retained);
        Assert.IsTrue(wire.Tables.All(table => table.RowCount == 1 && table.ColumnCount == 1));
        Assert.IsTrue(plot.Data!.PreparedXY.Dependencies.All(prefix.Covers));
        Assert.AreEqual(1, plan.Plots.Count, plan.Diagnostic);
        var scatter = plan.Plots.Single().Scatter!;
        Assert.AreEqual(9036, scatter.HelperPositions);
        CollectionAssert.AreEqual(new[] { 250, 2000, 2, 2 }, scatter.Series.Select(series => series.X.Length).ToArray());
        foreach (var series in scatter.Series.Take(2))
        {
            var original = plot.Data.PreparedXY.Series.Single(item => item.Id == series.SeriesId);
            CollectionAssert.AreEqual(original.Points.Select(point => point.X!.Value).ToArray(), series.X);
            CollectionAssert.AreEqual(original.Points.Select(point => point.Y!.Value).ToArray(), series.Y);
            CollectionAssert.AreEqual(original.Points.Select(point => point.ObservationKey).ToArray(), series.PointKeys);
        }
    }

    private static async Task<(PortableWorksheetCharts.Plan Plan, WorksheetOutputPrefix Prefix, OfficeOutputPlan Wire)> PlanRetainedChart(
        OutputDocument result, OutputPlotArtifact plot, int allowance, bool columns = false)
    {
        using var session = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser("en-US"), session);
        await strings.InitializeAsync();
        var preferences = OfficePreferenceTests.Snapshot().ToData();
        preferences.WorksheetOutputCells = allowance.ToString(CultureInfo.InvariantCulture);
        var target = TargetPlanner.Create(new SpreadsheetOutputTarget
        {
            Destination = SpreadsheetOutputDestination.NewWorksheet, StartRow = 1, StartColumn = 1,
            WorksheetName = "Retained report chart"
        }, HostCapabilityProfiles.WindowsExcelDna());
        var wire = OutputPlanPresentation.Prepare(result, target.ToTarget(), .05, PreferenceSnapshot.Normalize(preferences).Snapshot,
            false, out var prefix, strings, correspondencePlot: plot.Id);
        var plan = PortableWorksheetCharts.Prepare(prefix, target, wire, "retained-correspondence",
            new OfficeChartProbe("workbook.ok", "OfficeOnline", true, false, true) { Columns = columns }, allowance - prefix.Retained, false,
            strings, ChartPlacement.Auto, default);
        return (plan, prefix, wire);
    }

    [TestMethod]
    public void FactorChartsUsePatternAndInitialSpectrumWithCompleteBacking()
    {
        var source = FactorBlocks();
        var result = FactorApplicationService.Run(source, FactorOptions());
        var document = result.Output;
        var (target, _, fullPrefix) = MixedChartPublicationTests.Output(document);
        var tablePositions = checked((int)fullPrefix.Retained);
        var shortPlan = Plan(document, tablePositions + 35, tablePositions);
        CollectionAssert.AreEqual(new[] { FactorReport.ScreePlotId }, shortPlan.Plots.Select(p => p.ArtifactId).ToArray());
        Assert.AreEqual("PortableChartBudget", shortPlan.Outcomes.Single(p => p.ArtifactId == FactorReport.LoadingPlotId).MessageKey);
        var restored = Plan(document, tablePositions + 36, tablePositions);
        CollectionAssert.AreEqual(new[] { FactorReport.ScreePlotId, FactorReport.LoadingPlotId },
            restored.Plots.Select(p => p.ArtifactId).ToArray());
        Assert.IsTrue(restored.Plots.All(p => p.Renderer == PortableWorksheetCharts.NativeId));
        var scree = restored.Plots[0].Scatter!;
        Assert.AreEqual(12, scree.HelperPositions);
        CollectionAssert.AreEqual(new[] { 1d, 2, 3, 4 }, scree.Series.Single().X);
        AssertNear([45d, 40, 10, 5], scree.Series.Single().Y);
        var loadings = restored.Plots[1].Scatter!;
        Assert.AreEqual(24, loadings.HelperPositions);
        Assert.AreEqual("Factor 1 [45.0%]", loadings.XTitle);
        Assert.AreEqual("Factor 2 [40.0%]", loadings.YTitle);
        var series = loadings.Series.Single();
        CollectionAssert.AreEqual(new[] { "Repeat", "Repeat", "C", "D" }, series.Provenance);
        CollectionAssert.AreEqual(new[] { "column-1", "column-2", "column-3", "column-4" }, series.PointKeys);
        var sign1 = Math.Sign(series.X[0]);
        var sign2 = Math.Sign(series.Y[2]);
        Assert.AreNotEqual(0, sign1);
        Assert.AreNotEqual(0, sign2);
        AssertNear([sign1 * Math.Sqrt(.9), sign1 * Math.Sqrt(.9), 0, 0], series.X);
        AssertNear([0, 0, sign2 * Math.Sqrt(.8), sign2 * Math.Sqrt(.8)], series.Y);
        Assert.AreEqual("FactorLoading3DInsufficient", restored.Outcomes.Single(p => p.ArtifactId == FactorReport.Loading3DPlotId).MessageKey);

        var options = OfficePreferenceTests.Snapshot().ToData();
        options.WorksheetOutputCells = "3";
        var wire = OutputPlanPresentation.Prepare(document, target.ToTarget(), .05, PreferenceSnapshot.Normalize(options).Snapshot,
            true, out var prefix);
        var partial = PortableWorksheetCharts.Prepare(prefix, target, wire, "short-factor",
            new("workbook.ok", "OfficeOnline", true, true, true), 0, true, null, ChartPlacement.Below, default);
        Assert.AreEqual(0, partial.Plots.Count);
        Assert.AreEqual("chart.dependency-omitted", partial.Outcomes.Single(p => p.ArtifactId == FactorReport.LoadingPlotId).Diagnostic);

        var (_, fullWire, _) = MixedChartPublicationTests.Output(document);
        var image = PortableWorksheetCharts.Prepare(fullPrefix, target, fullWire, "image-factor",
            new("workbook.ok", "OfficeOnline", false, true, false), 36, true, null, ChartPlacement.Below, default);
        var loadingArtifact = document.Artifacts.OfType<OutputPlotArtifact>().Single(p => p.Id == FactorReport.LoadingPlotId);
        var loadingImage = image.Plots.Single(p => p.ArtifactId == FactorReport.LoadingPlotId);
        Assert.AreEqual(PortableWorksheetCharts.ImageId, loadingImage.Renderer);
        Assert.AreEqual(PortableWorksheetCharts.Preview(loadingArtifact, null)!.Svg, loadingImage.Svg);

        var three = FactorOptions();
        three.Model.RetentionValue = 3;
        var eligible = FactorApplicationService.Run(source, three).Output.Artifacts.OfType<OutputPlotArtifact>()
            .Single(p => p.Id == FactorReport.Loading3DPlotId);
        Assert.AreEqual(ChartAvailability.UnsupportedProjection, ChartDocumentProjection.Capture("factor", [eligible]).Charts.Single().Availability);
        Console.WriteLine($"Factor loaded artifact positions: {tablePositions}; scree helper 12; loading helper 24.");
    }

    [TestMethod]
    public async Task FactorReportRepublishesAfterOutputIncreaseWithoutReadingOrFittingAgain()
    {
        var source = FactorBlocks();
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Reference = source.ToReference() };
        var config = OfficePreferenceTests.Snapshot().ToData();
        config.WorksheetOutputCells = "15";
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage { Saved = config }));
        await preferences.InitializeAsync();
        using var draft = new FactorInputOptionDraft(FactorOptions());
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.FactorAnalysis),
            draft, workbook, host, preferenceSession: preferences);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var retained = state.PreparedDocument!;
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "First factor report");
        await state.WriteResultsAsync();
        Assert.AreEqual(1, workbook.Writes, state.Code);
        Assert.IsNotNull(state.OutputTruncationNotice);
        Assert.AreEqual(15, workbook.Plan!.Tables.Sum(t => t.RowCount * t.ColumnCount));
        Assert.AreSame(retained, state.PreparedDocument);

        config.WorksheetOutputCells = "100000";
        Assert.IsTrue(await preferences.SaveAsync(PreferenceSnapshot.Normalize(config).Snapshot, sessionOnly: true));
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Full factor report");
        await state.WriteResultsAsync();
        Assert.AreEqual(2, workbook.Writes, state.Code);
        Assert.IsNull(state.OutputTruncationNotice);
        Assert.IsTrue(workbook.Plan!.Tables.Any(t => t.ArtifactId == FactorReport.RowsTableId));
        Assert.AreSame(retained, state.PreparedDocument);
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(1, host.Pins);
    }

    private static FactorInputAnalysisOptions FactorOptions() => new()
    {
        Model = new() { Extraction = FactorAnalysisExtractionMethod.PrincipalComponents,
            RetentionValue = 2, Rotation = FactorAnalysisRotationMethod.None, Scores = FactorAnalysisScoreMethod.None }
    };

    private static SpreadsheetRangeData FactorBlocks()
    {
        var rows = new List<object[]> { new object[] { "Repeat", "Repeat", "C", "D" } };
        foreach (var a in new[] { -1d, 1d })
            foreach (var b in new[] { -1d, 1d })
                foreach (var c in new[] { -1d, 1d })
                    rows.Add([a, .8 * a + .6 * b, c, .6 * c + .8 * a * b]);
        return MixedChartPublicationTests.Worksheet(12, 3, rows.ToArray());
    }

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
