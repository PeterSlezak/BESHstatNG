using System.Buffers;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class ClusteringOfficeTests
{
    private static readonly double[][] Basic = [[0, 0], [0, 1], [2, 0], [10, 10], [10, 12], [13, 10]];
    private static readonly double[][] Asymmetric = [[0, 3, 5], [1, 4, 2], [4, 1, 7], [5, 9, 0], [8, 3, 2], [14, 8, 4], [27, 14, 3]];
    private const double Tolerance = 1e-10;

    [TestMethod]
    public void FixedCentersMatchHandExampleAndUsePinnedSourceFields()
    {
        var input = Fixture(Basic, ["A", "B", "C", "D", "E", "F"], [[0, 0], [10, 10]]);
        var settings = new ClusteringAnalysisOptions
        {
            Clusters = 2, HasLabels = true, Seed = 0, Starts = 19,
            Initialization = KMeansInitializationMethod.UserSpecifiedCenters
        };
        var detail = ClusteringApplicationService.Run(input, settings);
        var fit = detail.KMeans!;
        CollectionAssert.AreEqual(new[] { 1, 1, 1, 2, 2, 2 }, fit.ClusterAssignments);
        Assert.AreEqual(2d / 3, fit.CentersOriginalScale[0, 0], Tolerance);
        Assert.AreEqual(1d / 3, fit.CentersOriginalScale[0, 1], Tolerance);
        Assert.AreEqual(11, fit.CentersOriginalScale[1, 0], Tolerance);
        Assert.AreEqual(32d / 3, fit.CentersOriginalScale[1, 1], Tolerance);
        Assert.AreEqual(10d / 3, fit.WithinClusterSSByCluster[0], Tolerance);
        Assert.AreEqual(26d / 3, fit.WithinClusterSSByCluster[1], Tolerance);
        Assert.AreEqual(12, fit.ObjectiveValue, Tolerance);
        Assert.AreEqual(997d / 3, fit.TotalSS, Tolerance);
        Assert.AreEqual(961d / 3, fit.BetweenClusterSS, Tolerance);
        Assert.AreEqual(1, fit.StartsEvaluated);
        Assert.AreEqual(1, fit.SelectedStart);
        var output = Worker(input, settings);
        var source = Table(output, "cluster-source");
        Assert.AreEqual("=Mária's Source.xlsx", source[1, 1]);
        Assert.AreEqual("Offset data", source[2, 1]);
        var rows = Table(output, "cluster-source-assignments");
        Assert.AreEqual("row-2", rows[2, 0]);
        Assert.AreEqual(13d, Convert.ToDouble(rows[2, 2], CultureInfo.InvariantCulture));
        Assert.AreEqual("A", rows[2, 3]);
        Assert.AreEqual("F", rows[7, 3]);
    }

    [TestMethod]
    public void ListwiseBlankKeepsOriginalAndActiveRowAxesWhileLiteralNaIsRejected()
    {
        var features = Basic.Take(2).Append([8, 99]).Concat(Basic.Skip(2)).ToArray();
        var input = Fixture(features, ["=same", "Ž", "missing", "=same", "001", "F", ""]);
        var settings = new ClusteringAnalysisOptions
        {
            Hierarchical = true, HasLabels = true, Linkage = HierarchicalLinkageMethod.Complete,
            Distance = HierarchicalDistanceMetric.Euclidean, Clusters = 2, Missing = ClusterMissingValuePolicy.ListwiseDeletion
        };
        input.Ranges[0].Rows[3][0] = SpreadsheetCellValue.TextCell("NA");
        var bad = ClusteringApplicationService.Validate(input, settings).Issues.Single();
        Assert.AreEqual("clustering.feature-value", bad.Code);
        Assert.AreEqual(15, bad.WorksheetRow);
        input.Ranges[0].Rows[3][0] = SpreadsheetCellValue.BlankCell();
        settings.Missing = ClusterMissingValuePolicy.ErrorOnMissing;
        Assert.AreEqual("clustering.missing", ClusteringApplicationService.Validate(input, settings).Issues.Single().Code);
        settings.Missing = ClusterMissingValuePolicy.ListwiseDeletion;
        var result = ClusteringApplicationService.Run(input, settings);
        CollectionAssert.AreEqual(new[] { 1, 2, 4, 5, 6, 7 }, result.Hierarchical!.ActiveRowIndices);
        var removed = result.Projection.Observations.Single(row => row.RemovedOrdinal.HasValue);
        Assert.AreEqual(15, removed.SourceRowId);
        Assert.IsNull(removed.ActiveOrdinal);
        var labels = result.Projection.Observations.Select(row => row.DisplayLabel).ToArray();
        CollectionAssert.AreEqual(new[] { "=same", "Ž", "missing", "=same", "001", "F", "Row 19" }, labels);
        settings.Clusters = 7;
        Assert.AreEqual("clustering.sample", ClusteringApplicationService.Validate(input, settings).Issues.Single().Code);
    }

    [DataTestMethod]
    [DataRow(DendrogramOrientation.Top)]
    [DataRow(DendrogramOrientation.Bottom)]
    [DataRow(DendrogramOrientation.Left)]
    [DataRow(DendrogramOrientation.Right)]
    public void CompleteLinkageInclusiveCutsAndDendrogramKeepOneLeafPerObservation(DendrogramOrientation orientation)
    {
        var input = Fixture(Basic, ["A", "B", "C", "D", "E", "F"]);
        var options = new ClusteringAnalysisOptions
        {
            Hierarchical = true, HasLabels = true, Linkage = HierarchicalLinkageMethod.Complete,
            Distance = HierarchicalDistanceMetric.Euclidean, Clusters = 2, Orientation = orientation
        };
        var detail = ClusteringApplicationService.Run(input, options);
        var fit = detail.Hierarchical!;
        Assert.AreEqual(5, fit.MergeHeights.Length);
        foreach (var (expected, actual) in new[] { 1, 2, Math.Sqrt(5), Math.Sqrt(13), Math.Sqrt(269) }.Zip(fit.MergeHeights))
            Assert.AreEqual(expected, actual, Tolerance);
        CollectionAssert.AreEqual(new[] { 1, 1, 1, 2, 2, 2 }, fit.GetMembershipByHeight(4));
        for (int step = 0; step < 5; step++)
        {
            var height = fit.MergeHeights[step];
            Assert.AreEqual(5 - step, fit.GetMembershipByHeight(height).Distinct().Count());
            Assert.AreEqual(6 - step, fit.GetMembershipByHeight(Math.BitDecrement(height)).Distinct().Count());
        }
        var chart = Chart(Worker(input, options));
        var drawing = PortableWorksheetCharts.Compose(chart, true);
        Assert.IsNotNull(drawing);
        var leaf = chart.Series.Single(series => series.Id == "leaves");
        var linked = drawing.Series.Single(series => series.SeriesId == "leaves");
        CollectionAssert.AreEqual(fit.LeafOrder.Select(position => $"row-{position + 1}").ToArray(), linked.PointKeys!);
        CollectionAssert.AreEqual(fit.LeafOrder.Select(position => 12 + position).ToArray(), leaf.Points.Select(point => point.SourceRow!.Value).ToArray());
        var reportLabels = fit.LeafOrder.Select(position => "ABCDEF"[position - 1].ToString()).ToArray();
        CollectionAssert.AreEqual(reportLabels, linked.Provenance!);
        var sideways = orientation is DendrogramOrientation.Left or DendrogramOrientation.Right;
        Assert.IsTrue((sideways ? linked.X : linked.Y).All(value => value == 0));
        Assert.IsTrue((sideways ? linked.Y : linked.X).SequenceEqual(sideways
            ? new double[] { 6, 5, 4, 3, 2, 1 } : [1, 2, 3, 4, 5, 6]));
        var tree = drawing.Series.Single(series => series.SeriesId == "tree");
        Assert.IsTrue(tree.Connect);
        Assert.IsFalse(tree.Markers);
        for (int i = 1; i < tree.X.Length; i++)
            Assert.IsTrue(tree.X[i - 1] == tree.X[i] || tree.Y[i - 1] == tree.Y[i], $"Diagonal tree connector at {i}.");
        Assert.AreEqual(2, chart.Dependencies.Count);
        var preview = PortableChartSvg.Render(chart, null);
        Assert.IsNotNull(preview);
    }

    [DataTestMethod]
    [DataRow(HierarchicalLinkageMethod.Centroid)]
    [DataRow(HierarchicalLinkageMethod.Median)]
    public void InvertedHeightCutKeepsHistoricalPrefixAndSuppressesAmbiguousLine(HierarchicalLinkageMethod linkage)
    {
        var input = Fixture([[-1, 0], [1, 0], [0, 1.8]]);
        var options = new ClusteringAnalysisOptions
        {
            Hierarchical = true, Linkage = linkage, Distance = HierarchicalDistanceMetric.Euclidean,
            Cut = HierarchicalMembershipDisplayMode.ByHeight, CutHeight = 1.9
        };
        var result = ClusteringApplicationService.Run(input, options);
        CollectionAssert.AreEqual(new[] { 2d, 1.8 }, result.Hierarchical!.MergeHeights);
        Assert.AreEqual(3, result.Hierarchical.GetMembershipByHeight(1.9).Distinct().Count());
        Assert.IsTrue(result.Output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Code == "clustering.inversion"));
        Assert.IsFalse(Chart(result.Output).Series.Any(series => series.Id == "cut"));
        options.HeightMode = DendrogramHeightMode.StepLevels;
        Assert.IsTrue(Chart(Worker(input, options)).Series.Any(series => series.Id == "cut"));
    }

    public static IEnumerable<object[]> LinkageMetricCases =>
        from linkage in Enum.GetValues<HierarchicalLinkageMethod>()
        from metric in Enum.GetValues<HierarchicalDistanceMetric>()
        select new object[] { linkage, metric };

    [TestMethod]
    [DynamicData(nameof(LinkageMetricCases))]
    public void LinkageMetricAdmissionAndIndependentReferenceCapture(HierarchicalLinkageMethod linkage, HierarchicalDistanceMetric metric)
    {
        var options = new ClusteringAnalysisOptions
        {
            Hierarchical = true, Linkage = linkage, Distance = metric, MinkowskiPower = 1.5, Clusters = 2, Plot = false
        };
        var input = Fixture(Asymmetric);
        var euclideanFamily = linkage is HierarchicalLinkageMethod.Centroid or HierarchicalLinkageMethod.Median or HierarchicalLinkageMethod.Ward;
        if (euclideanFamily && metric is not (HierarchicalDistanceMetric.Euclidean or HierarchicalDistanceMetric.SquaredEuclidean))
        {
            Assert.AreEqual("clustering.linkage-distance", ClusteringApplicationService.Validate(input, options).Issues.Single().Code);
            return;
        }
        var fit = ClusteringApplicationService.Run(input, options).Hierarchical!;
        Assert.AreEqual(Asymmetric.Length, fit.MergeClusterSizes[^1]);
        CollectionAssert.AreEquivalent(Enumerable.Range(1, Asymmetric.Length).ToArray(), fit.LeafOrder);
        Capture($"hc-{linkage}-{metric}", new { Data = Asymmetric, Linkage = linkage.ToString(), Metric = metric.ToString(),
            options.MinkowskiPower, fit.MergeLeftClusterIds, fit.MergeRightClusterIds, fit.MergeHeights, fit.MergeClusterSizes, fit.LeafOrder });
    }

    [DataTestMethod]
    [DataRow(0, KMeansInitializationMethod.KMeansPlusPlus)]
    [DataRow(17, KMeansInitializationMethod.Forgy)]
    [DataRow(-17, KMeansInitializationMethod.Forgy)]
    [DataRow(int.MaxValue, KMeansInitializationMethod.RandomPartition)]
    [DataRow(-int.MaxValue, KMeansInitializationMethod.RandomPartition)]
    [DataRow(int.MinValue, KMeansInitializationMethod.KMeansPlusPlus)]
    public void EffectiveSeedReplaysWorkerReportWithSameSelectedStart(int seed, KMeansInitializationMethod initialization)
    {
        var input = Fixture(Asymmetric);
        var options = new ClusteringAnalysisOptions
        {
            Clusters = 3, Seed = seed, Starts = 7, Initialization = initialization,
            Standardization = ClusterStandardizationMode.ZScores
        };
        var fit = ClusteringApplicationService.Run(input, options).KMeans!;
        options.Seed = fit.RandomSeedUsed;
        if (seed != int.MinValue) Assert.AreEqual(seed, fit.RandomSeedUsed);
        Assert.AreNotEqual(int.MinValue, fit.RandomSeedUsed);
        var replay = Worker(input, options);
        Assert.AreEqual(PortableOutputCodec.WriteDocument(replay), PortableOutputCodec.WriteDocument(Worker(input, options)));
        var replayTable = Table(replay, "cluster-replay");
        Assert.AreEqual(fit.SelectedStart, Convert.ToInt32(replayTable[2, 1], CultureInfo.InvariantCulture));
        Assert.AreEqual(fit.RandomSeedUsed, Convert.ToInt32(replayTable[3, 1], CultureInfo.InvariantCulture));
        Assert.AreEqual(fit.Iterations, Convert.ToInt32(replayTable[4, 1], CultureInfo.InvariantCulture));
        Assert.AreEqual(fit.Converged, replayTable[5, 1]);
        var assignments = Table(replay, "cluster-source-assignments");
        CollectionAssert.AreEqual(fit.ClusterAssignments, Enumerable.Range(2, Asymmetric.Length).
            Select(row => Convert.ToInt32(assignments[row, 7], CultureInfo.InvariantCulture)).ToArray());
        Capture($"km-{seed}-{initialization}", new { Data = Asymmetric, Initialization = initialization.ToString(),
            RequestedSeed = seed, fit.RandomSeedUsed, fit.StartsEvaluated, fit.SelectedStart, fit.Iterations, fit.Converged,
            fit.ClusterAssignments, fit.ClusterSizes, fit.TotalSS, fit.TotalWithinClusterSS, fit.BetweenClusterSS,
            Centers = Enumerable.Range(0, 3).Select(i => Enumerable.Range(0, 3).Select(j => fit.CentersWorkingScale[i, j]).ToArray()).ToArray() });
    }

    [TestMethod]
    public void OptionsRejectReservedSeedBadPowerAndMutableSelectionOrder()
    {
        using var draft = new ClusteringOptionDraft(new());
        draft.Seed = int.MinValue.ToString(CultureInfo.InvariantCulture);
        Assert.IsFalse(draft.IsValid);
        draft.Reset();
        draft.Columns = "3, 1";
        draft.SetTolerance("0,001", CultureInfo.GetCultureInfo("sk"));
        var model = (ClusteringAnalysisOptions)draft.Snapshot();
        CollectionAssert.AreEqual(new[] { 2, 0 }, model.Variables);
        Assert.AreEqual(.001, model.Tolerance);
        model.Variables[0] = 0;
        CollectionAssert.AreEqual(new[] { 2, 0 }, ((ClusteringAnalysisOptions)draft.Snapshot()).Variables);
        var input = Fixture(Asymmetric);
        var options = new ClusteringAnalysisOptions
        {
            Hierarchical = true, Linkage = HierarchicalLinkageMethod.SingleLinkage, Distance = HierarchicalDistanceMetric.Minkowski
        };
        foreach (var power in new[] { double.NaN, double.PositiveInfinity, 0, -1 })
        {
            options.MinkowskiPower = power;
            Assert.AreEqual("clustering.minkowski", ClusteringApplicationService.Validate(input, options).Issues.Single().Code);
        }
    }

    [TestMethod]
    public void LabelColumnsNeverEnterTheSelectedFeatureMatrix()
    {
        var input = Fixture(Basic, ["A", "A", "Č", "001", "F", "=Literal"]);
        input.Ranges[1].StartColumn = 7;
        input.Ranges[1].Address = "G13:G18";
        var options = new ClusteringAnalysisOptions { HasLabels = true, Seed = 0 };
        Assert.AreEqual("clustering.label-feature", ClusteringApplicationService.Validate(input, options).Issues.Single().Code);
        options.Variables = [0];
        Assert.IsTrue(ClusteringApplicationService.Validate(input, options).IsValid);
        var retained = ClusteringApplicationService.Run(input, options);
        Assert.AreEqual(1, retained.Projection.Variables.Count);
        Assert.AreEqual("=Literal", retained.Projection.Observations[^1].DisplayLabel);
    }

    [TestMethod]
    public void WardUsesSseIncrementAndConstantProfilesRetainZeroHeightMerges()
    {
        var wardInput = Fixture([[0], [1], [4], [7]]);
        var options = new ClusteringAnalysisOptions { Hierarchical = true, Clusters = 2 };
        var ward = ClusteringApplicationService.Run(wardInput, options).Hierarchical!;
        Assert.AreEqual(.5, ward.MergeHeights[0], Tolerance);
        Assert.AreEqual(4.5, ward.MergeHeights[1], Tolerance);
        Assert.AreEqual(25, ward.MergeHeights[2], Tolerance);
        options.Distance = HierarchicalDistanceMetric.Euclidean;
        CollectionAssert.AreEqual(ward.MergeHeights, ClusteringApplicationService.Run(wardInput, options).Hierarchical!.MergeHeights);

        var identical = Fixture(Enumerable.Range(0, 6).Select(_ => new[] { .1, .2 }).ToArray());
        options.Standardization = ClusterStandardizationMode.ZScores;
        var result = ClusteringApplicationService.Run(identical, options);
        CollectionAssert.AreEqual(new[] { 1d, 1d }, result.Hierarchical!.StandardizationScales);
        CollectionAssert.AreEqual(new double[5], result.Hierarchical.MergeHeights);
        Assert.IsFalse(Chart(result.Output).Series.Any(series => series.Id == "cut"));
        Assert.IsTrue(result.Output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Code == "clustering.tied-cut"));
        Assert.AreEqual(1, result.Hierarchical.GetMembershipByHeight(0).Distinct().Count());
    }

    [TestMethod]
    public void FixedCenterShapeErrorsAndWorkAdmissionAreExplicit()
    {
        var options = new ClusteringAnalysisOptions { Initialization = KMeansInitializationMethod.UserSpecifiedCenters, Clusters = 2 };
        var input = Fixture(Basic, centers: [[0, 0]]);
        Assert.AreEqual("clustering.centers-shape", ClusteringApplicationService.Validate(input, options).Issues.Single().Code);
        input = Fixture(Basic, centers: [[0, 0], [10, 10]]);
        input.Ranges[1].Rows[1][1] = SpreadsheetCellValue.BlankCell();
        Assert.AreEqual("clustering.center-value", ClusteringApplicationService.Validate(input, options).Issues.Single().Code);
        var large = Fixture(Enumerable.Range(0, 1000).Select(row => new[] { (double)row, 2d * row }).ToArray());
        options = new() { Hierarchical = true, Linkage = HierarchicalLinkageMethod.Complete };
        Assert.AreEqual("clustering.hierarchical-capacity", ClusteringApplicationService.Validate(large, options).Issues.Single().Code);
        options = new() { Starts = 10000, MaximumIterations = 100000 };
        Assert.AreEqual("clustering.kmeans-capacity", ClusteringApplicationService.Validate(large, options).Issues.Single().Code);
        options = new() { Clusters = 1000, Starts = 1, MaximumIterations = 1 };
        Assert.AreEqual("clustering.kmeans-capacity", ClusteringApplicationService.Validate(large, options).Issues.Single().Code);
        using var canceled = new CancellationTokenSource();
        canceled.Cancel();
        Assert.ThrowsException<OperationCanceledException>(() => ClusteringApplicationService.Run(large, options, canceled.Token));
    }


    [DataTestMethod]
    [DataRow(HierarchicalLinkageMethod.SingleLinkage)]
    [DataRow(HierarchicalLinkageMethod.Complete)]
    [DataRow(HierarchicalLinkageMethod.Average)]
    [DataRow(HierarchicalLinkageMethod.WeightedAverage)]
    public void UndefinedWorkingProfilesRefuseBeforeOutputAndRetainPhysicalRows(HierarchicalLinkageMethod linkage)
    {
        var input = Fixture([[1, 2], [99, 99], [2, 4], [3, 6]], ["001", "Excluded", "Ž", "Ž"]);
        input.Ranges[0].Rows[2][0] = SpreadsheetCellValue.BlankCell();
        var options = new ClusteringAnalysisOptions
        {
            Hierarchical = true, HasLabels = true, Missing = ClusterMissingValuePolicy.ListwiseDeletion,
            Clusters = 2, Linkage = linkage, Distance = HierarchicalDistanceMetric.Cosine,
            Standardization = ClusterStandardizationMode.ZScores
        };
        var cosine = RunFault(input, options);
        Assert.AreEqual("clustering.cosine-profile", cosine.Code);
        StringAssert.Contains(cosine.Message, "1: 15 (Ž)");
        Assert.IsFalse(cosine.Message.Contains("14"));
        options.Distance = HierarchicalDistanceMetric.Correlation;
        var correlation = RunFault(input, options);
        Assert.AreEqual("clustering.correlation-profile", correlation.Code);
        StringAssert.Contains(correlation.Message, "3: 13 (001), 15 (Ž), 16 (Ž)");
        options.Distance = HierarchicalDistanceMetric.Cosine;
        options.Standardization = ClusterStandardizationMode.RangeZeroToOne;
        StringAssert.Contains(RunFault(input, options).Message, "1: 13 (001)");
        options.Distance = HierarchicalDistanceMetric.Euclidean;
        var fit = Chart(Worker(input, options));
        Assert.AreEqual(3, fit.Series.Single(series => series.Id == "leaves").Points.Count);
        Capture("cl1-transformed-" + linkage, new { cosine.Message, Correlation = correlation.Message,
            Active = fit.Series.Single(series => series.Id == "leaves").Points.Select(point => point.SourceRow) });
    }

    [TestMethod]
    public void UndefinedRawProfilesAreDistinctFromValidZeroDistances()
    {
        var options = new ClusteringAnalysisOptions { Hierarchical = true, Clusters = 2, Plot = false,
            Linkage = HierarchicalLinkageMethod.SingleLinkage, Distance = HierarchicalDistanceMetric.Cosine };
        StringAssert.Contains(RunFault(Fixture([[0, 0], [1, 0], [0, 1]]), options).Message, "1: 13");
        Assert.AreEqual(1, FitHeight([[1, 0], [0, 1]], options));
        Assert.AreEqual(0, FitHeight([[1e-250, 2e-250], [2e-250, 4e-250]], options));
        options.Distance = HierarchicalDistanceMetric.Correlation;
        StringAssert.Contains(RunFault(Fixture([[2, 2, 2], [1, 2, 3], [3, 2, 1]]), options).Message, "1: 13");
        Assert.AreEqual(2, FitHeight([[1, 2, 3], [3, 2, 1]], options));
        Assert.AreEqual(0, FitHeight([[1, 2, 3], [3, 5, 7]], options));
        var one = RunFault(Fixture([[1], [2], [3]]), options);
        Assert.AreEqual("clustering.correlation-features", one.Code);
        StringAssert.Contains(one.Message, "3: 13, 14, 15");
        Assert.AreEqual(2, FitHeight([[1, 1 + Math.ScaleB(1, -52)], [1 + Math.ScaleB(1, -52), 1]], options));

        double[,] shared = { { 1, 0 }, { 0, 1 }, { 1, 1 } };
        var reusable = new HierarchicalClustering();
        reusable.dataInputs(shared);
        reusable.settingsInputs(HierarchicalLinkageMethod.SingleLinkage, HierarchicalDistanceMetric.Cosine);
        reusable.Fit();
        Assert.IsNotNull(reusable.Result);
        shared[0, 0] = 0;
        Assert.ThrowsException<UndefinedClusteringProfileException>(() => reusable.Fit());
        Assert.IsNull(reusable.Result);
        shared[0, 0] = 1;
        reusable.Fit();
        Assert.IsNotNull(reusable.Result);
        Assert.ThrowsException<ArgumentException>(() =>
            reusable.settingsInputs(HierarchicalLinkageMethod.SingleLinkage, HierarchicalDistanceMetric.Minkowski, double.NaN));
        Assert.IsNull(reusable.Result);
    }

    [DataTestMethod]
    [DataRow(0.1, 0d, 1000d, 0.1)]
    [DataRow(10d, 0d, 1000d, 10d)]
    [DataRow(3d, 4d, 1d, 7d)]
    [DataRow(3d, 4d, 2d, 5d)]
    [DataRow(1d, 1d, 0.5, 4d)]
    [DataRow(1e-200, 1e-200, 0.001, 1.07150860718625e101)]
    public void ScaledMinkowskiPreservesRepresentablePositiveDistances(double x, double y, double power, double expected)
    {
        var options = new ClusteringAnalysisOptions { Hierarchical = true, Clusters = 2, Plot = false,
            Linkage = HierarchicalLinkageMethod.SingleLinkage, Distance = HierarchicalDistanceMetric.Minkowski, MinkowskiPower = power };
        var measured = FitHeight([[0, 0], [x, y]], options);
        PositiveRatio(expected, measured);
        Capture("cl2-minkowski-" + x.ToString("R", CultureInfo.InvariantCulture) + "-" + power.ToString("R", CultureInfo.InvariantCulture),
            new { x, y, power, measured });
    }

    [TestMethod]
    public void ScaledDistancesPreserveOrdersAndRefuseUnrepresentableSquares()
    {
        var options = new ClusteringAnalysisOptions { Hierarchical = true, Clusters = 2, Plot = false,
            Linkage = HierarchicalLinkageMethod.SingleLinkage, Distance = HierarchicalDistanceMetric.Minkowski, MinkowskiPower = 1000 };
        var model = ClusteringApplicationService.Run(Fixture([[0], [.1], [.11]]), options).Hierarchical!;
        CollectionAssert.AreEqual(new[] { 2, 1 }, model.MergeLeftClusterIds);
        CollectionAssert.AreEqual(new[] { 3, 4 }, model.MergeRightClusterIds);
        PositiveRatio(.01, model.MergeHeights[0]);
        options.Distance = HierarchicalDistanceMetric.Euclidean;
        var small = FitHeight([[0, 0], [3e-200, 4e-200]], options);
        var large = FitHeight([[0, 0], [3e200, 4e200]], options);
        PositiveRatio(5e-200, small);
        PositiveRatio(5e200, large);
        options.Distance = HierarchicalDistanceMetric.SquaredEuclidean;
        StringAssert.Contains(RunFault(Fixture([[0, 0], [3e-200, 4e-200]]), options).Message, "representable");
        StringAssert.Contains(RunFault(Fixture([[0, 0], [3e200, 4e200]]), options).Message, "representable");
        options.Distance = HierarchicalDistanceMetric.Euclidean;
        Assert.AreEqual(5, FitHeight([[0, 0], [3, 4]], options));
        Capture("cl2-euclidean-orders", new { small, large, first = model.MergeHeights[0] });
    }

    [TestMethod]
    public void AngularDistanceIsRescalingInvariantAndResolvesSmallPositiveAngles()
    {
        var options = new ClusteringAnalysisOptions { Hierarchical = true, Clusters = 2, Plot = false,
            Linkage = HierarchicalLinkageMethod.Complete, Distance = HierarchicalDistanceMetric.Cosine };
        foreach (var scale in new[] { 1e-250, 1d, 1e250 })
        {
            Assert.AreEqual(1d, FitHeight([[scale, 0], [0, scale]], options));
            Assert.AreEqual(2d, FitHeight([[scale, 0], [-scale, 0]], options));
        }
        var near = FitHeight([[1, 0], [1, 1e-150]], options);
        PositiveRatio(5e-301, near);
        StringAssert.Contains(RunFault(Fixture([[1, 0], [1, 1e-200]]), options).Message, "representable");
        options.Distance = HierarchicalDistanceMetric.Correlation;
        foreach (var scale in new[] { 1e-250, 1d, 1e250 })
            PositiveRatio(1, FitHeight([[-scale, 0, scale], [scale, -2 * scale, scale]], options));
        Capture("cl2-angular-near", new { near });
    }

    [DataTestMethod]
    [DataRow(DendrogramOrientation.Top)]
    [DataRow(DendrogramOrientation.Bottom)]
    [DataRow(DendrogramOrientation.Left)]
    [DataRow(DendrogramOrientation.Right)]
    public void DendrogramHeightTicksStartAtLeafBaselineAndLabelsHaveTheirOwnSpace(DendrogramOrientation orientation)
    {
        var input = Fixture(Basic, ["Žltý dlhý názov pozorovania", "same", "same", "001", "E", "F"]);
        var options = new ClusteringAnalysisOptions { Hierarchical = true, HasLabels = true, Clusters = 2,
            Linkage = HierarchicalLinkageMethod.Complete, Distance = HierarchicalDistanceMetric.Euclidean, Orientation = orientation,
            HeightMode = DendrogramHeightMode.StepLevels };
        var chart = Chart(Worker(input, options));
        var side = orientation is DendrogramOrientation.Left or DendrogramOrientation.Right;
        var reflected = orientation is DendrogramOrientation.Left or DendrogramOrientation.Bottom;
        var axis = side ? chart.XAxis : chart.YAxis;
        Assert.AreEqual("Merge step", axis.Title);
        Assert.AreEqual(0d, reflected ? axis.Maximum : axis.Minimum);
        Assert.AreEqual(1d, axis.MajorUnit);
        var svg = PortableChartSvg.Render(chart)?.Svg;
        Assert.IsNotNull(svg);
        var xml = System.Xml.Linq.XDocument.Parse(svg);
        var tickNodes = xml.Descendants().Where(node => (string?)node.Attribute("data-role") == "dendrogram-height-tick").ToArray();
        var ticks = tickNodes.Select(node => Number(node, "data-id")).ToArray();
        CollectionAssert.AreEqual(new[] { 0d, 1, 2, 3, 4, 5 }, ticks);
        CollectionAssert.AreEqual(ticks.Select(tick => reflected ? -tick : tick).ToArray(),
            tickNodes.Select(node => Number(node, "data-source")).ToArray());
        var leafLabels = xml.Descendants().Where(node => (string?)node.Attribute("data-role") == "dendrogram-leaf-label").ToArray();
        Assert.AreEqual(6, leafLabels.Length);
        Assert.AreEqual(2, leafLabels.Count(node => (string?)node.Attribute("aria-label") == "same"));
        Assert.IsTrue(leafLabels.Any(node => (string?)node.Attribute("aria-label") == "Žltý dlhý názov pozorovania"));
        var labels = xml.Descendants().Single(node => (string?)node.Attribute("data-id") == "observation-labels");
        Assert.IsFalse(labels.Ancestors().Any(node => node.Attribute("clip-path") is not null));
        var leaves = chart.Series.Single(series => series.Id == "leaves").Points;
        var ns = xml.Root!.Name.Namespace;
        var clip = xml.Descendants(ns + "clipPath").Single().Element(ns + "rect")!;
        var x = Number(clip, "x") + 4;
        var y = Number(clip, "y") + 4;
        var width = Number(clip, "width") - 8;
        var height = Number(clip, "height") - 8;
        for (int i = 0; i < leafLabels.Length; i++)
        {
            Assert.AreEqual(leaves[i].ObservationKey, (string?)leafLabels[i].Attribute("data-source"));
            var text = leafLabels[i].Element(ns + "text")!;
            var fraction = (i + .5) / leaves.Count;
            // Serializing an SVG coordinate to .001 is the only rounding here.
            if (side)
            {
                Assert.AreEqual(y + height * fraction + 4, Number(text, "y"), .0005);
                Assert.AreEqual(reflected ? x + width + 12 : x - 12, Number(text, "x"), .0005);
            }
            else
            {
                Assert.AreEqual(x + width * fraction, Number(text, "x"), .0005);
                Assert.AreEqual(reflected ? y - 13 : y + height + 25, Number(text, "y"), .0005);
            }
        }

        static double Number(System.Xml.Linq.XElement node, string attribute) =>
            double.Parse(node.Attribute(attribute)!.Value, CultureInfo.InvariantCulture);
    }

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public void SplitTieWarnsWithoutPlotAndRetainsInclusiveHeightCut(bool permuted)
    {
        double[][] square = [[0, 0], [1, 0], [0, 1], [1, 1]];
        var input = Fixture(permuted ? new[] { square[3], square[0], square[2], square[1] } : square);
        var options = new ClusteringAnalysisOptions { Hierarchical = true, Clusters = 3, Plot = false,
            Linkage = HierarchicalLinkageMethod.Complete, Distance = HierarchicalDistanceMetric.SquaredEuclidean };
        var fit = ClusteringApplicationService.Run(input, options);
        Assert.IsTrue(fit.Output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Code == "clustering.tied-cut"));
        options.Plot = true;
        Assert.IsFalse(Chart(Worker(input, options)).Series.Any(series => series.Id == "cut"));
        options.Cut = HierarchicalMembershipDisplayMode.ByHeight;
        options.CutHeight = 1;
        var inclusive = ClusteringApplicationService.Run(input, options);
        Assert.AreEqual(2, inclusive.Hierarchical!.GetMembershipByHeight(1).Distinct().Count());
        Assert.IsTrue(Chart(inclusive.Output).Series.Any(series => series.Id == "cut"));
        options.CutHeight = -1;
        Assert.AreEqual("clustering.cut-height", RunFault(input, options).Code);
    }

    private static double FitHeight(double[][] points, ClusteringAnalysisOptions options) =>
        ClusteringApplicationService.Run(Fixture(points), options).Hierarchical!.MergeHeights[0];

    private static void PositiveRatio(double expected, double measured)
    {
        Assert.IsTrue(double.IsFinite(measured) && measured > 0);
        Assert.IsTrue(Math.Abs(measured / expected - 1) < 1e-12, $"{measured:R} vs {expected:R}");
    }

    private static OutputDiagnosticArtifact RunFault(SpreadsheetRangeSetData input, ClusteringAnalysisOptions options)
    {
        var document = MultivariateWorkerContract.Run(AnalysisIds.HierarchicalClustering, input, options, CancellationToken.None);
        return (OutputDiagnosticArtifact)document.Artifacts.Single();
    }

    private static void Capture(string name, object value)
    {
        var directory = Environment.GetEnvironmentVariable("BESH_CLUSTER_NUMERICAL_CAPTURE");
        if (!string.IsNullOrEmpty(directory))
            File.WriteAllText(Path.Combine(directory, name + ".json"), JsonSerializer.Serialize(value));
    }

    private static ChartDescription Chart(OutputDocument document) =>
        ChartDocumentProjection.Capture("clustering", document.Artifacts.OfType<OutputPlotArtifact>()).Charts.Single();

    private static object[,] Table(OutputDocument document, string id) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == id).Model.Values;

    private static OutputDocument Worker(SpreadsheetRangeSetData input, ClusteringAnalysisOptions options)
    {
        var request = MultivariateWorkerContract.Prepare(input, options);
        var decoded = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
        var document = MultivariateWorkerContract.Compute(decoded);
        var fault = document.Artifacts.OfType<OutputDiagnosticArtifact>().FirstOrDefault(d => d.Severity == OutputDiagnosticSeverity.Fault);
        Assert.IsNull(fault, fault?.Message);
        return PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document));
    }

    private static SpreadsheetRangeSetData Fixture(double[][] features, string[]? labels = null, double[][]? centers = null)
    {
        var cells = features.Select(row => row.Select(value => SpreadsheetCellValue.NumberCell(value)).ToList()).ToList();
        cells.Insert(0, features[0].Select(_ => SpreadsheetCellValue.TextCell("duplicate")).ToList());
        var ranges = new List<SpreadsheetRangeData> { Range(12, 6, cells) };
        if (labels is not null) ranges.Add(Range(13, 4, labels.Select(label => new List<SpreadsheetCellValue>
        { SpreadsheetCellValue.TextCell(label) }).ToList()));
        if (centers is not null) ranges.Add(Range(27, 11,
            centers.Select(row => row.Select(value => SpreadsheetCellValue.NumberCell(value)).ToList()).ToList()));
        return new SpreadsheetRangeSetData { Ranges = ranges };
    }

    private static SpreadsheetRangeData Range(int row, int column, List<List<SpreadsheetCellValue>> cells) => new()
    {
        WorkbookId = "test-workbook", WorkbookName = "=Mária's Source.xlsx", WorksheetId = "sheet-offset", WorksheetName = "Offset data",
        Address = $"{SpreadsheetRangeAddress.ColumnLetters(column)}{row}:" +
                  $"{SpreadsheetRangeAddress.ColumnLetters(column + cells[0].Count - 1)}{row + cells.Count - 1}",
        StartRow = row, StartColumn = column, RowCount = cells.Count, ColumnCount = cells[0].Count, Rows = cells
    };
}
