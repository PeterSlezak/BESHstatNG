using System.Buffers;
using System.Text;
using System.Text.Json;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class DistributionCurveTests
{
    private static OutputDocument Curves(string id, GroupedNumericData input, DistributionCurveOptions options)
    {
        var result = SharedAnalysisApplicationService.RunDocument(id, input, options);
        Assert.AreEqual(0, result.Faults.Count, string.Join("; ", result.Faults.Select(f => f.Message)));
        var document = OutputDocument.FromPreparedAnalysis(result);
        var packet = DistributionCurveWorkerContract.Prepare(input, options);
        var transported = DistributionCurveWorkerContract.Compute(DistributionCurveWorkerContract.DecodeFragments(
            new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(packet.EncodeStandalone()))));
        Assert.AreEqual(PortableOutputCodec.WriteDocument(document), PortableOutputCodec.WriteDocument(transported));
        return transported;
    }

    private static ChartDescription Chart(OutputDocument output, string reference, bool available = true)
    {
        var plot = output.Artifacts.OfType<OutputPlotArtifact>().Single(p => p.ReferenceKey == reference);
        var chart = ChartDocumentProjection.Capture("curve-tests", [plot]).Charts.Single();
        Assert.AreEqual(available, chart.Availability == ChartAvailability.Available, chart.Diagnostic);
        return chart;
    }

    private static void Witness(OutputDocument output, ChartDescription chart, string name, object expected)
    {
        var frame = PortableOutputCodec.WriteChartDocument(new ChartDocument("witness", [chart])).Single();
        Assert.AreEqual(frame, PortableOutputCodec.WriteChartDocument(PortableOutputCodec.ReadChartDocument([frame])).Single());
        var document = PortableOutputCodec.WriteDocument(output);
        Assert.AreEqual(document, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(document)));
        var svg = PortableChartSvg.Render(chart)!;
        Assert.IsNotNull(svg, chart.Id);
        if (Environment.GetEnvironmentVariable("BESH_1004_A_CAPTURE") is not { } directory) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, name + ".jsonl"), frame + "\n");
        File.WriteAllText(Path.Combine(directory, name + ".document.json"), document);
        File.WriteAllText(Path.Combine(directory, name + ".svg"), svg.Svg);
        File.WriteAllText(Path.Combine(directory, name + ".expected.json"), JsonSerializer.Serialize(expected));
    }

    private static double[] X(ChartSeries series) => series.Points.Select(p => p.X!.Value).ToArray();
    private static double[] Y(ChartSeries series) => series.Points.Select(p => p.Y!.Value).ToArray();

    [TestMethod]
    public void EmpiricalJumpsAreAlreadyExpandedAndBindAtTheirTrueAbscissae()
    {
        var options = new DistributionCurveOptions(SpreadsheetAnalysisKind.CumulativeDistributionPlot)
        {
            Mode = CumulativeDistributionPlotMode.EmpiricalOnly,
            YScale = CumulativeDistributionYScale.Probability, ExtendEmpirical = false
        };
        var output = Curves(AnalysisIds.CumulativeDistributionPlot, new GroupedNumericData(["A"], [[1, 1, 2, 4]]), options);
        var chart = Chart(output, "cdf-curve");
        double[] x = [1, 1, 2, 2, 4, 4], y = [0, .5, .5, .75, .75, 1];
        Assert.AreEqual(ChartConnection.Straight, chart.Series[0].Connection);
        CollectionAssert.AreEqual(x, X(chart.Series[0]));
        CollectionAssert.AreEqual(y, Y(chart.Series[0]));
        var native = PortableWorksheetCharts.Compose(chart, true);
        Assert.IsNotNull(native);
        CollectionAssert.AreEqual(x, native.Series[0].X);
        CollectionAssert.AreEqual(y, native.Series[0].Y);
        Witness(output, chart, "ecdf", new { x, y, input = new[] { 1, 1, 2, 4 } });

        var (target, _, _) = MixedChartPublicationTests.Output(output);
        var config = OfficePreferenceTests.Snapshot().ToData();
        config.WorksheetOutputCells = "1";
        var wire = OutputPlanPresentation.Prepare(output, target.ToTarget(), .05, PreferenceSnapshot.Normalize(config).Snapshot,
            false, out var prefix);
        Assert.IsNotNull(prefix.FirstOmittedTable);
        var plan = PortableWorksheetCharts.Prepare(prefix, target, wire, "curve-extract",
            new("workbook.ok", "OfficeOnline", false, true, true), 0, true, null, ChartPlacement.Below, default);
        Assert.AreEqual("office.png", plan.Plots.Single().Renderer);
        Assert.AreEqual(chart.ArtifactId, plan.Plots.Single().ArtifactId);
        Assert.AreEqual(1, wire.Tables.Sum(table => table.Cells.Count));
    }

    [TestMethod]
    public void CdfAppearanceReplansLinkedDrawingWithoutChangingPreparedCoordinates()
    {
        var options = new DistributionCurveOptions(SpreadsheetAnalysisKind.CumulativeDistributionPlot)
        {
            Mode = CumulativeDistributionPlotMode.EmpiricalOnly,
            ExtendEmpirical = false
        };
        var draft = new DistributionCurveDraft(options);
        Assert.AreEqual(new CdfWorksheetAppearance(), draft.Appearance);
        var changed = 0;
        var refit = 0;
        draft.AppearanceChanged += () => changed++;
        draft.Changed += () => refit++;
        Assert.IsTrue(draft.SetDimension(true, "640"));
        Assert.IsTrue(draft.SetDimension(false, "360"));
        Assert.IsFalse(draft.SetDimension(true, "5001"));
        draft.SetGridlines(true, false);
        draft.SetGridlines(false, true);
        Assert.AreEqual(4, changed);
        Assert.AreEqual(0, refit);

        var output = Curves(AnalysisIds.CumulativeDistributionPlot, new GroupedNumericData(["A"], [[1, 1, 2, 4]]), options);
        var (target, plan, prefix) = MixedChartPublicationTests.Output(output);
        var route = PortableWorksheetCharts.Prepare(prefix, target, plan, "cdf-layout",
            new("workbook.ok", "OfficeOnline", true, true, true),
            10000, false, null, ChartPlacement.Below, default, cdfAppearance: draft.Appearance);
        var native = route.Plots.Single();
        Assert.AreEqual("office.xy", native.Renderer);
        Assert.IsTrue(native.SizeInPoints);
        Assert.AreEqual((640d, 360d), (native.Width, native.Height));
        Assert.AreEqual(false, native.Scatter!.HorizontalGridlines);
        Assert.AreEqual(true, native.Scatter.VerticalGridlines);
        CollectionAssert.AreEqual(new[] { 1d, 1d, 2d, 2d, 4d, 4d }, native.Scatter.Series.Single().X);
        var image = PortableChartSvg.Render(Chart(output, "cdf-curve"), draft.Appearance)!;
        Assert.AreEqual((640d, 360d), (image.Width, image.Height));
        StringAssert.Contains(image.Svg, "viewBox=\"0 0 640 360\"");
        StringAssert.Contains(image.Svg, "transform=\"scale(");
        Assert.IsTrue(image.SizeInPoints);
        Assert.AreEqual((640d, 360d), ChartViewport.WorksheetPoints(native));
        draft.ResetDimensions();
        Assert.AreEqual(new CdfWorksheetAppearance(720, 440, false, true), draft.Appearance);
        Assert.AreEqual(5, changed);
        Assert.AreEqual(0, refit);
    }

    [TestMethod]
    public void FitFailureRetainsConstantEmpiricalSeriesAndGroupIdentity()
    {
        var options = new DistributionCurveOptions(SpreadsheetAnalysisKind.CumulativeDistributionPlot)
        {
            AllCurvesInLegend = true, ExtendEmpirical = false,
            ShowPercentileLines = true, ShowPercentileLabels = true, PercentilesText = "75; 25; 25"
        };
        var output = Curves(AnalysisIds.CumulativeDistributionPlot, new GroupedNumericData(["Å", "Å"], [[-1, -1], [-3, -1, 0, 7]]), options);
        var chart = Chart(output, "cdf-curve");
        var observed = chart.Series.Where(s => s.Role == ChartSeriesRole.Observation).ToArray();
        CollectionAssert.AreEqual(new[] { "group-0", "group-1" }, observed.Select(s => s.GroupKey).ToArray());
        CollectionAssert.AreEqual(new[] { -1d, -1d }, X(observed[0]));
        CollectionAssert.AreEqual(new[] { 0d, 100d }, Y(observed[0]));
        Assert.AreEqual("group-1", chart.Series.Single(s => s.Role == ChartSeriesRole.Fit).GroupKey);
        Assert.AreEqual(4, chart.Series.Count(s => s.Points.Any(p => p.Label is not null)));
        Assert.IsNull(PortableWorksheetCharts.Compose(chart, true)); // editable XY has no text labels per point
        Assert.IsTrue(output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Code == "cdf.fit-unavailable"));
    }

    [TestMethod]
    public void RocUsesClassChoiceDirectionTiesAndPublishedChanceVertices()
    {
        var input = new GroupedNumericData(["Present", "Absent"], [[.9, .7, .4], [.7, .3]]);
        var options = new DistributionCurveOptions(SpreadsheetAnalysisKind.RocCurve) { DescriptiveStatistics = false };
        var output = Curves(AnalysisIds.RocCurve, input, options);
        var chart = Chart(output, "roc-curve");
        double[] x = [1, .5, .5, 0, 0], y = [1, 1, 2d / 3, 1d / 3, 0];
        CollectionAssert.AreEqual(x, X(chart.Series[0]));
        CollectionAssert.AreEqual(y, Y(chart.Series[0]));
        var pairs = input.Groups[0].SelectMany(p => input.Groups[1].Select(n => p > n ? 1 : p == n ? .5 : 0));
        Assert.AreEqual(.75, pairs.Average());
        Assert.AreEqual(.75, Integrate(chart.Series[0]), 1e-15);
        CollectionAssert.AreEqual(new[] { 0d, 1d }, X(chart.Series[1]));
        CollectionAssert.AreEqual(new[] { 0d, 1d }, Y(chart.Series[1]));
        var native = PortableWorksheetCharts.Compose(chart, true);
        Assert.IsNotNull(native);
        CollectionAssert.AreEqual(x, native.Series[0].X);
        CollectionAssert.AreEqual(y, native.Series[0].Y);
        Witness(output, chart, "roc", new { x, y, auc = .75, input = input.Groups });

        options.LowerScoresPositive = true;
        var reversed = Chart(Curves(AnalysisIds.RocCurve, input, options), "roc-curve");
        Assert.AreEqual(.25, Integrate(reversed.Series[0]), 1e-15);
        options.LowerScoresPositive = false;
        options.PositiveGroupIndex = 1;
        var swapped = Chart(Curves(AnalysisIds.RocCurve, input, options), "roc-curve");
        Assert.AreEqual("Absent", swapped.Series[0].GroupLabel);
        Assert.AreEqual(.25, Integrate(swapped.Series[0]), 1e-15);
    }

    [TestMethod]
    public void RocWorksheetHandlesOnePerClassExtremeThresholdsAndLargeTiedClasses()
    {
        var tied = RocDataCore.ComputeForWorksheet([[3, 3], [3, 3, 3]]);
        Assert.AreEqual(.5, tied.Auc);
        CollectionAssert.AreEqual(new[] { 1d, 0 }, tied.FalsePositiveRate);
        CollectionAssert.AreEqual(new[] { 1d, 0 }, tied.Sensitivity);
        var next = Math.BitDecrement(double.MaxValue);
        var perfect = RocDataCore.ComputeForWorksheet([[double.MaxValue], [next]]);
        Assert.AreEqual(1d, perfect.Auc);
        Assert.AreEqual(double.MaxValue, perfect.Cutoffs[0]);
        Assert.IsTrue(double.IsNaN(perfect.Cutoffs[1]));
        Assert.IsNull(perfect.DeLongInterval);
        CollectionAssert.AreEqual(new[] { 1d, 0, 0 }, perfect.FalsePositiveRate);
        CollectionAssert.AreEqual(new[] { 1d, 1, 0 }, perfect.Sensitivity);
        Assert.ThrowsException<ArgumentException>(() => RocDataCore.ComputeForWorksheet([[3], []]));
        double[] largePositive = Enumerable.Repeat(1d, 50_000).ToArray();
        double[] largeNegative = Enumerable.Repeat(0d, 50_000).ToArray();
        var large = RocDataCore.ComputeForWorksheet([largePositive, largeNegative]);
        Assert.AreEqual(1d, large.Auc);
        Assert.AreEqual(1d, large.DeLongInterval.Estimate);
    }

    private static double Integrate(ChartSeries s) => Enumerable.Range(1, s.Points.Count - 1).Sum(i =>
        (s.Points[i - 1].X!.Value - s.Points[i].X!.Value) * (s.Points[i - 1].Y!.Value + s.Points[i].Y!.Value) / 2);

    [TestMethod]
    [DataRow(NormalPlotScore.Blom, NormalPlotReference.SPSS, -1.0973881043774225, 1.8761796623226898)]
    [DataRow(NormalPlotScore.Blom, NormalPlotReference.OLS, -0.9562102134080254, 1.6435379957931453)]
    [DataRow(NormalPlotScore.Blom, NormalPlotReference.RQuartiles, -1.3649266025840727, 2.2748776709734546)]
    [DataRow(NormalPlotScore.Rankit, NormalPlotReference.SPSS, -1.0973881043774225, 1.8761796623226898)]
    [DataRow(NormalPlotScore.Rankit, NormalPlotReference.OLS, -1.019513537696431, 1.7530446885822404)]
    [DataRow(NormalPlotScore.Rankit, NormalPlotReference.RQuartiles, -1.4249494939380742, 2.3749158232301237)]
    [DataRow(NormalPlotScore.VanDerWaerden, NormalPlotReference.SPSS, -1.0973881043774225, 1.8761796623226898)]
    [DataRow(NormalPlotScore.VanDerWaerden, NormalPlotReference.OLS, -0.8178576653872384, 1.4043023151192597)]
    [DataRow(NormalPlotScore.VanDerWaerden, NormalPlotReference.RQuartiles, -1.214081550352947, 2.0234692505882452)]
    public void QqUsesStoredRanksReferenceAndSignedVerticalDifferences(NormalPlotScore score, NormalPlotReference reference,
        double referenceLower, double referenceUpper)
    {
        double[] unsorted = [4, -1, 9, -3, -1, 2, 0], sorted = [-3, -1, -1, 0, 2, 4, 9];
        int[] sourceOrder = [3, 1, 4, 6, 5, 0, 2];
        double[] scores = score switch
        {
            NormalPlotScore.Blom => [-1.3644887481703283, -.5443409149356105, -.5443409149356105, 0,
                .3529339861269166, .7582925569911515, 1.3644887481703285],
            NormalPlotScore.Rankit => [-1.4652337926855223, -.5659488219328631, -.5659488219328631, 0,
                .3661063568005697, .7916386077433746, 1.4652337926855223],
            _ => [-1.1503493803760079, -.4887764111146694, -.4887764111146694, 0,
                .31863936396437514, .6744897501960817, 1.1503493803760079]
        };
        var sources = unsorted.Select((_, i) => new UnivariateObservationSource(0, i, 2 + i, 1,
            11 + i, 1, "book", "sheet", "Sheet", "A10:A17"));
        var options = new DistributionCurveOptions(SpreadsheetAnalysisKind.NormalPlot)
        {
            ScoreMethod = score, ReferenceMethod = reference, Detrended = true, DescriptiveStatistics = false
        };
        var output = Curves(AnalysisIds.NormalPlot, new SourcedGroupedNumericData(["Meranie"], [unsorted], sources), options);
        var qq = Chart(output, "normal-qq");
        var de = Chart(output, "detrended-normal-qq");
        CollectionAssert.AreEqual(sorted, X(qq.Series[0]));
        CollectionAssert.AreEqual(sorted, X(de.Series[0]));
        CollectionAssert.AreEqual(sourceOrder.Select(i => (int?)(i + 11)).ToArray(), qq.Series[0].Points.Select(p => p.SourceRow).ToArray());
        CollectionAssert.AreEqual(qq.Series[0].Points.Select(p => p.ObservationKey).ToArray(), de.Series[0].Points.Select(p => p.ObservationKey).ToArray());
        const double tolerance = 5e-8;
        var offsets = sorted.Select((value, i) => scores[i] - (referenceLower + (referenceUpper - referenceLower) * (value + 3) / 12)).ToArray();
        for (var i = 0; i < sorted.Length; i++)
        {
            Assert.AreEqual(scores[i], qq.Series[0].Points[i].Y!.Value, tolerance);
            Assert.AreEqual(offsets[i], de.Series[0].Points[i].Y!.Value, tolerance);
        }
        CollectionAssert.AreEqual(new[] { -3d, 9d }, X(qq.Series[1]));
        Assert.AreEqual(referenceLower, Y(qq.Series[1])[0], tolerance);
        Assert.AreEqual(referenceUpper, Y(qq.Series[1])[1], tolerance);
        CollectionAssert.AreEqual(new[] { 0d, 0d }, Y(de.Series[1]));
        Assert.IsNotNull(PortableWorksheetCharts.Compose(qq, true));
        Assert.IsNotNull(PortableWorksheetCharts.Compose(de, true));
        if (score == NormalPlotScore.Blom && reference == NormalPlotReference.OLS)
        {
            Witness(output, qq, "normal-qq", new { unsorted, sorted, scores, referenceLower, referenceUpper, sourceOrder });
            Witness(output, de, "detrended-normal-qq", new { unsorted, sorted, offsets, sourceOrder });
        }
    }

    [TestMethod]
    public void NormalPlotRespectsIndependentSelectionsAndConstantData()
    {
        var options = new DistributionCurveOptions(SpreadsheetAnalysisKind.NormalPlot);
        var group = new GroupedNumericData(["Ties"], [[4, 4, 4]]);
        Assert.IsTrue(options.Ordinary);
        Assert.IsFalse(options.Detrended);
        Assert.AreEqual(ChartAvailability.ScientificUnavailable, Chart(Curves(AnalysisIds.NormalPlot, group, options), "normal-qq", false).Availability);
        options.Ordinary = false;
        options.Detrended = true;
        Assert.AreEqual(ChartAvailability.ScientificUnavailable, Chart(Curves(AnalysisIds.NormalPlot, group, options), "detrended-normal-qq", false).Availability);
        options.Detrended = false;
        Assert.AreEqual(0, Curves(AnalysisIds.NormalPlot, group, options).Artifacts.OfType<OutputPlotArtifact>().Count());
        options.DescriptiveStatistics = false;
        Assert.ThrowsException<ArgumentException>(() => options.Validate());
    }

    [TestMethod]
    public void RocDraftKeepsTheExplicitPositiveClassDuringRunReacquisition()
    {
        using var draft = new DistributionCurveDraft(new DistributionCurveOptions(SpreadsheetAnalysisKind.RocCurve));
        var input = new GroupedNumericData(["A", "B"], [[.9, .7, .4], [.7, .3]]);
        draft.CaptureInput(input);
        draft.Update(o => o.PositiveGroupIndex = 1);
        draft.CaptureInput(null); // Run clears its transient admitted groups before pinning the input again.
        draft.CaptureInput(input);
        var options = (DistributionCurveOptions)draft.Snapshot();
        var chart = Chart(Curves(AnalysisIds.RocCurve, input, options), "roc-curve");
        Assert.AreEqual("B", chart.Series[0].GroupLabel);
        Assert.AreEqual(.25, Integrate(chart.Series[0]), 1e-15);
        draft.InvalidateInput(); // A deliberate source change resets the initial class choice.
        Assert.AreEqual(0, ((DistributionCurveOptions)draft.Snapshot()).PositiveGroupIndex);
    }

    [TestMethod]
    public void RankitQuartileReferenceKeepsTablesWhenTwoObservationsCannotSupplyALine()
    {
        var input = new GroupedNumericData(["Pair"], [[-1, 2]]);
        var options = new DistributionCurveOptions(SpreadsheetAnalysisKind.NormalPlot)
        {
            ScoreMethod = NormalPlotScore.Rankit, ReferenceMethod = NormalPlotReference.RQuartiles, Detrended = true,
            DescriptiveStatistics = false
        };
        var output = Curves(AnalysisIds.NormalPlot, input, options);
        Chart(output, "normal-qq", false);
        Chart(output, "detrended-normal-qq", false);
        Assert.IsTrue(output.Artifacts.OfType<OutputTableArtifact>().Any());
    }

    [TestMethod]
    public void KsChartUsesBothSidesOfEveryJumpAndTheStoredWitnesses()
    {
        var input = new GroupedNumericData(["A"], [[1, 1, 2, 4]]);
        var options = new NormalityAnalysisOptions(.05, false, false,
            new KolmogorovSmirnovNormalityOptions(KolmogorovSmirnovNormalityMode.FixedNormal, 0, 1));
        var output = NormalityWorkerContract.Compute(NormalityWorkerContract.Decode(NormalityWorkerContract.Capture(input, options)));
        var chart = Chart(output, "kolmogorov-smirnov");
        var ecdf = chart.Series.First();
        CollectionAssert.AreEqual(new[] { 1d, 1, 2, 2, 4, 4 }, X(ecdf)[1..^1]);
        CollectionAssert.AreEqual(new[] { 0d, .5, .5, .75, .75, 1 }, Y(ecdf)[1..^1]);
        var dMinus = chart.Series.Single(s => s.Id == "d-minus");
        CollectionAssert.AreEqual(new[] { 1d, 1d }, X(dMinus));
        Assert.AreEqual(0d, Y(dMinus)[0]);
        Assert.AreEqual(.8413447460685429, Y(dMinus)[1], 5e-8);
        Assert.IsTrue(chart.Warnings.Any(w => w.Key == "ks.ties"));
        Assert.IsNotNull(PortableWorksheetCharts.Compose(chart, true));
        Witness(output, chart, "fixed-ks", new { input = input.Groups, mean = 0, standardDeviation = 1, dMinus = .8413447460685429 });
    }
}
