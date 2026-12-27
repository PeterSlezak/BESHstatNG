using System.Text.Json;
using System.Xml.Linq;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class DistributionChartTests
{
    private static readonly double[] A = [0, 0, 1, 2, 2, 4], B = [0, 1, 1, 1, 2, 3, 4, 4];
    private static GroupedNumericData Samples(double[][] data, params string[] labels) => new(labels, data);

    private static OutputDocument Run(string id, SpreadsheetAnalysisInput input, SpreadsheetAnalysisOptions options)
    {
        var result = SharedAnalysisApplicationService.RunDocument(id, input, options);
        Assert.AreEqual(0, result.Faults.Count, string.Join("; ", result.Faults.Select(f => f.Message)));
        return OutputDocument.FromPreparedAnalysis(result);
    }

    private static ChartDescription Chart(OutputDocument output, string reference)
    {
        var plot = output.Artifacts.OfType<OutputPlotArtifact>().Single(p => p.ReferenceKey == reference);
        var chart = ChartDocumentProjection.Capture("distribution-tests", [plot]).Charts.Single();
        Assert.AreEqual(ChartAvailability.Available, chart.Availability, chart.Diagnostic);
        return chart;
    }

    private static void Witness(OutputDocument output, ChartDescription chart, string name, object expected)
    {
        var frame = PortableOutputCodec.WriteChartDocument(new ChartDocument("witness", [chart])).Single();
        Assert.AreEqual(frame, PortableOutputCodec.WriteChartDocument(PortableOutputCodec.ReadChartDocument([frame])).Single());
        var document = PortableOutputCodec.WriteDocument(output);
        Assert.AreEqual(document, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(document)));
        var preview = PortableChartSvg.Render(chart);
        Assert.IsNotNull(preview, chart.Id);
        var xml = XDocument.Parse(preview.Svg);
        Assert.AreEqual("img", xml.Root!.Attribute("role")?.Value);
        Assert.IsTrue(xml.Descendants().Any(n => n.Name.LocalName == "desc"));
        var evidence = Environment.GetEnvironmentVariable("BESH_DISTRIBUTION_CAPTURE");
        if (evidence is null) return;
        Directory.CreateDirectory(evidence);
        File.WriteAllText(Path.Combine(evidence, name + ".jsonl"), frame + "\n");
        File.WriteAllText(Path.Combine(evidence, name + ".document.json"), document);
        File.WriteAllText(Path.Combine(evidence, name + ".svg"), preview.Svg);
        File.WriteAllText(Path.Combine(evidence, name + ".expected.json"), JsonSerializer.Serialize(expected));
    }

    [TestMethod]
    public void FixedEdgesPreserveRightEndpointsZeroBinsAndDenominators()
    {
        double[] edges = [-.5, .5, 1.5, 2.5, 3.5, 4.5];
        int[] Count(double[] samples)
        {
            var counts = new int[edges.Length - 1];
            foreach (var value in samples) counts[HistogramBinningCore.FindBin(value, edges)]++;
            return counts;
        }
        CollectionAssert.AreEqual(new[] { 2, 1, 2, 0, 1 }, Count(A));
        CollectionAssert.AreEqual(new[] { 1, 3, 1, 1, 2 }, Count(B));
        Assert.AreEqual(1, Count(A).Sum(n => n / 6d), 2e-16);
        Assert.AreEqual(1, Count(B).Sum(n => n / 8d), 2e-16);
        Assert.AreEqual(0, HistogramBinningCore.FindBin(edges[0], edges));
        Assert.AreEqual(4, HistogramBinningCore.FindBin(edges[^1], edges));
        Assert.ThrowsException<ArgumentOutOfRangeException>(() => HistogramBinningCore.FindBin(Math.BitDecrement(edges[0]), edges));
        Assert.ThrowsException<ArgumentOutOfRangeException>(() => HistogramBinningCore.FindBin(Math.BitIncrement(edges[^1]), edges));
        for (int i = 1; i < edges.Length - 1; i++)
        {
            Assert.AreEqual(i - 1, HistogramBinningCore.FindBin(Math.BitDecrement(edges[i]), edges));
            Assert.AreEqual(i, HistogramBinningCore.FindBin(edges[i], edges));
            Assert.AreEqual(i, HistogramBinningCore.FindBin(Math.BitIncrement(edges[i]), edges));
        }
    }

    [TestMethod]
    public void AutomaticMannWhitneyBindsPooledPreparedPercentagesInSampleOrder()
    {
        var result = Run(AnalysisIds.MannWhitney, Samples([A, B], "Ž", "Ž"),
            new MannWhitneyOptions(includeShift: false, includeDescriptive: true, includeBoxPlot: true));
        var chart = Chart(result, "mann-whitney-comparative-histogram");
        // Pooled Q1=1 and Q3=3 by the existing rank rule. Width=4/cbrt(14).
        // Round(4/width)=2 target bins, then the pretty step of 2 gives edges 0,2,4.
        double[] edgePairs = [0, 2, 2, 4];
        foreach (var series in chart.Series) CollectionAssert.AreEqual(edgePairs, series.Points.Select(p => p.X!.Value).ToArray());
        CollectionAssert.AreEqual(new[] { 50d, 50, 50, 50 }, chart.Series[0].Points.Select(p => p.Y!.Value).ToArray());
        CollectionAssert.AreEqual(new[] { -50d, -50, -50, -50 }, chart.Series[1].Points.Select(p => p.Y!.Value).ToArray());
        CollectionAssert.AreEqual(new[] { "Ž", "Ž" }, chart.Series.Select(s => s.Name).ToArray());
        CollectionAssert.AreEqual(new[] { "group-0", "group-1" }, chart.Series.Select(s => s.GroupKey).ToArray());
        var native = PortableWorksheetCharts.ComposeColumns(chart);
        Assert.IsNotNull(native);
        Assert.AreEqual(100, native.Columns!.Overlap);
        Assert.AreEqual(30, native.Columns.GapWidth);
        CollectionAssert.AreEqual(new[] { "1", "3" }, native.Columns.Labels);
        Assert.AreEqual(12, native.HelperPositions);
        Witness(result, chart, "mann-whitney", new { edges = edgePairs, counts = new[] { new[] { 3, 3 }, new[] { 4, 4 } }, n = new[] { 6, 8 } });
    }

    [TestMethod]
    public void UnequalWidthsAndNormalOverlayUseExplicitSvgIntervals()
    {
        double[] values = [-4, -2, -1, 0, 1, 3, 4, 8, 15];
        var input = Samples([values], "Meranie");
        var options = new DistributionPlotOptions(SpreadsheetAnalysisKind.Histogram)
        { HistogramBox = false, NormalOverlay = true, PrettyBreaks = false };
        var result = Run(AnalysisIds.Histogram, input, options);
        var chart = Chart(result, "histogram");
        Assert.IsNull(PortableWorksheetCharts.ComposeColumns(chart));
        var core = HistogramPlotDataCore.Compute(values, true, "(Sturges)", false, false);
        var bars = chart.Series.Single(s => s.Connection == ChartConnection.HistogramBins);
        var curve = chart.Series.Single(s => s.Id == "normal");
        CollectionAssert.AreEqual(core.NormalX, curve.Points.Select(p => p.X!.Value).ToArray());
        CollectionAssert.AreEqual(core.NormalY, curve.Points.Select(p => p.Y!.Value).ToArray());
        CollectionAssert.AreEqual(core.Frequencies.Select(x => (double)x).ToArray(),
            bars.Points.Where((_, i) => i % 2 == 0).Select(p => p.Y!.Value).ToArray());
        var unequal = new ChartDescription("unequal", "unequal", "histogram", "Histogram", "Histogram", "", "Unequal intervals",
            ChartKind.XY, ChartAvailability.Available, new(ChartScale.Linear, minimum: 0, maximum: 3),
            new(ChartScale.Linear, minimum: 0, maximum: 5), [new("bins", "Counts", ChartSeriesRole.Unspecified,
                ChartConnection.HistogramBins, ChartMarker.NoMarker, [new(0, 2), new(1, 2), new(1, 4), new(3, 4)])]);
        Assert.IsNull(PortableWorksheetCharts.ComposeColumns(unequal));
        var rectangles = XDocument.Parse(PortableChartSvg.Render(unequal)!.Svg).Descendants()
            .Where(n => n.Name.LocalName == "rect" && n.Attribute("fill")?.Value == "#1e5d91").ToArray();
        CollectionAssert.AreEqual(new[] { "212", "424" }, rectangles.Select(r => r.Attribute("width")!.Value).ToArray());
        options.HistogramBox = true;
        var withStrip = Chart(Run(AnalysisIds.Histogram, input, options), "histogram");
        Assert.IsTrue(withStrip.YAxis.Minimum < 0);
        var svg = XDocument.Parse(PortableChartSvg.Render(withStrip)!.Svg);
        var frequencyLabels = svg.Descendants().Where(n => n.Name.LocalName == "text" && n.Attribute("x")?.Value == "100")
            .Select(n => double.Parse(n.Value, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        Assert.IsTrue(frequencyLabels.Length >= 2 && frequencyLabels[0] == 0 && frequencyLabels.Skip(1).All(value => value > 0));
        Witness(result, chart, "ordinary-overlay", new { edges = core.ClassificationEdges, counts = core.Frequencies });
    }

    [DataTestMethod]
    [DataRow(CategoricalHistogramPlotType.BarsWithLegend, CategoricalHistogramComparativeOrientation.Vertical, "ColumnClustered")]
    [DataRow(CategoricalHistogramPlotType.StackedBar, CategoricalHistogramComparativeOrientation.Vertical, "ColumnStacked")]
    [DataRow(CategoricalHistogramPlotType.DifferentSampleSizes, CategoricalHistogramComparativeOrientation.Vertical, "ColumnClustered")]
    [DataRow(CategoricalHistogramPlotType.Comparative, CategoricalHistogramComparativeOrientation.Horizontal, "BarClustered")]
    public void GroupedHistogramsKeepIdenticalNamesSeparate(CategoricalHistogramPlotType mode,
        CategoricalHistogramComparativeOrientation orientation, string chartType)
    {
        var result = Run(AnalysisIds.CategoricalHistogram, Samples([A, B], "Žltá", "Žltá"),
            new DistributionPlotOptions(SpreadsheetAnalysisKind.CategoricalHistogram) { GroupedMode = mode, ComparativeOrientation = orientation });
        var chart = Chart(result, "categorical-histogram");
        CollectionAssert.AreEqual(new[] { "group-0", "group-1" }, chart.Series.Select(s => s.GroupKey).ToArray());
        CollectionAssert.AreEqual(new[] { "Žltá", "Žltá" }, chart.Series.Select(s => s.GroupLabel).ToArray());
        var native = PortableWorksheetCharts.ComposeColumns(chart);
        Assert.IsNotNull(native);
        Assert.AreEqual(chartType, native.Columns!.Type);
        Witness(result, chart, "grouped-" + mode, new { groupSizes = new[] { 6, 8 }, mode = mode.ToString(), orientation = orientation.ToString() });
    }

    [TestMethod]
    public void LabelsAreTypedOrderedAndInertInBothRoutes()
    {
        var input = new SpreadsheetRangeData
        {
            WorksheetName = "Mária's ž", Address = "A1:A6", StartRow = 1, StartColumn = 1, RowCount = 6, ColumnCount = 1,
            Rows = [[SpreadsheetCellValue.TextCell("Label")], [SpreadsheetCellValue.TextCell("=Ž")],
                [SpreadsheetCellValue.NumberCell(1)], [SpreadsheetCellValue.TextCell("1")],
                [SpreadsheetCellValue.TextCell("=Ž")], [SpreadsheetCellValue.BlankCell()]]
        };
        var result = Run(AnalysisIds.CategoricalHistogram, input,
            new DistributionPlotOptions(SpreadsheetAnalysisKind.CategoricalHistogram) { DiscreteFrequencies = true });
        var chart = Chart(result, "category-frequencies");
        CollectionAssert.AreEqual(new[] { "=Ž", "1", "1" }, chart.XAxis.Categories.Select(c => c.Text).ToArray());
        Assert.AreEqual(3, chart.XAxis.Categories.Select(c => c.Key).Distinct().Count());
        CollectionAssert.AreEqual(new[] { 2d, 1, 1 }, chart.Series.Single().Points.Select(p => p.Y!.Value).ToArray());
        Assert.IsNotNull(PortableWorksheetCharts.ComposeColumns(chart));
        Witness(result, chart, "categories", new { labels = new[] { "=Ž", "1", "1" }, counts = new[] { 2, 1, 1 } });
    }

    [TestMethod]
    public void BoxKeepsObservedEndsQuartileConventionZeroSpreadAndOrdinal()
    {
        var result = Run(AnalysisIds.BoxAndWhiskers,
            Samples([[-9, -7, -5, -3, -1], [1, 2, 3, 4, 5, 6, 7, 100], [-2, -2, -2]], "Negative", "Outlier", "Ties"),
            new DistributionPlotOptions(SpreadsheetAnalysisKind.BoxAndWhiskers));
        var chart = Chart(result, "grouped-box");
        var boxes = chart.Series.Where(s => s.Id.EndsWith("-body")).ToArray();
        CollectionAssert.AreEqual(new[] { -7d, -7, -3, -3, -7 }, boxes[0].Points.Select(p => p.Y!.Value).ToArray());
        CollectionAssert.AreEqual(new[] { 2.5, 2.5, 6.5, 6.5, 2.5 }, boxes[1].Points.Select(p => p.Y!.Value).ToArray());
        Assert.IsTrue(boxes[2].Points.All(p => p.Y == -2));
        var caps = chart.Series.Single(s => s.Id == "group-1-caps").Points;
        CollectionAssert.AreEqual(new double?[] { 1, 1, null, 7, 7 }, caps.Select(p => p.Y).ToArray());
        CollectionAssert.AreEqual(new[] { 1.88, 2.12, 1.88, 1.88, 2.12 }, caps.Select(p => p.X!.Value).ToArray());
        var outlier = chart.Series.Single(s => s.Id == "group-1-outliers").Points.Single();
        Assert.AreEqual(100d, outlier.Y);
        Assert.AreEqual(2d, outlier.X);
        Assert.AreEqual("group-1-observation-7", outlier.ObservationKey);
        Assert.IsNull(PortableWorksheetCharts.Compose(chart, true));
        Witness(result, chart, "box", new { quartiles = new[] { new[] { -7d, -5, -3 }, new[] { 2.5, 4.5, 6.5 }, new[] { -2d, -2, -2 } },
            whiskers = new[] { new[] { -9d, -1 }, new[] { 1d, 7 }, new[] { -2d, -2 } } });
    }

    [TestMethod]
    public void BoxObservationModeUsesPreparedJitterWithoutDuplicatingOutliers()
    {
        double[][] groups = [[-9, -7, -5, -3, -1], [1, 2, 3, 4, 5, 6, 7, 100]];
        var result = Run(AnalysisIds.BoxAndWhiskers, Samples(groups, "Negative", "Outlier"),
            new DistributionPlotOptions(SpreadsheetAnalysisKind.BoxAndWhiskers)
            { BoxMean = false, Observations = true, DescriptiveStatistics = false });
        var chart = Chart(result, "grouped-box");
        Assert.IsFalse(chart.Series.Any(s => s.Role == ChartSeriesRole.Centre));
        Assert.IsFalse(chart.Series.Any(s => s.Id.EndsWith("-outliers")));
        var points = chart.Series.Single(s => s.Id == "group-1-observations").Points;
        CollectionAssert.AreEqual(groups[1], points.Select(p => p.Y!.Value).ToArray());
        var core = BoxPlotDataCore.Compute(groups, ["Negative", "Outlier"]);
        CollectionAssert.AreEqual(core.Groups[1].ObservationX, points.Select(p => p.X!.Value).ToArray());
        Assert.AreEqual("group-1-observation-7", points[^1].ObservationKey);
        Assert.AreEqual(1, result.Artifacts.OfType<OutputTableArtifact>().Count());
    }

    [TestMethod]
    public void PairedDifferencesUsePreparedZeroReferenceAndAdmittedSourceRows()
    {
        double[] differences = [1, 2, 3, 4, 5, 6, 7, 100];
        var paired = PairedDifferencePlotData.Prepare(differences, "Before", "After", [4, 5, 6, 8, 9, 10, 11, 12]);
        var artifact = new OutputPlotArtifact("plot-paired", "paired-differences", "Paired box",
            OutputPlotData.FromPairedDifferences(paired), "Paired differences", "Prepared paired differences");
        var chart = ChartDocumentProjection.Capture("paired", [artifact]).Charts.Single();
        Assert.AreEqual(ChartAvailability.Available, chart.Availability);
        Assert.AreEqual(ChartSeriesRole.Reference, chart.Series[0].Role);
        Assert.IsTrue(chart.Series[0].Points.All(p => p.Y == 0));
        Assert.AreEqual(12, chart.Series.Single(s => s.Id.EndsWith("-outliers")).Points.Single().SourceRow);
    }

    [TestMethod]
    public void WorkerTransportsPreparedGeometryAndRejectsAnInvalidAdmission()
    {
        var input = Samples([[1, 2, 3], [10, 10, 14, 18]], "Ž", "A");
        var options = new DistributionPlotOptions(SpreadsheetAnalysisKind.ViolinPlot)
            { ConnectMeans = true, ConnectMinima = true };
        var worker = DistributionWorkerContract.Prepare(input, options);
        var bytes = new System.Buffers.ReadOnlySequence<byte>(System.Text.Encoding.UTF8.GetBytes(worker.EncodeStandalone()));
        var request = DistributionWorkerContract.DecodeFragments(bytes);
        Assert.AreEqual(DistributionWorkerContract.Workflow, worker.Workflow);
        var foreground = Run(AnalysisIds.ViolinPlot, input, options);
        var background = DistributionWorkerContract.Compute(request);
        Assert.AreEqual(PortableOutputCodec.WriteDocument(foreground), PortableOutputCodec.WriteDocument(background));
        Assert.ThrowsException<JsonException>(() => DistributionWorkerContract.Prepare(Samples([[1, double.NaN]], "invalid"), options));
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.ThrowsException<OperationCanceledException>(() =>
            ChartDocumentProjection.Capture("cancelled", background.Artifacts.OfType<OutputPlotArtifact>(), cancellation: cancellation.Token));
    }

    [TestMethod]
    public void MixedReportKeepsAColumnChartAnAcceptedScatterAndALegacyNeighbor()
    {
        var histogram = Run(AnalysisIds.CategoricalHistogram, Samples([A, B], "Ž", "A"),
            new DistributionPlotOptions(SpreadsheetAnalysisKind.CategoricalHistogram)
            { GroupedMode = CategoricalHistogramPlotType.Comparative });
        var accepted = MixedChartPublicationTests.Example(false);
        var table = histogram.Artifacts.OfType<OutputTableArtifact>().Single();
        var plot = histogram.Artifacts.OfType<OutputPlotArtifact>().Single();
        var document = new OutputDocument([table, plot, accepted.Agreement, accepted.Legacy,
            accepted.Document.Artifacts.OfType<OutputDiagnosticArtifact>().Single()]);
        var (target, wire, prefix) = MixedChartPublicationTests.Output(document, SpreadsheetOutputDestination.CurrentWorksheet);
        var probe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true) { Columns = true };
        PortableWorksheetCharts.Plan Plan(int positions) => PortableWorksheetCharts.Prepare(prefix, target, wire, "distribution-mixed", probe,
            positions, false, null, ChartPlacement.Below, default);
        var full = Plan(10000);
        CollectionAssert.AreEqual(new[] { plot.Id, accepted.Agreement.Id, accepted.Legacy.Id }, full.Plots.Select(p => p.ArtifactId).ToArray());
        CollectionAssert.AreEqual(new[] { "office.columns", "office.xy", null }, full.Plots.Select(p => p.Renderer).ToArray());
        var cost = full.Plots[0].Scatter!.HelperPositions!.Value;
        Assert.AreEqual(plot.Id, Plan(cost).Plots.First().ArtifactId);
        Assert.AreEqual("chart.helper-budget", Plan(cost - 1).Outcomes[0].Diagnostic);
        Assert.AreSame(document, prefix.SourceDocument);
        if (Environment.GetEnvironmentVariable("BESH_DISTRIBUTION_CAPTURE") is not { } dir) return;
        Directory.CreateDirectory(dir);
        var plots = full.Plots;
        var intent = new WriteIntent("distribution-mixed", "distribution-choice", target.ToTarget(), wire.Tables
            .Select(t => new WriteRegion(t.ArtifactId, t.Bounds))
            .Concat(plots.Select(p => new WriteRegion(p.ArtifactId, p.Bounds))), guards: plots.Select(p => p.Bounds),
            workbookIdentity: "recording", worksheetIdentity: "existing");
        using var stream = File.Create(Path.Combine(dir, "mixed-plan.json"));
        JsonSerializer.Serialize(stream, new { wire, plots, intent }, new JsonSerializerOptions(JsonSerializerDefaults.Web));
    }

    [DataTestMethod]
    [DataRow(0)][DataRow(1)][DataRow(2)][DataRow(3)][DataRow(4)][DataRow(5)][DataRow(6)][DataRow(7)]
    public void ViolinPreservesGaussianGridClosedProfilesAndIndependentConnectors(int mask)
    {
        double[][] groups = [[1, 2, 3], [10, 10, 14, 18]];
        var result = Run(AnalysisIds.ViolinPlot, Samples(groups, "Z", "A"),
            new DistributionPlotOptions(SpreadsheetAnalysisKind.ViolinPlot) { Bandwidth = ViolinBandwidthRule.Manual,
                BandwidthValue = 1, GridPoints = 32, ConnectMeans = (mask & 1) != 0, ConnectMinima = (mask & 2) != 0,
                ConnectMaxima = (mask & 4) != 0 });
        var chart = Chart(result, "violin-plot");
        var polygons = chart.Series.Where(s => s.Id.EndsWith("-density")).ToArray();
        double maximumError = 0;
        for (int i = 0; i < groups.Length; i++)
        {
            const int grid = 32;
            var polygon = polygons[i];
            var ys = Enumerable.Range(0, grid).Select(j => groups[i][0] + (groups[i][^1] - groups[i][0]) * j / 31d).ToArray();
            var density = ys.Select(y => groups[i].Average(v => Math.Exp(-.5 * (y - v) * (y - v)) / Math.Sqrt(2 * Math.PI))).ToArray();
            var peak = density.Max();
            var center = 1d + i;
            Assert.AreEqual(grid * 2 + 1, polygon.Points.Count);
            for (int j = 0; j < grid; j++)
            {
                var width = .4 * density[j] / peak;
                var right = polygon.Points[j];
                var left = polygon.Points[grid * 2 - 1 - j];
                Assert.AreEqual(ys[j], right.Y!.Value, 4e-15);
                Assert.AreEqual(right.Y, left.Y);
                maximumError = Math.Max(maximumError, Math.Abs(right.X!.Value - center - width));
                maximumError = Math.Max(maximumError, Math.Abs(center - left.X!.Value - width));
            }
            Assert.AreEqual(polygon.Points[0].X, polygon.Points[^1].X);
            Assert.AreEqual(polygon.Points[0].Y, polygon.Points[^1].Y);
        }
        Assert.IsTrue(maximumError <= 2e-14, $"Maximum coordinate error {maximumError:R}");
        var expected = new[] { ("mean", new[] { 2d, 13 }), ("minimum", new[] { 1d, 10 }), ("maximum", new[] { 3d, 18 }) };
        for (int i = 0; i < expected.Length; i++)
        {
            var line = chart.Series.SingleOrDefault(s => s.Id == "connect-" + expected[i].Item1);
            Assert.AreEqual((mask & (1 << i)) != 0, line is not null);
            if (line is not null)
            {
                CollectionAssert.AreEqual(new[] { 1d, 2 }, line.Points.Select(p => p.X!.Value).ToArray());
                CollectionAssert.AreEqual(expected[i].Item2, line.Points.Select(p => p.Y!.Value).ToArray());
            }
        }
        Assert.IsNull(PortableWorksheetCharts.Compose(chart, true));
        if (mask == 7) Witness(result, chart, "violin", new { grid = 32, maximumError, mean = new[] { 2, 13 }, min = new[] { 1, 10 }, max = new[] { 3, 18 } });
    }
}
