using System.Buffers;
using System.Text.Json;
using System.Text;
using System.Xml.Linq;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class DistributionCorrectionTests
{
    private static SpreadsheetRangeData Column(params SpreadsheetCellValue[] cells) => new()
    {
        WorksheetName = "Data", Address = $"A1:A{cells.Length}", StartRow = 1, StartColumn = 1,
        RowCount = cells.Length, ColumnCount = 1, Rows = cells.Select(cell => new List<SpreadsheetCellValue> { cell }).ToList()
    };

    private static DistributionPlotOptions LabelOptions(SpreadsheetHeaderMode mode) =>
        new(SpreadsheetAnalysisKind.CategoricalHistogram) { DiscreteFrequencies = true, Header = mode };

    private static OutputDocument Worker(SpreadsheetAnalysisInput input, DistributionPlotOptions options)
    {
        var request = DistributionWorkerContract.Prepare(input, options);
        var bytes = new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone()));
        return DistributionWorkerContract.Compute(DistributionWorkerContract.DecodeFragments(bytes));
    }

    private static OutputPlotArtifact Plot(OutputDocument result) => result.Artifacts.OfType<OutputPlotArtifact>().Single();

    private static OutputDocument Violin(int groups, int grid) =>
        Worker(new GroupedNumericData(Enumerable.Range(1, groups).Select(i => "V" + i).ToArray(),
                Enumerable.Range(1, groups).Select(i => new[] { (double)i, i + 1d, i + 2d }).ToArray()),
            new DistributionPlotOptions(SpreadsheetAnalysisKind.ViolinPlot) { GridPoints = grid });

    [TestMethod]
    public void AmbiguousSingleColumnHasNoAutomaticAdmission()
    {
        var input = Column(new[] { "A", "B", "A", "C" }.Select(value => SpreadsheetCellValue.TextCell(value)).ToArray());
        var report = DistributionPlotApplication.ValidateFrequencyRange(input, SpreadsheetHeaderMode.Auto, default);
        Assert.IsFalse(report.IsValid);
        Assert.AreEqual("distribution.explicit-headers", report.Issues.Single().Code);
        var rejected = Worker(input, LabelOptions(SpreadsheetHeaderMode.Auto));
        Assert.IsFalse(rejected.Artifacts.Any(a => a is OutputPlotArtifact or OutputTableArtifact));
        Assert.IsFalse(SharedAnalysisApplicationService.RunDocument(AnalysisIds.CategoricalHistogram,
            input, LabelOptions(SpreadsheetHeaderMode.Auto)).Faults.Count == 0);
    }

    [DataTestMethod]
    [DataRow(1, 128)]
    [DataRow(1, 4096)]
    [DataRow(2, 1024)]
    [DataRow(3, 1024)]
    [DataRow(20, 128)]
    [DataRow(1, 16)]
    public void FullResolutionViolinHasACompletePreview(int groups, int grid)
    {
        var document = Violin(groups, grid);
        var plot = Plot(document);
        var chart = ChartDocumentProjection.Capture("full-violin", [plot]).Charts.Single();
        var profiles = chart.Series.Where(series => series.Id.EndsWith("-density")).ToArray();
        Assert.AreEqual(groups, profiles.Length);
        Assert.IsTrue(profiles.All(profile => profile.Points.Count == 2 * grid + 1));
        foreach (var profile in profiles)
        {
            Assert.AreEqual(profile.Points[0].X, profile.Points[^1].X);
            Assert.AreEqual(profile.Points[0].Y, profile.Points[^1].Y);
        }
        var preview = PortableWorksheetCharts.Preview(plot, null);
        Assert.IsNotNull(preview);
        var permitted = Plan(document, true);
        Assert.AreEqual("office.png", permitted.Plots.Single().Renderer);
        Assert.AreEqual(preview.Svg, permitted.Plots.Single().Svg);
        Assert.AreEqual("chart.fallback-disabled", Plan(document, false).Diagnostic);
        Capture(document, chart, preview, $"hc-violin-{groups}-{grid}",
            new { groups, grid, points = chart.Series.Sum(series => series.Points.Count) });
    }

    [DataTestMethod]
    [DataRow("Frequency")][DataRow("Group")][DataRow("Measurement")][DataRow("Density")]
    [DataRow("Percent")][DataRow("Violin plot")][DataRow("Žltá")]
    public async Task SlovakHistogramKeepsSourceFrequencyHeader(string source)
    {
        using var session = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
            { Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false }));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), session);
        await strings.InitializeAsync();
        var result = Worker(new GroupedNumericData([source], [[0d, 0, 1, 2, 4]]),
            new DistributionPlotOptions(SpreadsheetAnalysisKind.Histogram) { HistogramBox = false });
        var preview = PortableWorksheetCharts.Preview(Plot(result), strings);
        Assert.IsNotNull(preview);
        var labels = XDocument.Parse(preview.Svg).Descendants().Where(node => node.Name.LocalName == "text")
            .Select(node => node.Value).ToArray();
        CollectionAssert.Contains(labels, source);
        CollectionAssert.Contains(labels, "Početnosť");
        StringAssert.Contains(preview.Description, source);
        var plan = Plan(result, false, strings);
        Assert.AreEqual("office.columns", plan.Plots.Single().Renderer);
        Assert.AreEqual(source, plan.Plots.Single().Scatter!.XTitle);
        Assert.AreEqual("Početnosť", plan.Plots.Single().Scatter!.YTitle);
    }

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public void ExplicitLabelInterpretationCountsEveryAdmittedObservation(bool header)
    {
        var rows = new List<string> { "A", "B", "A", "C" };
        if (header) rows.Insert(0, "Label");
        var mode = header ? SpreadsheetHeaderMode.Required : SpreadsheetHeaderMode.None;
        var source = Column(rows.Select(value => SpreadsheetCellValue.TextCell(value)).ToArray());
        var document = Worker(source, LabelOptions(mode));
        var chart = ChartDocumentProjection.Capture("labels", [Plot(document)]).Charts.Single();
        CollectionAssert.AreEqual(new[] { "A", "B", "C" }, chart.XAxis.Categories.Select(c => c.Text).ToArray());
        CollectionAssert.AreEqual(new[] { 2d, 1, 1 }, chart.Series.Single().Points.Select(p => p.Y!.Value).ToArray());
        var table = document.Artifacts.OfType<OutputTableArtifact>().Single().Model;
        var first = table.TitleRows + table.HeaderTopRows;
        CollectionAssert.AreEqual(new[] { 2, 1, 1 }, Enumerable.Range(first, 3).Select(i => Convert.ToInt32(table.Values[i, 1])).ToArray());
        Assert.AreEqual("office.columns", Plan(document, false).Plots.Single().Renderer);
    }

    [TestMethod]
    public void LabelSingletonMissingFirstAndTypedKeysKeepExactCounts()
    {
        var none = LabelOptions(SpreadsheetHeaderMode.None);
        var singleton = Worker(Column(SpreadsheetCellValue.TextCell("A")), none);
        var lone = ChartDocumentProjection.Capture("singleton", [Plot(singleton)]).Charts.Single();
        Assert.AreEqual(1d, lone.Series.Single().Points.Single().Y);
        var values = new[] { SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.TextCell("1"),
            SpreadsheetCellValue.TextCell("=Ž"), SpreadsheetCellValue.NumberCell(1) };
        foreach (var input in new[] { Column(values), Column([SpreadsheetCellValue.BlankCell(), ..values]) })
        {
            var chart = ChartDocumentProjection.Capture("typed", [Plot(Worker(input, none))]).Charts.Single();
            CollectionAssert.AreEqual(new[] { "1", "1", "=Ž" }, chart.XAxis.Categories.Select(c => c.Text).ToArray());
            CollectionAssert.AreEqual(new[] { 2d, 1, 1 }, chart.Series.Single().Points.Select(p => p.Y!.Value).ToArray());
            Assert.AreEqual(3, chart.XAxis.Categories.Select(c => c.Key).Distinct().Count());
        }
        foreach (var first in new[] { SpreadsheetCellValue.TextCell("Header"), SpreadsheetCellValue.BlankCell() })
        {
            var missing = Column(first, SpreadsheetCellValue.BlankCell());
            var invalid = DistributionPlotApplication.ValidateFrequencyRange(missing, SpreadsheetHeaderMode.Required, default);
            Assert.AreEqual("distribution.no-labels", invalid.Issues.Single().Code);
            Assert.IsFalse(Worker(missing, LabelOptions(SpreadsheetHeaderMode.Required)).Artifacts.OfType<OutputPlotArtifact>().Any());
        }
    }

    [DataTestMethod]
    [DataRow(15)][DataRow(4097)]
    public void WorkerRejectsGridOutsideExtendedCoreRange(int grid)
    {
        var input = new GroupedNumericData(["A"], [[1d, 2, 3]]);
        Assert.ThrowsException<JsonException>(() => DistributionWorkerContract.Prepare(input,
            new DistributionPlotOptions(SpreadsheetAnalysisKind.ViolinPlot) { GridPoints = grid }));
        Assert.ThrowsException<ArgumentOutOfRangeException>(() => ViolinPlotCore.ComputeExtendedGrid([1d, 2, 3],
            new[] { "A", "A", "A" }, new ViolinPlotOptions { GridPoints = grid }));
    }

    [DataTestMethod]
    [DataRow(1790, true)][DataRow(1791, false)]
    public void ViolinBudgetCountsEveryObservationAlongsideFullGrid(int sampleSize, bool fits)
    {
        var input = new GroupedNumericData(["A"], [Enumerable.Range(0, sampleSize).Select(i => (double)(i % 5)).ToArray()]);
        var result = Worker(input, new DistributionPlotOptions(SpreadsheetAnalysisKind.ViolinPlot)
            { GridPoints = 4096, Observations = true });
        Assert.IsTrue(result.Artifacts.OfType<OutputTableArtifact>().Any());
        var plot = Plot(result);
        var preview = PortableWorksheetCharts.Preview(plot, null);
        Assert.AreEqual(fits, preview is not null);
        var plan = Plan(result, true);
        if (fits)
        {
            var chart = ChartDocumentProjection.Capture("boundary", [plot]).Charts.Single();
            Assert.AreEqual(10000, chart.Series.Sum(series => series.Points.Count));
            Assert.AreEqual("office.png", plan.Plots.Single().Renderer);
            Capture(result, chart, preview!, "hc-violin-exact-capacity", new { sampleSize, points = 10000 });
        }
        else
        {
            Assert.IsTrue(PortableWorksheetCharts.IsViolinCapacity(plot));
            Assert.AreEqual(DistributionPlotApplication.ViolinCapacityCode, plan.Diagnostic);
            Assert.AreEqual(0, plan.Plots.Count);
            var neighborDocument = Violin(1, 128);
            var neighbor = Plot(neighborDocument);
            var retained = new OutputDocument(neighborDocument.Artifacts.OfType<OutputTableArtifact>().Cast<OutputArtifact>()
                .Append(new OutputPlotArtifact("plot-excess", plot.ReferenceKey, plot.Purpose, plot.Caption, plot.Description))
                .Append(neighbor));
            Assert.AreEqual(neighbor.Id, Plan(retained, true).Plots.Single().ArtifactId);
        }
    }

    [DataTestMethod]
    [DataRow(false)][DataRow(true)]
    public void AsymmetricMannWhitneyRetainsBinPercentagesAndSelectionOrder(bool reversed)
    {
        SpreadsheetRangeData Range(string name, double[] observations) =>
            Column([SpreadsheetCellValue.TextCell(name), ..observations.Select(value => SpreadsheetCellValue.NumberCell(value))]);
        var a = Range("Frequency", [0, 0, 0, 1, 1, 4]);
        var b = Range("Ž", [1, 1, 2, 2, 2, 3, 4, 4]);
        b.StartColumn = 2;
        b.Address = "B1:B9";
        var analysis = MannWhitneyApplicationService.Run(reversed ? b : a, reversed ? a : b,
            new MannWhitneyOptions(includeShift: false, includeBoxPlot: reversed));
        var document = new OutputDocument(analysis.PlotArtifacts);
        var plot = analysis.PlotArtifacts.Single(a => a.ReferenceKey == "mann-whitney-comparative-histogram");
        var chart = ChartDocumentProjection.Capture("asymmetric", [plot]).Charts.Single();
        var native = PortableWorksheetCharts.ComposeColumns(chart);
        Assert.IsNotNull(native);
        CollectionAssert.AreEqual(new[] { "1", "3" }, native.Columns!.Labels);
        CollectionAssert.AreEqual(new[] { 0d, 2d, 4d }, analysis.Histogram.Edges ??
            new[] { analysis.Histogram.BinMinimum, analysis.Histogram.BinMinimum + analysis.Histogram.BinWidth, analysis.Histogram.BinMaximum });
        var counts = reversed ? new[] { new[] { 2, 6 }, new[] { 5, 1 } } : new[] { new[] { 5, 1 }, new[] { 2, 6 } };
        var labels = reversed ? new[] { "Ž", "Frequency" } : new[] { "Frequency", "Ž" };
        CollectionAssert.AreEqual(labels, chart.Series.Select(series => series.Name).ToArray());
        Assert.AreEqual(reversed, analysis.PlotArtifacts.Any(item => item.ReferenceKey == "grouped-box"));
        for (var i = 0; i < 2; i++)
        {
            CollectionAssert.AreEqual(counts[i].Select(n => (double)n).ToArray(), analysis.Histogram.Series[i].Counts);
            var expected = counts[i].Select(n => (i == 0 ? 100d : -100d) * n / counts[i].Sum()).ToArray();
            var actual = chart.Series[i].Points.Where((_, j) => j % 2 == 0).Select(p => p.Y!.Value).ToArray();
            for (var bin = 0; bin < expected.Length; bin++) Assert.AreEqual(expected[bin], actual[bin], 2e-14);
            Assert.AreEqual(100, actual.Sum(Math.Abs), 2e-14);
        }
        Capture(document, chart, PortableWorksheetCharts.Preview(plot, null)!, "hc-mann-asymmetric-" + reversed,
            new { counts, labels, pooledN = 14, q1 = 1, q3 = 3, width = 4 / Math.Cbrt(14d) });
    }

    private static PortableWorksheetCharts.Plan Plan(OutputDocument document, bool images, OfficeStrings? strings = null)
    {
        var (target, wire, prefix) = MixedChartPublicationTests.Output(document, SpreadsheetOutputDestination.NewWorksheet);
        return PortableWorksheetCharts.Prepare(prefix, target, wire, "hc-review",
            new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true) { Columns = true },
            100000, images, strings, ChartPlacement.Below, default);
    }

    private static void Capture(OutputDocument document, ChartDescription chart, BlockedPlotPreview preview, string name, object expected)
    {
        var text = PortableOutputCodec.WriteDocument(document);
        var frame = PortableOutputCodec.WriteChartDocument(new ChartDocument("hc-witness", [chart])).Single();
        Assert.AreEqual(text, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(text)));
        Assert.AreEqual(frame, PortableOutputCodec.WriteChartDocument(PortableOutputCodec.ReadChartDocument([frame])).Single());
        var folder = Environment.GetEnvironmentVariable("BESH_DISTRIBUTION_CAPTURE");
        if (folder is null) return;
        Directory.CreateDirectory(folder);
        File.WriteAllText(Path.Combine(folder, name + ".document.json"), text);
        File.WriteAllText(Path.Combine(folder, name + ".jsonl"), frame + "\n");
        File.WriteAllText(Path.Combine(folder, name + ".svg"), preview.Svg);
        File.WriteAllText(Path.Combine(folder, name + ".expected.json"), JsonSerializer.Serialize(expected));
    }
}
