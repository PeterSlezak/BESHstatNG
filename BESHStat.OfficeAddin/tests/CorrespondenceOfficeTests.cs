using System.Buffers;
using System.Text;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CorrespondenceOfficeTests
{
    [TestMethod]
    public void CountTableWorkerKeepsBothPopulationsAndIndividualAxisPercentages()
    {
        var data = Input([
            ["Group", "A", "B", "C", "D"],
            ["Same", 4, 2, 3, 2], ["Same", 4, 3, 7, 4], ["Third", 25, 10, 12, 4],
            ["Fourth", 18, 24, 33, 13], ["Fifth", 10, 6, 7, 2]
        ]);
        var document = Run(data, new() { Header = SpreadsheetHeaderMode.Required, RowLabels = true });
        var charts = Charts(document);
        Assert.AreEqual(5, charts.Count);
        var map = charts.Single(chart => chart.ReferenceKey == "ca-map");
        StringAssert.Contains(map.XAxis.Title, "87.76");
        StringAssert.Contains(map.YAxis.Title, "11.76");
        CollectionAssert.AreEquivalent(new[] { 4, 5 },
            map.Series.Where(series => series.Role != ChartSeriesRole.Reference).Select(series => series.Points.Count).ToArray());
        var native = PortableWorksheetCharts.Compose(map, true)!;
        Assert.IsNotNull(native);
        Assert.AreEqual(84, native.HelperPositions);
        foreach (var (series, linked) in map.Series.Zip(native.Series))
        {
            if (series.Role != ChartSeriesRole.Reference)
                CollectionAssert.AreEqual(series.Points.Select(point => point.ObservationKey).ToArray(), linked.PointKeys!);
            CollectionAssert.AreEqual(series.Points.Select(point => point.X!.Value).ToArray(), linked.X);
            CollectionAssert.AreEqual(series.Points.Select(point => point.Y!.Value).ToArray(), linked.Y);
        }
        Assert.IsTrue(native.Series.Any(series => series.Provenance?.Count(value => value == "Same") == 2));
    }

    [TestMethod]
    public void MultipleCorrespondenceWorkerKeepsDistinctKeysForSharedLevelNames()
    {
        var data = Input([
            ["A", "B"], ["No", "No"], ["No", "No"], ["No", "Yes"], ["Yes", "No"], ["Yes", "Yes"], ["Yes", "Yes"]
        ]);
        var document = Run(data, new() { Header = SpreadsheetHeaderMode.Required, Multiple = true });
        var charts = Charts(document);
        Assert.AreEqual(3, charts.Count);
        var map = charts.Single(chart => chart.ReferenceKey == "mca-map");
        var points = map.Series.Single(series => series.Role != ChartSeriesRole.Reference).Points;
        Assert.AreEqual(4, points.Count);
        Assert.AreEqual(4, points.Select(point => point.ObservationKey).Distinct().Count());
        Assert.AreEqual(4, points.Select(point => point.Label).Distinct().Count());
        var native = PortableWorksheetCharts.Compose(map, true)!.Series.Single(series => series.Role != ChartSeriesRole.Reference);
        CollectionAssert.AreEqual(points.Select(point => point.ObservationKey).ToArray(), native.PointKeys);
        var signs = new[] { (1, 1), (-1, -1), (1, -1), (-1, 1) };
        // The centered indicator contrasts are orthogonal with inertias 2/3 and 1/3.
        // Each coordinate has a common eigenvector sign across all four categories.
        var firstSign = Math.Sign(points[0].X!.Value);
        var secondSign = Math.Sign(points[0].Y!.Value);
        for (int i = 0; i < signs.Length; i++)
        {
            Assert.AreEqual(firstSign * signs[i].Item1 * Math.Sqrt(2d / 3), points[i].X!.Value, 1e-12);
            Assert.AreEqual(secondSign * signs[i].Item2 * Math.Sqrt(1d / 3), points[i].Y!.Value, 1e-12);
            Assert.AreEqual(points[i].X!.Value, native.X[i]);
            Assert.AreEqual(points[i].Y!.Value, native.Y[i]);
            Console.WriteLine(FormattableString.Invariant($"MCA {native.PointKeys![i]} ({native.X[i]:R}, {native.Y[i]:R})"));
        }
        var contribution = charts.Single(chart => chart.ReferenceKey == "mca-category-contribution-1");
        CollectionAssert.AreEqual(points.Select(point => point.ObservationKey).ToArray(),
            contribution.XAxis.Categories.Select(category => category.Key).ToArray());
        Assert.AreEqual(1d, contribution.Series.Single().Points.Sum(point => point.Y!.Value), 1e-12);
        foreach (var point in contribution.Series.Single().Points)
            Assert.AreEqual(.25d, point.Y!.Value, 1e-12);
    }

    [TestMethod]
    public void ResetRestoresExplicitCountTableFormat()
    {
        using var draft = new CorrespondenceOptionDraft(new());
        draft.RowLabels = true;
        Assert.IsTrue(((CorrespondenceAnalysisOptions)draft.Snapshot()).RowLabels);
        draft.Reset();
        var restored = (CorrespondenceAnalysisOptions)draft.Snapshot();
        Assert.IsFalse(restored.RowLabels);
        Assert.AreEqual(SpreadsheetHeaderMode.None, restored.Header);
    }

    private static IReadOnlyList<ChartDescription> Charts(OutputDocument document) =>
        ChartDocumentProjection.Capture("correspondence", document.Artifacts.OfType<OutputPlotArtifact>()).Charts;

    private static OutputDocument Run(SpreadsheetRangeData input, CorrespondenceAnalysisOptions options)
    {
        var request = MultivariateWorkerContract.Prepare(input, options);
        var bytes = Encoding.UTF8.GetBytes(request.EncodeStandalone());
        var decoded = MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(bytes));
        var document = MultivariateWorkerContract.Compute(decoded);
        var fault = document.Artifacts.OfType<OutputDiagnosticArtifact>().FirstOrDefault(d => d.Severity == OutputDiagnosticSeverity.Fault);
        Assert.IsNull(fault, fault?.Message);
        return PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document));
    }

    private static SpreadsheetRangeData Input(object[][] rows) => new()
    {
        WorkbookId = "test-workbook", WorkbookName = "Sources.xlsx", WorksheetId = "sheet-offset", WorksheetName = "Input",
        Address = $"F12:{SpreadsheetRangeAddress.ColumnLetters(5 + rows[0].Length)}{11 + rows.Length}",
        StartRow = 12, StartColumn = 6, RowCount = rows.Length, ColumnCount = rows[0].Length,
        Rows = rows.Select(row => row.Select(value => value is string label
            ? SpreadsheetCellValue.TextCell(label) : SpreadsheetCellValue.NumberCell((int)value)).ToList()).ToList()
    };
}
