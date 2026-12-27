using System.Buffers;
using System.Text;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class RocClassificationReportTests
{
    private static readonly double[][] Samples = [[.9, .7, .4], [.7, .3]];

    [TestMethod]
    [DataRow(0, false, .75, 2d / 3, .5)]
    [DataRow(0, true, .25, 1d / 3, .5)]
    [DataRow(1, false, .25, .5, 1d / 3)]
    [DataRow(1, true, .75, .5, 2d / 3)]
    public void WorkerKeepsClassifierContextAndRatesTogether(int positive, bool lower, double expectedAuc,
        double expectedSensitivity, double expectedSpecificity)
    {
        var source = Wide("=Žltý", "Negatívny");
        var input = WideInput(source);
        using var draft = new DistributionCurveDraft(new(SpreadsheetAnalysisKind.RocCurve) { DescriptiveStatistics = false });
        draft.CaptureInput(input);
        draft.SelectPositiveIndex(positive);
        draft.Update(options => options.LowerScoresPositive = lower);
        var options = (DistributionCurveOptions)draft.Snapshot();
        var output = RoundTrip(input, options);
        var summary = Table(output, OutputDocument.DistributionRocSummaryTableId);
        var cutoffs = Table(output, OutputDocument.DistributionRocCutoffsTableId);
        var plot = output.Artifacts.OfType<OutputPlotArtifact>().Single();
        var chart = ChartDocumentProjection.Capture("roc-report-check", [plot]).Charts.Single();
        var points = chart.Series.Single(series => series.Id == "roc").Points;
        var rule = lower ? "score ≤ c → positive; score > c → negative" : "score ≥ c → positive; score < c → negative";

        CollectionAssert.AreEqual(new[] { "Positive class", "Positive source", "Negative class", "Negative source",
            "Score direction", "Decision rule", "Wilcoxon AUC" }, Enumerable.Range(1, 7).Select(row => (string)summary[row, 0]).ToArray());
        Assert.AreEqual(input.GroupNames[positive], summary[1, 1]);
        Assert.AreEqual($"column:{positive + 1} | Input!A1:B4", summary[2, 1]);
        Assert.AreEqual(input.GroupNames[1 - positive], summary[3, 1]);
        Assert.AreEqual($"column:{2 - positive} | Input!A1:B4", summary[4, 1]);
        Assert.AreEqual(lower ? "Lower scores" : "Higher scores", summary[5, 1]);
        Assert.AreEqual(rule, summary[6, 1]);
        Assert.AreEqual(expectedAuc, summary[7, 1]);
        Assert.AreEqual(input.GroupNames[positive], chart.Series[0].GroupLabel);
        foreach (var (key, row) in new[] { ("roc-positive-class", 1), ("roc-positive-source", 2),
                     ("roc-negative-class", 3), ("roc-negative-source", 4) })
            Assert.AreEqual(summary[row, 1], chart.Annotations.Single(item => item.Key == key).Text);
        StringAssert.Contains(chart.Description, rule);
        Assert.AreEqual(OutputDocument.DistributionRocSummaryTableId, chart.Dependencies.Single().TableId);
        Assert.AreEqual(7, chart.Dependencies.Single().LastRow);

        var positiveScores = Samples[positive];
        var negativeScores = Samples[1 - positive];
        bool Positive(double value, double c) => lower ? value <= c : value >= c;
        var concordance = positiveScores.SelectMany(p => negativeScores.Select(n => p == n ? .5 : Positive(p, n) ? 1 : 0));
        Assert.AreEqual(expectedAuc, concordance.Average());
        var tiedCounts = (positiveScores.Count(value => Positive(value, .7)), negativeScores.Count(value => Positive(value, .7)));
        Assert.AreEqual(positive == 0 || lower ? 2 : 1, tiedCounts.Item1);
        Assert.AreEqual(positive == 1 || lower ? 2 : 1, tiedCounts.Item2);

        Assert.AreEqual(5, cutoffs.GetLength(0));
        Assert.AreEqual(5, points.Count);
        Assert.AreEqual((1d, 1d), (points[0].X!.Value, points[0].Y!.Value));
        var area = 0d;
        var foundMidpoint = false;
        for (var row = 1; row < cutoffs.GetLength(0); row++)
        {
            var cutoff = (double)cutoffs[row, 0];
            var sensitivity = positiveScores.Count(value => Positive(value, cutoff)) / (double)positiveScores.Length;
            var specificity = negativeScores.Count(value => !Positive(value, cutoff)) / (double)negativeScores.Length;
            Assert.AreEqual(sensitivity, (double)cutoffs[row, 1], 1e-15, $"cutoff {cutoff:R} sensitivity");
            Assert.AreEqual(specificity, (double)cutoffs[row, 2], 1e-15, $"cutoff {cutoff:R} specificity");
            Assert.AreEqual(sensitivity, points[row].Y!.Value, 1e-15);
            Assert.AreEqual(1 - specificity, points[row].X!.Value, 1e-15);
            area += (points[row - 1].X!.Value - points[row].X!.Value) * (points[row - 1].Y!.Value + points[row].Y!.Value) / 2;
            if (Math.Abs(cutoff - .55) > 1e-15) continue;
            Assert.AreEqual(expectedSensitivity, sensitivity, 1e-15);
            Assert.AreEqual(expectedSpecificity, specificity, 1e-15);
            foundMidpoint = true;
        }
        Assert.IsTrue(foundMidpoint);
        Assert.AreEqual(expectedAuc, area, 1e-15);
        Assert.IsNotNull(PortableWorksheetCharts.Compose(chart, true));
    }

    [TestMethod]
    public void SnapshotRequiresReselectionForSwappedDuplicateColumnsAndStaleSources()
    {
        using var draft = new DistributionCurveDraft(new(SpreadsheetAnalysisKind.RocCurve));
        var original = WideInput(Wide("=Žltý", "=Žltý"));
        draft.CaptureInput(original);
        draft.SelectPositiveIndex(1);
        draft.Update(options => options.LowerScoresPositive = true);
        draft.CaptureInput(null);
        draft.CaptureInput(WideInput(Wide("=Žltý", "=Žltý")));
        Assert.AreEqual(1, draft.SelectedPositiveIndex);
        Assert.IsNull(draft.ValidateInput());

        draft.CaptureInput(WideInput(Wide("=Žltý", "=Žltý", swap: true)));
        Assert.IsTrue(draft.NeedsPositiveReselection);
        Assert.AreEqual("options.roc-positive-stale", draft.ValidateInput());
        draft.SelectPositiveIndex(0);
        Assert.IsNull(draft.ValidateInput());
        Assert.AreEqual(0, draft.SelectedPositiveIndex);
        draft.InvalidateInput();
        draft.CaptureInput(original);
        Assert.IsTrue(draft.NeedsPositiveReselection);
    }

    [TestMethod]
    public void RealIdKeySurvivesFirstAppearanceReorderAndTravelsToTheReport()
    {
        var category = new[] { SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.TextCell("1"),
            SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.TextCell("1"), SpreadsheetCellValue.NumberCell(1) };
        var scores = new[] { .9, .7, .7, .3, .4 };
        GroupedNumericData Parse(int[] order)
        {
            var ids = Snapshot("C1:C5", 3, order.Select(index => new[] { category[index] }).ToArray());
            var values = Snapshot("M1:M5", 13, order.Select(index => new[] { SpreadsheetCellValue.NumberCell(scores[index]) }).ToArray());
            var parsed = GroupedInput.Parse([ids, values], new(SpreadsheetGroupedOrientation.LongFormat,
                SpreadsheetHeaderMode.None, new(MinimumGroups: 2, MaximumGroups: 2, MinimumObservations: 1)), verifyObservations: true);
            Assert.IsTrue(parsed.Valid);
            return parsed.Data!;
        }

        using var draft = new DistributionCurveDraft(new(SpreadsheetAnalysisKind.RocCurve));
        var orientation = SpreadsheetGroupedOrientation.LongFormat;
        var header = SpreadsheetHeaderMode.None;
        var original = Parse([0, 1, 2, 3, 4]);
        draft.CaptureRocInput(original, orientation, header);
        draft.SelectPositiveIndex(1);
        draft.CaptureInput(null);
        var reordered = Parse([1, 0, 2, 3, 4]);
        draft.CaptureRocInput(reordered, orientation, header);
        Assert.AreEqual(0, draft.SelectedPositiveIndex);
        var options = (DistributionCurveOptions)draft.SnapshotForInput(orientation, header);
        var output = RoundTrip(reordered, options);
        var summary = Table(output, OutputDocument.DistributionRocSummaryTableId);
        Assert.AreEqual("1", summary[1, 1]);
        Assert.AreEqual("id:text:1 | Input!M1:M5", summary[2, 1]);
        Assert.AreEqual("1", summary[3, 1]);
        Assert.AreEqual("id:number:1 | Input!M1:M5", summary[4, 1]);
        Assert.AreEqual(.25d, summary[7, 1]);

        var staleRequest = WorkerRequest(reordered, options);
        staleRequest.Options.PositiveGroupIndex = 1;
        var rejected = DistributionCurveWorkerContract.Compute(staleRequest);
        Assert.IsTrue(rejected.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault));
        Assert.IsFalse(rejected.Artifacts.OfType<OutputTableArtifact>().Any());
    }

    [TestMethod]
    public async Task SourceChangeAbortsPublicationAndReloadRequiresExplicitClass()
    {
        var original = Wide("Positive", "Negative");
        var workbook = new AnalysisPilotTests.Workbook(original);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        using var draft = new DistributionCurveDraft(new(SpreadsheetAnalysisKind.RocCurve) { DescriptiveStatistics = false });
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.RocCurve), draft, workbook, host);
        state.InputReference.Edit("Input!A1:B4");
        await state.ValidateAsync();
        draft.SelectPositiveIndex(1);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!D2", "ROC");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        workbook.Range = Wide("Negative", "Positive", swap: true);
        host.CheckCode = "user.document-changed";
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsFalse(state.CanWrite);

        host.CheckCode = "workbook.ok";
        await state.RunAsync();
        Assert.AreEqual("options.roc-positive-stale", state.Code);
        Assert.IsNull(state.PreparedDocument);
        draft.SelectPositiveIndex(0);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var summary = Table(state.PreparedDocument!, OutputDocument.DistributionRocSummaryTableId);
        Assert.AreEqual("Negative", summary[1, 1]);
        Assert.AreEqual("column:1 | Input!A1:B4", summary[2, 1]);
    }

    private static OutputDocument RoundTrip(GroupedNumericData input, DistributionCurveOptions options)
    {
        var output = DistributionCurveWorkerContract.Compute(WorkerRequest(input, options));
        Assert.IsFalse(output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault));
        return PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(output));
    }

    private static DistributionCurveWorkerRequest WorkerRequest(GroupedNumericData input, DistributionCurveOptions options)
    {
        var encoded = DistributionCurveWorkerContract.Prepare(input, options).EncodeStandalone();
        return DistributionCurveWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(encoded)));
    }

    private static object[,] Table(OutputDocument output, string id) =>
        output.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == id).Model.Values;

    private static SpreadsheetRangeData Wide(string first, string second, bool swap = false)
    {
        var values = swap ? Samples.Reverse().ToArray() : Samples;
        return Snapshot("A1:B4", 1, [[SpreadsheetCellValue.TextCell(first), SpreadsheetCellValue.TextCell(second)],
            .. Enumerable.Range(0, 3).Select(row => values.Select(sample => row < sample.Length
                ? SpreadsheetCellValue.NumberCell(sample[row]) : SpreadsheetCellValue.BlankCell()).ToArray())]);
    }

    private static GroupedNumericData WideInput(SpreadsheetRangeData sheet)
    {
        var parsed = GroupedInput.Parse([sheet], new(SpreadsheetGroupedOrientation.GroupsInColumns,
            SpreadsheetHeaderMode.Required, new(MinimumGroups: 2, MaximumGroups: 2, MinimumObservations: 1)), verifyObservations: true);
        Assert.IsTrue(parsed.Valid);
        return parsed.Data!;
    }

    private static SpreadsheetRangeData Snapshot(string address, int column, SpreadsheetCellValue[][] rows) => new()
    {
        StartRow = 1, StartColumn = column, RowCount = rows.Length, ColumnCount = rows[0].Length,
        WorkbookId = "book", WorkbookName = "Book", WorksheetName = "Input", WorksheetId = "sheet-1", Address = address,
        Rows = rows.Select(row => row.ToList()).ToList()
    };
}
