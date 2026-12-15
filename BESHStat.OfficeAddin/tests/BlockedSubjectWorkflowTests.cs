using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class BlockedSubjectWorkflowTests
{
    internal static SpreadsheetRangeData Wide() => SpecificationBuilderTests.Source(
        ["Baseline", "Visit", "Visit"], [2, 5, 4], [7, 10, 5], [9, null, 8], [4, 3, 7],
        [5, 9, 10], [null, 3, 9], [2, 7, 9], [6, 6, 8]);

    [TestMethod]
    public async Task BothProductionDispatchesRetainOneValidatedLeaseAndRequireAnInspectedWrite()
    {
        var source = Wide();
        foreach (var id in new[] { AnalysisIds.RepeatedMeasuresAnova, AnalysisIds.Friedman })
        {
            var descriptor = AnalysisCatalog.GetById(id);
            using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
            draft.SetAlpha(".02");
            if (draft is FriedmanOptionDraft f)
            {
                f.IncludeNemenyi = true;
                f.CriticalDifference = f.MeanRank = true;
            }
            var host = new AnalysisPilotTests.Host();
            var workbook = new AnalysisPilotTests.Workbook(source);
            await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
            state.InputReference.Edit("'Hárok 1'!B3:D11");
            Assert.IsFalse(state.CanRun);
            await state.RunAsync();
            Assert.AreEqual(0, workbook.Reads);
            await state.ValidateAsync();
            Assert.IsTrue(state.CanRun, state.Code);
            Assert.AreEqual(1, host.Pins);
            Assert.AreEqual(1, workbook.Reads);
            var prepared = state.PreparedBlockedInput!;
            var rows = prepared.IncludedSubjects.Select(index => prepared.Cell(index, 0).Response.WorksheetRow);
            CollectionAssert.AreEqual(new[] { 4, 5, 7, 8, 10, 11 }, rows.ToArray());
            CollectionAssert.AreEqual(new[] { 6, 9 }, state.Preview!.Blocked!.ExcludedWorksheetRows.ToArray());
            CollectionAssert.AreEqual(new[] { 2, 3, 4 }, prepared.SourceHeaders.Select(v => v.WorksheetColumn).ToArray());
            CollectionAssert.AreEqual(new[] { "Baseline", "Visit", "Visit" }, prepared.TreatmentNames.ToArray());
            var original = prepared.CompleteMatrix().Cast<double>().ToArray();
            await state.RunAsync();
            Assert.AreEqual("analysis.completed", state.Code);
            Assert.AreSame(prepared, state.PreparedBlockedInput);
            CollectionAssert.AreEqual(original, prepared.CompleteMatrix().Cast<double>().ToArray());
            Assert.AreEqual(1, workbook.Reads);
            Assert.AreEqual(1, host.Pins);
            Assert.AreEqual(id == AnalysisIds.Friedman ? 3 : 1, state.Plots.Count);
            Assert.IsTrue(state.Plots.All(plot => state.PreviewPlot(plot) is { } chart && chart.Svg.StartsWith("<svg", StringComparison.Ordinal)));
            var document = state.PreparedDocument!;
            var wire = PortableOutputCodec.WriteDocument(document);
            Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
            Assert.AreEqual(0, workbook.Writes);
            await state.WriteResultsAsync();
            Assert.AreEqual(0, workbook.Writes);
            await state.InspectAsync();
            Assert.IsTrue(state.CanWrite, state.Code);
            Assert.AreEqual(0, workbook.Writes);
            await state.WriteResultsAsync();
            Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
            Assert.AreEqual(1, workbook.Writes);
            Assert.AreEqual(state.Plots.Count, workbook.Intent!.Guards.Count);
            CollectionAssert.AreEqual(workbook.Intent.Regions.Select(r => r.ArtifactId).ToArray(),
                state.WriteOutcome.ConfirmedWritten.Select(r => r.ArtifactId).ToArray());
            Assert.IsTrue(workbook.Plan!.Tables.SelectMany(table => table.Cells).Any(cell => cell.IsPValue &&
                cell.Value.NumberValue is >= 0 and <= 1));
            await state.WriteResultsAsync();
            Assert.AreEqual(1, workbook.Writes);
            Capture(id, source, wire, workbook.Plan, workbook.Intent, host.Plots);
        }
    }

    [DataTestMethod]
    [DataRow("alpha")]
    [DataRow("header")]
    [DataRow("source")]
    [DataRow("destination")]
    [DataRow("options")]
    [DataRow("stale")]
    [DataRow("cancel")]
    public async Task BlockedInspectionCannotAuthorizeWriteAfterStateChanges(string change)
    {
        var source = Wide();
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Friedman);
        using var draft = (FriedmanOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        state.InputReference.Edit("'Hárok 1'!B3:D11");
        await state.ValidateAsync();
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection!.ConfirmationRequired);
        switch (change)
        {
            case "alpha": draft.SetAlpha(".03"); break;
            case "header": state.SetInterpretation(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.None); break;
            case "source": state.InputReference.Edit("'Hárok 1'!B3:D10"); break;
            case "destination": state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Output"); break;
            case "options": draft.IncludeNemenyi = !draft.IncludeNemenyi; break;
            case "stale": host.CheckCode = "user.document-changed"; break;
            case "cancel": state.Cancel(); break;
        }
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsNull(state.Inspection);
    }

    [DataTestMethod]
    [DataRow(false, false, false)]
    [DataRow(true, false, false)]
    [DataRow(false, true, false)]
    [DataRow(false, false, true)]
    public async Task FriedmanComparisonTableAndRankPlotsAreIndependent(bool nemenyi, bool criticalDifference, bool meanRank)
    {
        var source = Wide();
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Friedman);
        using var draft = (FriedmanOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.IncludeNemenyi = nemenyi;
        draft.CriticalDifference = criticalDifference;
        draft.MeanRank = meanRank;
        draft.IncludeBoxPlot = draft.IncludeDescriptive = false;
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, new AnalysisPilotTests.Host());
        state.InputReference.Edit("'Hárok 1'!B3:D11");
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var expectedPlots = new List<string>();
        if (criticalDifference) expectedPlots.Add("friedman-critical-difference");
        if (meanRank) expectedPlots.Add("friedman-mean-rank");
        CollectionAssert.AreEqual(expectedPlots.ToArray(), state.Plots.Select(plot => plot.ReferenceKey).ToArray());
        var wire = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        var options = (FriedmanAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(nemenyi, options.IncludeNemenyi);
        // The fixed four native-style primary tables precede the optional pairwise section.
        Assert.AreEqual(nemenyi ? 6 : 4, state.ValueTables.Count);
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.RepeatedMeasuresAnova)]
    [DataRow(AnalysisIds.Friedman)]
    public async Task ZeroCompleteRowsRefuseInferenceAndOneCompleteRowRemainsInspectable(string id)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var one = SpecificationBuilderTests.Source(["Q1", "Q2"], [2, 3], [null, 4], [5, null]);
        var zero = SpecificationBuilderTests.Source(["Q1", "Q2"], [null, 3], [2, null], [null, 6]);
        var workbook = new AnalysisPilotTests.Workbook(zero);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, new AnalysisPilotTests.Host());
        state.InputReference.Edit("'Hárok 1'!B3:C6");
        await state.ValidateAsync();
        Assert.IsFalse(state.CanRun);
        Assert.AreEqual(0, state.Preview!.Blocked!.Admitted);
        CollectionAssert.AreEqual(new[] { 4, 5, 6 }, state.Preview.Blocked.ExcludedWorksheetRows.ToArray());
        workbook.Range = one;
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        await state.RunAsync();
        Assert.AreEqual(1, state.PreparedBlockedInput!.IncludedSubjects.Count);
        Assert.IsNotNull(state.PreparedDocument);
        Assert.IsTrue(state.ValueTables.Count > 0);
    }

    private static void Capture(string id, SpreadsheetRangeData source, string document, OfficeOutputPlan plan,
        WriteIntent intent, IReadOnlyList<WorksheetPlot> plots)
    {
        var directory = Environment.GetEnvironmentVariable("BESHSTAT_BLOCKED_MANAGED_CAPTURES");
        if (string.IsNullOrWhiteSpace(directory)) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, id + "-workflow.json"),
            JsonSerializer.Serialize(new { source, document, plan, intent, plots }, new JsonSerializerOptions(JsonSerializerDefaults.Web)));
    }
}
