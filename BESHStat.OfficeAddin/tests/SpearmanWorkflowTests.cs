using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SpearmanWorkflowTests
{
    private const string AnalysisId = "nonparametric.spearman-rank-correlation";
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById(AnalysisId);

    [TestMethod]
    public void InheritedAlphaAndResetUseNativeBoundsAndDefaultDescriptives()
    {
        using var draft = (SpearmanOptionDraft)new AnalysisEditorRegistry().Create(Descriptor)!.Draft;
        Assert.IsTrue(draft.IncludeDescriptive);
        Assert.IsTrue(draft.AlphaInherited);
        draft.FollowGlobalAlpha(.0005);
        Assert.AreEqual(.001, ((SpearmanCorrelationAnalysisOptions)draft.Snapshot()).Alpha);
        draft.FollowGlobalAlpha(.10);
        Assert.AreEqual(.10, ((SpearmanCorrelationAnalysisOptions)draft.Snapshot()).Alpha);
        draft.SetAlpha(".0009");
        Assert.IsFalse(draft.IsValid);
        draft.SetAlpha(".999");
        Assert.IsTrue(draft.IsValid);
        draft.FollowGlobalAlpha(.15);
        Assert.AreEqual(.999, ((SpearmanCorrelationAnalysisOptions)draft.Snapshot()).Alpha);
        draft.IncludeDescriptive = false;
        draft.Reset();
        Assert.IsTrue(draft.AlphaInherited);
        Assert.IsTrue(draft.IncludeDescriptive);
        Assert.AreEqual(.15, ((SpearmanCorrelationAnalysisOptions)draft.Snapshot()).Alpha);
    }

    [DataTestMethod]
    [DataRow("missing", 4, 1d, 0d, 2d / 24, false, false)]
    [DataRow("offset", 4, .8, .2, 8d / 24, true, true)]
    [DataRow("whole", 2, 1d, -1d, 1d, true, false)]
    [DataRow("tied", 8, .8518518518518519, .007252399085170737, 496d / 40320, false, true)]
    public async Task PairedSelectionProducesTableOnlyReportAndConsentedExactCells(string fixture, int n,
        double rho, double tP, double exactP, bool newSheet, bool descriptives)
    {
        var sources = Sources(fixture);
        using var draft = new SpearmanOptionDraft(new()) { IncludeDescriptive = descriptives };
        var host = PairedTTestWorkflowTests.HostFor(sources);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        if (fixture == "offset")
            state.SetInterpretation(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.None);
        if (fixture == "whole")
        {
            state.FirstPairedReference.Edit("Input!A:A");
            state.SecondPairedReference.Edit("Input!K:K");
        }
        else PairedTTestWorkflowTests.SetReferences(state, sources);

        await state.ValidateAsync();
        Assert.IsTrue(state.Preview!.Valid, state.Code);
        Assert.AreEqual(n, state.Preview.Paired!.Admitted);
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(0, state.Plots.Count);
        Assert.AreEqual(descriptives ? 2 : 1, state.Tables.Count);
        Assert.AreEqual(0, workbook.Reads, "Both references use the paired source lease.");

        host.Occupancy = newSheet ? OutputOccupancy.Empty : OutputOccupancy.Occupied;
        state.SetDestination(newSheet ? SpreadsheetOutputDestination.NewWorksheet : SpreadsheetOutputDestination.CurrentWorksheet,
            newSheet ? "A1" : "Input!M2", "Spearman results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        if (newSheet)
            await state.WriteAsync();
        else
            await state.WriteAsync(true);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        var table = workbook.Plan!.Tables[0];
        var values = table.Cells.Where(c => c.Column == 1).ToDictionary(c => c.Row, c => c);
        Assert.AreEqual(n, values[1].Value.NumberValue!.Value);
        Assert.AreEqual(rho, values[2].Value.NumberValue!.Value, 2e-13);
        if (tP < 0)
        {
            Assert.AreEqual("blank", values[4].Value.Kind);
            Assert.IsFalse(values[4].IsPValue);
        }
        else Assert.AreEqual(tP, values[4].Value.NumberValue!.Value, 2e-13);
        Assert.IsTrue(values[7].IsPValue);
        Assert.AreEqual(exactP, values[7].Value.NumberValue!.Value, 2e-13);
        Record(fixture, state, workbook.Plan, sources);
    }

    [DataTestMethod]
    [DataRow(true)]
    [DataRow(false)]
    public async Task EditingEitherReferenceAfterInspectRetiresWriteConsent(bool firstRole)
    {
        var sources = Sources("missing");
        var host = PairedTTestWorkflowTests.HostFor(sources);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        using var draft = new SpearmanOptionDraft(new()) { IncludeDescriptive = false };
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        PairedTTestWorkflowTests.SetReferences(state, sources);
        await state.RunAsync();
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!M2", "Spearman results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite);
        (firstRole ? state.FirstPairedReference : state.SecondPairedReference)
            .Edit(firstRole ? "Input!A20:A25" : "Input!K20:K25");
        Assert.IsFalse(state.CanWrite);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
    }

    private static SpreadsheetRangeData[] Sources(string fixture) => fixture switch
    {
        "offset" => [Column(1,20,999d,888d,9d,13d,15d,20d), Column(11,22,8d,14d,12d,17d,777d,666d)],
        "whole" => [Column(1,1,"X",10d,null,20d,30d), Column(11,1,"Y",8d,6d,null,21d)],
        "tied" => [Column(1,20,"Same",1d,1d,2d,3d,3d,4d,5d,5d), Column(11,20,"Same",2d,1d,1d,4d,3d,3d,5d,4d)],
        _ => PairedTTestWorkflowTests.WorkedPair()
    };

    private static SpreadsheetRangeData Column(int column,int first,params object?[] values) =>
        PairedTTestWorkflowTests.Column(column,first,values);

    private static void Record(string fixture, AnalysisPilotState state, OfficeOutputPlan plan, SpreadsheetRangeData[] sources)
    {
        var directory = Environment.GetEnvironmentVariable("BESHSTAT_SPEARMAN_OFFICE_CAPTURES");
        if (string.IsNullOrEmpty(directory)) return;
        Directory.CreateDirectory(directory);
        var document = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        Assert.AreEqual(document, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(document)));
        File.WriteAllText(Path.Combine(directory, fixture + "-document.json"), document);
        var options = new JsonSerializerOptions(JsonSerializerDefaults.Web);
        File.WriteAllText(Path.Combine(directory, fixture + "-plan.json"), JsonSerializer.Serialize(plan, options));
        File.WriteAllText(Path.Combine(directory, fixture + "-inputs.json"), JsonSerializer.Serialize(sources, options));
    }
}
