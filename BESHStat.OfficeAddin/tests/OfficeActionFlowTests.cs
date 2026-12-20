using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class OfficeActionFlowTests
{
    [DataTestMethod]
    [DataRow(AnalysisIds.UnpairedTTest)]
    [DataRow(AnalysisIds.MannWhitney)]
    [DataRow(AnalysisIds.RepeatedMeasuresAnova)]
    [DataRow(AnalysisIds.Friedman)]
    [DataRow(AnalysisIds.PairedTTest)]
    [DataRow(AnalysisIds.LinearModel)]
    public async Task OneRunKeepsItsResultAcrossTypedPickedAndNewSheetDestinations(string id)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var paired = PairedTTestWorkflowTests.WorkedPair();
        var source = id switch
        {
            AnalysisIds.PairedTTest => paired[0],
            AnalysisIds.LinearModel => LinearModelWorkflowTests.Hand(),
            _ => SpecificationBuilderTests.Source(["Before", "Week1", "Week2"],
                [8, 7, 5], [10, 8, 9], [7, 6, 4], [12, 10, 8], [9, 9, 6], [11, 7, 7])
        };
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = id == AnalysisIds.PairedTTest ? PairedTTestWorkflowTests.HostFor(paired) : new AnalysisPilotTests.Host();
        if (id is AnalysisIds.UnpairedTTest or AnalysisIds.MannWhitney)
        {
            workbook.ResolveRange = reference => new SpreadsheetRangeData
            {
                WorkbookId = source.WorkbookId, WorksheetName = source.WorksheetName, WorksheetId = source.WorksheetId,
                Address = reference.Address, StartRow = reference.StartRow, StartColumn = reference.StartColumn,
                RowCount = reference.RowCount, ColumnCount = 1,
                Rows = source.Rows.Select(row => new List<SpreadsheetCellValue> { row[reference.StartColumn - source.StartColumn] }).ToList()
            };
        }
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        if (id == AnalysisIds.PairedTTest)
            PairedTTestWorkflowTests.SetReferences(state, paired);
        else if (id is AnalysisIds.UnpairedTTest or AnalysisIds.MannWhitney)
        {
            state.CategoryReference.Edit($"'{source.WorksheetName}'!B3:B9");
            state.ValueReference.Edit($"'{source.WorksheetName}'!C3:C9");
        }
        else state.InputReference.Edit(source.ToReference().QualifiedAddress);
        if (draft is LinearModelOptionDraft linear)
        {
            await state.RunAsync();
            Assert.IsNull(state.PreparedDocument);
            Assert.IsTrue(linear.Columns.Count > 0);
            linear.Specification.Response = 0;
            linear.Specification.SetPredictors([1]);
            linear.Specification.ManualFormula = true;
            linear.Specification.FormulaText = "'=X'";
        }
        Assert.IsTrue(state.CanRun);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var document = state.PreparedDocument!;
        var wire = PortableOutputCodec.WriteDocument(document);
        var reads = workbook.Reads;
        Assert.AreEqual(0, workbook.Writes);
        host.Occupancy = OutputOccupancy.Occupied;
        await state.WriteResultsAsync();
        var original = state.Inspection!;
        Assert.IsTrue(original.ConfirmationRequired);
        Assert.AreEqual(10, original.Intent.StartColumn);
        state.OutputReference.Edit("B");
        Assert.IsFalse(state.OutputDraftValid);
        Assert.AreSame(document, state.PreparedDocument);
        state.OutputReference.Edit("B20");
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteResultsAsync();
        var typed = state.Inspection!;
        Assert.AreEqual(20, typed.Intent.StartRow);
        Assert.AreEqual(2, typed.Intent.StartColumn);
        Assert.AreEqual(source.WorksheetName, typed.Intent.WorksheetName);
        Assert.AreNotEqual(original.Intent.PlanIdentity, typed.Intent.PlanIdentity);
        Assert.AreSame(document, state.PreparedDocument);
        var originalInput = state.InputReference.Text;
        await state.OutputReference.ArmAsync();
        host.Reference = SpreadsheetRangeReference.FromAddress("B20", "Other report");
        host.Reference.WorksheetId = "report-sheet";
        host.EmitCapture(new() { Code = "workbook.ok", Handle = "picked", Owner = host.Owner, Reference = host.Reference });
        Assert.AreEqual(originalInput, state.InputReference.Text);
        await state.OutputReference.FinishAsync();
        host.ResolveReply = reference =>
        {
            reference.WorksheetId = reference.WorksheetName == "Other report" ? "report-sheet" : source.WorksheetId;
            return new() { Code = "workbook.ok", Handle = reference.Address, Reference = reference };
        };
        await state.WriteResultsAsync();
        var picked = state.Inspection!;
        Assert.AreEqual("Other report", picked.Intent.WorksheetName);
        Assert.AreEqual("report-sheet", picked.Intent.WorksheetIdentity);
        Assert.AreNotEqual(typed.Intent.PlanIdentity, picked.Intent.PlanIdentity);
        Assert.AreEqual(0, workbook.Writes);
        state.SwitchDestination(SpreadsheetOutputDestination.NewWorksheet);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        host.Occupancy = OutputOccupancy.Empty;
        await state.WriteResultsAsync();
        if (state.ShowsEmptyConfirmation) await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual("BESHStat results", workbook.Intent!.WorksheetName);
        Assert.AreEqual(1, workbook.Intent.StartRow);
        Assert.AreEqual(1, workbook.Intent.StartColumn);
        Assert.IsNull(workbook.Consent);
        Assert.AreSame(document, state.PreparedDocument);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(state.PreparedDocument!));
        Assert.AreEqual(originalInput, state.InputReference.Text);
        Assert.AreEqual(reads, workbook.Reads);
        Assert.IsTrue(state.Current);
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Second report");
        await state.WriteResultsAsync();
        if (state.ShowsEmptyConfirmation) await state.WriteAsync();
        Assert.AreEqual(2, workbook.Writes);
        Assert.AreEqual("Second report", workbook.Intent!.WorksheetName);
    }

    [TestMethod]
    public async Task ScalarRunAndWriteNeedNeitherInputCaptureNorManualInspection()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeSingleProportion);
        using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var workbook = new AnalysisPilotTests.Workbook(new());
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        Assert.IsTrue(state.CanRun);
        await state.RunAsync();
        var document = state.PreparedDocument;
        Assert.IsNotNull(document);
        state.OutputReference.Edit("B20");
        await state.WriteResultsAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation);
        Assert.AreEqual(1, host.Inspections);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync();
        Assert.AreEqual(20, workbook.Intent!.StartRow);
        Assert.AreEqual(2, workbook.Intent.StartColumn);
        Assert.AreSame(document, state.PreparedDocument);
        state.SwitchDestination(SpreadsheetOutputDestination.NewWorksheet);
        await state.WriteResultsAsync();
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Intent!.StartRow);
        Assert.AreEqual(1, workbook.Intent.StartColumn);
        Assert.AreEqual(2, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(1, host.Placements);
    }

    [TestMethod]
    public async Task RetiringAnInFlightDestinationCannotPublishTheOldInspection()
    {
        var source = SpecificationBuilderTests.Source(["Before", "After"], [4, 5], [7, 5], [9, 10], [5, 6]);
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.RepeatedMeasuresAnova);
        using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { PendingInspection = new(TaskCreationOptions.RunContinuationsAsynchronously) };
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        state.InputReference.Edit(source.ToReference().QualifiedAddress);
        await state.RunAsync();
        var document = state.PreparedDocument;
        Assert.IsNotNull(document);
        var original = state.WriteResultsAsync();
        Assert.IsTrue(state.Busy);
        state.OutputReference.Edit("B20");
        await original;
        Assert.IsFalse(state.Busy);
        Assert.IsNull(state.Inspection);
        Assert.AreSame(document, state.PreparedDocument);
        Assert.AreEqual(0, workbook.Writes);
        host.PendingInspection = null;
        await state.WriteResultsAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation);
        Assert.AreEqual(20, state.Inspection!.Intent.StartRow);
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.RepeatedMeasuresAnova, 6, 2)]
    [DataRow(AnalysisIds.Friedman, 6, 2)]
    [DataRow(AnalysisIds.RepeatedMeasuresAnova, 800, 3)]
    [DataRow(AnalysisIds.Friedman, 800, 3)]
    public async Task DirectSelectionRunFinishesForTiesAndIncompleteBlocks(string id, int subjectCount, int treatments)
    {
        var rows = new List<object?[]> { new[] { "Before", "Week1", "Week2" }.Take(treatments).Cast<object?>().ToArray() };
        for (var subject = 0; subject < subjectCount; subject++)
        {
            double baseline = 8 + subject % 11;
            object?[] values = [baseline, subject == 3 ? null : baseline - subject % 5, baseline + subject % 7 - 2];
            rows.Add(values.Take(treatments).ToArray());
        }
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        Assert.IsTrue(state.CanRun);
        await state.RunAsync().WaitAsync(TimeSpan.FromSeconds(10));
        Assert.IsFalse(state.Busy);
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(subjectCount - 1, state.Preview!.Blocked!.Admitted);
        CollectionAssert.AreEqual(new[] { source.StartRow + 4 }, state.Preview.Blocked.ExcludedWorksheetRows.ToArray());
        var document = state.PreparedDocument;
        Assert.IsNotNull(document);
        Assert.IsTrue(state.Tables.Count > 0);
        Assert.AreEqual(0, workbook.Writes);
        await state.RunAsync().WaitAsync(TimeSpan.FromSeconds(10));
        Assert.IsFalse(state.Busy);
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(PortableOutputCodec.WriteDocument(document), PortableOutputCodec.WriteDocument(state.PreparedDocument!));
    }
}
