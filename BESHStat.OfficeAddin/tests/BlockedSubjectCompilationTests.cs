using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class BlockedSubjectCompilationTests
{
    [TestMethod]
    public void RepeatedAnovaAndFriedmanConsumeTheSameCaptureAndKeepTheirOwnOptions()
    {
        var source = SpecificationBuilderTests.Source(
            ["Baseline", "Week 4", "Week 8"],
            [2, 5, 4], [7, 10, 5], [9, null, 8], [4, 3, 7],
            [5, 9, 10], [null, 3, 9], [2, 7, 9], [6, 6, 8]);
        var parsed = BlockedSubjectCompilation.CompileWide(source, SpreadsheetHeaderMode.Required,
            new(BlockedSubjectMissingPolicy.SkipIncompleteBlocks, 2, 3), UnexpectedNumericCellPolicy.Error);
        Assert.IsTrue(parsed.Success);
        var prepared = parsed.Data;
        var admittedRows = prepared.IncludedSubjects.Select(index => prepared.Cell(index, 0).Response.WorksheetRow);
        CollectionAssert.AreEqual(new[] { 4, 5, 7, 8, 10, 11 }, admittedRows.ToArray());
        CollectionAssert.AreEqual(new double[] { 2, 5, 4, 7, 10, 5, 4, 3, 7, 5, 9, 10, 2, 7, 9, 6, 6, 8 },
            prepared.CompleteMatrix().Cast<double>().ToArray());
        var rm = RepeatedMeasuresAnovaApplicationService.Run(prepared,
            new(alpha: .1, mauchly: false, greenhouseGeisser: false, huynhFeldt: false,
                tukey: false, includeDescriptive: false, includeBoxPlot: false));
        var friedman = FriedmanApplicationService.Run(prepared,
            new(alpha: .05, includeDescriptive: false, includeBoxPlot: true, criticalDifference: false, meanRank: true));
        Assert.AreSame(prepared, rm.Input);
        Assert.AreSame(prepared, friedman.Input);
        Assert.AreEqual(.1, rm.Options.Alpha);
        Assert.AreEqual(.05, friedman.Options.Alpha);
        Assert.IsTrue(rm.Availability.Omnibus);
        Assert.IsNull(rm.Availability.GreenhouseGeisser);
        Assert.AreEqual(0, rm.Plots.Count);
        Assert.IsNotNull(friedman.BoxPlot);
        Assert.AreEqual(1, friedman.RankScenes.Count);
        Assert.AreEqual(3.739130434782609, friedman.ChiSquare.GetValueOrDefault(), 1e-12);
        Assert.AreEqual(2.263157894736842, friedman.FApproximation.Statistic.GetValueOrDefault(), 1e-12);
        Assert.AreEqual(.15460466513241863, friedman.FApproximation.UpperTailProbability.GetValueOrDefault(), 1e-12);
    }

    [TestMethod]
    public void WideCompilationKeepsTheSameCompleteRowsAndPhysicalVisits()
    {
        var source = SpecificationBuilderTests.Source(
            ["Baseline", "Návšteva", "Follow-up"],
            [-0.0, 7, 9], [null, 8, 10], [3, "8", 11],
            [4, 9, SpreadsheetCellValue.ErrorCell("#N/A", "native-42")], [5, 10, 12]);
        var options = new BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks, 2, 3);
        var parsed = BlockedSubjectCompilation.CompileWide(source, SpreadsheetHeaderMode.Required, options,
            UnexpectedNumericCellPolicy.Warn);
        Assert.IsTrue(parsed.Success, string.Join("\n", parsed.Validation.Issues.Select(issue => issue.Message)));
        var prepared = parsed.Data;
        CollectionAssert.AreEqual(new[] { "Baseline", "Návšteva", "Follow-up" }, prepared.TreatmentNames.ToArray());
        CollectionAssert.AreEqual(new[] { 0, 4 }, prepared.IncludedSubjects.ToArray());
        CollectionAssert.AreEqual(new[] { 1, 2, 3 }, prepared.ExcludedSubjects.ToArray());
        CollectionAssert.AreEqual(new[] { -0.0, 7, 9, 5, 10, 12 }, prepared.CompleteMatrix().Cast<double>().ToArray());
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits(prepared.Cell(0, 0).Response.Value));
        Assert.AreEqual(4, prepared.Cell(0, 0).Response.WorksheetRow);
        Assert.AreEqual(8, prepared.Cell(4, 2).Response.WorksheetRow);
        Assert.AreEqual(4, prepared.Cell(4, 2).Response.WorksheetColumn);
        Assert.AreEqual(3, prepared.SourceHeaders[1].WorksheetRow);
        Assert.AreEqual(source.SelectionRevision, prepared.SourceFrame.SelectionRevision);
        var issue = parsed.Validation.Issues.Single(item => item.Code == "cell.not-numeric");
        Assert.AreEqual(SpreadsheetValidationSeverity.Warning, issue.Severity);
        Assert.AreEqual(6, issue.WorksheetRow);
        Assert.AreEqual(3, issue.WorksheetColumn);
        var error = parsed.Validation.Issues.Single(item => item.Code == "cell.excel-error");
        Assert.AreEqual(7, error.WorksheetRow);
        Assert.AreEqual(4, error.WorksheetColumn);
        Assert.AreEqual("native-42", prepared.Cell(3, 2).ResponseSource.NativeErrorCode);
        source.Rows[1][0].NumberValue = 99;
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits(prepared.CompleteMatrix()[0, 0]));
        Assert.IsFalse(BlockedSubjectCompilation.CompileWide(source, SpreadsheetHeaderMode.Required, options,
            UnexpectedNumericCellPolicy.Error).Success);
        Assert.ThrowsException<OperationCanceledException>(() => BlockedSubjectCompilation.CompileWide(
            source, SpreadsheetHeaderMode.Required, options, UnexpectedNumericCellPolicy.Warn, new(true)));
    }

    private static SpreadsheetRangeData Input() => WorksheetDiscoveryTests.AtRowOne(SpecificationBuilderTests.Source(
        ["Subject", null, "Visit", null, "Response"],
        ["S2", null, "V2", null, 6], ["S1", null, "V1", null, 1],
        ["S2", null, "V1", null, 2], ["S1", null, "V2", null, 4]));
    private static SpecificationDraft Draft() => new() { Family=SpecificationFamily.Repeated,Subject=0,Visit=1,Response=2 };
    [TestMethod]
    public void ActualCatalogRoleBridgeRetainsNonadjacentPhysicalColumnsAndIdentity()
    {
        var raw=Input(); var catalog=new WorksheetColumnCatalog("document",raw);var draft=Draft();
        var result=BlockedSubjectCompilation.Compile(catalog,draft,new());
        Assert.IsTrue(result.Success,string.Join(";",result.Validation.Issues.Select(i=>i.Message)));
        Assert.AreEqual(raw.WorkbookId,result.Data.SourceFrame.WorkbookId);
        Assert.AreEqual(raw.WorksheetId,result.Data.SourceFrame.WorksheetId);
        CollectionAssert.AreEqual(new double[]{6,2,4,1},result.Data.CompleteMatrix().Cast<double>().ToArray());
        Assert.AreEqual(raw.StartColumn+4,result.Data.Cell(0,0).Response.WorksheetColumn);
        Assert.AreEqual(raw.StartColumn,result.Data.Cell(0,0).SubjectSource.WorksheetColumn);
        Assert.AreEqual(raw.StartColumn+2,result.Data.Cell(0,0).VisitSource.WorksheetColumn);
        raw.Rows[1][4].NumberValue=999;draft.Response=0;
        Assert.AreEqual(6.0,result.Data.Cell(0,0).Response.Value);
    }
    [DataTestMethod] [DataRow("mixed")] [DataRow("role")] [DataRow("cancelled")]
    public void InvalidOrCancelledRolesCannotPrepareOutput(string mode)
    {
        var catalog=new WorksheetColumnCatalog("document",Input());var draft=Draft();
        if(mode=="mixed") {draft.Family=SpecificationFamily.Mixed;Assert.ThrowsException<ArgumentException>(()=>BlockedSubjectCompilation.Compile(catalog,draft,new()));}
        if(mode=="role") {draft.Response=1;Assert.IsFalse(BlockedSubjectCompilation.Compile(catalog,draft,new()).Success);}
        if(mode=="cancelled") Assert.ThrowsException<OperationCanceledException>(()=>BlockedSubjectCompilation.Compile(catalog,draft,new(),cancellation:new(true)));
    }
    [DataTestMethod] [DataRow("draft")] [DataRow("cancel")] [DataRow("document")] [DataRow("dispose")]
    public async Task ProductionBuilderRetiresReadOnlyBlockedBridgeWithoutActivatingMethod(string change)
    {
        var raw=Input();var host=new AnalysisPilotTests.Host();var workbook=new AnalysisPilotTests.Workbook(raw);host.ConfigureWorksheet(raw);
        var state=new SpecificationBuilderState(workbook,host);
        await state.InitializeAsync();state.Draft.Family=SpecificationFamily.Repeated;state.Draft.Subject=0;state.Draft.Visit=1;state.Draft.Response=2;
        await state.PreviewAsync();
        Assert.AreEqual(SpecificationStatus.Ready,state.Status,state.Code);
        var prepared=state.PrepareBlockedInput(new());Assert.IsTrue(prepared.Success);
        if(change=="draft")state.Draft.Response=0;
        if(change=="cancel")state.Cancel();
        if(change=="document")state.DocumentChanged();
        if(change=="dispose")await state.DisposeAsync();
        Assert.ThrowsException<InvalidOperationException>(()=>state.PrepareBlockedInput(new()));
        if(change=="dispose") Assert.AreEqual(SpecificationStatus.Disposed,state.Status); else Assert.IsNull(state.Preview);
        await state.DisposeAsync();
    }

    [TestMethod]
    public void HeaderRefusalUsesCatalogNonadjacentColumnIdentity()
    {
        var raw=Input();raw.Rows[0][2]=SpreadsheetCellValue.BlankCell();
        var catalog=new WorksheetColumnCatalog("document",raw);
        var result=BlockedSubjectCompilation.Compile(catalog,Draft(),new());
        Assert.IsFalse(result.Success);Assert.IsNull(result.Data);
        var issue=result.Validation.Issues.Single(i=>i.SelectedRow==1&&i.SelectedColumn==3);
        Assert.AreEqual(raw.StartRow,issue.WorksheetRow);Assert.AreEqual(raw.StartColumn+2,issue.WorksheetColumn);
    }
    [DataTestMethod] [DataRow(double.NaN)] [DataRow(double.PositiveInfinity)] [DataRow(double.NegativeInfinity)]
    public void CatalogRejectsNonfiniteResponseBeforeBlockedCompilation(double bad)
    {
        var raw=Input();raw.Rows[2][4]=SpreadsheetCellValue.NumberCell(bad);
        Assert.ThrowsException<ArgumentException>(()=>new WorksheetColumnCatalog("document",raw));
    }
}
