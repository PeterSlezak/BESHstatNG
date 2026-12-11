using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class BlockedSubjectCompilationTests
{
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
