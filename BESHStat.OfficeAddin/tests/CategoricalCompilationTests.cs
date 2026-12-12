using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CategoricalCompilationTests
{
    private static SpreadsheetRangeData Input() => WorksheetDiscoveryTests.AtRowOne(SpecificationBuilderTests.Source(
        ["group",null,"response"], ["A",null,"Yes"], ["B",null,"No"], ["A",null,"No"],
        ["A",null,"Yes"], ["B",null,"Yes"], ["B",null,"No"]));
    private static SpecificationDraft Draft() => new() { Family=SpecificationFamily.Categorical,Category=0 };

    [TestMethod]
    public void ActualCatalogCaptureAndExplicitSecondRoleConsumeTheCommonReportOwner()
    {
        var raw=Input();var catalog=new WorksheetColumnCatalog("document",raw);var draft=Draft();
        var parsed=CategoricalCompilation.CompilePairs(catalog,draft,1);
        Assert.IsTrue(parsed.Success,string.Join(";",parsed.Validation.Issues.Select(i=>i.Code+":"+i.Message)));
        var input=parsed.Data;
        CollectionAssert.AreEqual(new long[]{2,1,1,2},input.Table.Counts.SelectMany(r=>r).ToArray());
        Assert.AreEqual(1,input.Pairs[0].First.SelectedColumn);Assert.AreEqual(3,input.Pairs[0].Second.SelectedColumn);
        Assert.AreEqual(raw.StartColumn,input.Pairs[0].First.WorksheetColumn);Assert.AreEqual(raw.StartColumn+2,input.Pairs[0].Second.WorksheetColumn);
        Assert.AreEqual(2,input.Pairs[0].First.WorksheetRow);Assert.AreEqual(raw.WorkbookId,input.Selection.WorkbookId);
        Assert.AreEqual(raw.SelectionRevision,input.SelectionRevision);
        var prepared=CategoricalReportPreparation.TwoByTwo(input,new(){Fisher=true,ChiSquare=true});
        Assert.IsTrue(prepared.Success);Assert.AreSame(input.Selection,prepared.Report.Input);
        Assert.AreEqual(4,prepared.Tables.Count);Assert.AreEqual(5,prepared.Probabilities.Count);
        raw.Rows[1][0].TextValue="changed";draft.IgnoreCase=true;
        Assert.AreEqual("A",input.Pairs[0].First.TextValue);Assert.IsFalse(input.Parsing.IgnoreTextCase);
    }

    [DataTestMethod] [DataRow("draft")] [DataRow("header")] [DataRow("missing")] [DataRow("case")]
    [DataRow("cancel")] [DataRow("document")] [DataRow("dispose")]
    public async Task ProductionStateRetiresReadOnlyPreparationWithoutWritingOrActivatingMethod(string change)
    {
        var raw=Input();var host=new AnalysisPilotTests.Host();var workbook=new AnalysisPilotTests.Workbook(raw);host.ConfigureWorksheet(raw);
        var state=new SpecificationBuilderState(workbook,host);
        await state.InitializeAsync();state.Draft.Family=SpecificationFamily.Categorical;state.Draft.Category=0;
        await state.PreviewAsync();Assert.AreEqual(SpecificationStatus.Ready,state.Status,state.Code);
        var parsed=state.PrepareCategoricalPairs(1);Assert.IsTrue(parsed.Success);Assert.AreSame(parsed.Data,state.CategoricalPreparation);
        Assert.AreEqual(0,workbook.Writes);Assert.IsNull(workbook.Plan);Assert.IsNull(workbook.Consent);
        switch(change) {
            case "draft":state.Draft.Category=1;break;
            case "header":state.Draft.Header=SpreadsheetHeaderMode.None;break;
            case "missing":state.Draft.Missing=SpreadsheetIncompleteObservationPolicy.Skip;break;
            case "case":state.Draft.IgnoreCase=true;break;
            case "cancel":state.Cancel();break;
            case "document":state.DocumentChanged();break;
            case "dispose":await state.DisposeAsync();break;
        }
        Assert.IsNull(state.CategoricalPreparation);
        Assert.ThrowsException<InvalidOperationException>(()=>state.PrepareCategoricalPairs(1));
        Assert.AreEqual(0,workbook.Writes);await state.DisposeAsync();
    }

    [DataTestMethod] [DataRow(-1)] [DataRow(0)] [DataRow(2)]
    public void InvalidRoleDoesNotPublishPreparation(int second)
    {
        var parsed=CategoricalCompilation.CompilePairs(new("document",Input()),Draft(),second);
        Assert.IsFalse(parsed.Success);Assert.IsNull(parsed.Data);
    }
    [TestMethod]
    public void CancellationAndHeaderErrorsPreserveRealCatalogCoordinates()
    {
        var raw=Input();var draft=Draft();
        Assert.ThrowsException<OperationCanceledException>(()=>CategoricalCompilation.CompilePairs(new("document",raw),draft,1,new(true)));
        raw.Rows[0][2]=SpreadsheetCellValue.NumberCell(1);
        var parsed=CategoricalCompilation.CompilePairs(new("document",raw),draft,1);
        Assert.IsFalse(parsed.Success);var issue=parsed.Validation.Issues.Single(i=>i.Code=="header.invalid");
        Assert.AreEqual(1,issue.SelectedRow);Assert.AreEqual(3,issue.SelectedColumn);Assert.AreEqual(raw.StartColumn+2,issue.WorksheetColumn);
    }
}
