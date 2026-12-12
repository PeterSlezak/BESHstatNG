Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class CategoricalNativePreparationTests
    <TestMethod>
    Public Sub ActualNativeDialogWorksheetAndRatioPartialReuseTheCommonReportWithoutChangingLayout()
        Dim imported As New DataObj
        imported.DataImportRawMatrix(New Object(,) {{12, 8}, {5, 15}}, {"a", "b"}, firstSourceRow:=20)
        Dim options As New TwoByTwoReportOptions With {.Fisher=True,.ChiSquare=True,.OddsRatio=True,.RiskRatio=True}
        Dim dialog=WindowsContingencyInputAdapter.AnalyzeDialog(12,8,5,15,options)
        Dim worksheet=Ui82x2.PrepareRatioReport(imported,0,0,0,0,options,True)
        Assert.IsTrue(dialog.Success) : Assert.IsTrue(worksheet.Success)
        For i=0 To dialog.Tables.Count-1
            CollectionAssert.AreEqual(dialog.Tables(i).ToCoreTable().ToOutputModel().Values.Cast(Of Object)().ToArray(),worksheet.Tables(i).ToCoreTable().ToOutputModel().Values.Cast(Of Object)().ToArray())
        Next
        Assert.AreEqual(20,worksheet.Input.Sources(0).WorksheetRow)
        Assert.AreEqual(0,worksheet.Input.Sources(0).WorksheetColumn,"Importer does not capture physical columns")
        Assert.AreEqual(0,dialog.Input.Sources(0).WorksheetRow)
        Dim rx=WindowsContingencyInputAdapter.AnalyzeRxC(imported,New RxCReportOptions With {.Nominal=True})
        Assert.IsTrue(rx.Success) : Assert.AreEqual(3,rx.Tables.Count)
        Assert.AreEqual(1960.0/391,CDbl(rx.Tables(1).Body(0,1)),0.000000000001)
        imported.CoreTable.ObjectMatrix(0,0)=99 : Assert.AreEqual(12,worksheet.Input.CoreCounts(0,0))
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub ActualNativeProportionsRetainHypothesisDirectionAndPFormatting(hypothesis As Integer)
        Dim report=WindowsContingencyInputAdapter.AnalyzeProportions(ProportionsMode.Independent,CType(hypothesis,IndependentProportionsHypothesis),20,12,20,8,Double.NaN,0.05,0.3)
        Assert.IsTrue(report.Success)
        Assert.AreEqual(If(hypothesis=0,0.2,-0.2),CDbl(report.Tables(0).Body(6,1)),0.000000000001)
        CollectionAssert.AreEqual(If(hypothesis=0,New Integer(){9,10},If(hypothesis=1,New Integer(){13},New Integer(){12,14,15})),report.Tables(0).ToCoreTable().ToOutputModel().PvalueCells.Select(Function(p) p.BodyRow).ToArray())
    End Sub
    <TestMethod>
    Public Sub NativeRefusalsPublishNoTablesAndPairedFieldsRemainExclusive()
        Assert.AreEqual(0,WindowsContingencyInputAdapter.AnalyzeDialog(-1,8,5,15,New TwoByTwoReportOptions With {.ChiSquare=True}).Tables.Count)
        Assert.AreEqual(0,WindowsContingencyInputAdapter.AnalyzeProportions(ProportionsMode.Paired,IndependentProportionsHypothesis.Superiority,30,17,0,12,9,0.05,0).Tables.Count)
        Dim paired=WindowsContingencyInputAdapter.AnalyzeProportions(ProportionsMode.Paired,IndependentProportionsHypothesis.Superiority,30,8,0,3,9,0.05,0)
        Assert.IsTrue(paired.Success) : Assert.AreEqual(17,CInt(paired.Tables(0).Body(1,1))) : Assert.AreEqual(12,CInt(paired.Tables(0).Body(3,1)))
    End Sub

    <DataTestMethod> <DataRow("duplicate")> <DataRow("zero")> <DataRow("short")> <DataRow("swapped")> <DataRow("missing")> <DataRow("raw")> <DataRow("numeric")>
    Public Sub NativeMutableInputCannotPublishStaleCountsOrInventCoordinates(kind As String)
        Dim data As New DataObj:data.DataImportRawMatrix(New Object(,) {{12,8},{5,15}},{"a","b"},firstSourceRow:=20)
        Select Case kind
            Case "duplicate":data.CoreTable.RowIds={20,20}
            Case "zero":data.CoreTable.RowIds={20,0}
            Case "short":data.CoreTable.RowIds={20}
            Case "swapped":data.CoreTable.RowIds={21,20}
            Case "missing":data.CoreTable.RowIds=Nothing
            Case "raw":data.CoreTable.ObjectMatrix(0,0)=99
            Case "numeric":data.CoreTable.NumericMatrix(0,0)=99
        End Select
        Dim result=WindowsContingencyInputAdapter.PrepareWorksheet(data,New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders=False,.HasRowLabels=False},True)
        If kind="missing" Then
            Assert.IsTrue(result.Success):Assert.IsTrue(result.Data.Cells.All(Function(c) c.Source.WorksheetRow=0 AndAlso c.Source.WorksheetColumn=0))
            Return
        End If
        Assert.IsFalse(result.Success):Assert.IsNull(result.Data)
        Assert.IsTrue(result.Validation.Issues.All(Function(i) i.WorksheetRow=0 AndAlso i.WorksheetColumn=0))
        Assert.AreEqual(0,WindowsContingencyInputAdapter.AnalyzeRxC(data,New RxCReportOptions()).Tables.Count)
    End Sub
    Private Shared Function SidecarInput(Optional equalValues As Boolean=False, Optional errorCell As Boolean=False) As DataObj
        Dim first=ContingencyInputPolicy.NumericSnapshot(New Double(,) {{99},{If(equalValues,1,12)},{If(equalValues,1,5)}})
        Dim second=ContingencyInputPolicy.NumericSnapshot(New Double(,) {{If(equalValues,1,8)},{If(equalValues,1,15)}})
        If errorCell Then second.Rows(1)(0)=SpreadsheetCellValue.ErrorCell("#N/A","native-42")
        first.StartRow=4:first.StartColumn=3:first.Address="C4:C6"
        second.StartRow=5:second.StartColumn=9:second.Address="I5:I6"
        For Each raw In {first,second}:raw.WorkbookId="book":raw.WorkbookName="Synthetic.xlsx":raw.WorksheetId="sheet":raw.WorksheetName="Input":Next
        Dim ranges As New SpreadsheetRangeSetData:ranges.Ranges.Add(first):ranges.Ranges.Add(second)
        Dim table=ExcelDnaDataImporter.ImportPhysicalSelection("C4:C6,I5:I6",{"C4:C6","I5:I6"},Function(addresses) ranges)
        Dim data As New DataObj:data.LoadCoreDataTable(table,CharCols:=0,SkipRow:=0,cloneTable:=False):Return data
    End Function
    <TestMethod>
    Public Sub ActualPhysicalImporterSidecarReachesNativeReportsWithExactAreaCoordinates()
        Dim data=SidecarInput(),prepared=WindowsContingencyInputAdapter.PrepareWorksheet(data,New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders=False,.HasRowLabels=False},True)
        Assert.IsTrue(prepared.Success,String.Join(";",prepared.Validation.Issues.Select(Function(i) i.Message)))
        Assert.IsNotNull(prepared.Data.Transport):Assert.AreEqual(40L,prepared.Data.Table.GrandTotal)
        CollectionAssert.AreEqual(New Integer(){2,1,3,2},prepared.Data.Selection.Sources.Select(Function(c) c.SelectedRow).ToArray())
        CollectionAssert.AreEqual(New Integer(){3,9,3,9},prepared.Data.Selection.Sources.Select(Function(c) c.WorksheetColumn).ToArray())
        Assert.AreEqual(1,prepared.Data.Transport.SourceAt(0,1).AreaIndex)
        Dim report=WindowsContingencyInputAdapter.AnalyzePrepared(prepared.Data,New TwoByTwoReportOptions With {.ChiSquare=True})
        Assert.IsTrue(report.Success):Assert.AreSame(prepared.Data.Selection,report.Input)
        Assert.AreEqual(1960.0/391,CDbl(report.Tables(1).Body(0,1)),0.000000000001)
        Assert.AreEqual("book",report.Input.WorkbookId):Assert.AreEqual("sheet",report.Input.WorksheetId)
    End Sub
    <DataTestMethod> <DataRow("rows")> <DataRow("raw")> <DataRow("numeric")> <DataRow("identity")>
    Public Sub EqualValuedPhysicalCountsStillRequireTheirOriginalSourceIdentity(kind As String)
        Dim data=SidecarInput(True)
        Select Case kind
            Case "rows":data.CoreTable.RowIds={6,5}
            Case "raw":data.CoreTable.ObjectMatrix(0,0)=2.0
            Case "numeric":data.CoreTable.NumericMatrix(0,0)=2.0
            Case "identity":data.CoreTable.SourceInfo.SheetName="Other"
        End Select
        Dim result=WindowsContingencyInputAdapter.PrepareWorksheet(data,New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders=False,.HasRowLabels=False},True)
        Assert.IsFalse(result.Success):Assert.IsNull(result.Data)
        Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code="contingency.source-state" AndAlso i.SelectedRow=0 AndAlso i.SelectedColumn=0))
    End Sub

    <TestMethod>
    Public Sub ActualRetainedNativeErrorRefusesMissingZeroUnderDefaultCountPolicy()
        Dim data=SidecarInput(errorCell:=True)
        Dim result=WindowsContingencyInputAdapter.PrepareWorksheet(data,New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders=False,.HasRowLabels=False,.TreatMissingAsZero=True},True)
        Assert.IsFalse(result.Success):Assert.IsNull(result.Data)
        Dim issue=result.Validation.Issues.Single(Function(i) i.Code="cell.excel-error")
        Assert.AreEqual(6,issue.WorksheetRow):Assert.AreEqual(9,issue.WorksheetColumn):Assert.AreEqual(2,issue.SelectedRow):Assert.AreEqual(1,issue.SelectedColumn)
    End Sub
End Class
