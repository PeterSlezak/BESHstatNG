Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Threading
Imports System.Collections.Generic
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MannWhitneyAdmissionTests
    Private Shared Function RangeOf(values As Object(), row As Integer, column As Integer, Optional horizontal As Boolean=False) As SpreadsheetRangeData
        Dim cells=values.Select(Function(v) If(v Is Nothing,SpreadsheetCellValue.BlankCell(),If(TypeOf v Is String,SpreadsheetCellValue.TextCell(CStr(v)),SpreadsheetCellValue.NumberCell(CDbl(v))))).ToArray()
        Return New SpreadsheetRangeData With {.WorkbookId="book",.WorksheetId="sheet",.WorksheetName="Input",.Address=If(horizontal,"B5:G5","B5:B11"),.StartRow=row,.StartColumn=column,
            .RowCount=If(horizontal,1,cells.Length),.ColumnCount=If(horizontal,cells.Length,1),.Rows=If(horizontal,New List(Of List(Of SpreadsheetCellValue)) From {cells.ToList()},cells.Select(Function(c) New List(Of SpreadsheetCellValue) From {c}).ToList())}
    End Function
    <DataTestMethod><DataRow(False)><DataRow(True)>
    Public Sub IndependentVectorsKeepUnequalLengthsPhysicalGapsAndDuplicateUnicodeLabels(horizontal As Boolean)
        Dim first=RangeOf({"同",1R,Nothing,2R,2R,5R},5,2,horizontal),second=RangeOf({"同",2R,4R,6R},20,7,horizontal)
        Dim result=MannWhitneyApplicationService.Run(first,second,New MannWhitneyOptions(False,False,False))
        CollectionAssert.AreEqual(New Double(){1,2,2,5},result.Input.Groups(0)) : CollectionAssert.AreEqual(New Double(){2,4,6},result.Input.Groups(1))
        Assert.AreEqual(3R,result.Ranks.U1) : Assert.AreEqual(.4R,result.Ranks.ExactTwoSidedPValue)
        Assert.AreEqual(7,result.Input.Sources.Count)
        Dim gap=result.Input.Sources(1)
        Assert.AreEqual(If(horizontal,5,8),gap.WorksheetRow) : Assert.AreEqual(If(horizontal,5,2),gap.WorksheetColumn)
        Assert.AreEqual(0,gap.GroupIndex) : Assert.AreEqual(1,gap.ObservationIndex)
        Assert.AreEqual("book",gap.WorkbookId) : Assert.AreEqual("sheet",gap.WorksheetId)
        Assert.AreEqual(SpreadsheetCellKind.Blank,If(horizontal,first.Rows(0)(2),first.Rows(2)(0)).Kind)
    End Sub
    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)>
    Public Sub HeaderModesRetainEligibleSingletonsWithoutChangingTAdmission(mode As Integer)
        Dim header=CType(mode,SpreadsheetHeaderMode),values=If(mode=1,New Object(){1R},New Object(){"1",1R})
        Dim a=RangeOf(values,5,2),b=RangeOf(If(mode=1,New Object(){2R},New Object(){"1",2R}),20,7)
        Dim result=MannWhitneyApplicationService.Run(a,b,New MannWhitneyOptions(False,False,False,header:=header))
        Assert.AreEqual(1,result.Input.Groups(0).Length) : Assert.AreEqual(1,result.Input.Groups(1).Length)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() IndependentSampleAdmission.Parse(a,b,header))
    End Sub
    <TestMethod>
    Public Sub LongRowsAlignBeforeIndependentMissingExclusionAndTwoGroupsRemainInParserOrder()
        Dim range As New SpreadsheetRangeData With {.WorkbookId="book",.WorksheetId="sheet",.StartRow=5,.StartColumn=2,.RowCount=7,.ColumnCount=2,.Address="B5:C11",
            .Rows=New List(Of List(Of SpreadsheetCellValue)) From {
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Group"),SpreadsheetCellValue.TextCell("Value")},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("A"),SpreadsheetCellValue.NumberCell(1)},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("B"),SpreadsheetCellValue.NumberCell(2)},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.BlankCell(),SpreadsheetCellValue.BlankCell()},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("A"),SpreadsheetCellValue.NumberCell(3)},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("B"),SpreadsheetCellValue.NumberCell(4)},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("B"),SpreadsheetCellValue.NumberCell(5)}}}
        Dim actual=MannWhitneyApplicationService.Run(range,New MannWhitneyOptions(False,False,False,orientation:=SpreadsheetGroupedOrientation.LongFormat))
        CollectionAssert.AreEqual(New Double(){1,3},actual.Input.Groups(0)) : CollectionAssert.AreEqual(New Double(){2,4,5},actual.Input.Groups(1))
        CollectionAssert.AreEqual(New Integer(){6,7,9,10,11},actual.Input.Sources.Select(Function(s) s.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(New Integer(){0,1,0,1,1},actual.Input.Sources.Select(Function(s) s.GroupIndex).ToArray())
        CollectionAssert.AreEqual(New Integer(){0,0,1,1,2},actual.Input.Sources.Select(Function(s) s.ObservationIndex).ToArray())
        Dim direct=MannWhitneyApplicationService.Run(New GroupedNumericData({"A","B"},{New Double(){1,3},New Double(){2,4,5}}),New MannWhitneyOptions(False,False,False))
        Assert.AreEqual(direct.Ranks.U1,actual.Ranks.U1) : Assert.AreEqual(0,direct.Input.Sources.Count)
        Assert.ThrowsException(Of ArgumentException)(Function() MannWhitneyApplicationService.Run(range,range,New MannWhitneyOptions(False,False,False,orientation:=SpreadsheetGroupedOrientation.LongFormat)))
    End Sub
    <TestMethod>
    Public Sub InvalidCellsExtraGroupsAndBoundsDoNotPublishResults()
        Dim bad=RangeOf({"A","12",1R},5,2),valid=RangeOf({"B",2R},20,7)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() MannWhitneyApplicationService.Run(bad,valid,New MannWhitneyOptions(False,False,False)))
        bad=RangeOf({"A",1R},5,2) : bad.RowCount+=1
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Function() MannWhitneyApplicationService.Run(bad,valid,New MannWhitneyOptions(False,False,False)))
        Assert.ThrowsException(Of ArgumentException)(Function() MannWhitneyApplicationService.Run(New GroupedNumericData({"A","B","C"},{New Double(){1},New Double(){2},New Double(){3}})))
    End Sub
    Private Class CancelProgress
        Implements IProgressReporter
        Friend Source As CancellationTokenSource
        Public Sub Report(percent As Integer,Optional message As String=Nothing) Implements IProgressReporter.Report
            Source.Cancel()
        End Sub
    End Class
    <TestMethod>
    Public Sub ExactProgressCancellationCannotReturnACompletedPreparation()
        Dim source As New CancellationTokenSource(),progress As New CancelProgress With {.Source=source}
        Assert.ThrowsException(Of OperationCanceledException)(Function() MannWhitneyApplicationService.Run(New GroupedNumericData({"A","B"},{New Double(){1,2,2,5},New Double(){2,4,6}}),New MannWhitneyOptions(False,False,False),source.Token,progress))
    End Sub
End Class
