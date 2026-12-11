Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class BlockedSubjectWindowsTests
    Private Shared Function Acquired() As MultiGroupsPairedData
        Dim imported As New DataObj
        imported.DataImportRawMatrix(New Object(,) {{1,4,3},{2,1,6},{9,Nothing,8},{4,7,5},{6,3,9}}, {"V1","V2","V3"}, firstSourceRow:=6)
        Dim message As String=""
        Dim result=WindowsPairedInputAdapter.SelectBlocks(imported,message)
        Assert.AreEqual("",message)
        Return result
    End Function
    <TestMethod>
    Public Sub ActualNativePreparationConsumesCapturedSurvivingRowsWithoutRefit()
        Dim data=Acquired(), evidence=WindowsPairedInputAdapter.GetBlockEvidence(data)
        CollectionAssert.AreEqual(New Integer() {6,7,9,10},evidence.Blocks.Select(Function(b) b(0).WorksheetRow).ToArray())
        Dim expected=AnovaWorkflowPolicy.RunRepeated(data.X,data.varNames,New RepeatedAnovaWorkflowOptions(),evidence)
        Dim actual=WindowsAnovaWorkflowAdapter.Repeated(data,New RepeatedAnovaWorkflowOptions())
        BlockedSubjectPreparationTests.EqualTables(expected.ToLegacyTables(),actual.Tables)
        Assert.AreEqual(1,actual.Report.Calls.Where(Function(c) c="compute").Count())
        Dim old=FriedmanReportPolicy.Prepare(data.X,data.varNames,0.05)
        BlockedSubjectPreparationTests.EqualTables(old.Tables,Ui0OneRefeditMulticol.CreateFriedmanPreparation(data,0.05,New FriedmanPlotOptions()).Tables)
    End Sub
    <DataTestMethod> <DataRow("value")> <DataRow("name")> <DataRow("shape")>
    Public Sub StaleLegacyDtoCannotBorrowOriginalProvenance(kind As String)
        Dim data=Acquired()
        Select Case kind
            Case "value" : data.X(0,0)=999
            Case "name" : data.varNames(0)="changed"
            Case "shape" : data.X=New Double(,) {{1,2,3}}
        End Select
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WindowsAnovaWorkflowAdapter.Repeated(data,New RepeatedAnovaWorkflowOptions()))
        Assert.ThrowsException(Of ArgumentException)(Sub() Ui0OneRefeditMulticol.CreateFriedmanPreparation(data,0.05,New FriedmanPlotOptions()))
    End Sub
End Class
