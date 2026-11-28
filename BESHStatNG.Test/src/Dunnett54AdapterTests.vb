Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Windows.Forms
Imports BESHStatNG.ExcelCommon
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class Dunnett54AdapterTests
    Private Class Writer54
        Inherits ExcelDnaResultWriter
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Public Sub New()
            MyBase.New(31,7)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent, numberFormat As String, alpha As Double?, autoFit As Boolean, Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block)
        End Sub
    End Class
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualWideAndLongProducersUseOneControlAndTheRealWriter(byId As Boolean)
        Dim data As MultiGroupsUnpairedData, errorText As String=""
        If byId Then
            Dim imported As New DataObj
            imported.DataImportRawMatrix(New Object(,){{"T",3},{"C",1},{"T",4},{"C",2},{"T",6},{"C",3},{"C",4}}, {"Group","Value"}, firstSourceRow:=101, CharCols:=0)
            data=WindowsUnivariateInputAdapter.SelectById(imported,errorText)
        Else
            Dim t As New DataObj, c As New DataObj
            t.DataImportRawMatrix(New Object(,){{3},{4},{6}}, {"T"},firstSourceRow:=101)
            c.DataImportRawMatrix(New Object(,){{1},{2},{3},{4}}, {"C"},firstSourceRow:=101)
            data=WindowsUnivariateInputAdapter.SelectColumns({t,c},errorText)
        End If
        Assert.IsNotNull(data,errorText)
        Dim captured=WindowsAnovaWorkflowAdapter.CaptureDunnettInput54(data)
        Dim options=New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,dunnett:=New DunnettOptions54(DunnettControlSelection54.Choices(captured)(1)),descriptive:=True)
        Dim workflow=WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data,options)
        Assert.AreEqual(5.0,workflow.Dunnett.Result.DegreesOfFreedom)
        Assert.AreEqual(3,workflow.Dunnett.Result.Comparisons(0).Group.Count)
        Assert.AreEqual(4,workflow.Dunnett.Result.Control.Count)
        Assert.AreEqual(1.833333333333333,workflow.Dunnett.Result.Comparisons(0).Difference,1.0E-12)
        Dim tables=workflow.LegacyAnalysis.Tables.Select(Function(model) New AnovaReportTableForTest54(model)).ToList()
        Dim supplements=WindowsAnovaWorkflowAdapter.PrepareSupplements(data,options).Tables
        supplements.InsertRange(0,workflow.Dunnett.Tables.Select(Function(t) t.ToLegacyTable()))
        Dim writer As New Writer54
        Dim process As New ProcessListofResultTables(supplements)
        Assert.AreEqual(13,process.TotCols)
        process.writeToSheet(writer,True)
        Assert.AreEqual(31,writer.Blocks(0).StartRow)
        Assert.AreEqual(7,writer.Blocks(0).StartColumn)
        Assert.IsTrue(writer.Blocks.Any(Function(b) b.StartRow>31))
        Assert.IsTrue(supplements.Last().returnSelf().Cast(Of Object)().Any(Function(v) If(TryCast(v,String),"").Contains("Mean")))
    End Sub
    'Retains a strongly typed capture of the unchanged primary output without native Excel.
    Private Class AnovaReportTableForTest54
        Public Sub New(model As ResultTableOutputModel)
            Me.Model=model
        End Sub
        Public ReadOnly Property Model As ResultTableOutputModel
    End Class
    <TestMethod>
    Public Sub ActualControlConfigurationIsOffEmptyAndUnavailableForOtherMethods()
        Using check As New CheckBox, choices As New ComboBox, load As New Button
            choices.Items.Add("stale") : choices.SelectedIndex=0 : check.Checked=True
            UibyID.ConfigureDunnettControls54(check,choices,load,True)
            Assert.IsFalse(check.Checked)
            Assert.AreEqual(-1,choices.SelectedIndex)
            Assert.AreEqual(0,choices.Items.Count)
            Assert.IsFalse(choices.Enabled)
            UibyID.ConfigureDunnettControls54(check,choices,load,False)
            Assert.IsFalse(check.Visible)
            Assert.IsFalse(load.Visible)
        End Using
    End Sub
    <TestMethod>
    Public Sub ActualCapturedAdapterRunsOnWorkerAndPropagatesCancellation()
        Dim data As New MultiGroupsUnpairedData With {.X={New Double(){1,2,3},New Double(){3,4,5,6}},.varNames={"C","T"}}
        Dim captured=WindowsAnovaWorkflowAdapter.CaptureDunnettInput54(data)
        Dim options=New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,dunnett:=New DunnettOptions54(DunnettControlSelection54.Choices(captured)(0)))
        data.X(0)(0)=1000
        Dim task=System.Threading.Tasks.Task.Run(Function() WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped54(captured,options))
        Dim result=task.GetAwaiter().GetResult()
        Assert.IsTrue(result.Dunnett.Result.Available)
        Assert.AreEqual(2.5,result.Dunnett.Result.Comparisons(0).Difference)
        Dim token As New System.Threading.CancellationToken(True), cancelled=False
        Try
            System.Threading.Tasks.Task.Run(Function() WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped54(captured,options,token)).GetAwaiter().GetResult()
        Catch ex As OperationCanceledException
            cancelled=True : Assert.AreEqual(token,ex.CancellationToken)
        End Try
        Assert.IsTrue(cancelled)
    End Sub
End Class
