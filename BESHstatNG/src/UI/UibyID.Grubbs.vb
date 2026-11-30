Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports System
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.Office.Interop.Excel

Partial Public Class UibyID
    Friend Function PrepareGrubbs(data As MultiGroupsUnpairedData) As WindowsPreparedAssumptionReport
        Return WindowsAssumptionReportAdapter.Prepare(data,New AssumptionReportOptions(AssumptionReportKind.Outliers,outlierMethod:=AssumptionOutlierMethod.Grubbs,alpha:=spinBtnAlphaOutliers.Value,descriptive:=ckDescriptive_Outliers.Checked,boxSummary:=ckBoxPlot_Outliers.Checked))
    End Function
    Private Sub RunGrubbs(data As MultiGroupsUnpairedData)
        Dim guard=optionalChartRun
        guard.EnsureCurrent()
        Dim prepared=PrepareGrubbs(data),tables=prepared.Tables,box=prepared.Box
        Dim plots=prepared.Computation.GrubbsResults.Select(Function(group) group.PreparePlot().Plot).ToArray()
        guard.EnsureCurrent() : guard.FreezeInput()
        Dim writer=GetResultWriter()
        BindOptionalOutput(guard,writer)
        Dim report As New ProcessListofResultTables(tables),outputRow=writer.RowID,outputColumn=writer.ColID
        Dim approved As Func(Of Boolean)=Function() OptionalChartConsent(guard,Function() Not AreaCheck(writer.RowID,writer.ColID,report.TotRows+tables.Count-1,report.TotCols,writer.ws) OrElse MsgBox("Output range not empty! Overwrite?",MsgBoxStyle.YesNo Or MsgBoxStyle.Exclamation,"Overwrite?")=vbYes)
        Dim reportBottom As Func(Of Double)=Function() CDbl(DirectCast(writer.ws.Cells(writer.RowID+1,writer.ColID),Range).Top)
        Dim boxAction As Func(Of Double)=Nothing
        If box IsNot Nothing Then boxAction=Function()
            Dim bottom=reportBottom()
            box.SetWs=writer.ws
            box.CreatedStatisticalChart=Sub(shape) bottom=Math.Max(bottom,CDbl(shape.Top)+CDbl(shape.Height))
            Try
                box.AddBoxPlot()
            Finally
                box.CreatedStatisticalChart=Nothing
            End Try
            Return bottom
        End Function
        Dim provisionalTop As Double=0
        OwnedStatisticalPlotOutput.Execute(Of OwnedStatisticalChart)(plots,approved,Function(spec,index)
            Dim anchor=DirectCast(writer.ws.Cells(outputRow,outputColumn),Range)
            If index=0 OrElse provisionalTop=0 Then provisionalTop=CDbl(anchor.Top)
            Dim owned=StatisticalPlotExcel.AddPlot(writer.ws,spec,CDbl(anchor.Left),provisionalTop)
            provisionalTop+=owned.Height+24
            Return owned
        End Function,Sub() report.writeToSheet(writer,True),boxAction,reportBottom,Function(owned,top) owned.Move(CDbl(DirectCast(writer.ws.Cells(outputRow,outputColumn),Range).Left),top),Sub(owned) owned.Delete(),Sub() guard.EnsureCurrent(),AddressOf StatisticalChartFailure)
    End Sub
    Private Sub StatisticalChartFailure(failure As Exception)
        Try
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger.Warn("Statistical tables written; requested chart unavailable/incomplete. Code " & UserFaultMapper.FromException(failure).Code)
        Catch
        End Try
        MsgBox("The statistical tables were written. One or more requested charts could not be completed: " & failure.Message,MsgBoxStyle.Exclamation,"Chart-only diagnostic")
    End Sub
End Class
