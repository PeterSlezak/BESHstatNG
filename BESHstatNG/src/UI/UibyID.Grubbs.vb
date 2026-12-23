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
        optionalChartRun?.EnsureCurrent()
        Dim prepared = PrepareGrubbs(data)
        Dim drawings As New Collections.Generic.List(Of NativeWorksheetDrawing)
        If prepared.Box IsNot Nothing Then drawings.Add(New NativeWorksheetDrawing("Box plot", AddressOf prepared.Box.AddBoxPlotAt, rows:=28, columns:=16))
        For Each group In prepared.Computation.GrubbsResults
            Dim plot = group.PreparePlot().Plot
            drawings.Add(NativeWorksheetDrawing.AtAnchor(plot.Title, 560, 340,
                Sub(sheet, anchor, notice) StatisticalPlotExcel.AddPlot(sheet, plot, CDbl(anchor.Left), CDbl(anchor.Top)),
                unavailable:=If(plot.Available, Nothing, plot.Diagnostic)))
        Next
        PublishWorksheetTables(prepared.Tables, drawings)
    End Sub

    Private Sub StatisticalChartFailure(failure As Exception)
        Try
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger.Warn("Statistical tables written; requested chart unavailable/incomplete. Code " & UserFaultMapper.FromException(failure).Code)
        Catch
        End Try
        MsgBox("The statistical tables were written. One or more requested charts could not be completed: " & failure.Message,MsgBoxStyle.Exclamation,"Chart-only diagnostic")
    End Sub
End Class
