Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Partial Public Class UibyID
    Private Sub UpdateKsControls() Handles ckKolmogorovSmirnov.CheckedChanged,cmbKsNullMode.SelectedIndexChanged
        Dim enabled=Me.ckKolmogorovSmirnov.Checked,fixedMode=Me.cmbKsNullMode.SelectedIndex=1
        Me.cmbKsNullMode.Enabled=enabled
        Me.txtKsMean.Enabled=enabled AndAlso fixedMode
        Me.txtKsStandardDeviation.Enabled=enabled AndAlso fixedMode
        Me.cmbKsReplicates.Enabled=enabled AndAlso Not fixedMode
        Me.lblKsAlpha.Text="Effective alpha: " & AppGlobals.DefaultAlpha.ToString(CultureInfo.CurrentCulture)
    End Sub
    Friend Function ReadKsOptions() As KolmogorovSmirnovNormalityOptions
        If CInt(Me.Tag)<>HelpTopic.NormalityTests OrElse Not Me.ckKolmogorovSmirnov.Checked Then Return Nothing
        UpdateKsControls()
        Return WindowsKolmogorovSmirnovNormality.OptionsFromText(Me.cmbKsNullMode.SelectedIndex=1,Me.txtKsMean.Text,Me.txtKsStandardDeviation.Text,If(Me.cmbKsReplicates.SelectedIndex=0,1999,9999),CultureInfo.CurrentCulture)
    End Function
    Friend Function PrepareNormalityKolmogorovSmirnovNormality(data As MultiGroupsUnpairedData) As WindowsPreparedAssumptionReport
        Return WindowsAssumptionReportAdapter.Prepare(data,New AssumptionReportOptions(AssumptionReportKind.Normality,ReadKsOptions(),Me.ckDescriptiveStatistics.Checked,Me.ckBoxPlot.Checked,AppGlobals.DefaultAlpha))
    End Function
    Private Sub RunNormalityKolmogorovSmirnovNormality(data As MultiGroupsUnpairedData)
        Dim reportBottom As Func(Of ExcelDnaResultWriter, Double) =
            Function(writer) CDbl(DirectCast(writer.ws.Cells(writer.RowID + 1, writer.ColID), Range).Top)
        Dim boxAction As Func(Of ExcelDnaResultWriter, WindowsPreparedAssumptionReport, Double) =
            Function(writer, prepared)
                Dim box = prepared.Box
                Dim bottom = reportBottom(writer)
                box.SetWs = writer.ws
                box.CreatedStatisticalChart = Sub(shape) bottom = Math.Max(bottom, CDbl(shape.Top) + CDbl(shape.Height))
                Try
                    box.AddBoxPlot()
                Finally
                    box.CreatedStatisticalChart = Nothing
                End Try
                Return bottom
            End Function
        Dim outputRow As Integer, outputColumn As Integer
        Dim initialLeft As Double, nextProvisionalTop As Double
        Dim create As Func(Of ExcelDnaResultWriter, KolmogorovSmirnovPlotSpec, Integer, KolmogorovSmirnovOwnedChart) =
            Function(writer, spec, index)
                If index = 0 Then
                    Dim anchor = DirectCast(writer.ws.Cells(outputRow, outputColumn), Range)
                    initialLeft = CDbl(anchor.Left) : nextProvisionalTop = CDbl(anchor.Top)
                End If
                Dim owned = KolmogorovSmirnovOwnedChart.Capture(CumulativeDistributionPlotExcel.AddKsChart(writer.ws, spec, initialLeft, nextProvisionalTop))
                nextProvisionalTop += owned.Height + 24
                Return owned
            End Function
        KolmogorovSmirnovChartOutput.Execute(optionalChartRun, Function() PrepareNormalityKolmogorovSmirnovNormality(data),
            Function()
                Dim writer = GetResultWriter()
                outputRow = writer.RowID : outputColumn = writer.ColID
                Return writer
            End Function,
            AddressOf BindOptionalOutput,
            Function(writer, rows, columns) Not AreaCheck(writer.RowID, writer.ColID, rows, columns, writer.ws) OrElse
                MsgBox("Output range not empty! Overwrite?", MsgBoxStyle.YesNo Or MsgBoxStyle.Exclamation, "Overwrite?") = vbYes,
            create, boxAction, reportBottom,
            Function(writer, owned, top) owned.Move(CDbl(DirectCast(writer.ws.Cells(outputRow, outputColumn), Range).Left), top),
            Sub(owned) owned.Shape.Delete(), AddressOf KolmogorovSmirnovChartFailure)
    End Sub
    Private Sub KolmogorovSmirnovChartFailure(failure As Exception)
        Try
            CoreServices.Logger.Warn("Numeric tables written; one or more KS charts unavailable/incomplete. Code " & UserFaultMapper.FromException(failure).Code)
        Catch
        End Try
        MsgBox("The statistical tables were written successfully. One or more KS charts could not be completed; see the KS chart-status table for geometry limits. Existing charts were preserved.",MsgBoxStyle.Exclamation,"KS chart only failure")
    End Sub
End Class
