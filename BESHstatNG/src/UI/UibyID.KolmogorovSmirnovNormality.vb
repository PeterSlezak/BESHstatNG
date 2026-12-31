Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Partial Public Class UibyID
    Private Sub UpdateKsControls() Handles ckKolmogorovSmirnov.CheckedChanged, cmbKsNullMode.SelectedIndexChanged, TabPage_OptionsNormality.Enter
        Dim enabled=Me.ckKolmogorovSmirnov.Checked,fixedMode=Me.cmbKsNullMode.SelectedIndex=1
        Me.cmbKsNullMode.Enabled=enabled
        Me.txtKsMean.Enabled=enabled AndAlso fixedMode
        Me.txtKsStandardDeviation.Enabled=enabled AndAlso fixedMode
        Me.cmbKsReplicates.Enabled=enabled AndAlso Not fixedMode
        Me.lblKsAlpha.Text="Effective alpha: " & AppGlobals.DefaultAlpha.ToString(CultureInfo.CurrentCulture)
    End Sub
    Private Function NormalityOptionValues() As Object()
        Dim values As New Collections.Generic.List(Of Object) From {
            Me.optByID.Checked, Me.optByColumn.Checked, Me.ckDescriptiveStatistics_Normality.Checked,
            Me.ckBoxPlot_Normality.Checked, AppGlobals.DefaultAlpha, Me.ckKolmogorovSmirnov.Checked}
        If Me.ckKolmogorovSmirnov.Checked Then
            values.Add(Me.cmbKsNullMode.SelectedIndex)
            If Me.cmbKsNullMode.SelectedIndex = 1 Then
                values.Add(Me.txtKsMean.Text)
                values.Add(Me.txtKsStandardDeviation.Text)
            Else
                values.Add(Me.cmbKsReplicates.SelectedIndex)
            End If
        End If
        Return values.ToArray()
    End Function

    Friend Function ReadKsOptions() As KolmogorovSmirnovNormalityOptions
        If CInt(Me.Tag)<>HelpTopic.NormalityTests OrElse Not Me.ckKolmogorovSmirnov.Checked Then Return Nothing
        UpdateKsControls()
        Return WindowsKolmogorovSmirnovNormality.OptionsFromText(Me.cmbKsNullMode.SelectedIndex=1,Me.txtKsMean.Text,Me.txtKsStandardDeviation.Text,If(Me.cmbKsReplicates.SelectedIndex=0,1999,9999),CultureInfo.CurrentCulture)
    End Function
    Friend Function PrepareNormalityKolmogorovSmirnovNormality(data As MultiGroupsUnpairedData) As WindowsPreparedAssumptionReport
        Return WindowsAssumptionReportAdapter.Prepare(data,New AssumptionReportOptions(AssumptionReportKind.Normality,ReadKsOptions(),Me.ckDescriptiveStatistics_Normality.Checked,Me.ckBoxPlot_Normality.Checked,AppGlobals.DefaultAlpha))
    End Function
    Private Sub RunNormalityKolmogorovSmirnovNormality(data As MultiGroupsUnpairedData)
        optionalChartRun?.EnsureCurrent()
        Dim prepared = PrepareNormalityKolmogorovSmirnovNormality(data)
        Dim charts = KolmogorovSmirnovChartPreparation.Prepare(prepared.Computation.KolmogorovSmirnov)
        prepared.Tables.Add(charts.StatusTable.ToLegacyTable())
        Dim drawings As New Collections.Generic.List(Of NativeWorksheetDrawing)
        If prepared.Box IsNot Nothing Then drawings.Add(New NativeWorksheetDrawing("Box plot", AddressOf prepared.Box.AddBoxPlotAt, rows:=28, columns:=16))
        For Each spec In charts.Specs
            Dim plot = spec
            drawings.Add(NativeWorksheetDrawing.AtAnchor("Kolmogorov–Smirnov plot", 700, 460,
                Sub(sheet, anchor, notice) CumulativeDistributionPlotExcel.AddKsChart(sheet, plot, CDbl(anchor.Left), CDbl(anchor.Top)),
                unavailable:=If(plot.Available, Nothing, charts.Diagnostic)))
        Next
        PublishWorksheetTables(prepared.Tables, drawings, NormalityOverwriteConfirmation)
    End Sub

    Private Sub KolmogorovSmirnovChartFailure(failure As Exception)
        Try
            CoreServices.Logger.Warn("Numeric tables written; one or more KS charts unavailable/incomplete. Code " & UserFaultMapper.FromException(failure).Code)
        Catch
        End Try
        MsgBox("The statistical tables were written successfully. One or more KS charts could not be completed; see the KS chart-status table for geometry limits. Existing charts were preserved.",MsgBoxStyle.Exclamation,"KS chart only failure")
    End Sub
End Class
