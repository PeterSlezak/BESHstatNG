Option Strict On
Imports System
Imports System.Globalization
Imports BESHStatNG.ExcelCommon
Imports BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Partial Public Class UibyID
    Private Sub UpdateKsControls63() Handles ckKolmogorovSmirnov.CheckedChanged,cmbKsNullMode.SelectedIndexChanged
        Dim enabled=Me.ckKolmogorovSmirnov.Checked,fixedMode=Me.cmbKsNullMode.SelectedIndex=1
        Me.cmbKsNullMode.Enabled=enabled
        Me.txtKsMean.Enabled=enabled AndAlso fixedMode
        Me.txtKsStandardDeviation.Enabled=enabled AndAlso fixedMode
        Me.cmbKsReplicates.Enabled=enabled AndAlso Not fixedMode
        Me.lblKsAlpha.Text="Effective alpha: " & AppGlobals.DefaultAlpha.ToString(CultureInfo.CurrentCulture)
    End Sub
    Friend Function ReadKsOptions63() As KsNormalityOptions63
        If CInt(Me.Tag)<>HelpTopic.NormalityTests OrElse Not Me.ckKolmogorovSmirnov.Checked Then Return Nothing
        UpdateKsControls63()
        Return WindowsKsNormality63.OptionsFromText(Me.cmbKsNullMode.SelectedIndex=1,Me.txtKsMean.Text,Me.txtKsStandardDeviation.Text,If(Me.cmbKsReplicates.SelectedIndex=0,1999,9999),CultureInfo.CurrentCulture)
    End Function
    Friend Function PrepareNormalityKs63(data As MultiGroupsUnpairedData) As WindowsPreparedAssumptionReport
        Return WindowsAssumptionReportAdapter.Prepare(data,New AssumptionReportOptions(AssumptionReportKind.Normality,ReadKsOptions63(),Me.ckDescriptiveStatistics.Checked,Me.ckBoxPlot.Checked,AppGlobals.DefaultAlpha))
    End Function
    Private Sub RunNormalityKs63(data As MultiGroupsUnpairedData)
        Dim guard=optionalChartRun61
        guard.EnsureCurrent()
        Dim prepared=PrepareNormalityKs63(data),tables=prepared.Tables,box=prepared.Box
        guard.EnsureCurrent() : guard.FreezeInput()
        Dim writer=GetResultWriter()
        BindOptionalOutput61(guard,writer)
        Dim report As New ProcessListofResultTables(tables)
        Dim approved As Func(Of Boolean)=Function() OptionalChartConsent61(guard,Function() Not AreaCheck(writer.RowID,writer.ColID,report.TotRows+tables.Count-1,report.TotCols,writer.ws) OrElse MsgBox("Output range not empty! Overwrite?",MsgBoxStyle.YesNo Or MsgBoxStyle.Exclamation,"Overwrite?")=vbYes)
        Dim reportBottom As Func(Of Double)=Function() CDbl(DirectCast(writer.ws.Cells(writer.RowID+1,writer.ColID),Range).Top)
        Dim boxAction As Func(Of Double)=Nothing
        If box IsNot Nothing Then boxAction=Function()
            Dim bottom=reportBottom()
            box.SetWs=writer.ws
            box.CreatedChart52=Sub(shape) bottom=Math.Max(bottom,CDbl(shape.Top)+CDbl(shape.Height))
            Try
                box.AddBoxPlot()
            Finally
                box.CreatedChart52=Nothing
            End Try
            Return bottom
        End Function
        ExecuteOptionalChart61(guard,approved,Sub() report.writeToSheet(writer,True),boxAction,Nothing,reportBottom,AddressOf OptionalChartFailure61)
    End Sub
End Class
