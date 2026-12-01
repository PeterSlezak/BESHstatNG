Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports System.Drawing
Imports System.Security.Cryptography
Imports System.Security.Policy
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Public Class Ui82x2
    Private inputContextCheck As System.Action
    Friend Property InputOperationFactory As Func(Of String, System.Action, WindowsImportOperation)

    Sub New(tagn As Integer)

        ' This call is required by the designer.
        InitializeComponent()
        Me.Tag = tagn
        ' Add any initialization after the InitializeComponent() call.
        Me.RefEdit1_WorksheetData.ExcelConnector = AppGlobals.app
        Me.RefEditOutput.ExcelConnector = AppGlobals.app
        Me.spinBtnAlpha.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlpha.Minimum, Me.spinBtnAlpha.Maximum)
        Me.WireHelp(Me.btnHelp)
    End Sub

    Private Sub btCompute_Click(sender As Object, e As System.EventArgs) Handles btCompute.Click
        If inputContextCheck IsNot Nothing Then Return
        Try
            If ratioPlotRunning Then Throw New InvalidOperationException("A ratio-plot analysis is already running on this form.")
            Dim options As New Global.BESHStatNG.Excel.Common.TwoByTwoReportOptions With {
                .Alpha = CDbl(Me.spinBtnAlpha.Value), .Fisher = Me.ckFisher.Checked,
                .ChiSquare = Me.ckChi2.Checked, .Association = Me.ckAssociation.Checked,
                .Liddell = Me.ckLiddel.Checked, .OddsRatio = Me.ckOR.Checked, .RiskRatio = Me.ckRR.Checked}
            If options.OddsRatio OrElse options.RiskRatio Then
                RunRatioPlots(options)
                Return
            End If
            Dim report As Global.BESHStatNG.Excel.Common.ContingencyReportResult
            If Me.optWorksheetData.Checked Then
                inputContextCheck = WindowsInputRanges.CaptureInputContext({Me.RefEdit1_WorksheetData})
                Dim input = WindowsContingencyInputAdapter.ParseWorksheet(Me.getDataMultipleGroups(),
                    New Global.BESHStatNG.Excel.Common.SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False, .HasRowLabels = False}, True)
                If Not input.Success Then
                    MsgBox(input.Validation.Issues.First(Function(i) i.Severity = Global.BESHStatNG.Excel.Common.SpreadsheetValidationSeverity.Error).Message, vbOKOnly, "2x2 table analysis")
                    Exit Sub
                End If
                report = Global.BESHStatNG.Excel.Common.ContingencyReportPolicy.TwoByTwo(input.Data, options)
            ElseIf Me.optScreenData.Checked Then
                report = WindowsContingencyInputAdapter.AnalyzeDialog(CDbl(Me.spinBtnA.Value), CDbl(Me.spinBtnB.Value),
                    CDbl(Me.spinBtnC.Value), CDbl(Me.spinBtnD.Value), options)
            Else
                MsgBox("Select a count input source.", vbOKOnly, "2x2 table analysis")
                Exit Sub
            End If
            For Each issue In report.Validation.Issues
                If issue.Severity = Global.BESHStatNG.Excel.Common.SpreadsheetValidationSeverity.Warning Then
                    MsgBox(issue.Message, vbOKOnly, "Fisher's exact test")
                End If
            Next
            If Not report.Success Then
                MsgBox(report.Validation.Issues.First(Function(i) i.Severity = Global.BESHStatNG.Excel.Common.SpreadsheetValidationSeverity.Error).Message, vbOKOnly, "2x2 table analysis")
                Exit Sub
            End If
            Dim res = report.ToLegacyTables()

            'Dump outputs
            Dim WriteRes = GetResultWriter() 'pass just table from the main test output
            Dim rr = New ProcessListofResultTables(res)
            Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
            Dim totcols As Integer = rr.TotCols
            If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
                If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                    Exit Sub
                End If
            End If

            rr.writeToSheet(WriteRes, True)
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True)
        Finally
            inputContextCheck = Nothing
        End Try
    End Sub

    Friend Function getDataMultipleGroups() As DataObj
        Dim imported As New DataObj
        Dim operation = PrepareWorksheetInput()
        operation.ImportInto(0, imported)
        Return imported
    End Function

    Friend Function PrepareWorksheetInput() As WindowsImportOperation
        Dim reference = Me.RefEdit1_WorksheetData.InputAddress()
        Dim verify = WindowsInputRanges.CaptureInputContext({Me.RefEdit1_WorksheetData})
        If InputOperationFactory IsNot Nothing Then Return InputOperationFactory(reference, verify)
        Return ExcelDnaDataImporter.PrepareImports({reference}, {True}, Me.RefEdit1_WorksheetData.ExcelWorkBook, checkpoint:=verify)
    End Function

    Private Function GetResultWriter() As ExcelDnaResultWriter
        inputContextCheck?.Invoke()
        Return CreateRefEditResultWriter(Me.optWorkbook.Checked, Me.optWorksheet.Checked, Me.RefEditOutput, If(Me.optWorksheetData.Checked, Me.RefEdit1_WorksheetData.ExcelWorkBook, Me.RefEditOutput.ExcelWorkBook))
    End Function

    Private Sub optWorksheetData_Click(sender As Object, e As System.EventArgs) Handles optWorksheetData.Click
        Me.RefEdit1_WorksheetData.Enabled = True
        Me.lblC1.Enabled = False
        Me.lblC2.Enabled = False
        Me.lblR1.Enabled = False
        Me.lblR2.Enabled = False
        Me.spinBtnA.Enabled = False
        Me.spinBtnB.Enabled = False
        Me.spinBtnC.Enabled = False
        Me.spinBtnD.Enabled = False
        If Me.optWorksheetData.Checked Then Me.RefEdit1_WorksheetData.txtAddress.Select()
    End Sub

    Private Sub optScreenData_Click(sender As Object, e As System.EventArgs) Handles optScreenData.Click
        Me.RefEdit1_WorksheetData.Enabled = False
        Me.lblC1.Enabled = True
        Me.lblC2.Enabled = True
        Me.lblR1.Enabled = True
        Me.lblR2.Enabled = True
        Me.spinBtnA.Enabled = True
        Me.spinBtnB.Enabled = True
        Me.spinBtnC.Enabled = True
        Me.spinBtnD.Enabled = True
    End Sub

    Private Sub optOutputRange_Click(sender As Object, e As System.EventArgs) Handles optOutputRange.Click
        Me.RefEditOutput.Enabled = True
        Me.RefEditOutput.txtAddress.Select()
    End Sub

    Private Sub optWorksheet_Click(sender As Object, e As System.EventArgs) Handles optWorksheet.Click
        Me.RefEditOutput.Enabled = False
    End Sub

    Private Sub optWorkbook_Click(sender As Object, e As System.EventArgs) Handles optWorkbook.Click
        Me.RefEditOutput.Enabled = False
    End Sub
End Class
