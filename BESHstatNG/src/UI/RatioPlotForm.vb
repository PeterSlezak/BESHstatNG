Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

Partial Public Class Ui82x2
    Private ratioPlotRunning As Boolean

    Friend Shared Function PrepareRatioReport(imported As DataObj, a As Double, b As Double, c As Double, d As Double,
                                             options As TwoByTwoReportOptions, useWorksheet As Boolean) As ContingencyReportResult
        If useWorksheet Then
            Dim input = WindowsContingencyInputAdapter.PrepareWorksheet(imported,
                New SpreadsheetContingencyCountParseOptions With {.HasColumnHeaders = False, .HasRowLabels = False}, True)
            If Not input.Success Then Return New ContingencyReportResult(Array.Empty(Of ContingencySemanticTable)(), input.Validation.Issues)
            Return WindowsContingencyInputAdapter.AnalyzePrepared(input.Data, options)
        End If
        Return WindowsContingencyInputAdapter.AnalyzeDialog(a, b, c, d, options)
    End Function

    Friend Shared Function PrepareRatioPlots(report As ContingencyReportResult, options As TwoByTwoReportOptions) As IReadOnlyList(Of StatisticalPlotSpec)
        If report Is Nothing Then Throw New ArgumentNullException(NameOf(report))
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        Dim plots As New List(Of StatisticalPlotSpec)
        If Not report.Success Then Return plots.AsReadOnly()
        If options.OddsRatio Then plots.Add(WindowsContingencyPlotOutput.Prepare("odds-ratio", "Odds ratio confidence intervals", Function() ContingencyForestPlot.BuildOddsRatio(report.Intervals)))
        If options.RiskRatio Then plots.Add(WindowsContingencyPlotOutput.Prepare("risk-ratio", "Risk ratio confidence interval", Function() ContingencyForestPlot.BuildRiskRatio(report.Intervals)))
        Return plots.AsReadOnly()
    End Function

    Private Function RatioPlotStamp() As String
        Return String.Join("|", {CStr(Me.Tag), Me.RefEdit1_WorksheetData.Address, If(Me.optWorkbook.Checked OrElse Me.optWorksheet.Checked, "", Me.RefEditOutput.Address),
            Me.optWorksheetData.Checked.ToString(), Me.optScreenData.Checked.ToString(),
            Me.optOutputRange.Checked.ToString(), Me.optWorksheet.Checked.ToString(), Me.optWorkbook.Checked.ToString(),
            Me.ckFisher.Checked.ToString(), Me.ckChi2.Checked.ToString(), Me.ckAssociation.Checked.ToString(),
            Me.ckLiddel.Checked.ToString(), Me.ckOR.Checked.ToString(), Me.ckRR.Checked.ToString(),
            Me.spinBtnAlpha.Value.ToString(CultureInfo.InvariantCulture),
            Me.spinBtnA.Value.ToString(CultureInfo.InvariantCulture), Me.spinBtnB.Value.ToString(CultureInfo.InvariantCulture),
            Me.spinBtnC.Value.ToString(CultureInfo.InvariantCulture), Me.spinBtnD.Value.ToString(CultureInfo.InvariantCulture)})
    End Function

    Private Sub RunRatioPlots(options As TwoByTwoReportOptions)
        If ratioPlotRunning Then Throw New InvalidOperationException("A ratio-plot analysis is already running on this form.")
        ratioPlotRunning = True
        Try
            If Not Me.optWorksheetData.Checked AndAlso Not Me.optScreenData.Checked Then
                MsgBox("Select a count input source.", vbOKOnly, "2x2 table analysis") : Return
            End If
            Dim outputKind = If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0))
            Dim stamp = RatioPlotStamp(), sourceAddress = If(Me.optWorksheetData.Checked, Me.RefEdit1_WorksheetData.InputAddress(), "")
            Dim sourceContext = Me.RefEdit1_WorksheetData.ExcelWorkBook, outputContext = If(outputKind = 0, Me.RefEditOutput.ExcelWorkBook, Nothing)
            Dim selectedInputCheck As System.Action = Nothing
            If Me.optWorksheetData.Checked Then selectedInputCheck = WindowsInputRanges.CaptureInputContext({Me.RefEdit1_WorksheetData})
            Dim sourceSheet As InteropExcel.Worksheet = Nothing
            If Me.optWorksheetData.Checked Then sourceSheet = WorksheetFromRefAdress(sourceAddress, sourceContext)
            Dim current As Func(Of Boolean) = Function()
                                                 If Me.IsDisposed OrElse Not ratioPlotRunning OrElse stamp <> RatioPlotStamp() OrElse
                                                     Not Object.ReferenceEquals(sourceContext, Me.RefEdit1_WorksheetData.ExcelWorkBook) OrElse (outputKind = 0 AndAlso Not Object.ReferenceEquals(outputContext, Me.RefEditOutput.ExcelWorkBook)) Then Return False
                                                 Try
                                                     selectedInputCheck?.Invoke()
                                                 Catch ex As ArgumentException
                                                     Return False
                                                 End Try
                                                 Return True
                                             End Function
            Using session = StatisticalOutputSession.Capture(sourceSheet, outputKind, If(outputKind=0,Me.RefEditOutput.OutputAddress(),""), outputContext, current)
                session.EnsureCurrent()
                Dim imported As DataObj = Nothing
                Dim inputs As Excel2007RefEdit() = Array.Empty(Of Excel2007RefEdit)()
                Dim inputNotice As String = Nothing
                If Me.optWorksheetData.Checked Then
                    inputs = {Me.RefEdit1_WorksheetData}
                    imported = New DataObj
                    Dim operation = PrepareWorksheetInput()
                    operation.ImportInto(0, imported)
                    operation.ConfirmInput()
                    inputNotice = operation.InputWarning
                End If
                session.EnsureCurrent()
                Dim report = PrepareRatioReport(imported, CDbl(Me.spinBtnA.Value), CDbl(Me.spinBtnB.Value),
                    CDbl(Me.spinBtnC.Value), CDbl(Me.spinBtnD.Value), options, Me.optWorksheetData.Checked)
                session.EnsureCurrent()
                For Each issue In report.Validation.Issues
                    If issue.Severity = SpreadsheetValidationSeverity.Warning Then MsgBox(issue.Message, vbOKOnly, "Fisher's exact test")
                Next
                session.EnsureCurrent()
                If Not report.Success Then
                    MsgBox(report.Validation.Issues.First(Function(item) item.Severity = SpreadsheetValidationSeverity.Error).Message, vbOKOnly, "2x2 table analysis") : Return
                End If
                Dim plots = PrepareRatioPlots(report, options)
                session.EnsureCurrent()
                Dim targetBook = If(inputs.Length > 0, sourceContext,
                    If(outputKind = 1, TryCast(AppGlobals.app.ActiveWorkbook, InteropExcel.Workbook), Nothing))
                WindowsContingencyPlotOutput.Execute(Me, report, plots, inputs, Me.RefEditOutput,
                    Function() If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0)),
                    AddressOf session.EnsureCurrent, targetBook, inputNotice, fittedReport)
            End Using
        Finally
            ratioPlotRunning = False
        End Try
    End Sub
End Class
