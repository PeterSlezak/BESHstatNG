Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

Partial Public Class Ui0OneRefeditMulticol
    Private ordinalPlotRunning As Boolean

    Friend Shared Function PrepareOrdinalReport(imported As DataObj, options As RxCReportOptions) As ContingencyReportResult
        Return WindowsContingencyInputAdapter.AnalyzeRxC(imported, options)
    End Function

    Friend Shared Function PrepareOrdinalPlots(report As ContingencyReportResult) As IReadOnlyList(Of StatisticalPlotSpec)
        If report Is Nothing Then Throw New ArgumentNullException(NameOf(report))
        If Not report.Success OrElse report.Intervals.Count = 0 Then Return Array.Empty(Of StatisticalPlotSpec)()
        Try
            Return OrdinalAssociationPlot.Build(report.Intervals)
        Catch ex As OperationCanceledException
            Throw
        Catch ex As DocumentLifecycleException
            Throw
        Catch ex As Exception
            Return {StatisticalPlotSpec.Unavailable("ordinal-association", "Ordinal association confidence intervals",
                "The requested charts could not be prepared (" & ex.GetType().Name & "); the statistical report is retained.")}
        End Try
    End Function

    Private Function OrdinalPlotStamp() As String
        Return String.Join("|", {CStr(Me.Tag), Me.RefEdit1.Address, If(Me.optWorkbook.Checked OrElse Me.optWorksheet.Checked, "", Me.RefEditOutput.Address),
            Me.optOutputRange.Checked.ToString(), Me.optWorksheet.Checked.ToString(), Me.optWorkbook.Checked.ToString(),
            Me.ckNominalAssociation.Checked.ToString(), Me.ckFFH.Checked.ToString(), Me.ckOrdinal.Checked.ToString(),
            Me.ckCochranArmitage.Checked.ToString(), Me.spinBtnAlphaICC.Value.ToString(CultureInfo.InvariantCulture)})
    End Function

    Private Sub RunOrdinalPlots()
        If ordinalPlotRunning Then Throw New InvalidOperationException("An ordinal-association plot analysis is already running on this form.")
        ordinalPlotRunning = True
        Try
            Dim outputKind = If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0))
            Dim stamp = OrdinalPlotStamp(), sourceAddress = Me.RefEdit1.InputAddress()
            Dim sourceContext = Me.RefEdit1.ExcelWorkBook, outputContext = If(outputKind = 0, Me.RefEditOutput.ExcelWorkBook, Nothing)
            Dim selectedInputCheck = WindowsInputRanges.CaptureInputContext({Me.RefEdit1})
            Dim sourceSheet = WorksheetFromRefAdress(sourceAddress, sourceContext)
            Dim current As Func(Of Boolean) = Function()
                                                 If Me.IsDisposed OrElse Not ordinalPlotRunning OrElse stamp <> OrdinalPlotStamp() OrElse
                                                     Not Object.ReferenceEquals(sourceContext, Me.RefEdit1.ExcelWorkBook) OrElse (outputKind = 0 AndAlso Not Object.ReferenceEquals(outputContext, Me.RefEditOutput.ExcelWorkBook)) Then Return False
                                                 Try
                                                     selectedInputCheck()
                                                 Catch ex As ArgumentException
                                                     Return False
                                                 End Try
                                                 Return True
                                             End Function
            Using session = StatisticalOutputSession.Capture(sourceSheet, outputKind, If(outputKind=0,Me.RefEditOutput.OutputAddress(),""), outputContext, current)
                session.EnsureCurrent()
                Dim sourceBook = DirectCast(sourceSheet.Parent, InteropExcel.Workbook)
                Dim operation = PrepareTableInput()
                Dim imported As New DataObj
                operation.ImportInto(0, imported)
                operation.ConfirmInput()
                session.EnsureCurrent()
                Dim report = PrepareOrdinalReport(imported, New RxCReportOptions With {
                    .Alpha = CDbl(Me.spinBtnAlphaICC.Value), .Nominal = Me.ckNominalAssociation.Checked,
                    .Exact = Me.ckFFH.Checked, .Ordinal = Me.ckOrdinal.Checked, .Trend = Me.ckCochranArmitage.Checked})
                session.EnsureCurrent()
                If Not report.Success Then
                    MsgBox(report.Validation.Issues.First(Function(item) item.Severity = SpreadsheetValidationSeverity.Error).Message, vbExclamation) : Return
                End If
                For Each issue In report.Validation.Issues
                    If issue.Severity = SpreadsheetValidationSeverity.Warning Then MsgBox(issue.Message, vbOKOnly, "Cochran-Armitage test")
                Next
                session.EnsureCurrent()
                Dim plots = PrepareOrdinalPlots(report)
                session.EnsureCurrent()
                WindowsContingencyPlotOutput.Execute(Me, report, plots, {Me.RefEdit1}, Me.RefEditOutput,
                    Function() If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0)),
                    AddressOf session.EnsureCurrent, sourceBook, operation.InputWarning, fittedReport)
            End Using
        Finally
            ordinalPlotRunning = False
        End Try
    End Sub
End Class
