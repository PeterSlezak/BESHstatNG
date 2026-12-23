Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

''' <summary>Selected contingency charts share the prepared report, captured destination
''' and owned chart-first output. Existing report-only callers are unchanged.</summary>
Friend NotInheritable Class WindowsContingencyPlotOutput
    Private Sub New()
    End Sub

    Friend Shared Function Prepare(key As String, title As String, build As Func(Of StatisticalPlotSpec)) As StatisticalPlotSpec
        Try
            Dim result = build()
            If result Is Nothing Then Throw New InvalidOperationException("The chart preparation returned no specification.")
            Return result
        Catch ex As OperationCanceledException
            Throw
        Catch ex As DocumentLifecycleException
            Throw
        Catch ex As Exception
            Return StatisticalPlotSpec.Unavailable(key, title, "The requested chart could not be prepared (" & ex.GetType().Name & "); the statistical report is retained.")
        End Try
    End Function

    Friend Shared Sub Execute(owner As System.Windows.Forms.Form, report As ContingencyReportResult,
                              plots As IReadOnlyList(Of StatisticalPlotSpec), inputs As Excel2007RefEdit(),
                              output As Excel2007RefEdit, destination As Func(Of Integer),
                              sourceCurrent As System.Action, Optional destinationBook As InteropExcel.Workbook = Nothing,
                              Optional inputNotice As String = Nothing, Optional fittedReport As WorksheetReportSession = Nothing)
        If report Is Nothing OrElse Not report.Success Then Throw New InvalidOperationException("A successful contingency report is required for publication.")
        Dim drawings As New List(Of NativeWorksheetDrawing)
        For Each spec In plots
            Dim plot = spec
            drawings.Add(NativeWorksheetDrawing.AtAnchor(plot.Title, 560, 340,
                Sub(sheet, anchor, notice) StatisticalPlotExcel.AddPlot(sheet, plot, CDbl(anchor.Left), CDbl(anchor.Top)),
                unavailable:=If(plot.Available, Nothing, plot.Diagnostic)))
        Next
        If fittedReport Is Nothing Then
            StatisticalOutputSession.PublishTables(owner, report.ToLegacyTables(), inputs, output, destination, sourceCurrent,
                inputNotice, drawings:=drawings, newWorksheetBook:=destinationBook)
        Else
            fittedReport.Complete(StatisticalOutputSession.DescribeTables(report.ToLegacyTables()), inputNotice, chartRequirements:=drawings)
            fittedReport.Publish(owner, output, destination, sourceCurrent, newWorksheetBook:=destinationBook)
        End If
    End Sub
End Class
