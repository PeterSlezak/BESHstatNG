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

    Friend Shared Sub Execute(session As StatisticalOutputSession, report As ContingencyReportResult,
                              plots As IReadOnlyList(Of StatisticalPlotSpec))
        If session Is Nothing Then Throw New ArgumentNullException(NameOf(session))
        If report Is Nothing OrElse Not report.Success Then Throw New InvalidOperationException("A successful prepared contingency report is required before output acquisition.")
        If plots Is Nothing Then Throw New ArgumentNullException(NameOf(plots))
        session.EnsureCurrent()
        Dim tables = report.ToLegacyTables(), prepared As New ProcessListofResultTables(tables)
        session.EnsureCurrent() : session.FreezeInput()
        Dim writer = session.AcquireWriter(), outputRow = writer.RowID, outputColumn = writer.ColID
        Dim approved As Func(Of Boolean) = Function()
            session.EnsureCurrent()
            Dim result = Not AreaCheck(writer.RowID, writer.ColID, prepared.TotRows + tables.Count - 1, prepared.TotCols, writer.ws) OrElse
                MsgBox("Output range not empty! Overwrite?", MsgBoxStyle.YesNo Or MsgBoxStyle.Exclamation, "Overwrite?") = vbYes
            session.EnsureCurrent()
            Return result
        End Function
        Dim initialLeft As Double? = Nothing, provisionalTop As Double? = Nothing
        Dim create As Func(Of StatisticalPlotSpec, Integer, OwnedStatisticalChart) = Function(spec, index)
            If Not provisionalTop.HasValue Then
                Dim anchor = DirectCast(writer.ws.Cells(outputRow, outputColumn), InteropExcel.Range)
                initialLeft = CDbl(anchor.Left) : provisionalTop = CDbl(anchor.Top)
            End If
            Dim owned = StatisticalPlotExcel.AddPlot(writer.ws, spec, initialLeft.Value, provisionalTop.Value)
            provisionalTop += owned.Height + 24.0R
            Return owned
        End Function
        Dim reportBottom As Func(Of Double) = Function() CDbl(DirectCast(writer.ws.Cells(writer.RowID + 1, writer.ColID), InteropExcel.Range).Top)
        OwnedStatisticalPlotOutput.Execute(plots, approved, create,
            Sub() prepared.writeToSheet(writer, True), Nothing, reportBottom,
            Function(owned, top) owned.Move(CDbl(DirectCast(writer.ws.Cells(outputRow, outputColumn), InteropExcel.Range).Left), top),
            Sub(owned) owned.Delete(), AddressOf session.EnsureCurrent,
            AddressOf ChartFailure, AddressOf CleanupFailure)
    End Sub

    Private Shared Sub CleanupFailure(failure As Exception)
        Try
            CoreServices.Logger.Warn("Owned contingency chart cleanup is incomplete. Code " & UserFaultMapper.FromException(failure).Code)
        Catch
        End Try
    End Sub

    Private Shared Sub ChartFailure(failure As Exception)
        Try
            CoreServices.Logger.Warn("Statistical tables written; requested contingency chart unavailable/incomplete. Code " & UserFaultMapper.FromException(failure).Code)
        Catch
        End Try
        Dim aggregate = TryCast(failure, AggregateException)
        Dim details = If(aggregate Is Nothing, failure.Message,
                         String.Join(Environment.NewLine, aggregate.InnerExceptions.Select(Function(item) item.Message)))
        MsgBox("The statistical tables were written. One or more requested charts are unavailable or incomplete." &
               Environment.NewLine & details, MsgBoxStyle.Exclamation, "Chart-only diagnostic")
    End Sub
End Class
