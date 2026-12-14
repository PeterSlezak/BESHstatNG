Option Explicit On
Option Strict On
Imports BESHStatNG.Core

Imports System
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

Friend NotInheritable Class WindowsPairedPlotOutput
    Private Sub New()
    End Sub

    ''' <summary>Capture only the identity returned at standard box allocation, before initialization.</summary>
    Friend Shared Function CreateOwned(Of T As Class)(draw As Action(Of Action(Of T)), captureDimensions As Action(Of T),
                                                     discard As Action(Of T), Optional cleanupFailure As Action(Of Exception) = Nothing) As T
        Dim owned As T = Nothing
        Try
            draw(Sub(created)
                     If created Is Nothing OrElse owned IsNot Nothing Then Throw New InvalidOperationException("The paired box renderer must allocate exactly one owned chart.")
                     owned = created
                 End Sub)
            If owned Is Nothing Then Throw New InvalidOperationException("The standard box renderer returned no allocation identity.")
            captureDimensions(owned)
            Return owned
        Catch failure As Exception
            If owned IsNot Nothing Then
                Try
                    discard(owned)
                Catch cleanup As Exception
                    Dim diagnostic As New InvalidOperationException("The provisional paired box could not be deleted; cleanup is incomplete.", cleanup)
                    failure.Data("OwnedChartCleanupFailure") = diagnostic
                    cleanupFailure?.Invoke(diagnostic)
                    If Not TypeOf failure Is OperationCanceledException AndAlso Not TypeOf failure Is DocumentLifecycleException Then
                        Throw New AggregateException("Paired box creation failed and owned cleanup is incomplete.", failure, diagnostic)
                    End If
                End Try
            End If
            Throw
        End Try
    End Function

    Friend Shared Function CreateBox(plot As PairedDifferencePlotData, worksheet As InteropExcel.Worksheet) As graphics.BoxPlot
        If plot Is Nothing OrElse Not plot.Available Then Throw New InvalidOperationException("A valid prepared paired-difference box is required.")
        Dim box As New graphics.BoxPlot(plot.Series, plot.Label) With {
            .AxisOverride = plot.Axis, .ChartTitle = "Paired differences (0 = no difference)", .ShowZeroReference = True}
        box.Calculate() : box.CalcForPlotting()
        If worksheet IsNot Nothing Then box.SetWs = worksheet
        Return box
    End Function

    Friend Shared Sub Execute(session As StatisticalOutputSession, prepared As WindowsPreparedPairedTtest,
                              Optional confirmOverwrite As Func(Of Boolean) = Nothing,
                              Optional chartNotice As Action(Of Exception) = Nothing)
        If session Is Nothing OrElse prepared Is Nothing OrElse prepared.Plot Is Nothing Then Throw New ArgumentNullException(NameOf(prepared))
        session.EnsureCurrent()
        Dim report As New ProcessListofResultTables(prepared.Tables)
        session.FreezeInput()
        Dim writer = session.AcquireWriter(), outputRow = writer.RowID, outputColumn = writer.ColID
        Dim approved As Func(Of Boolean) = Function()
            session.EnsureCurrent()
            Dim result = Not AreaCheck(writer.RowID, writer.ColID, report.TotRows + prepared.Tables.Count - 1, report.TotCols, writer.ws) OrElse
                If(confirmOverwrite Is Nothing,
                   MsgBox("Output range not empty! Overwrite?", MsgBoxStyle.YesNo Or MsgBoxStyle.Exclamation, "Overwrite?") = vbYes,
                   confirmOverwrite.Invoke())
            session.EnsureCurrent() : Return result
        End Function
        Dim create As Func(Of PairedDifferencePlotData, Integer, OwnedStatisticalChart) = Function(plot, index)
            Dim box = CreateBox(plot, writer.ws)
            Return CreateOwned(Of OwnedStatisticalChart)(Sub(capture)
                box.CallerOwnsCreatedStatisticalChart=True
                box.CreatedStatisticalChart = Sub(shape)
                    capture(New OwnedStatisticalChart(shape))
                    Dim anchor = DirectCast(writer.ws.Cells(outputRow, outputColumn), InteropExcel.Range)
                    shape.Left = CSng(anchor.Left) : shape.Top = CSng(anchor.Top)
                End Sub
                Try
                    box.AddBoxPlot()
                Finally
                    box.CreatedStatisticalChart = Nothing
                    box.CallerOwnsCreatedStatisticalChart=False
                End Try
            End Sub, Sub(owned) owned.CaptureDimensions(), Sub(owned) owned.Delete())
        End Function
        OwnedStatisticalPlotOutput.ExecuteSingle(prepared.Plot, "paired-difference box", Function(plot) plot.Available,
            Function(plot) plot.Diagnostic, approved, create, Sub() report.writeToSheet(writer, True),
            Function() CDbl(DirectCast(writer.ws.Cells(writer.RowID + 1, writer.ColID), InteropExcel.Range).Top),
            Function(owned, top) owned.Move(CDbl(DirectCast(writer.ws.Cells(outputRow, outputColumn), InteropExcel.Range).Left), top),
            Sub(owned) owned.Delete(), AddressOf session.EnsureCurrent, If(chartNotice, New Action(Of Exception)(AddressOf ChartFailure)))
    End Sub

    Friend Shared Function DiagnosticDetails(failure As Exception) As String
        If failure Is Nothing Then Return ""
        Dim messages As New Collections.Generic.List(Of String)
        Dim visited As New Collections.Generic.HashSet(Of Exception)
        Dim visit As Action(Of Exception) = Nothing
        visit = Sub(item)
            If item Is Nothing OrElse Not visited.Add(item) Then Return
            If Not messages.Contains(item.Message) Then messages.Add(item.Message)
            Dim aggregate = TryCast(item, AggregateException)
            If aggregate IsNot Nothing Then
                For Each inner In aggregate.InnerExceptions : visit(inner) : Next
            Else
                visit(item.InnerException)
            End If
            For Each detail As Object In item.Data.Values
                Dim diagnostic = TryCast(detail, Exception)
                If diagnostic IsNot Nothing AndAlso Not Object.ReferenceEquals(item, diagnostic) Then visit(diagnostic)
            Next
        End Sub
        visit(failure)
        Return String.Join(Environment.NewLine, messages)
    End Function

    Private Shared Sub ChartFailure(failure As Exception)
        Dim details = DiagnosticDetails(failure)
        MsgBox("The statistical tables were written. The paired-difference box plot is unavailable or incomplete." & Environment.NewLine & details,
               MsgBoxStyle.Exclamation, "Chart-only diagnostic")
    End Sub
End Class
