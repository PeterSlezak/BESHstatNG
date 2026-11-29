Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.ExcelCommon

''' <summary>Chart-first output for a prepared statistical-plot batch only.
''' Existing MW, KS, Q-Q and report-first transactions are not modified.</summary>
Friend NotInheritable Class OwnedStatisticalPlotOutput
    Private Sub New()
    End Sub

    Private NotInheritable Class OwnedItem(Of T As Class)
        Friend Value As T
        Friend Key As String
        Friend CleanupAttempted As Boolean
    End Class

    Friend Shared Sub Execute(Of T As Class)(specs As IReadOnlyList(Of StatisticalPlotSpec), approved As Func(Of Boolean),
        createOne As Func(Of StatisticalPlotSpec, Integer, T), write As System.Action, box As Func(Of Double),
        reportBottom As Func(Of Double), moveOne As Func(Of T, Double, Double), discardOne As Action(Of T),
        checkpoint As System.Action, notice As Action(Of Exception), Optional cleanupFailure As Action(Of Exception) = Nothing)
        If specs Is Nothing Then Throw New ArgumentNullException(NameOf(specs))
        If approved Is Nothing OrElse createOne Is Nothing OrElse write Is Nothing OrElse reportBottom Is Nothing OrElse moveOne Is Nothing OrElse discardOne Is Nothing Then
            Throw New ArgumentNullException(NameOf(approved), "Consent, creation, write, placement and discard callbacks are required.")
        End If
        Dim check As System.Action = Sub() checkpoint?.Invoke()
        Dim owned As New List(Of OwnedItem(Of T)), pending As New List(Of Exception), finalized = False
        Dim cleanup As Action(Of OwnedItem(Of T)) = Sub(item)
            If item.CleanupAttempted Then Return
            item.CleanupAttempted = True
            Try
                discardOne(item.Value)
            Catch failure As Exception
                Dim diagnostic As New InvalidOperationException("An owned statistical chart could not be deleted; cleanup is incomplete.", failure)
                pending.Add(diagnostic)
                StatisticalPlotExcel.ReportCleanupFailure(diagnostic, cleanupFailure)
            End Try
        End Sub
        check()
        If Not approved() Then Return
        check()
        Try
            For index = 0 To specs.Count - 1
                check()
                Dim spec = specs(index)
                If spec Is Nothing OrElse Not spec.Available Then
                    pending.Add(New InvalidOperationException(If(spec Is Nothing, "Missing statistical chart specification.", spec.Key & ": " & spec.Diagnostic)))
                    Continue For
                End If
                Try
                    Dim value = createOne(spec, index)
                    If value Is Nothing Then Throw New InvalidOperationException("Chart creation returned no owned identity.")
                    owned.Add(New OwnedItem(Of T) With {.Value = value, .Key = spec.Key})
                Catch failure As OperationCanceledException
                    Throw
                Catch failure As DocumentLifecycleException
                    Throw
                Catch failure As Exception
                    pending.Add(New InvalidOperationException(spec.Key & ": chart creation failed.", failure))
                End Try
                check()
            Next
            check() : write() : check()
            Dim boxBottom As Double? = Nothing
            If box IsNot Nothing Then
                check() : boxBottom = box() : check()
            End If
            If owned.Count > 0 Then
                Try
                    check()
                    Dim bottom = reportBottom()
                    If Not StatisticalPlotExcel.Finite(bottom) OrElse (boxBottom.HasValue AndAlso Not StatisticalPlotExcel.Finite(boxBottom.Value)) Then Throw New InvalidOperationException("The final chart anchor/extent is not finite.")
                    If boxBottom.HasValue Then bottom = Math.Max(bottom, boxBottom.Value)
                    Dim top = bottom + 24.0R
                    If Not StatisticalPlotExcel.Finite(top) Then Throw New InvalidOperationException("The final chart anchor cannot be represented.")
                    For Each item In owned
                        Try
                            check()
                            Dim movedBottom = moveOne(item.Value, top)
                            If Not StatisticalPlotExcel.Finite(movedBottom) OrElse movedBottom <= top Then Throw New InvalidOperationException("The positioned chart has no finite positive height.")
                            check()
                            Dim nextTop = movedBottom + 24.0R
                            If Not StatisticalPlotExcel.Finite(nextTop) Then Throw New InvalidOperationException("The next chart anchor cannot be represented.")
                            top = nextTop
                        Catch failure As OperationCanceledException
                            Throw
                        Catch failure As DocumentLifecycleException
                            Throw
                        Catch failure As Exception
                            pending.Add(New InvalidOperationException(item.Key & ": chart positioning failed.", failure))
                            cleanup(item)
                        End Try
                    Next
                Catch failure As OperationCanceledException
                    Throw
                Catch failure As DocumentLifecycleException
                    Throw
                Catch failure As Exception
                    pending.Add(New InvalidOperationException("The statistical chart placement anchor is unavailable.", failure))
                    For Each item In owned : cleanup(item) : Next
                End Try
            End If
            check()
            finalized = True
        Catch failure As Exception
            'Keep cancellation/lifecycle/write exceptions distinct. The list remains live
            'through Finally so cleanup faults are inspectable even without a log callback.
            failure.Data("OwnedStatisticalPlotDiagnostics") = pending
            Throw
        Finally
            If Not finalized Then
                For Each item In owned : cleanup(item) : Next
            End If
        End Try
        If pending.Count > 0 Then
            Dim failure As New AggregateException("The statistical report/optional box completed; one or more requested charts are unavailable or incomplete. See inner diagnostics, including any cleanup failure.", pending)
            If notice Is Nothing Then Throw failure
            notice(failure)
        End If
    End Sub
End Class
