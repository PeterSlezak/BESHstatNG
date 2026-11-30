Option Strict On
Imports BESHStatNG.Excel.Common
Imports System

'Writer/consent/placement boundary used by the legacy MW and standalone
'homogeneity routes. Inference and valid numeric output never depend on a chart.
Friend NotInheritable Class OptionalChartOutput61
    Private Sub New()
    End Sub
    Friend Shared Sub AcquireTarget(kind As Integer,newWorkbook As System.Action,newWorksheet As System.Action,existingRange As System.Action)
        Select Case kind
            Case 2 : newWorkbook()
            Case 1 : newWorksheet()
            Case 0 : existingRange()
            Case Else : Throw New ArgumentException("Unsupported output destination.")
        End Select
    End Sub
    Friend Shared Sub Execute(approved As Func(Of Boolean),write As System.Action,box As Func(Of Double),draw As Action(Of Double),reportBottom As Func(Of Double),Optional cancellation As Func(Of Boolean)=Nothing,Optional chartFailure As Action(Of Exception)=Nothing)
        Dim checkpoint As System.Action=Sub()
                                            If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException()
                                        End Sub
        checkpoint()
        If Not approved() Then Return
        checkpoint() : write()
        checkpoint()
        If draw Is Nothing Then
            If box IsNot Nothing Then box()
            Return
        End If
        Dim bottom=reportBottom()
        If box IsNot Nothing Then bottom=Math.Max(bottom,box())
        checkpoint()
        Try
            draw(bottom+24)
        Catch ex As OperationCanceledException
            Throw
        Catch ex As Global.BESHStatNG.Excel.Common.DocumentLifecycleException
            Throw
        Catch ex As Exception
            If chartFailure Is Nothing Then Throw
            chartFailure(ex)
        End Try
    End Sub
End Class


'MW-only owner-selected order. The shared report-first Execute above is unchanged.
'Callbacks retain the returned owned chart; this policy never discovers native charts.
Friend NotInheritable Class MannWhitneyChartFirst59
    Private Sub New()
    End Sub
    Friend Shared Sub Execute(Of T As Class)(approved As Func(Of Boolean),create As Func(Of T),write As System.Action,box As Func(Of Double),reportBottom As Func(Of Double),move As Action(Of T,Double),discard As Action(Of T),Optional cancellation As Func(Of Boolean)=Nothing,Optional chartFailure As Action(Of Exception)=Nothing)
        Dim checkpoint As System.Action=Sub()
                                            If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException()
                                        End Sub
        checkpoint()
        If Not approved() Then Return
        checkpoint()
        Dim owned As T=Nothing,finalized=False,pending As Exception=Nothing
        Try
            Try
                owned=create()
                If owned Is Nothing Then Throw New InvalidOperationException("Histogram creation returned no owned chart.")
            Catch ex As OperationCanceledException
                Throw
            Catch ex As Global.BESHStatNG.Excel.Common.DocumentLifecycleException
                Throw
            Catch ex As Exception
                pending=ex
            End Try
            checkpoint() 'After creation and before any report write.
            write()
            checkpoint()
            Dim bottom=reportBottom()
            checkpoint() 'Before the optional box; its extent excludes the histogram.
            If box IsNot Nothing Then
                bottom=Math.Max(bottom,box())
                checkpoint()
            End If
            If owned IsNot Nothing Then
                Try
                    move(owned,bottom+24)
                    checkpoint()
                Catch ex As OperationCanceledException
                    Throw
                Catch ex As Global.BESHStatNG.Excel.Common.DocumentLifecycleException
                    Throw
                Catch ex As Exception
                    pending=ex
                End Try
            End If
            finalized=(owned IsNot Nothing AndAlso pending Is Nothing)
        Finally
            If owned IsNot Nothing AndAlso Not finalized Then
                Try : discard(owned) : Catch : End Try
            End If
        End Try
        If pending IsNot Nothing Then
            checkpoint()
            If chartFailure Is Nothing Then Throw pending
            chartFailure(pending) 'Tables really succeeded; at most one chart-only notice.
        End If
    End Sub
End Class
