Option Strict On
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
        Catch ex As BESHStatNG.ExcelCommon.DocumentLifecycleException
            Throw
        Catch ex As Exception
            If chartFailure Is Nothing Then Throw
            chartFailure(ex)
        End Try
    End Sub
End Class

'One bounded post-command repaint request. No form guard, timer, COM worker or
'global cache. A successful Refresh command is not proof of visible pixels.
Friend NotInheritable Class CategoricalRefreshTicket61
    Implements IDisposable
    Private _valid As Func(Of Boolean), _screenEnabled As Func(Of Boolean)
    Private _refresh As System.Action, _cleanup As System.Action
    Private _warning As Action(Of String)
    Private _queued As Boolean, _finished As Boolean, _retired As Boolean
    Friend ReadOnly Property Outcome As String="Pending"
    Friend Sub New(valid As Func(Of Boolean),screenEnabled As Func(Of Boolean),refresh As System.Action,cleanup As System.Action,warning As Action(Of String))
        _valid=valid : _screenEnabled=screenEnabled : _refresh=refresh : _cleanup=cleanup : _warning=warning
    End Sub
    Friend Sub Queue(schedule As Action(Of System.Action))
        If _queued OrElse _retired Then Return
        _queued=True
        Try
            schedule(AddressOf Finish)
        Catch
            _Outcome="QueueFailed" : Warn("The chart is configured, but final redraw could not be queued; native visibility is not verified.")
            Dispose()
        End Try
    End Sub
    Private Sub Warn(message As String)
        Try : _warning?.Invoke(message) : Catch : End Try
    End Sub
    Private Sub Finish()
        If _finished OrElse _retired Then Return
        _finished=True
        Try
            If Not _valid() Then
                _Outcome="SkippedStale" : Return
            End If
            If Not _screenEnabled() Then
                _Outcome="ScreenUpdatingDisabled"
                Warn("The chart is configured, but Excel screen updating is disabled. Its state was preserved; native visibility is not verified.")
                Return
            End If
            _refresh()
            _Outcome="RefreshCommandCompleted" 'Never labelled rendered/visible.
        Catch ex As BESHStatNG.ExcelCommon.DocumentLifecycleException
            _Outcome="SkippedStale"
        Catch
            _Outcome="RefreshFailed"
            Warn("The chart and statistical tables were retained, but final redraw was not confirmed. Native visibility is not verified.")
        Finally
            Dispose()
        End Try
    End Sub
    Public Sub Dispose() Implements IDisposable.Dispose
        If _retired Then Return
        _retired=True
        If _Outcome="Pending" Then _Outcome="Retired"
        Try
            _cleanup?.Invoke()
        Catch
            Warn("Chart finalization observation could not be detached cleanly.")
        Finally
            _valid=Nothing : _screenEnabled=Nothing : _refresh=Nothing : _cleanup=Nothing : _warning=Nothing
        End Try
    End Sub
End Class

Friend NotInheritable Class CategoricalRefreshOwner61
    Private _pending As CategoricalRefreshTicket61
    Friend Sub Adopt(ticket As CategoricalRefreshTicket61)
        Retire() : _pending=ticket
    End Sub
    Friend Sub Retire()
        _pending?.Dispose() : _pending=Nothing
    End Sub
End Class
