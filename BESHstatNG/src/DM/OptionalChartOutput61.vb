Option Strict On
Imports System

'Writer/consent/placement boundary used by the legacy MW and standalone
'homogeneity routes. Inference and valid numeric output never depend on a chart.
Friend NotInheritable Class OptionalChartOutput61
    Private Sub New()
    End Sub
    Friend Shared Sub Execute(approved As Func(Of Boolean),write As System.Action,box As Func(Of Double),draw As Action(Of Double),reportBottom As Func(Of Double),Optional cancellation As Func(Of Boolean)=Nothing)
        Dim checkpoint As System.Action=Sub()
                                            If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException()
                                        End Sub
        checkpoint()
        If Not approved() Then Return
        checkpoint() : write()
        Dim bottom=reportBottom()
        If box IsNot Nothing Then bottom=Math.Max(bottom,box())
        checkpoint()
        If draw IsNot Nothing Then draw(bottom+24)
    End Sub
End Class
