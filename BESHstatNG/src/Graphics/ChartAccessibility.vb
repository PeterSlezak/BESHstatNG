Option Explicit On
Option Strict On

Imports System

''' <summary>Managed annotation command boundary. The caller retains its owned object
''' and rollback policy; a native annotation failure is never reported as success.</summary>
Friend NotInheritable Class ChartAccessibility
    Private Sub New()
    End Sub

    Friend Shared Sub Apply(description As String, assign As Action(Of String))
        If String.IsNullOrWhiteSpace(description) Then Throw New ArgumentException("A meaningful chart description is required.", NameOf(description))
        If assign Is Nothing Then Throw New ArgumentNullException(NameOf(assign))
        assign(description)
    End Sub
End Class
