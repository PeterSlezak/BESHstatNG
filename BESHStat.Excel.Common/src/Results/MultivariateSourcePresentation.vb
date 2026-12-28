Option Explicit On
Option Strict On

Public NotInheritable Class MultivariateSourcePresentation
    Private Sub New()
    End Sub

    Public Shared Function WorkbookDisplayName(name As String) As String
        Return If(String.IsNullOrWhiteSpace(name), "Unavailable", name)
    End Function
End Class
