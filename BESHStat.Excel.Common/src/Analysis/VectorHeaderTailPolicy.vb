Option Explicit On
Option Strict On
Imports System
Namespace ExcelCommon
    Public NotInheritable Class VectorHeaderTailPolicy
        Private Sub New()
        End Sub
        Public Shared Function DropFirstPreservingNothing(values As Object()) As Object()
            If values Is Nothing Then Return Nothing
            Return DropFirstOrEmpty(values)
        End Function
        Public Shared Function DropFirstOrEmpty(values As Object()) As Object()
            If values Is Nothing OrElse values.Length <= 1 Then Return Array.Empty(Of Object)()
            Dim result(values.Length - 2) As Object
            Array.Copy(values, 1, result, 0, result.Length)
            Return result
        End Function
    End Class
End Namespace
