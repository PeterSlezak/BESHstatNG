Option Explicit On
Option Strict On
Imports System.Globalization

Namespace ExcelCommon
    ''' <summary>Single publication appearance shared by the SVG and Excel adapters.
    ''' Presentation only: no inference, grouping or coordinate decisions.</summary>
    Public NotInheritable Class FriedmanPublicationStyle52
        Private Sub New()
        End Sub
        Public Const Identifier As String = "04A52-publication-refresh"
        Public Const FontFamily As String = "Arial"
        Public Const Background As Integer = &HFFFFFF
        Public Shared Function FontSize(role As String) As Double
            Select Case role
                Case "title" : Return 18
                Case "treatment-label", "cd-ruler-label" : Return 14
                Case "group-membership" : Return 13
                Case Else : Return 12
            End Select
        End Function
        Public Shared Function Bold(role As String) As Boolean
            Return role = "title" OrElse role = "cd-ruler-label"
        End Function
        Public Shared Function Stroke(role As String) As Integer
            Select Case role
                Case "rank-grid" : Return &HE4E4E4
                Case "visual-cd-span", "visual-cd-span-cap" : Return &H888888
                Case Else : Return &H333333
            End Select
        End Function
        Public Shared Function TextColor(role As String) As Integer
            Return If(role = "method" OrElse role = "nominal-level" OrElse role = "diagnostic", &H555555, &H242424)
        End Function
        Public Shared Function Fill(kind As String) As Integer
            Return If(kind = "circle", &H242424, &HFFFFFF)
        End Function
        Public Shared Function Radius(kind As String) As Double
            Return 5
        End Function
        Public Shared Function SvgColor(oleRgb As Integer) As String
            Return "#" & (oleRgb And 255).ToString("x2", CultureInfo.InvariantCulture) &
                ((oleRgb >> 8) And 255).ToString("x2", CultureInfo.InvariantCulture) &
                ((oleRgb >> 16) And 255).ToString("x2", CultureInfo.InvariantCulture)
        End Function
    End Class
End Namespace
