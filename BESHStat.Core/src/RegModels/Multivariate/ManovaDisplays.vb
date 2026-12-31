Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.Matrix
Imports BESHStatNG.Core.ManovaNumerics

Public NotInheritable Class ManovaCanonicalDisplay
    Friend Sub New(coordinates As Double(,), coefficients As Double(,))
        Me.Coordinates = coordinates
        Me.Coefficients = coefficients
    End Sub
    Public ReadOnly Property Coordinates As Double(,)
    Public ReadOnly Property Coefficients As Double(,)
End Class

Partial Public NotInheritable Class ManovaFit
    Public Function CanonicalDisplay(effect As ManovaEffect, Optional token As CancellationToken = Nothing) As ManovaCanonicalDisplay
        If effect Is Nothing OrElse effect.Axes Is Nothing Then Return Nothing
        If effect.CoordinateFit IsNot Nothing AndAlso effect.CoordinateFit IsNot Me Then
            Return effect.CoordinateFit.CanonicalDisplay(effect, token)
        End If
        Dim axes = effect.Axes
        Dim coefficients(ResponseCount - 1, axes.GetUpperBound(1)) As Double
        Dim centers(ResponseCount - 1) As Double
        For j = 0 To ResponseCount - 1
            For i = 0 To SampleSize - 1
                If (i And 4095) = 0 Then token.ThrowIfCancellationRequested()
                centers(j) += normalized(i, j)
            Next
            centers(j) /= SampleSize
            For axis = 0 To axes.GetUpperBound(1)
                coefficients(j, axis) = axes(j, axis) / scales(j)
            Next
        Next
        Dim scores(SampleSize - 1, axes.GetUpperBound(1)) As Double
        For row = 0 To SampleSize - 1
            If (row And 4095) = 0 Then token.ThrowIfCancellationRequested()
            For axis = 0 To axes.GetUpperBound(1)
                For j = 0 To ResponseCount - 1
                    scores(row, axis) += (normalized(row, j) - centers(j)) * axes(j, axis)
                Next
            Next
        Next
        Return New ManovaCanonicalDisplay(scores, coefficients)
    End Function

    ''' <summary>Unit contours for the selected 2D SSCP submatrix divided by its degrees of freedom.</summary>
    Public Shared Function SscpContour(sscp As Double(,), x As Integer, y As Integer, df As Integer) As Double(,)
        Dim vx = sscp(x, x) / df, vy = sscp(y, y) / df
        Dim cross = sscp(x, y) / df
        If Not Finite(vx) OrElse Not Finite(vy) OrElse Not Finite(cross) OrElse vx < 0 OrElse vy < 0 Then Return Nothing
        Dim sx = Math.Sqrt(vx), sy = Math.Sqrt(vy)
        If sx = 0 AndAlso sy = 0 Then Return New Double(,) {{0, 0}}
        If sx = 0 Then Return New Double(,) {{0, -sy}, {0, sy}}
        If sy = 0 Then Return New Double(,) {{-sx, 0}, {sx, 0}}
        Dim loading = cross / sx
        Dim rho = If(sy > 0, loading / sy, 0.0)
        If Math.Abs(rho) > 1 + 128 * Epsilon Then Return Nothing
        Dim remaining = Math.Max(0, (1 - rho) * (1 + rho))
        If remaining <= 128 * Epsilon Then Return New Double(,) {{-sx, -loading}, {sx, loading}}
        Dim output(64, 1) As Double
        Dim other = sy * Math.Sqrt(remaining)
        For i = 0 To 64
            Dim angle = 2.0 * Math.PI * i / 64
            output(i, 0) = sx * Math.Cos(angle)
            output(i, 1) = loading * Math.Cos(angle) + other * Math.Sin(angle)
        Next
        Return output
    End Function
End Class
