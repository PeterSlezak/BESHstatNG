Option Strict On

Imports System

''' <summary>Display limits for a score chart. These limits do not alter any fitted coordinates.</summary>
Public Structure PcaDisplayBounds
    Public Sub New(xMinimum As Double, xMaximum As Double, yMinimum As Double, yMaximum As Double)
        Me.XMinimum = xMinimum
        Me.XMaximum = xMaximum
        Me.YMinimum = yMinimum
        Me.YMaximum = yMaximum
    End Sub

    Public ReadOnly Property XMinimum As Double
    Public ReadOnly Property XMaximum As Double
    Public ReadOnly Property YMinimum As Double
    Public ReadOnly Property YMaximum As Double
End Structure

''' <summary>Balances physically equal PCA score axes and sets readable automatic tick intervals.</summary>
Public NotInheritable Class PcaAxisLayout
    Public Const MinimumWidth As Double = 144.0R
    Public Const MinimumHeight As Double = 72.0R

    Private Sub New()
    End Sub

    Public Shared Function Expand(area As ChartLabelBounds, xMinimum As Double, xMaximum As Double,
                                  yMinimum As Double, yMaximum As Double, automaticX As Boolean,
                                  automaticY As Boolean) As PcaDisplayBounds
        Dim xSpan = xMaximum - xMinimum
        Dim ySpan = yMaximum - yMinimum
        If Not PositiveFinite(xSpan) OrElse Not PositiveFinite(ySpan) Then
            Return New PcaDisplayBounds(xMinimum, xMaximum, yMinimum, yMaximum)
        End If
        ' Compute the available length directly from the span ratio, without
        ' dividing the drawing units by a potentially subnormal data span.
        If automaticX AndAlso area.Height * (xSpan / ySpan) < Math.Min(area.Width, MinimumWidth) Then
            Widen(xMinimum, xMaximum, ySpan * (area.Width / area.Height))
        ElseIf automaticY AndAlso area.Width * (ySpan / xSpan) < Math.Min(area.Height, MinimumHeight) Then
            Widen(yMinimum, yMaximum, xSpan * (area.Height / area.Width))
        End If
        Return New PcaDisplayBounds(xMinimum, xMaximum, yMinimum, yMaximum)
    End Function

    Public Shared Function AutomaticMajorUnit(minimum As Double, maximum As Double,
                                               drawingLength As Double, minimumSpacing As Double) As Double
        Dim span = maximum - minimum
        If Not PositiveFinite(span) OrElse Not PositiveFinite(drawingLength) OrElse
           Not PositiveFinite(minimumSpacing) Then Return 0
        Dim intervals = Math.Max(1.0R, Math.Min(8.0R, Math.Floor(drawingLength / minimumSpacing)))
        Dim wanted = span / intervals
        If wanted = 0 Then Return span
        Dim magnitude = Math.Pow(10.0R, Math.Floor(Math.Log10(wanted)))
        If Not PositiveFinite(magnitude) Then Return wanted
        Dim multiple = wanted / magnitude
        Dim unit = magnitude * If(multiple <= 1, 1, If(multiple <= 2, 2, If(multiple <= 5, 5, 10)))
        Return If(PositiveFinite(unit), unit, wanted)
    End Function

    Private Shared Sub Widen(ByRef minimum As Double, ByRef maximum As Double, span As Double)
        If Double.IsPositiveInfinity(span) Then span = Double.MaxValue
        If Not PositiveFinite(span) OrElse span <= maximum - minimum Then Return
        Dim midpoint = minimum / 2.0R + maximum / 2.0R
        Dim low = midpoint - span / 2.0R
        Dim high = midpoint + span / 2.0R
        If Double.IsNegativeInfinity(low) Then
            low = -Double.MaxValue
            high = low + span
        ElseIf Double.IsPositiveInfinity(high) Then
            high = Double.MaxValue
            low = high - span
        End If
        low = Math.Min(low, minimum)
        high = Math.Max(high, maximum)
        If Not PositiveFinite(high - low) Then Return
        minimum = low
        maximum = high
    End Sub

    Private Shared Function PositiveFinite(value As Double) As Boolean
        Return value > 0 AndAlso Not Double.IsInfinity(value)
    End Function
End Class
