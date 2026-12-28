Option Strict On

Imports System

''' <summary>Fits correspondence map axes into the measured inner plot area.</summary>
Public NotInheritable Class CorrespondenceMapLayout
    Private Sub New()
    End Sub

    Public Shared Function EqualUnits(area As ChartLabelBounds, xSpan As Double, ySpan As Double) As ChartLabelBounds
        Dim units = Math.Min(area.Width / xSpan, area.Height / ySpan)
        Dim width = Math.Min(area.Width, units * xSpan)
        Dim height = Math.Min(area.Height, units * ySpan)
        Return New ChartLabelBounds(area.X + (area.Width - width) / 2.0R, area.Y + (area.Height - height) / 2.0R,
                                    width, height)
    End Function
End Class
