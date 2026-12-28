Option Strict On

Imports System

''' <summary>A projected straight mark and its stroke radius in drawing units.
''' A zero-length mark with a positive radius can reserve space for a marker.</summary>
Public Structure ChartLabelStroke
    Public Sub New(start As ChartVectorPoint, finish As ChartVectorPoint, radius As Double)
        ChartSnapshot.Require(start.IsFinite AndAlso finish.IsFinite AndAlso
            ChartVectorGeometry.IsFinite(radius) AndAlso radius >= 0,
            "chart.invalid-viewport", NameOf(ChartLabelStroke))
        Me.Start = start
        Me.Finish = finish
        Me.Radius = radius
    End Sub

    Public ReadOnly Property Start As ChartVectorPoint
    Public ReadOnly Property Finish As ChartVectorPoint
    Public ReadOnly Property Radius As Double

    Friend Function Clip(bounds As ChartLabelBounds) As ChartLabelStroke?
        Dim lower = 0.0, upper = 1.0
        If Not ClipTo(bounds, Radius, lower, upper) Then Return Nothing
        Dim connector As New ChartVectorConnector(Start, Finish)
        Return New ChartLabelStroke(connector.At(lower), connector.At(upper), Radius)
    End Function

    Friend Function Intersects(bounds As ChartLabelBounds, padding As Double) As Boolean
        Dim lower = 0.0, upper = 1.0
        Return ClipTo(bounds, Radius + padding, lower, upper)
    End Function

    Private Function ClipTo(bounds As ChartLabelBounds, padding As Double,
                            ByRef lower As Double, ByRef upper As Double) As Boolean
        Return ClipInterval(Start.X, Finish.X, bounds.X - padding, bounds.Right + padding, lower, upper) AndAlso
            ClipInterval(Start.Y, Finish.Y, bounds.Y - padding, bounds.Bottom + padding, lower, upper)
    End Function

    Friend Shared Function ClipInterval(start As Double, finish As Double, minimum As Double, maximum As Double,
                                        ByRef lower As Double, ByRef upper As Double) As Boolean
        If start = finish Then Return start >= minimum AndAlso start <= maximum
        Dim a = (minimum - start) / (finish - start), b = (maximum - start) / (finish - start)
        lower = Math.Max(lower, Math.Min(a, b))
        upper = Math.Min(upper, Math.Max(a, b))
        Return lower <= upper
    End Function
End Structure
