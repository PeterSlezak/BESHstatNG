Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading

''' <summary>A coordinate in the caller's data or drawing units.</summary>
Public Structure ChartVectorPoint
    Public Sub New(x As Double, y As Double)
        Me.X = x
        Me.Y = y
    End Sub

    Public ReadOnly Property X As Double
    Public ReadOnly Property Y As Double

    Friend ReadOnly Property IsFinite As Boolean
        Get
            Return ChartVectorGeometry.IsFinite(X) AndAlso ChartVectorGeometry.IsFinite(Y)
        End Get
    End Property
End Structure

''' <summary>A prepared vertex, or an implicit step corner with no source point.</summary>
Public Structure ChartPathVertex
    Friend Sub New(position As ChartVectorPoint, pointIndex As Integer?)
        Me.Position = position
        Me.PointIndex = pointIndex
    End Sub

    Public ReadOnly Property Position As ChartVectorPoint
    Public ReadOnly Property PointIndex As Integer?
End Structure

Public NotInheritable Class ChartVectorRun
    Friend Sub New(seriesId As String, groupKey As String, vertices As List(Of ChartPathVertex), closed As Boolean)
        Me.SeriesId = seriesId
        Me.GroupKey = groupKey
        Me.Vertices = vertices.AsReadOnly()
        Me.Closed = closed
    End Sub

    Public ReadOnly Property SeriesId As String
    Public ReadOnly Property GroupKey As String
    Public ReadOnly Property Vertices As IReadOnlyList(Of ChartPathVertex)
    Public ReadOnly Property Closed As Boolean
End Class

''' <summary>Maps a data axis to a directed interval in host drawing units.</summary>
Public NotInheritable Class ChartVectorAxis
    Private ReadOnly origin As Double
    Private ReadOnly span As Double
    Private ReadOnly start As Double
    Private ReadOnly length As Double
    Private ReadOnly logarithmic As Boolean
    Private ReadOnly reverse As Boolean

    Public Sub New(minimum As Double, maximum As Double, start As Double, finish As Double,
                   logarithmic As Boolean, order As ChartAxisOrder)
        origin = If(logarithmic, Math.Log10(minimum), minimum)
        span = If(logarithmic, Math.Log10(maximum), maximum) - origin
        length = finish - start
        ChartSnapshot.Known(order, NameOf(order))
        ChartSnapshot.Require(ChartVectorGeometry.IsFinite(origin) AndAlso ChartVectorGeometry.IsFinite(span) AndAlso
            span > 0 AndAlso ChartVectorGeometry.IsFinite(start) AndAlso ChartVectorGeometry.IsFinite(length) AndAlso
            length <> 0, "chart.invalid-viewport", NameOf(ChartVectorAxis))
        Me.start = start
        Me.logarithmic = logarithmic
        reverse = order = ChartAxisOrder.Reverse
    End Sub

    ''' <summary>Does not clamp out-of-domain coordinates. The renderer clips the mark as a whole.</summary>
    Public Function Map(value As Double) As Double
        Dim data = If(logarithmic, Math.Log10(value), value)
        Dim fraction = (data - origin) / span
        If reverse Then fraction = 1 - fraction
        Dim result = start + length * fraction
        ChartSnapshot.Require(ChartVectorGeometry.IsFinite(result), "chart.invalid-viewport", NameOf(value))
        Return result
    End Function
End Class

''' <summary>A connector with explicit endpoints and optional exact cubic controls in drawing units.</summary>
Public Structure ChartVectorConnector
    Public Sub New(start As ChartVectorPoint, finish As ChartVectorPoint)
        Me.New(start, finish, CType(Nothing, ChartVectorPoint?), CType(Nothing, ChartVectorPoint?))
    End Sub

    Public Sub New(start As ChartVectorPoint, finish As ChartVectorPoint,
                   firstControl As ChartVectorPoint, secondControl As ChartVectorPoint)
        Me.New(start, finish, CType(firstControl, ChartVectorPoint?), CType(secondControl, ChartVectorPoint?))
    End Sub

    Private Sub New(start As ChartVectorPoint, finish As ChartVectorPoint,
                    firstControl As ChartVectorPoint?, secondControl As ChartVectorPoint?)
        ChartSnapshot.Require(start.IsFinite AndAlso finish.IsFinite AndAlso
            (Not firstControl.HasValue OrElse firstControl.Value.IsFinite) AndAlso
            (Not secondControl.HasValue OrElse secondControl.Value.IsFinite), "chart.invalid-connector", NameOf(ChartVectorConnector))
        Me.Start = start
        Me.Finish = finish
        Me.FirstControl = firstControl
        Me.SecondControl = secondControl
    End Sub

    Public ReadOnly Property Start As ChartVectorPoint
    Public ReadOnly Property Finish As ChartVectorPoint
    Public ReadOnly Property FirstControl As ChartVectorPoint?
    Public ReadOnly Property SecondControl As ChartVectorPoint?

    ''' <summary>Evaluates the exact line or cubic. No tessellation or tolerance is applied.</summary>
    Public Function At(parameter As Double) As ChartVectorPoint
        If Not (parameter >= 0 AndAlso parameter <= 1) Then Throw New ArgumentOutOfRangeException(NameOf(parameter))
        If parameter = 0 Then Return Start
        If parameter = 1 Then Return Finish
        If Not FirstControl.HasValue Then Return Blend(Start, Finish, parameter)
        Dim a = Blend(Start, FirstControl.Value, parameter)
        Dim b = Blend(FirstControl.Value, SecondControl.Value, parameter)
        Dim c = Blend(SecondControl.Value, Finish, parameter)
        Return Blend(Blend(a, b, parameter), Blend(b, c, parameter), parameter)
    End Function

    Private Shared Function Blend(a As ChartVectorPoint, b As ChartVectorPoint, t As Double) As ChartVectorPoint
        Return New ChartVectorPoint((1 - t) * a.X + t * b.X, (1 - t) * a.Y + t * b.Y)
    End Function
End Structure

Public NotInheritable Class ChartVectorGeometry
    Private Sub New()
    End Sub

    ''' <summary>Enumerates ordered runs from validated chart series. Missing ordinates split open paths.
    ''' A filled series is one explicitly closed ring. Duplicate vertices and winding are preserved.</summary>
    Public Shared Iterator Function Runs(series As ChartSeries, x As Func(Of ChartPoint, Double),
                                         Optional cancellation As CancellationToken = Nothing) As IEnumerable(Of ChartVectorRun)
        cancellation.ThrowIfCancellationRequested()
        Dim closed = series.Connection = ChartConnection.FilledPolygon
        Dim vertices As New List(Of ChartPathVertex)()
        For index = 0 To series.Points.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim point = series.Points(index)
            If Not point.Y.HasValue Then
                ChartSnapshot.Require(Not closed, "chart.invalid-polygon", series.Id)
                If vertices.Count > 0 Then
                    Yield New ChartVectorRun(series.Id, series.GroupKey, vertices, False)
                    vertices = New List(Of ChartPathVertex)()
                End If
                Continue For
            End If
            Dim position As New ChartVectorPoint(x(point), point.Y.Value)
            ChartSnapshot.Require(position.IsFinite, "chart.invalid-coordinate", series.Id)
            If series.Connection = ChartConnection.RightContinuousStep AndAlso vertices.Count > 0 Then
                Dim previous = vertices(vertices.Count - 1).Position
                If previous.X <> position.X AndAlso previous.Y <> position.Y Then
                    vertices.Add(New ChartPathVertex(New ChartVectorPoint(position.X, previous.Y), Nothing))
                End If
            End If
            vertices.Add(New ChartPathVertex(position, index))
        Next
        If closed Then
            ChartSnapshot.Require(vertices.Count >= 4, "chart.invalid-polygon", series.Id)
            Dim first = vertices(0).Position, last = vertices(vertices.Count - 1).Position
            ChartSnapshot.Require(first.X = last.X AndAlso first.Y = last.Y, "chart.invalid-polygon", series.Id)
        End If
        If vertices.Count > 0 Then Yield New ChartVectorRun(series.Id, series.GroupKey, vertices, closed)
    End Function

    Friend Shared Function IsFinite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
