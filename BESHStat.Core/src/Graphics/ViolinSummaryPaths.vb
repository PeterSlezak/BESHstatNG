Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Globalization

Public Enum ViolinSummaryRole
    Mean
    Minimum
    Maximum
End Enum

''' <summary>A copy-safe snapshot of an existing statistic at its displayed centre.
''' Source ordinals identify rows in the original Compute input, not worksheet rows.
''' Group type/text describe the first admitted category value; the ordinal is its
''' identity within this result. No grouping or numerical admission is repeated.</summary>
Public NotInheritable Class ViolinSummaryAnchor
    Private ReadOnly ordinals As Integer()

    Friend Sub New(source As ViolinPlotSeries, ordinal As Integer, x As Double,
                   value As Double, startsSegment As Boolean)
        GroupOrdinal = ordinal
        GroupName = source.Name
        GroupValueType = source.GroupValue.GetType().FullName
        GroupValueText = Convert.ToString(source.GroupValue, CultureInfo.InvariantCulture)
        Me.X = x
        If Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value) Then Y = value
        Me.StartsSegment = startsSegment OrElse Not Y.HasValue
        ordinals = source.SourceObservationOrdinals
    End Sub

    Public ReadOnly Property GroupOrdinal As Integer
    Public ReadOnly Property GroupName As String
    Public ReadOnly Property GroupValueType As String
    Public ReadOnly Property GroupValueText As String
    Public ReadOnly Property X As Double
    ''' <summary>Nothing means a nonfinite existing statistic: a path break.</summary>
    Public ReadOnly Property Y As Double?
    Public ReadOnly Property StartsSegment As Boolean
    Public ReadOnly Property SourceObservationOrdinals As Integer()
        Get
            Return If(ordinals Is Nothing, Nothing, DirectCast(ordinals.Clone(), Integer()))
        End Get
    End Property
End Class

Public NotInheritable Class ViolinSummaryPath
    Private ReadOnly data As ViolinSummaryAnchor()

    Friend Sub New(role As ViolinSummaryRole, anchors As ViolinSummaryAnchor())
        Me.Role = role
        data = DirectCast(anchors.Clone(), ViolinSummaryAnchor())
    End Sub

    Public ReadOnly Property Role As ViolinSummaryRole
    Public ReadOnly Property Anchors As ViolinSummaryAnchor()
        Get
            Return DirectCast(data.Clone(), ViolinSummaryAnchor())
        End Get
    End Property
End Class

''' <summary>Projects existing group summaries only. Current violin admission omits
''' empty groups entirely, so their neighbours connect without inventing slots.
''' Unavailable statistics retain their displayed position and break both edges.</summary>
Public NotInheritable Class ViolinSummaryPaths
    Private Sub New()
    End Sub

    ''' <summary>Clips a straight summary edge to Y bounds, retaining the true X
    ''' intersections. Nothing means wholly outside. Never clamps two off-screen
    ''' endpoints into a misleading horizontal line at the chart boundary.</summary>
    Public Shared Function ClipEdge(x1 As Double, y1 As Double, x2 As Double, y2 As Double,
                                    minimum As Double, maximum As Double) As PlotCoordinatesData
        For Each value In {x1, y1, x2, y2, minimum, maximum}
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Throw New ArgumentException("Edge and bounds must be finite.")
        Next
        If minimum >= maximum Then Throw New ArgumentException("Minimum must be smaller than maximum.")
        If (y1 < minimum AndAlso y2 < minimum) OrElse (y1 > maximum AndAlso y2 > maximum) Then Return Nothing
        'Determine visible Y values first. Reconstructing them from rounded
        'fractions loses narrow visible spans on very tall edges.
        Dim firstY = y1, lastY = y2
        If firstY < minimum Then firstY = minimum
        If firstY > maximum Then firstY = maximum
        If lastY < minimum Then lastY = minimum
        If lastY > maximum Then lastY = maximum
        If firstY = lastY AndAlso (y1 <> y2 OrElse x1 = x2) Then Return Nothing

        Dim firstX = x1, lastX = x2
        If firstY <> y1 Then firstX = XAtClippedY(x1, y1, x2, y2, firstY)
        If lastY <> y2 Then lastX = XAtClippedY(x1, y1, x2, y2, lastY)
        'Equal rounded X values or fractions do not imply a point contact:
        'a nonzero visible Y span must still be returned.
        Return New PlotCoordinatesData({firstX, lastX}, {firstY, lastY})
    End Function

    Private Shared Function XAtClippedY(x1 As Double, y1 As Double, x2 As Double, y2 As Double, y As Double) As Double
        Dim difference = y2 - y1
        Dim fraction As Double
        If Double.IsInfinity(difference) Then
            'Only scale when ordinary subtraction overflows. Separately
            'normalizing nearby finite values would erase their differences.
            fraction = (y * 0.5R - y1 * 0.5R) / (y2 * 0.5R - y1 * 0.5R)
        Else
            fraction = (y - y1) / difference
        End If
        If fraction = 0.0R Then Return x1
        If fraction = 1.0R Then Return x2
        Dim xDifference = x2 - x1
        If Double.IsInfinity(xDifference) Then Return x1 * (1.0R - fraction) + x2 * fraction
        Return x1 + xDifference * fraction
    End Function

    Public Shared Function Build(result As ViolinPlotResult, positions As Double(), role As ViolinSummaryRole) As ViolinSummaryPath
        If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
        If positions Is Nothing Then Throw New ArgumentNullException(NameOf(positions))
        If positions.Length <> result.GroupCount Then Throw New ArgumentException("One centre is required per displayed group.", NameOf(positions))
        If Not [Enum].IsDefined(GetType(ViolinSummaryRole), role) Then Throw New ArgumentOutOfRangeException(NameOf(role))
        Dim groups = result.Series
        Dim anchors As New List(Of ViolinSummaryAnchor)()
        Dim startsSegment = True
        For i As Integer = 0 To groups.Length - 1
            If Double.IsNaN(positions(i)) OrElse Double.IsInfinity(positions(i)) Then Throw New ArgumentException("Group centres must be finite.", NameOf(positions))
            Dim value As Double
            Select Case role
                Case ViolinSummaryRole.Mean : value = groups(i).Mean
                Case ViolinSummaryRole.Minimum : value = groups(i).Minimum
                Case Else : value = groups(i).Maximum
            End Select
            Dim anchor As New ViolinSummaryAnchor(groups(i), i, positions(i), value, startsSegment)
            anchors.Add(anchor)
            startsSegment = Not anchor.Y.HasValue
        Next
        Return New ViolinSummaryPath(role, anchors.ToArray())
    End Function
End Class
