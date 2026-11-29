Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG

Namespace ExcelCommon

    ''' <summary>04A.68 neutral, typed specification of the portable detrended normal Q-Q
    ''' series, built from the same <see cref="DetrendedNormalPlot68"/> Core result with no
    ''' second computation. It carries observed X / signed-delta points, the selected score/line
    ''' labels, the available/diagnostic state, the exact source observation ordinals
    ''' (<see cref="NormalPlotSeriesData.SortedToSource"/> is preserved; no physical worksheet row
    ''' is invented), an explicit zero-reference line from min to max X at Y = 0, and unambiguous
    ''' axis text. This is a contract for the future 04A.69 renderer only: it adds no Excel
    ''' option, Office dispatch or public UI capability. All getters copy.</summary>
    Public NotInheritable Class DetrendedNormalPlotSpec68
        Private ReadOnly xData() As Double, deltaData() As Double, zeroLineXData() As Double, zeroLineYData() As Double, ordinalsData() As Integer

        Private Sub New(x() As Double, delta() As Double, zeroLineX() As Double, zeroLineY() As Double, ordinals() As Integer,
                        scoreMethod As String, lineMethod As String, diagnostic As String, available As Boolean)
            xData = Copy(x) : deltaData = Copy(delta) : zeroLineXData = Copy(zeroLineX) : zeroLineYData = Copy(zeroLineY)
            ordinalsData = Copy(ordinals)
            Me.ScoreMethod = If(scoreMethod, "") : Me.LineMethod = If(lineMethod, "")
            Me.Diagnostic = If(diagnostic, "") : Me.Available = available
        End Sub

        Private Shared Function Copy(values() As Double) As Double()
            Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), Double()))
        End Function

        Private Shared Function Copy(values() As Integer) As Integer()
            Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), Integer()))
        End Function

        ''' <summary>Builds the neutral specification from the Core detrended result without any
        ''' recomputation. A missing or unavailable Core result yields an unavailable spec with the
        ''' same diagnostic and no partial points or false zero line.</summary>
        Public Shared Function Build(detrended As DetrendedNormalPlot68) As DetrendedNormalPlotSpec68
            If detrended Is Nothing Then Return New DetrendedNormalPlotSpec68(Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Integer)(), "", "", "Detrended normal Q-Q: missing detrended Core result.", False)
            If Not detrended.Available Then Return New DetrendedNormalPlotSpec68(Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Integer)(), detrended.ScoreMethod, detrended.LineMethod, detrended.Diagnostic, False)
            Dim x = detrended.X, delta = detrended.Delta
            Dim zeroLineX = {x(0), x(x.Length - 1)}, zeroLineY = {0.0R, 0.0R}
            Return New DetrendedNormalPlotSpec68(x, delta, zeroLineX, zeroLineY, detrended.SortedToSource, detrended.ScoreMethod, detrended.LineMethod, "", True)
        End Function

        Public ReadOnly Property Available As Boolean
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property ScoreMethod As String
        Public ReadOnly Property LineMethod As String

        Public ReadOnly Property PointCount As Integer
            Get
                Return xData.Length
            End Get
        End Property

        ''' <summary>Observed X points (ordinary Q-Q X axis, sorted).</summary>
        Public ReadOnly Property X As Double()
            Get
                Return Copy(xData)
            End Get
        End Property

        ''' <summary>Signed detrended points delta(x) = y - yRef(x) in normal-score units.</summary>
        Public ReadOnly Property Delta As Double()
            Get
                Return Copy(deltaData)
            End Get
        End Property

        ''' <summary>Source observation ordinals, identical to the Core SortedToSource permutation.</summary>
        Public ReadOnly Property SourceOrdinals As Integer()
            Get
                Return Copy(ordinalsData)
            End Get
        End Property

        ''' <summary>Explicit zero-reference line X endpoints: {min X, max X}.</summary>
        Public ReadOnly Property ZeroLineX As Double()
            Get
                Return Copy(zeroLineXData)
            End Get
        End Property

        ''' <summary>Explicit zero-reference line Y endpoints: {0, 0}.</summary>
        Public ReadOnly Property ZeroLineY As Double()
            Get
                Return Copy(zeroLineYData)
            End Get
        End Property

        Public ReadOnly Property ChartTitle As String = "Detrended Normal Q-Q Plot"
        Public ReadOnly Property XAxisTitle As String = "Observed value (x)"
        Public ReadOnly Property YAxisTitle As String = "Signed delta y - yRef(x) (normal-score units)"

        ''' <summary>Reuses the existing <see cref="OrderedPlotGroups.PointOrder"/> seam only to match
        ''' the actual source permutation (and optional physical rows when the host supplied them);
        ''' the spec itself never invents worksheet rows.</summary>
        Public Function PointOrder(groups As OrderedPlotGroups, Optional groupOrdinal As Integer = 0) As IReadOnlyList(Of OrderedPlotPoint)
            If groups Is Nothing Then Throw New ArgumentNullException(NameOf(groups))
            Return groups.PointOrder(groupOrdinal, SourceOrdinals)
        End Function
    End Class
End Namespace
