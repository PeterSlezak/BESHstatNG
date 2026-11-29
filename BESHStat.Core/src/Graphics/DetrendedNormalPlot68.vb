Option Explicit On
Option Strict On

Imports System

''' <summary>04A.68 portable detrended normal Q-Q snapshot derived from one existing
''' <see cref="NormalPlotSeriesData"/> snapshot. No new scoring, ranking, quantile, fit or
''' filtering: the ordinary plot axes are kept (X = sorted observed value, Y = normal score)
''' and the already stored 2x2 reference endpoints (rows = endpoints, columns = X/Y) define
''' the fixed convention
''' <c>yRef(x) = y0 + (y1 - y0) * (x - x0) / (x1 - x0)</c>,
''' <c>delta(x) = y - yRef(x)</c>.
''' The delta is the vertical difference in normal-score units; it is not a new inference,
''' confidence interval, z-standardized regression residual, or a different R Q-Q orientation.
''' At the two line endpoints the stored reference y values are reused exactly
''' (x = x0 gives yRef = y0, x = x1 gives yRef = y1). Interpolation is only evaluated on the
''' admitted range [min(x0,x1), max(x0,x1)]; observations outside that domain, invalid spans
''' and non-representable (overflowing/non-finite) coordinates make the whole series
''' unavailable with an explicit diagnostic instead of extrapolating, clamping or inventing
''' values. One slot per observation is kept; the source-order permutations are passed through
''' unchanged. All getters copy.</summary>
Public NotInheritable Class DetrendedNormalPlot68
    Private ReadOnly xData() As Double, yData() As Double, referenceYData() As Double, deltaData() As Double
    Private ReadOnly lineData(,) As Double
    Private ReadOnly sortedToSourceData() As Integer, sourceToSortedData() As Integer

    Private Sub New(x() As Double, y() As Double, referenceY() As Double, delta() As Double, referenceLine(,) As Double,
                    sortedToSource() As Integer, sourceToSorted() As Integer, scoreMethod As String, lineMethod As String,
                    diagnostic As String, available As Boolean)
        xData = Copy(x) : yData = Copy(y) : referenceYData = Copy(referenceY) : deltaData = Copy(delta)
        lineData = If(referenceLine Is Nothing, Nothing, DirectCast(referenceLine.Clone(), Double(,)))
        sortedToSourceData = Copy(sortedToSource) : sourceToSortedData = Copy(sourceToSorted)
        Me.ScoreMethod = If(scoreMethod, "") : Me.LineMethod = If(lineMethod, "")
        Me.Diagnostic = If(diagnostic, "") : Me.Available = available
    End Sub

    Private Shared Function Copy(values() As Double) As Double()
        Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), Double()))
    End Function

    Private Shared Function Copy(values() As Integer) As Integer()
        Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), Integer()))
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared ReadOnly ScoreMethods As String() = {"Blom", "Rankit", "Van Der Waerden"}
    Private Shared ReadOnly LineMethods As String() = {"SPSS", "OLS", "R"}

    Private Shared Function IsKnown(candidates As String(), method As String) As Boolean
        For Each candidate In candidates
            If String.Equals(candidate, method, StringComparison.Ordinal) Then Return True
        Next
        Return False
    End Function

    Private Shared Function Unavailable(diagnostic As String, scoreMethod As String, lineMethod As String) As DetrendedNormalPlot68
        Return New DetrendedNormalPlot68(Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(),
                                         Nothing, Array.Empty(Of Integer)(), Array.Empty(Of Integer)(), scoreMethod, lineMethod, diagnostic, False)
    End Function

    ''' <summary>Derives the detrended snapshot from one existing ordinary snapshot without
    ''' recomputing scores or the reference line. Returns an unavailable result with a clear
    ''' diagnostic (never a partial series) when the snapshot is missing/incomplete, the method
    ''' labels are unknown, the score vector is missing or mismatched, the 2x2 endpoints are
    ''' invalid, fewer than two distinct observed X values exist, needed coordinates are
    ''' non-finite, the span is invalid, an observation lies outside the reference domain, or a
    ''' residual is not representable.</summary>
    Public Shared Function Build(source As NormalPlotSeriesData) As DetrendedNormalPlot68
        If source Is Nothing Then Return Unavailable("Detrended normal Q-Q: missing NormalPlotSeriesData snapshot.", Nothing, Nothing)
        Dim scoreMethod = If(source.ScoreMethod, "")
        Dim lineMethod = If(source.LineMethod, "")
        If Not IsKnown(ScoreMethods, scoreMethod) Then Return Unavailable("Detrended normal Q-Q: unknown score method '" & scoreMethod & "' (expected Blom, Rankit or Van Der Waerden).", scoreMethod, lineMethod)
        If Not IsKnown(LineMethods, lineMethod) Then Return Unavailable("Detrended normal Q-Q: unknown line method '" & lineMethod & "' (expected SPSS, OLS or R).", scoreMethod, lineMethod)
        Dim x = source.X, y = source.Y, line = source.ReferenceLine
        If x Is Nothing OrElse x.Length = 0 Then Return Unavailable("Detrended normal Q-Q: incomplete snapshot (no observations).", scoreMethod, lineMethod)
        If y Is Nothing OrElse y.Length <> x.Length Then Return Unavailable("Detrended normal Q-Q: missing or mismatched normal-score vector.", scoreMethod, lineMethod)
        If line Is Nothing OrElse line.GetLength(0) <> 2 OrElse line.GetLength(1) <> 2 Then Return Unavailable("Detrended normal Q-Q: invalid reference line endpoints (expected a 2x2 matrix, rows=endpoints, columns=X/Y).", scoreMethod, lineMethod)
        Dim n = x.Length
        For i As Integer = 0 To n - 1
            If Not Finite(x(i)) OrElse Not Finite(y(i)) Then Return Unavailable("Detrended normal Q-Q: non-finite observed value or normal score.", scoreMethod, lineMethod)
        Next
        Dim x0 = line(0, 0), x1 = line(1, 0), y0 = line(0, 1), y1 = line(1, 1)
        If Not (Finite(x0) AndAlso Finite(x1) AndAlso Finite(y0) AndAlso Finite(y1)) Then Return Unavailable("Detrended normal Q-Q: non-finite reference line endpoint.", scoreMethod, lineMethod)
        If n < 2 OrElse x(0) = x(n - 1) Then Return Unavailable("Detrended normal Q-Q: fewer than two distinct observed X values.", scoreMethod, lineMethod)
        Dim dx = x1 - x0
        If dx = 0 OrElse Not Finite(dx) Then Return Unavailable("Detrended normal Q-Q: invalid reference span (zero or non-finite endpoint X difference).", scoreMethod, lineMethod)
        Dim lo = Math.Min(x0, x1), hi = Math.Max(x0, x1)
        For i As Integer = 0 To n - 1
            If x(i) < lo OrElse x(i) > hi Then Return Unavailable("Detrended normal Q-Q: observation outside the reference line domain; no extrapolation is applied.", scoreMethod, lineMethod)
        Next
        Dim dy = y1 - y0
        If Not Finite(dy) OrElse Not Finite(dy / dx) Then Return Unavailable("Detrended normal Q-Q: reference rise or slope not representable for finite endpoints.", scoreMethod, lineMethod)
        Dim referenceY(n - 1) As Double, delta(n - 1) As Double
        For i As Integer = 0 To n - 1
            Dim ref As Double
            If x(i) = x0 Then
                ref = y0
            ElseIf x(i) = x1 Then
                ref = y1
            Else
                Dim t = (x(i) - x0) / dx
                If Not Finite(t) Then Return Unavailable("Detrended normal Q-Q: reference interpolation not representable.", scoreMethod, lineMethod)
                ref = y0 + dy * t
                If Not Finite(ref) Then Return Unavailable("Detrended normal Q-Q: reference value not representable.", scoreMethod, lineMethod)
            End If
            Dim d = y(i) - ref
            If Not Finite(d) Then Return Unavailable("Detrended normal Q-Q: signed delta not representable (non-finite difference).", scoreMethod, lineMethod)
            referenceY(i) = ref : delta(i) = d
        Next
        Return New DetrendedNormalPlot68(x, y, referenceY, delta, line, source.SortedToSource, source.SourceToSorted, scoreMethod, lineMethod, "", True)
    End Function

    ''' <summary>Convenience entry: calls the existing <see cref="NormalPlotSeriesData.Compute"/>
    ''' exactly once and derives the detrended snapshot from that result.</summary>
    Public Shared Function Compute(values() As Double, scoreMethod As String, lineMethod As String) As DetrendedNormalPlot68
        Return Build(NormalPlotSeriesData.Compute(values, scoreMethod, lineMethod))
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

    ''' <summary>Sorted observed values (ordinary Q-Q X axis).</summary>
    Public ReadOnly Property X As Double()
        Get
            Return Copy(xData)
        End Get
    End Property

    ''' <summary>Actual normal scores (ordinary Q-Q Y axis).</summary>
    Public ReadOnly Property Y As Double()
        Get
            Return Copy(yData)
        End Get
    End Property

    ''' <summary>Reference-line Y evaluated at each observed X (yRef).</summary>
    Public ReadOnly Property ReferenceY As Double()
        Get
            Return Copy(referenceYData)
        End Get
    End Property

    ''' <summary>Signed delta y - yRef(x) in normal-score units.</summary>
    Public ReadOnly Property Delta As Double()
        Get
            Return Copy(deltaData)
        End Get
    End Property

    ''' <summary>Stored 2x2 reference endpoints (rows=endpoints, columns=X/Y); Nothing when unavailable.</summary>
    Public ReadOnly Property ReferenceLine As Double(,)
        Get
            Return If(lineData Is Nothing, Nothing, DirectCast(lineData.Clone(), Double(,)))
        End Get
    End Property

    Public ReadOnly Property SortedToSource As Integer()
        Get
            Return Copy(sortedToSourceData)
        End Get
    End Property

    Public ReadOnly Property SourceToSorted As Integer()
        Get
            Return Copy(sourceToSortedData)
        End Get
    End Property
End Class
