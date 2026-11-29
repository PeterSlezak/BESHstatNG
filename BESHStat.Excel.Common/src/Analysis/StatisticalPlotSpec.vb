Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Linq

Namespace ExcelCommon
    ''' <summary>Copied, finite XY coordinates and display instructions for one existing scatter series.</summary>
    Public NotInheritable Class StatisticalPlotSeries
        Private ReadOnly _x As Double()
        Private ReadOnly _y As Double()
        Private ReadOnly _labels As String()

        Public Sub New(name As String, x As IEnumerable(Of Double), y As IEnumerable(Of Double),
                       markers As Boolean, connect As Boolean, Optional labels As IEnumerable(Of String) = Nothing,
                       Optional color As Integer = &H9B5B, Optional dashed As Boolean = False,
                       Optional emphasis As Boolean = False)
            If x Is Nothing Then Throw New ArgumentNullException(NameOf(x))
            If y Is Nothing Then Throw New ArgumentNullException(NameOf(y))
            _x = x.ToArray()
            _y = y.ToArray()
            _labels = If(labels Is Nothing, Array.Empty(Of String)(), labels.Select(Function(value) If(value, String.Empty)).ToArray())
            If _x.Length = 0 OrElse _x.Length <> _y.Length Then Throw New ArgumentException("Series coordinates must have equal nonzero lengths.")
            If _labels.Length <> 0 AndAlso _labels.Length <> _x.Length Then Throw New ArgumentException("Point labels must be absent or match the coordinate count.")
            If _x.Any(Function(value) Not IsFinite(value)) OrElse _y.Any(Function(value) Not IsFinite(value)) Then Throw New ArgumentException("Scatter coordinates must be finite; missing endpoints cannot be manufactured.")
            If Not markers AndAlso Not connect Then Throw New ArgumentException("A series must display markers or a line.")
            If color < 0 OrElse color > &HFFFFFF Then Throw New ArgumentOutOfRangeException(NameOf(color))
            Me.Name = If(name, String.Empty)
            Me.Markers = markers
            Me.Connect = connect
            Me.Color = color
            Me.Dashed = dashed
            Me.Emphasis = emphasis
        End Sub

        Public ReadOnly Property Name As String
        Public ReadOnly Property Markers As Boolean
        Public ReadOnly Property Connect As Boolean
        Public ReadOnly Property Color As Integer
        Public ReadOnly Property Dashed As Boolean
        Public ReadOnly Property Emphasis As Boolean
        Public ReadOnly Property XValues As Double()
            Get
                Return DirectCast(_x.Clone(), Double())
            End Get
        End Property
        Public ReadOnly Property YValues As Double()
            Get
                Return DirectCast(_y.Clone(), Double())
            End Get
        End Property
        Public ReadOnly Property Labels As String()
            Get
                Return DirectCast(_labels.Clone(), String())
            End Get
        End Property

        Private Shared Function IsFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Class

    ''' <summary>Validated precomputed scatter geometry. It contains no inference or native chart operations.</summary>
    Public NotInheritable Class StatisticalPlotSpec
        Private ReadOnly _series As IReadOnlyList(Of StatisticalPlotSeries)

        Public Sub New(key As String, title As String, xTitle As String, yTitle As String,
                       xmin As Double, xmax As Double, xmajor As Double,
                       ymin As Double, ymax As Double, ymajor As Double,
                       logarithmic As Boolean, series As IEnumerable(Of StatisticalPlotSeries),
                       Optional diagnostic As String = "", Optional available As Boolean = True)
            If series Is Nothing Then Throw New ArgumentNullException(NameOf(series))
            Dim captured = series.ToArray()
            If captured.Any(Function(item) item Is Nothing) Then Throw New ArgumentException("A plot cannot contain an absent series.")
            If available Then
                If captured.Length = 0 Then Throw New ArgumentException("An available plot needs at least one series.")
                If Not OrderedAxis(xmin, xmax, xmajor) OrElse Not OrderedAxis(ymin, ymax, ymajor) Then Throw New ArgumentException("Plot axes must be finite, strictly ordered and have positive finite major units.")
                If logarithmic AndAlso xmin <= 0 Then Throw New ArgumentException("A logarithmic value axis requires positive original-ratio bounds.")
                For Each item In captured
                    If item.XValues.Any(Function(value) value < xmin OrElse value > xmax OrElse (logarithmic AndAlso value <= 0)) OrElse
                       item.YValues.Any(Function(value) value < ymin OrElse value > ymax) Then Throw New ArgumentException("The prepared axes must enclose every supplied coordinate without clipping.")
                Next
            ElseIf captured.Length <> 0 Then
                Throw New ArgumentException("An unavailable plot must not expose partial drawable series.")
            End If
            Me.Key = If(key, String.Empty)
            Me.Title = If(title, String.Empty)
            Me.XAxisTitle = If(xTitle, String.Empty)
            Me.YAxisTitle = If(yTitle, String.Empty)
            Me.XMinimum = xmin
            Me.XMaximum = xmax
            Me.XMajorUnit = xmajor
            Me.YMinimum = ymin
            Me.YMaximum = ymax
            Me.YMajorUnit = ymajor
            Me.Logarithmic = logarithmic
            Me.Diagnostic = If(diagnostic, String.Empty)
            Me.Available = available
            _series = New ReadOnlyCollection(Of StatisticalPlotSeries)(captured)
        End Sub

        Public ReadOnly Property Key As String
        Public ReadOnly Property Title As String
        Public ReadOnly Property XAxisTitle As String
        Public ReadOnly Property YAxisTitle As String
        Public ReadOnly Property XMinimum As Double
        Public ReadOnly Property XMaximum As Double
        Public ReadOnly Property XMajorUnit As Double
        Public ReadOnly Property YMinimum As Double
        Public ReadOnly Property YMaximum As Double
        Public ReadOnly Property YMajorUnit As Double
        Public ReadOnly Property Logarithmic As Boolean
        Public ReadOnly Property Available As Boolean
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property Series As IReadOnlyList(Of StatisticalPlotSeries)
            Get
                Return _series
            End Get
        End Property

        Public Shared Function Unavailable(key As String, title As String, diagnostic As String) As StatisticalPlotSpec
            Return New StatisticalPlotSpec(key, title, String.Empty, String.Empty,
                                           Double.NaN, Double.NaN, Double.NaN,
                                           Double.NaN, Double.NaN, Double.NaN,
                                           False, Array.Empty(Of StatisticalPlotSeries)(), diagnostic, False)
        End Function

        Private Shared Function OrderedAxis(minimum As Double, maximum As Double, major As Double) As Boolean
            Return IsFinite(minimum) AndAlso IsFinite(maximum) AndAlso IsFinite(major) AndAlso minimum < maximum AndAlso major > 0
        End Function
        Private Shared Function IsFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Class
End Namespace
