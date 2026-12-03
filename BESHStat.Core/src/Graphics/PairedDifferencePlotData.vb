Option Explicit On
Option Strict On

Imports System
Imports System.Linq

''' <summary>A copy of the completed paired test's differences in admitted pair order.
''' Box summaries use the ordinary box policy; no differences or inference are recomputed.</summary>
Public NotInheritable Class PairedDifferencePlotData
    Private ReadOnly values As Double()
    Private ReadOnly rows As Integer()
    'Copies completed display facts; does not prepare differences, box summaries or axes.
    Friend Sub New(completedDifferences As Double(), sourceRows As Integer(), storedLabel As String, storedAvailable As Boolean,
                   storedDiagnostic As String, storedSeries As BoxPlotSeriesData, storedAxis As ChartAxisScaleResult)
        values = DirectCast(completedDifferences.Clone(), Double())
        rows = If(sourceRows Is Nothing, Nothing, DirectCast(sourceRows.Clone(), Integer()))
        Label = storedLabel : Available = storedAvailable : Diagnostic = storedDiagnostic : Series = storedSeries : Axis = storedAxis
    End Sub

    Private Sub New(completedDifferences As Double(), firstName As String, secondName As String, sourceRows As Integer())
        values = If(completedDifferences Is Nothing, Array.Empty(Of Double)(), DirectCast(completedDifferences.Clone(), Double()))
        rows = If(sourceRows Is Nothing, Nothing, DirectCast(sourceRows.Clone(), Integer()))
        Label = "Difference: " & firstName & " - " & secondName
        If String.Equals(firstName, secondName, StringComparison.Ordinal) Then Label = "Difference: " & firstName & " [first] - " & secondName & " [second]"
        Try
            If values.Length = 0 OrElse values.Any(Function(value) Not Finite(value)) Then Throw New ArithmeticException("The tested differences contain no usable finite box data.")
            If rows IsNot Nothing AndAlso rows.Length <> values.Length Then Throw New ArgumentException("The admitted pair row mapping does not match the tested differences.")
            Series = BoxPlotDataCore.Compute(New Double()() {values}, {Label})
            Dim group = Series.Groups(0), summary = group.Aggregate
            If {summary.LQuartile, summary.Median, summary.UQuartile, summary.Mean, summary.IQR,
                group.LowerWhiskerLength, group.UpperWhiskerLength,
                group.Segments.Blank, group.Segments.Median, group.Segments.Q3,
                group.Segments.MedianMinus, group.Segments.Q3Minus}.Any(Function(value) Not Finite(value)) Then
                Throw New ArithmeticException("The ordinary box summary is not representable at this scale.")
            End If
            Axis = ChartAxisScalingCore.Compute(Math.Min(0.0R, summary.Minimum), Math.Max(0.0R, summary.Maximum))
            If Not Finite(Axis.Min) OrElse Not Finite(Axis.Max) OrElse Not Finite(Axis.Scale) OrElse Axis.Scale <= 0.0R OrElse
                Axis.Min >= Axis.Max OrElse Axis.Min > Math.Min(0.0R, summary.Minimum) OrElse Axis.Max < Math.Max(0.0R, summary.Maximum) Then
                Throw New ArithmeticException("A finite box axis enclosing every difference and zero is unavailable.")
            End If
            Available = True
            Diagnostic = ""
        Catch failure As Exception
            Series = Nothing : Axis = Nothing
            Diagnostic = "The paired-difference box plot is unavailable: " & failure.Message
        End Try
    End Sub
    Public Shared Function Prepare(completedDifferences As Double(), firstName As String, secondName As String,
                                   Optional sourceRows As Integer() = Nothing) As PairedDifferencePlotData
        Return New PairedDifferencePlotData(completedDifferences, firstName, secondName, sourceRows)
    End Function
    Public ReadOnly Property Differences As Double()
        Get
            Return DirectCast(values.Clone(), Double())
        End Get
    End Property
    ''' <summary>Physical source rows when supplied by the paired parser; Nothing means unknown.
    ''' Array order always corresponds to admitted pair ordinals, never guessed sheet rows.</summary>
    Public ReadOnly Property SourceRows As Integer()
        Get
            Return If(rows Is Nothing, Nothing, DirectCast(rows.Clone(), Integer()))
        End Get
    End Property
    Public ReadOnly Property Label As String
    Public ReadOnly Property Available As Boolean
    Public ReadOnly Property Diagnostic As String
    Public ReadOnly Property Series As BoxPlotSeriesData
    Public ReadOnly Property Axis As ChartAxisScaleResult
    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
