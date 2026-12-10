Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq

''' <summary>Stable identities in the standalone Windows checkbox order. ShapiroWilk
''' is one selection producing both the W statistic and its probability.</summary>
Public Enum DescriptiveStatistic
    Count
    Mean
    Median
    CoefficientOfVariation
    Variance
    StandardDeviation
    StandardError
    Skewness
    Kurtosis
    FirstQuartile
    ThirdQuartile
    InterquartileRange
    Minimum
    Maximum
    Range
    ShapiroWilk
End Enum

''' <summary>Immutable selection; omitted means shipping standalone defaults, while
''' an explicit empty collection means no descriptive table. Order is canonical.</summary>
Public NotInheritable Class DescriptiveSummaryOptions
    Private ReadOnly _statistics As IReadOnlyList(Of DescriptiveStatistic)
    Private ReadOnly _keys As IReadOnlyList(Of String)
    Private Shared ReadOnly Keys As String() = {"n", "mean", "median", "cv", "variance", "sd", "sem", "skewness", "kurtosis", "q1", "q3", "iqr", "minimum", "maximum", "range", "swstat"}
    Public Sub New(Optional statistics As IEnumerable(Of DescriptiveStatistic) = Nothing)
        Dim selected = If(statistics, [Enum].GetValues(GetType(DescriptiveStatistic)).Cast(Of DescriptiveStatistic)()).ToArray()
        If selected.Any(Function(s) Not [Enum].IsDefined(GetType(DescriptiveStatistic), s)) Then Throw New ArgumentException("Unknown descriptive statistic.", NameOf(statistics))
        If selected.Distinct().Count() <> selected.Length Then Throw New ArgumentException("Duplicate descriptive statistic.", NameOf(statistics))
        Array.Sort(selected)
        _statistics = Array.AsReadOnly(selected)
        Dim keys As New List(Of String)
        For Each choice In selected
            keys.Add(DescriptiveSummaryOptions.Keys(CInt(choice)))
            If choice = DescriptiveStatistic.ShapiroWilk Then keys.Add("swpvalue")
        Next
        _keys = keys.AsReadOnly()
    End Sub
    Public ReadOnly Property Statistics As IReadOnlyList(Of DescriptiveStatistic)
        Get
            Return _statistics
        End Get
    End Property
    Public ReadOnly Property StorageKeys As IReadOnlyList(Of String)
        Get
            Return _keys
        End Get
    End Property
End Class

''' <summary>Statistical choices only. Alpha retains the host's p-value display
''' emphasis preference; no Shapiro decision or confidence interval is inferred.</summary>
Public NotInheritable Class DescriptiveStatisticsAnalysisOptions
    Inherits SpreadsheetAnalysisOptions
    Public Sub New(Optional statistics As IEnumerable(Of DescriptiveStatistic) = Nothing, Optional includeBoxPlot As Boolean = True,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required,
                   Optional orientation As SpreadsheetGroupedOrientation = SpreadsheetGroupedOrientation.GroupsInColumns,
                   Optional categoryColumnIndex As Integer = 0, Optional valueColumnIndex As Integer = 1)
        Summary = New DescriptiveSummaryOptions(statistics)
        Me.IncludeBoxPlot = includeBoxPlot
        Me.Header = header : Me.Orientation = orientation
        Me.CategoryColumnIndex = categoryColumnIndex : Me.ValueColumnIndex = valueColumnIndex
    End Sub
    Public ReadOnly Property Summary As DescriptiveSummaryOptions
    Public ReadOnly Property IncludeBoxPlot As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Orientation As SpreadsheetGroupedOrientation
    Public ReadOnly Property CategoryColumnIndex As Integer
    Public ReadOnly Property ValueColumnIndex As Integer
    Public Property Alpha As Double = 0.05R
End Class
