Option Explicit On
Option Strict On
Imports System

Public Enum IndependentMeanHypothesis
    TwoSidedDifference = 0
    NonInferiority = 1
    Equivalence = 2
End Enum
Public Enum IndependentVariance
    Welch = 0
    Pooled = 1
End Enum

''' <summary>Immutable request. Omitted choices preserve native Welch/two-sided/.05/descriptive/box defaults.</summary>
Public NotInheritable Class UnpairedTTestAnalysisOptions
    Inherits SpreadsheetAnalysisOptions
    Public Sub New(Optional hypothesis As IndependentMeanHypothesis = IndependentMeanHypothesis.TwoSidedDifference,
                   Optional variance As IndependentVariance = IndependentVariance.Welch, Optional alpha As Double = 0.05,
                   Optional margin As Nullable(Of Double) = Nothing, Optional includeDescriptive As Boolean = True,
                   Optional includeBoxPlot As Boolean = True, Optional explicitInputOrder As Boolean = False,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required,
                   Optional orientation As SpreadsheetGroupedOrientation = SpreadsheetGroupedOrientation.GroupsInColumns)
        If Not [Enum].IsDefined(GetType(IndependentMeanHypothesis), hypothesis) OrElse Not [Enum].IsDefined(GetType(IndependentVariance), variance) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), header) OrElse Not [Enum].IsDefined(GetType(SpreadsheetGroupedOrientation), orientation) Then Throw New ArgumentException("Unknown unpaired t-test option.")
        If Double.IsNaN(alpha) OrElse Double.IsInfinity(alpha) OrElse alpha <= 0 OrElse alpha >= 1 Then Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be finite and between zero and one.")
        If margin.HasValue AndAlso (Double.IsNaN(margin.Value) OrElse Double.IsInfinity(margin.Value) OrElse margin.Value <= 0) Then Throw New ArgumentOutOfRangeException(NameOf(margin), "Margin must be finite and positive.")
        If hypothesis <> IndependentMeanHypothesis.TwoSidedDifference Then
            If alpha >= 0.5 Then Throw New ArgumentOutOfRangeException(NameOf(alpha), "One-sided alpha must be less than 0.5.")
            If Not margin.HasValue Then Throw New ArgumentException("A positive explicit margin is required.", NameOf(margin))
            If Not explicitInputOrder OrElse orientation = SpreadsheetGroupedOrientation.LongFormat Then Throw New ArgumentException("Noninferiority/equivalence require explicit control/reference input 1 and experimental/test input 2; by-ID direction is unavailable.")
        End If
        Me.Hypothesis = hypothesis : Me.Variance = variance : Me.Alpha = alpha : Me.Margin = margin
        Me.IncludeDescriptive = includeDescriptive : Me.IncludeBoxPlot = includeBoxPlot : Me.ExplicitInputOrder = explicitInputOrder
        Me.Header = header : Me.Orientation = orientation
    End Sub
    Public ReadOnly Property Hypothesis As IndependentMeanHypothesis
    Public ReadOnly Property Variance As IndependentVariance
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Margin As Nullable(Of Double)
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property IncludeBoxPlot As Boolean
    Public ReadOnly Property ExplicitInputOrder As Boolean
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Orientation As SpreadsheetGroupedOrientation
End Class
