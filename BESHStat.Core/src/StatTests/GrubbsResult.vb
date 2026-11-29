Option Strict On
Imports System
Imports System.Linq

''' <summary>Immutable projection of the single legacy Grubbs calculation and exact admitted identity.</summary>
Public NotInheritable Class GrubbsResult
    Private ReadOnly _values As Double(), _candidates As Integer()
    Friend Sub New(values As Double(),mean As Double,standardDeviation As Double,observed As Double,critical As Double,alpha As Double,candidates As Integer(),conclusion As String,extreme As String)
        _values=DirectCast(values.Clone(),Double()) : _candidates=DirectCast(candidates.Clone(),Integer())
        Me.Mean=mean : Me.StandardDeviation=standardDeviation : Me.ObservedStatistic=observed : Me.CriticalStatistic=critical : Me.Alpha=alpha : Me.LegacyConclusion=conclusion : Me.SelectedExtreme=extreme
        Me.StatisticAvailable=values.Length>=3 AndAlso values.All(Function(v) Finite(v)) AndAlso Finite(mean) AndAlso Finite(standardDeviation) AndAlso standardDeviation>0 AndAlso Finite(observed) AndAlso Finite(critical) AndAlso critical>=0 AndAlso Finite(alpha) AndAlso alpha>0 AndAlso alpha<1
        Me.Rejected=observed>critical
        If Not StatisticAvailable Then
            IdentityDiagnostic="Grubbs geometry unavailable: finite nonconstant sample, resolved statistic/critical value and valid alpha are required; legacy result policy is retained."
        ElseIf Rejected AndAlso candidates.Length=1 Then
            SelectedIndex=candidates(0) : IdentityDiagnostic="Unique rejected observation in original admitted order."
        ElseIf candidates.Length<>1 Then
            IdentityDiagnostic="Equal maximum deviations leave observation identity ambiguous; legacy max-first conclusion is not proof of a unique outlier. No observation is uniquely flagged."
        Else
            IdentityDiagnostic="No rejected outlier; the most extreme observation is not flagged."
        End If
    End Sub
    Public ReadOnly Property N As Integer
        Get
            Return _values.Length
        End Get
    End Property
    Public ReadOnly Property Values As Double()
        Get
            Return DirectCast(_values.Clone(),Double())
        End Get
    End Property
    Public ReadOnly Property ConsideredIndices As Integer()
        Get
            Return Enumerable.Range(0,N).ToArray()
        End Get
    End Property
    Public ReadOnly Property MaximumCandidateIndices As Integer()
        Get
            Return DirectCast(_candidates.Clone(),Integer())
        End Get
    End Property
    Public ReadOnly Property Mean As Double
    Public ReadOnly Property StandardDeviation As Double
    Public ReadOnly Property ObservedStatistic As Double
    Public ReadOnly Property CriticalStatistic As Double
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Rejected As Boolean
    Public ReadOnly Property SelectedIndex As Integer?
    Public ReadOnly Property StatisticAvailable As Boolean
    Public ReadOnly Property IdentityDiagnostic As String
    Public ReadOnly Property LegacyConclusion As String
    Public ReadOnly Property SelectedExtreme As String
    Public ReadOnly Property Status As String
        Get
            If Not StatisticAvailable Then Return "Unavailable"
            If Not Rejected Then Return "No rejection"
            Return If(SelectedIndex.HasValue,"Unique rejected observation","Ambiguous rejected identity")
        End Get
    End Property
    Public Function ToLegacyResult() As TestResult
        Return New TestResult With {.TestStatistics1=CriticalStatistic,.TestStatistics2=ObservedStatistic,.strSpecialInformation=LegacyConclusion}
    End Function
    Private Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
