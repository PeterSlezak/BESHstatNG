Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq

Public NotInheritable Class SampleSizeResultFieldDescriptor
    Friend Sub New(role As String, kind As SampleSizeResultFieldKind, units As String,
                   Optional requiresProvidedRole As String = Nothing, Optional mayBeUnrepresentable As Boolean = False)
        Me.Role = role
        Me.Kind = kind
        Me.Units = units
        Me.RequiresProvidedRole = requiresProvidedRole
        Me.MayBeUnrepresentable = mayBeUnrepresentable
    End Sub

    Public ReadOnly Property Role As String
    Public ReadOnly Property Kind As SampleSizeResultFieldKind
    Public ReadOnly Property Units As String
    Friend ReadOnly Property MayBeUnrepresentable As Boolean
    ''' <summary>Input that controls availability, with absent distinct from zero or a default.</summary>
    Public ReadOnly Property RequiresProvidedRole As String
End Class

Friend NotInheritable Class SampleSizeResultFields
    Private Sub New()
    End Sub

    Friend Shared Function Describe(method As SampleSizePlanningMethod) As IReadOnlyList(Of SampleSizeResultFieldDescriptor)
        Select Case method
            Case SampleSizePlanningMethod.LogRankSampleSize
                Return Array.AsReadOnly({
                    Count("RequiredEvents", "Events"), Count("NumberOfControls", "Control subjects"),
                    Count("NumberOfExperimental", "Experimental subjects"), Count("TotalNumberOfSubjects", "Subjects"),
                    Number("ControlAllocationProportion", "Planned fraction"), Number("ExperimentalAllocationProportion", "Planned fraction"),
                    Number("AverageEventProportion", "Fraction")})
            Case SampleSizePlanningMethod.CoxEventCountBinaryCovariate, SampleSizePlanningMethod.CoxEventCountContinuousCovariate
                Return Array.AsReadOnly({
                    Count("RequiredEvents", "Events"), Count("EstimatedNumberOfSubjects", "Subjects", "overallEventProportion"),
                    Number("OverallEventProportion", "Fraction", "overallEventProportion"),
                    Number("LogHazardRatio", "Log hazard ratio"), Number("EffectiveVariance", "Effective covariate variance", mayBeUnrepresentable:=method = SampleSizePlanningMethod.CoxEventCountContinuousCovariate),
                    Number("RSquaredWithOtherCovariates", "Fraction")})
            Case SampleSizePlanningMethod.IccHypothesisTestSampleSize
                Return Array.AsReadOnly({
                    Count("NumberOfSubjects", "Subjects"), Count("NumberOfObservationsPerSubject", "Measurements per subject"),
                    Number("NullIcc", "Intraclass correlation"), Number("AlternativeIcc", "Intraclass correlation"),
                    Number("AchievedPower", "Probability")})
            Case SampleSizePlanningMethod.BlandAltmanLoASampleSize
                Return Array.AsReadOnly({
                    Count("NumberOfPairs", "Pairs"), Number("ExpectedSdOfDifferences", "Measurement scale"),
                    Number("DesiredHalfWidth", "LoA CI half-width"), Number("AchievedHalfWidth", "LoA CI half-width", mayBeUnrepresentable:=True),
                    Number("Alpha", "Precision CI significance"), Number("LoAMultiplier", "LoA SD multiplier")})
            Case Else
                Return Array.AsReadOnly(SampleSizeTables.ResultRoles(method).Select(Function(role)
                    If role = "DrivingBound" Then Return New SampleSizeResultFieldDescriptor(role, SampleSizeResultFieldKind.Text, "Component")
                    Dim units = If(role.EndsWith("Controls", StringComparison.Ordinal), "Control subjects",
                                If(role.EndsWith("Experimental", StringComparison.Ordinal), "Experimental subjects",
                                   If(role = "NumberOfPairs", "Pairs", "Subjects")))
                    Return Count(role, units)
                End Function).ToArray())
        End Select
    End Function

    Private Shared Function Count(role As String, units As String, Optional dependency As String = Nothing) As SampleSizeResultFieldDescriptor
        Return New SampleSizeResultFieldDescriptor(role, SampleSizeResultFieldKind.Count, units, dependency)
    End Function

    Private Shared Function Number(role As String, units As String, Optional dependency As String = Nothing,
                                   Optional mayBeUnrepresentable As Boolean = False) As SampleSizeResultFieldDescriptor
        Return New SampleSizeResultFieldDescriptor(role, SampleSizeResultFieldKind.Continuous, units, dependency, mayBeUnrepresentable)
    End Function
End Class
