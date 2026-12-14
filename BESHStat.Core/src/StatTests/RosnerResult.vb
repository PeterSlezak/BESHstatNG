Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic

''' <summary>Why the generalized ESD calculation did not evaluate another removal.</summary>
Public Enum RosnerTermination
    Completed
    InsufficientSample
    InvalidAlpha
    NonfiniteSample
    ExhaustedVariance
    NumericalFailure
End Enum

''' <summary>One evaluated step of generalized ESD, with identities in original admission order.</summary>
Public NotInheritable Class RosnerRemovalStep
    Private _isFinalRemoval As Boolean

    Friend Sub New(iteration As Integer, remainingCount As Integer, candidates As Integer(),
                   value As Double, mean As Double, standardDeviation As Double,
                   observedStatistic As Double, criticalStatistic As Double)
        Me.Iteration = iteration
        Me.RemainingCount = remainingCount
        Me.ObservationIndex = candidates(0)
        Me.CandidateIndices = Array.AsReadOnly(candidates)
        Me.Value = value
        Me.Mean = mean
        Me.SampleStandardDeviation = standardDeviation
        Me.ObservedStatistic = observedStatistic
        Me.CriticalStatistic = criticalStatistic
    End Sub

    ''' <summary>One-based iteration number.</summary>
    Public ReadOnly Property Iteration As Integer
    Public ReadOnly Property RemainingCount As Integer
    ''' <summary>Zero-based original index chosen for this provisional removal.</summary>
    Public ReadOnly Property ObservationIndex As Integer
    ''' <summary>All original indices attaining the same maximum deviation, in original order.</summary>
    Public ReadOnly Property CandidateIndices As IReadOnlyList(Of Integer)
    Public ReadOnly Property Value As Double
    Public ReadOnly Property Mean As Double
    Public ReadOnly Property SampleStandardDeviation As Double
    Public ReadOnly Property ObservedStatistic As Double
    Public ReadOnly Property CriticalStatistic As Double
    Public ReadOnly Property IsSignificant As Boolean
        Get
            Return ObservedStatistic > CriticalStatistic
        End Get
    End Property
    ''' <summary>True when the chosen removal belongs to the reported prefix, even if this step was nonsignificant.</summary>
    Public ReadOnly Property IsFinalRemoval As Boolean
        Get
            Return _isFinalRemoval
        End Get
    End Property

    Friend Sub MarkFinalRemoval()
        _isFinalRemoval = True
    End Sub
End Class

''' <summary>The single generalized ESD decision, evaluated steps and original observation identities.</summary>
Public NotInheritable Class RosnerResult
    Private ReadOnly _selected As New HashSet(Of Integer)
    Private ReadOnly _ambiguous As New HashSet(Of Integer)

    Friend Sub New(original As Double(), alpha As Double, steps As List(Of RosnerRemovalStep),
                   rejectedCount As Integer, termination As RosnerTermination)
        OriginalValues = Array.AsReadOnly(original)
        Me.Alpha = alpha
        Me.Steps = steps.AsReadOnly()
        Me.Termination = termination
        Me.RejectedCount = rejectedCount
        For index As Integer = 0 To rejectedCount - 1
            Dim stepValue = steps(index)
            stepValue.MarkFinalRemoval()
            _selected.Add(stepValue.ObservationIndex)
        Next

        Dim uncertainSequence = False
        For index As Integer = 0 To rejectedCount - 1
            Dim stepValue = steps(index)
            Dim whollySelected = True
            For Each candidate In stepValue.CandidateIndices
                whollySelected = whollySelected AndAlso _selected.Contains(candidate)
                ' Equal numeric values are exchangeable. Unequal tied extrema can change subsequent removals.
                uncertainSequence = uncertainSequence OrElse original(candidate) <> stepValue.Value
            Next
            If uncertainSequence OrElse Not whollySelected Then _ambiguous.UnionWith(stepValue.CandidateIndices)
        Next
        If _ambiguous.Count > 0 Then
            ' Uncertainty about a tied identity applies to every overlapping final tie.
            Dim previousCount As Integer
            Do
                previousCount = _ambiguous.Count
                For index As Integer = 0 To rejectedCount - 1
                    Dim candidates = steps(index).CandidateIndices
                    If _ambiguous.Overlaps(candidates) Then _ambiguous.UnionWith(candidates)
                Next
            Loop While _ambiguous.Count > previousCount
        End If
    End Sub

    Public ReadOnly Property OriginalValues As IReadOnlyList(Of Double)
    Public ReadOnly Property SampleSize As Integer
        Get
            Return OriginalValues.Count
        End Get
    End Property
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property Steps As IReadOnlyList(Of RosnerRemovalStep)
    Public ReadOnly Property Termination As RosnerTermination
    ''' <summary>The size of the original-order removal prefix up to the last significant step.</summary>
    Public ReadOnly Property RejectedCount As Integer
    Public ReadOnly Property SmallSampleWarning As Boolean
        Get
            Return SampleSize >= 15 AndAlso SampleSize < 25
        End Get
    End Property
    Public ReadOnly Property StatisticAvailable As Boolean
        Get
            Return Steps.Count > 0
        End Get
    End Property

    Public Function IsConfirmed(observationIndex As Integer) As Boolean
        Return _selected.Contains(observationIndex) AndAlso Not _ambiguous.Contains(observationIndex)
    End Function

    Public Function IsAmbiguous(observationIndex As Integer) As Boolean
        Return _ambiguous.Contains(observationIndex)
    End Function

    ''' <summary>Returns the historical value-only shape in provisional removal order, or Nothing.</summary>
    Public Function ToLegacyValues() As Double()
        If RejectedCount = 0 Then Return Nothing
        Dim values(RejectedCount - 1) As Double
        For index As Integer = 0 To values.Length - 1
            values(index) = Steps(index).Value
        Next
        Return values
    End Function
End Class
