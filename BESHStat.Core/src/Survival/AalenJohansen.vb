Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Threading

Namespace survival
    ''' <summary>One independent subject. CauseIndex is zero-based, or -1 for censoring.</summary>
    Public Structure CompetingRiskObservation
        Public Sub New(time As Double, causeIndex As Integer, sourceIndex As Integer)
            Me.Time = If(time = 0.0, 0.0, time)
            Me.CauseIndex = causeIndex
            Me.SourceIndex = sourceIndex
        End Sub

        Public ReadOnly Property Time As Double
        Public ReadOnly Property CauseIndex As Integer
        Public ReadOnly Property SourceIndex As Integer
    End Structure

    Public Structure CauseIncidence
        Friend Sub New(events As Integer, increment As Double, probability As Double)
            Me.Events = events
            Me.Increment = increment
            Me.Probability = probability
        End Sub

        Public ReadOnly Property Events As Integer
        Public ReadOnly Property Increment As Double
        Public ReadOnly Property Probability As Double
    End Structure

    ''' <summary>One simultaneous block, with membership in the curve's ordered observations.</summary>
    Public NotInheritable Class CompetingRiskStep
        Friend Sub New(time As Double, atRisk As Integer, events As Integer, censors As Integer,
                       survivalBefore As Double, survivalAfter As Double, causes As CauseIncidence(), firstObservation As Integer)
            Me.Time = time
            Me.AtRisk = atRisk
            Me.Events = events
            Me.Censors = censors
            Me.SurvivalBefore = survivalBefore
            Me.SurvivalAfter = survivalAfter
            Me.Causes = Array.AsReadOnly(causes)
            Me.FirstObservation = firstObservation
        End Sub

        Public ReadOnly Property Time As Double
        Public ReadOnly Property AtRisk As Integer
        Public ReadOnly Property Events As Integer
        Public ReadOnly Property Censors As Integer
        Public ReadOnly Property SurvivalBefore As Double
        Public ReadOnly Property SurvivalAfter As Double
        Public ReadOnly Property Causes As IReadOnlyList(Of CauseIncidence)
        Public ReadOnly Property FirstObservation As Integer
        Public ReadOnly Property ObservationCount As Integer
            Get
                Return Events + Censors
            End Get
        End Property
    End Class

    ''' <summary>A completed point curve. The initial state is S=1 and every CIF=0.</summary>
    Public NotInheritable Class CompetingRiskCurve
        Friend Sub New(ordered As CompetingRiskObservation(), steps As List(Of CompetingRiskStep))
            Observations = Array.AsReadOnly(ordered)
            Me.Steps = steps.AsReadOnly()
        End Sub

        Public ReadOnly Property Observations As IReadOnlyList(Of CompetingRiskObservation)
        Public ReadOnly Property Steps As IReadOnlyList(Of CompetingRiskStep)
    End Class

    Public NotInheritable Class AalenJohansen
        Private Const UnitRoundoff As Double = 1.1102230246251565E-16
        Public Const MaximumAuditValues As Integer = 500000
        Public Const MaximumObservations As Integer = 500000

        Private Sub New()
        End Sub

        ''' <summary>Calculate a right-continuous point curve for one group.</summary>
        Public Shared Function Estimate(observations As IReadOnlyList(Of CompetingRiskObservation), causeCount As Integer,
                                        Optional cancellation As CancellationToken = Nothing) As CompetingRiskCurve
            cancellation.ThrowIfCancellationRequested()
            If observations Is Nothing Then Throw New ArgumentNullException(NameOf(observations))
            If observations.Count = 0 OrElse observations.Count > MaximumObservations Then
                Throw New ArgumentException("The observation count is outside the supported range.", NameOf(observations))
            End If
            Dim auditWidth = 6L + 3L * causeCount
            If causeCount < 1 OrElse auditWidth > MaximumAuditValues Then Throw New ArgumentOutOfRangeException(NameOf(causeCount))

            Dim ordered(observations.Count - 1) As CompetingRiskObservation
            Dim seen As New HashSet(Of Integer)
            For i = 0 To ordered.Length - 1
                cancellation.ThrowIfCancellationRequested()
                Dim observation = observations(i)
                If Double.IsNaN(observation.Time) OrElse Double.IsInfinity(observation.Time) OrElse observation.Time < 0 OrElse
                    observation.CauseIndex < -1 OrElse observation.CauseIndex >= causeCount OrElse
                    observation.SourceIndex < 0 OrElse Not seen.Add(observation.SourceIndex) Then
                    Throw New ArgumentException("Invalid time, cause index or repeated source identity.", NameOf(observations))
                End If
                ordered(i) = observation
            Next

            Array.Sort(ordered, Function(a, b)
                                    Dim byTime = a.Time.CompareTo(b.Time)
                                    If byTime <> 0 Then Return byTime
                                    Return a.SourceIndex.CompareTo(b.SourceIndex)
                                End Function)
            Dim stepCount = 1
            For i = 1 To ordered.Length - 1
                cancellation.ThrowIfCancellationRequested()
                If ordered(i).Time <> ordered(i - 1).Time Then stepCount += 1
            Next
            If stepCount * auditWidth > MaximumAuditValues Then
                Throw New ArgumentException("The complete competing-risk audit exceeds the Core table budget.", NameOf(observations))
            End If

            Dim steps As New List(Of CompetingRiskStep)(stepCount)
            Dim probabilities(causeCount - 1) As Double
            Dim counts(causeCount - 1) As Integer
            Dim survival = 1.0, start = 0
            While start < ordered.Length
                cancellation.ThrowIfCancellationRequested()
                Array.Clear(counts, 0, counts.Length)
                Dim time = ordered(start).Time
                Dim atRisk = ordered.Length - start
                Dim finish = start, events = 0
                While finish < ordered.Length AndAlso ordered(finish).Time = time
                    cancellation.ThrowIfCancellationRequested()
                    Dim cause = ordered(finish).CauseIndex
                    If cause >= 0 Then
                        counts(cause) += 1
                        events += 1
                    End If
                    finish += 1
                End While

                Dim censors = finish - start - events
                Dim after = survival * (CDbl(atRisk - events) / atRisk)
                Dim causes(causeCount - 1) As CauseIncidence
                Dim mass = after
                For cause = 0 To causeCount - 1
                    cancellation.ThrowIfCancellationRequested()
                    Dim increment = survival * (CDbl(counts(cause)) / atRisk)
                    probabilities(cause) += increment
                    mass += probabilities(cause)
                    causes(cause) = New CauseIncidence(counts(cause), increment, probabilities(cause))
                Next

                ' Nonnegative arithmetic gives monotone state updates. Allow rounded
                ' division, products and additions per block plus this sum over states.
                Dim massBound = 8.0 * UnitRoundoff * (steps.Count + 1.0 + causeCount)
                If censors < 0 OrElse events + censors > atRisk OrElse after < 0 OrElse after > survival OrElse
                   Not (Math.Abs(mass - 1.0) <= massBound) Then
                    Throw New ArithmeticException("The competing-risk calculation failed its count or probability invariant.")
                End If
                steps.Add(New CompetingRiskStep(time, atRisk, events, censors, survival, after, causes, start))
                survival = after
                start = finish
            End While
            cancellation.ThrowIfCancellationRequested()
            Return New CompetingRiskCurve(ordered, steps)
        End Function
    End Class
End Namespace
