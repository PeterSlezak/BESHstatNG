Option Explicit On
Option Strict On

Imports System.Collections
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.survival
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class AalenJohansenTests
    Private Const ProbabilityTolerance As Double = 1.0E-12

    Private Shared Function Observations(times As Double(), statuses As Integer()) As CompetingRiskObservation()
        Return times.Select(Function(time, i) New CompetingRiskObservation(time, statuses(i) - 1, i)).ToArray()
    End Function

    <TestMethod>
    Public Sub HandControlUsesPreEventRiskForAllTiedCausesAndCensors()
        Dim data = Observations({0, 1, 1, 1, 2, 3, 3, 3, 4, 4}, {0, 1, 2, 0, 0, 1, 1, 2, 2, 0})
        Dim curve = AalenJohansen.Estimate(data, 2)
        CollectionAssert.AreEqual(New Integer() {10, 9, 6, 5, 2}, curve.Steps.Select(Function(s) s.AtRisk).ToArray())
        CollectionAssert.AreEqual(New Integer() {1, 1, 1, 0, 1}, curve.Steps.Select(Function(s) s.Censors).ToArray())
        CollectionAssert.AreEqual(New Integer() {0, 1, 0, 2, 0}, curve.Steps.Select(Function(s) s.Causes(0).Events).ToArray())
        CollectionAssert.AreEqual(New Integer() {0, 1, 0, 1, 1}, curve.Steps.Select(Function(s) s.Causes(1).Events).ToArray())
        Dim last = curve.Steps.Last()
        Assert.AreEqual(0, last.AtRisk - last.ObservationCount)
        Assert.AreEqual(14.0 / 45, last.SurvivalBefore, ProbabilityTolerance)
        Assert.AreEqual(7.0 / 45, last.SurvivalAfter, ProbabilityTolerance)
        Assert.AreEqual(19.0 / 45, last.Causes(0).Probability, ProbabilityTolerance)
        Assert.AreEqual(19.0 / 45, last.Causes(1).Probability, ProbabilityTolerance)
        Dim causeCensored = Observations(data.Select(Function(r) r.Time).ToArray(),
                                        data.Select(Function(r) If(r.CauseIndex = 0, 1, 0)).ToArray())
        Dim incorrect = 1.0 - AalenJohansen.Estimate(causeCensored, 1).Steps.Last().SurvivalAfter
        Assert.AreEqual(7.0 / 15, incorrect, ProbabilityTolerance)
        Assert.IsTrue(Math.Abs(incorrect - last.Causes(0).Probability) > 0.04)
    End Sub

    <TestMethod>
    Public Sub SingleCauseAndAllCauseSurvivalMatchAcceptedKaplanMeier()
        Dim time As Double() = {0, 1, 1, 1, 2, 3, 3, 3, 4, 4, 5}
        Dim status = {0, 1, 2, 0, 0, 1, 1, 2, 2, 0, 0}
        Dim binary = status.Select(Function(s) If(s = 0, 0, 1)).ToArray()
        Dim input = Observations(time, binary)
        Dim errorText = String.Empty
        Dim records = Survival.CreatSurvivalData(time, binary, Enumerable.Repeat("All", time.Length).ToArray(),
                                                 Enumerable.Repeat("All", time.Length).ToArray(), errorText)
        Assert.AreEqual(String.Empty, errorText)
        Dim km = DirectCast(New Survival_KM_LR(records).SurvivalCurveTabularOutput()(0), List(Of SurvivalTableRecord))
        Dim pooled = AalenJohansen.Estimate(input, 1)
        Dim full = AalenJohansen.Estimate(Observations(time, status), 2)
        For i = 0 To pooled.Steps.Count - 1
            Dim stepValue = pooled.Steps(i), multi = full.Steps(i)
            Assert.AreEqual(km(i).Time, stepValue.Time)
            Assert.AreEqual(km(i).AtRisk, stepValue.AtRisk)
            Assert.AreEqual(km(i).Prob, stepValue.SurvivalAfter, ProbabilityTolerance)
            Assert.AreEqual(stepValue.SurvivalAfter, multi.SurvivalAfter)
            Assert.AreEqual(1 - km(i).Prob, stepValue.Causes(0).Probability, ProbabilityTolerance)
            Assert.AreEqual(multi.Causes.Sum(Function(c) c.Probability), stepValue.Causes(0).Probability, ProbabilityTolerance)
        Next
        Assert.AreEqual(full.Steps(4).SurvivalAfter, full.Steps(5).SurvivalAfter)
    End Sub

    <TestMethod>
    Public Sub ExactAdjacentTimesAndOriginTieGiveEmpiricalIncidencesWithNoCensoring()
        Dim zeroTie = AalenJohansen.Estimate(Observations({0, 0, 0}, {1, 1, 2}), 3).Steps.Single()
        Assert.AreEqual(1.0, zeroTie.SurvivalBefore)
        Assert.AreEqual(0.0, zeroTie.SurvivalAfter)
        Assert.AreEqual(2.0 / 3, zeroTie.Causes(0).Probability, ProbabilityTolerance)
        Assert.AreEqual(1.0 / 3, zeroTie.Causes(1).Probability, ProbabilityTolerance)
        Assert.AreEqual(0.0, zeroTie.Causes(2).Probability)
        Dim times = {1.0, Math.BitIncrement(1.0), 0.0, 1.0, 2.0}
        Dim statuses = {1, 2, 2, 1, 3}
        Dim input = Observations(times, statuses).Reverse().ToArray()
        Dim result = AalenJohansen.Estimate(input, 3)
        Assert.AreEqual(4, result.Steps.Count)
        Assert.AreEqual(Math.BitIncrement(1.0), result.Steps(2).Time)
        For Each point In result.Steps
            For cause = 0 To 2
                Dim causeIndex = cause
                Dim expected = input.Where(Function(r) r.Time <= point.Time AndAlso r.CauseIndex = causeIndex).Count() / CDbl(input.Length)
                Assert.AreEqual(expected, point.Causes(cause).Probability, ProbabilityTolerance)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub CountsAndPointCurvesSurviveCausePoolingLeavingAnotherCauseIntact()
        Dim times As Double() = {0, 1, 1, 2, 3, 4, 4, 5}
        Dim original = AalenJohansen.Estimate(Observations(times, {3, 1, 2, 0, 3, 2, 1, 0}), 3)
        Dim pooled = AalenJohansen.Estimate(Observations(times, {2, 1, 1, 0, 2, 1, 1, 0}), 2)
        For i = 0 To original.Steps.Count - 1
            Dim a = original.Steps(i), b = pooled.Steps(i)
            Assert.AreEqual(a.Events, b.Events)
            Assert.AreEqual(a.AtRisk, b.AtRisk)
            Assert.AreEqual(a.SurvivalAfter, b.SurvivalAfter)
            Assert.AreEqual(a.Causes(0).Probability + a.Causes(1).Probability, b.Causes(0).Probability, ProbabilityTolerance)
            Assert.AreEqual(a.Causes(2).Probability, b.Causes(1).Probability)
        Next
    End Sub

    <TestMethod>
    Public Sub AllCensoredAndOneSubjectReturnCompleteCurves()
        For Each point In AalenJohansen.Estimate(Observations({0, 3}, {0, 0}), 2).Steps
            Assert.AreEqual(1.0, point.SurvivalAfter)
            Assert.AreEqual(0.0, point.Causes.Sum(Function(c) c.Probability))
        Next
        Dim soleEvent = AalenJohansen.Estimate(Observations({0}, {2}), 2).Steps.Single()
        Assert.AreEqual(1.0, soleEvent.Causes(1).Probability)
        Assert.AreEqual(0.0, soleEvent.SurvivalAfter)
    End Sub

    <TestMethod>
    Public Sub InvalidObservationAndWorkspaceInputsFailBeforeReturningAnEstimate()
        For Each invalid In {New CompetingRiskObservation(Double.NaN, 0, 1), New CompetingRiskObservation(Double.PositiveInfinity, 0, 1),
                             New CompetingRiskObservation(-1, 0, 1), New CompetingRiskObservation(0, -2, 1),
                             New CompetingRiskObservation(0, 1, 1), New CompetingRiskObservation(0, 0, -1)}
            Assert.ThrowsException(Of ArgumentException)(Function() AalenJohansen.Estimate({invalid}, 1))
        Next
        Dim entry As New CompetingRiskObservation(0, 0, 0)
        Assert.ThrowsException(Of ArgumentException)(Function() AalenJohansen.Estimate({entry, entry}, 1))
        Assert.ThrowsException(Of ArgumentException)(Function() AalenJohansen.Estimate(Array.Empty(Of CompetingRiskObservation)(), 1))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Function() AalenJohansen.Estimate({entry}, 0))
        Dim n = AalenJohansen.MaximumAuditValues \ 12 + 1
        Dim many = Enumerable.Range(0, n).Select(Function(i) New CompetingRiskObservation(i, 0, i)).ToArray()
        Assert.ThrowsException(Of ArgumentException)(Function() AalenJohansen.Estimate(many, 2))
    End Sub

    <TestMethod>
    Public Sub CancellationDuringObservationCaptureReturnsNoPartialCurve()
        Using cancellation As New CancellationTokenSource
            Dim rows As New CancellingRows(cancellation)
            Assert.ThrowsException(Of OperationCanceledException)(Function() AalenJohansen.Estimate(rows, 1, cancellation.Token))
            Assert.AreEqual(2001, rows.Reads)
        End Using
    End Sub

    Private NotInheritable Class CancellingRows
        Implements IReadOnlyList(Of CompetingRiskObservation)

        Private ReadOnly _cancellation As CancellationTokenSource
        Public Property Reads As Integer

        Public Sub New(cancellation As CancellationTokenSource)
            _cancellation = cancellation
        End Sub
        Public ReadOnly Property Count As Integer = 5000 Implements IReadOnlyCollection(Of CompetingRiskObservation).Count
        Default Public ReadOnly Property Item(index As Integer) As CompetingRiskObservation Implements IReadOnlyList(Of CompetingRiskObservation).Item
            Get
                Reads += 1
                If index = 2000 Then _cancellation.Cancel()
                Return New CompetingRiskObservation(index, 0, index)
            End Get
        End Property
        Public Function GetEnumerator() As IEnumerator(Of CompetingRiskObservation) Implements IEnumerable(Of CompetingRiskObservation).GetEnumerator
            Throw New NotSupportedException()
        End Function
        Private Function Enumerate() As IEnumerator Implements IEnumerable.GetEnumerator
            Return GetEnumerator()
        End Function
    End Class
End Class
