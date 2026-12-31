Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.CausalInference
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PsmConstrainedOptimalCoreTests
    Private Const Caliper As Double = 0.25R

    <TestMethod>
    Public Sub OptimalAssignmentAgreesWithExhaustiveFeasiblePairEnumeration()
        Dim treated As Double()() = {
            New Double() {0.25R, 0.375R}, New Double() {0.25R, 0.375R, 0.875R}, New Double() {0.125R, 0.25R},
            New Double() {0.25R, 0.5R}, New Double() {0.25R, 0.5R, 0.75R}, New Double() {0.5625R, 0.5R}, New Double() {0.5R, 0.5R}
        }
        Dim controls As Double()() = {
            New Double() {0.375R, 0.875R}, New Double() {0.375R, 0.875R, 0.75R}, New Double() {0.75R, 0.875R, 0.9375R},
            New Double() {0.0625R, 0.75R, 0.9375R}, New Double() {0.25R, 0.625R}, New Double() {0.25R, 0.3125R, 0.9375R}, New Double() {0.25R, 0.75R}
        }
        For i As Integer = 0 To treated.Length - 1
            'Treating the enumerator's labels as restrictions includes edges that are score-equivalent but forbidden.
            Dim groupCount = If(i = 4, 2, 1)
            Dim tg = Enumerable.Range(0, treated(i).Length).Select(Function(row) ChrW(65 + row Mod groupCount).ToString()).ToArray()
            Dim cg = Enumerable.Range(0, controls(i).Length).Select(Function(row) ChrW(65 + row Mod groupCount).ToString()).ToArray()
            For Each estimand As PsmEstimand In {PsmEstimand.ATT, PsmEstimand.ATC}
                Check(treated(i), controls(i), tg, cg, estimand, i)
                Check(treated(i).Reverse().ToArray(), controls(i).Reverse().ToArray(),
                      tg.Reverse().ToArray(), cg.Reverse().ToArray(), estimand, i)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub OptimalAssignsTheUnconstrainedMinimumAndHonorsCancellation()
        Dim input = Fixture({0.5R, 0.875R}, {0.125R, 0.625R}, {"A", "A"}, {"A", "A"})
        Dim options As New PsmOptions With {.ScoreMethod = PsmScoreMethod.Supplied}
        Dim obs = Observations(input, options)
        Dim actual = PsmAdvancedMatching.MatchOptimalPairs(input, obs, options)
        Assert.AreEqual(2, actual.Count)
        Assert.AreEqual(0.625R, actual.Sum(Function(pair) pair.Distance))
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() PsmAdvancedMatching.MatchOptimalPairs(input, obs, options, New CancellationToken(True)))
    End Sub

    Private Shared Sub Check(treated As Double(), controls As Double(), treatedGroup As String(), controlGroup As String(),
                             estimand As PsmEstimand, caseNumber As Integer)
        Dim expected = Enumerate(treated, controls, treatedGroup, controlGroup, 0, 0)
        Dim input = Fixture(treated, controls, treatedGroup, controlGroup)
        Dim options As New PsmOptions With {.ScoreMethod = PsmScoreMethod.Supplied, .Estimand = estimand,
            .CaliperScale = PsmCaliperScale.RawPropensityScore, .Caliper = Caliper}
        Dim obs = Observations(input, options)
        Dim actual = PsmAdvancedMatching.MatchOptimalPairs(input, obs, options)
        Assert.AreEqual(expected.Count, actual.Count, $"Design {caseNumber}, {estimand}")
        Assert.AreEqual(expected.Cost, actual.Sum(Function(pair) pair.Distance), $"Design {caseNumber}, {estimand}")
        Assert.AreEqual(actual.Count, actual.Select(Function(pair) pair.TreatedRowIndex).Distinct().Count())
        Assert.AreEqual(actual.Count, actual.Select(Function(pair) pair.ControlRowIndex).Distinct().Count())
        For Each pair In actual
            Dim t = pair.TreatedRowIndex
            Dim c = pair.ControlRowIndex - treated.Length
            Assert.AreEqual(treatedGroup(t), controlGroup(c))
            Assert.AreEqual(Math.Abs(treated(t) - controls(c)), pair.Distance)
            Assert.IsTrue(pair.Distance <= Caliper)
            Assert.AreEqual(If(estimand = PsmEstimand.ATT, pair.TreatedRowIndex, pair.ControlRowIndex), pair.FocalRowIndex)
        Next
        Dim replay = PsmAdvancedMatching.MatchOptimalPairs(input, obs, options)
        CollectionAssert.AreEqual(actual.Select(Function(p) (p.SetId, p.TreatedRowIndex, p.ControlRowIndex)).ToArray(),
                                  replay.Select(Function(p) (p.SetId, p.TreatedRowIndex, p.ControlRowIndex)).ToArray())
    End Sub

    Private Shared Function Enumerate(treated As Double(), controls As Double(), tg As String(), cg As String(),
                                      i As Integer, used As Integer) As (Count As Integer, Cost As Double)
        If i = treated.Length Then Return (0, 0.0R)
        Dim best = Enumerate(treated, controls, tg, cg, i + 1, used)
        For j As Integer = 0 To controls.Length - 1
            Dim bit = 1 << j
            Dim distance = Math.Abs(treated(i) - controls(j))
            If (used And bit) <> 0 OrElse tg(i) <> cg(j) OrElse distance > Caliper Then Continue For
            Dim tail = Enumerate(treated, controls, tg, cg, i + 1, used Or bit)
            Dim count = tail.Count + 1
            Dim cost = tail.Cost + distance
            If count > best.Count OrElse (count = best.Count AndAlso cost < best.Cost) Then best = (count, cost)
        Next
        Return best
    End Function

    Private Shared Function Fixture(treated As Double(), controls As Double(), tg As String(), cg As String()) As PsmInputData
        Dim x(treated.Length + controls.Length - 1, 0) As Double
        For i As Integer = 0 To x.GetLength(0) - 1
            x(i, 0) = i
        Next
        Return New PsmInputData With {.Treatment = Enumerable.Repeat(1.0R, treated.Length).Concat(Enumerable.Repeat(0.0R, controls.Length)).ToArray(),
            .Covariates = x, .CovariateNames = {"X"}, .ExactGroupLabels = tg.Concat(cg).ToArray(),
            .SuppliedPropensityScores = treated.Concat(controls).ToArray()}
    End Function

    Private Shared Function Observations(input As PsmInputData, options As PsmOptions) As List(Of PsmObservation)
        Return PsmMatchingEngine.BuildObservations(input, PsmPropensityEstimator.Estimate(input, options), options)
    End Function
End Class
