Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.survival
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class CoxPhAssumptionTests
    Private Shared Function Records(time As Double(), status As Integer(), x As Double()) As List(Of SurvivalRecord)
        Return Enumerable.Range(0, time.Length).Select(Function(i) New SurvivalRecord With {
            .Index = 101 + i * 3, .Time = time(i), .Censorship = status(i), .Stratum = "0", .Covariates = {x(i)}}).ToList()
    End Function

    <TestMethod>
    Public Sub BreslowControlWithSameTimeCensorsAndCensorOnlyTime()
        Dim rows = Records({1.0R, 1, 1, 2, 3, 3, 3, 4}, {1, 1, 0, 0, 1, 1, 0, 0}, {1.0R, 1, 0, 0, 0, 0, 1, 1})
        Dim test = CoxPhAssumption.Compute(rows, {0.0R}, TieMethod.Breslow, Nothing)
        Assert.AreEqual(2.0R, test.TransformedEventTime(2, 1))
        Assert.AreEqual(6.0R, test.TransformedEventTime(2, 3))
        Assert.AreEqual(0.0R, test.TransformedEventTime(3, 1))
        Assert.AreEqual(0.25R, test.TransformedEventTime(3, 3))
        For i = 0 To 3
            Dim result = test.Test(i, {0})
            Assert.IsNull(result.Unavailable)
            Assert.AreEqual(4.0R, result.Statistic.Value, 2.0E-13R)
            Assert.AreEqual(0.0455002638963584R, result.Probability.Value, 2.0E-13R)
        Next
    End Sub

    <TestMethod>
    Public Sub AZeroFailureDisablesOnlyLogAndAZeroCensorStillEntersPooledRank()
        Dim rows = Records({0.0R, 1, 1, 2, 3, 3, 3, 4}, {0, 1, 1, 0, 1, 1, 0, 0}, {0.0R, 1, 1, 0, 0, 0, 1, 1})
        Dim test = CoxPhAssumption.Compute(rows, {0.0R}, TieMethod.Breslow, Nothing)
        Assert.AreEqual(2.5R, test.TransformedEventTime(2, 1))
        Assert.IsTrue(test.Test(1, {0}).Probability.HasValue)
        Dim zero = rows(0)
        zero.Censorship = 1
        rows(0) = zero
        test = CoxPhAssumption.Compute(rows, {0.0R}, TieMethod.Breslow, Nothing)
        StringAssert.Contains(test.Test(1, {0}).Unavailable, "strictly positive failure times")
        For Each i In {0, 2, 3}
            Assert.IsTrue(test.Test(i, {0}).Probability.HasValue)
        Next
    End Sub

    <TestMethod>
    Public Sub MultipleStrataUsePooledEventsForRankAndKm()
        Dim rows = Records({1.0R, 1, 2, 2, 3, 3, 4, 5}, {1, 1, 0, 1, 0, 1, 0, 0}, {1.0R, 0, 0, 1, 0, 0, 1, 1})
        For Each i In {1, 2, 5, 6}
            Dim row = rows(i)
            row.Stratum = "far"
            rows(i) = row
        Next
        Dim test = CoxPhAssumption.Compute(rows, {0.0R}, TieMethod.Efron, Nothing)
        Assert.AreEqual(1.5R, test.TransformedEventTime(2, 1))
        Assert.AreEqual(3.5R, test.TransformedEventTime(2, 2))
        Assert.AreEqual(0.25R, test.TransformedEventTime(3, 2))
        Assert.AreEqual(0.375R, test.TransformedEventTime(3, 3))
        rows.Reverse()
        Dim permuted = CoxPhAssumption.Compute(rows, {0.0R}, TieMethod.Efron, Nothing)
        For i = 0 To 3
            Assert.AreEqual(test.Test(i, {0}).Statistic.Value, permuted.Test(i, {0}).Statistic.Value, 2.0E-13R)
        Next
    End Sub

    <TestMethod>
    Public Sub ZeroStatisticAndTinySurvivalProbabilityAreNumeric()
        Dim balanced = Records({1.0R, 1, 2, 2, 3, 3}, {1, 1, 1, 1, 0, 0}, {0.0R, 1, 0, 1, 0, 1})
        Dim zero = CoxPhAssumption.Compute(balanced, {0.0R}, TieMethod.Breslow, Nothing).Test(2, {0})
        Assert.AreEqual(0.0R, zero.Statistic.Value)
        Assert.AreEqual(1.0R, zero.Probability.Value)
        For Each repeats In {50, 400}
            Dim rows As New List(Of SurvivalRecord)
            For j = 0 To repeats - 1
                rows.AddRange(Records({1.0R, 1, 1, 2, 3, 3, 3, 4}, {1, 1, 0, 0, 1, 1, 0, 0}, {1.0R, 1, 0, 0, 0, 0, 1, 1}))
            Next
            Dim result = CoxPhAssumption.Compute(rows, {0.0R}, TieMethod.Breslow, Nothing).Test(2, {0})
            Assert.AreEqual(4.0R * repeats, result.Statistic.Value, 2.0E-10R)
            If repeats = 50 Then
                ' R pchisq(200, 1, lower.tail=FALSE, log.p=TRUE)
                Assert.AreEqual(-102.87988902484489R, Math.Log(result.Probability.Value), 2.0E-10R)
            Else
                Assert.IsFalse(result.Probability.HasValue)
                StringAssert.Contains(result.Unavailable, "representable range")
            End If
        Next
    End Sub

    <TestMethod>
    Public Sub AnUnestimableTimeEffectRetainsIndependentTests()
        Dim time = {1.0R, 1, 2, 2, 3, 3, 4, 4}
        Dim status = {1, 0, 0, 0, 1, 1, 0, 0}
        Dim rows As New List(Of SurvivalRecord)
        For i = 0 To time.Length - 1
            rows.Add(New SurvivalRecord With {.Index = i, .Time = time(i), .Censorship = status(i),
                .Stratum = If(i < 2, "one", "two"),
                .Covariates = {If(i = 0, 1.0R, 0.0R), If(i >= 2, CDbl(i Mod 2), 0.0R)}})
        Next
        ' A failure in the second stratum at time 2 makes only its second effect testable.
        Dim row = rows(2)
        row.Censorship = 1
        rows(2) = row
        Dim diagnostic = CoxPhAssumption.Compute(rows, {0.0R, 0}, TieMethod.Breslow, Nothing)
        Assert.IsFalse(diagnostic.Test(2, {0}).Statistic.HasValue)
        Assert.IsTrue(diagnostic.Test(2, {1}).Statistic.HasValue)
        Assert.IsFalse(diagnostic.Test(2, {0, 1}).Statistic.HasValue)
    End Sub

    <TestMethod>
    Public Sub UninformativeTimeAndSingularNuisanceReturnDiagnosticReasons()
        Dim rows = Records({1.0R, 1, 2, 3}, {1, 1, 0, 0}, {0.0R, 1, 0, 1})
        Dim result = CoxPhAssumption.Compute(rows, {0.0R}, TieMethod.Efron, Nothing).Test(2, {0})
        Assert.IsFalse(result.Statistic.HasValue)
        StringAssert.Contains(result.Unavailable, "constant")
        rows = Records({1.0R, 2, 3, 4}, {1, 1, 0, 0}, {0.0R, 1, 0, 1})
        rows = rows.Select(Function(row)
                               row.Covariates = {row.Covariates(0), row.Covariates(0)}
                               Return row
                           End Function).ToList()
        result = CoxPhAssumption.Compute(rows, {0.0R, 0}, TieMethod.Efron, Nothing).Test(2, {0})
        StringAssert.Contains(result.Unavailable, "main-effect information")
        Using source As New CancellationTokenSource()
            source.Cancel()
            Assert.ThrowsException(Of OperationCanceledException)(
                Function() CoxPhAssumption.Compute(rows, {0.0R, 0}, TieMethod.Breslow, source.Token))
        End Using
    End Sub
End Class
