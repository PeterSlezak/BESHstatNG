Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.CausalInference
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PsmBootstrapQualificationTests
    <DataTestMethod>
    <DataRow(0, 100, PsmBootstrapIntervalStatus.InsufficientSuccesses)>
    <DataRow(1, 100, PsmBootstrapIntervalStatus.InsufficientSuccesses)>
    <DataRow(99, 100, PsmBootstrapIntervalStatus.InsufficientSuccesses)>
    <DataRow(100, 100, PsmBootstrapIntervalStatus.Qualified)>
    <DataRow(101, 101, PsmBootstrapIntervalStatus.Qualified)>
    <DataRow(100, 126, PsmBootstrapIntervalStatus.LowSuccessRate)>
    <DataRow(100, 125, PsmBootstrapIntervalStatus.Qualified)>
    <DataRow(101, 125, PsmBootstrapIntervalStatus.Qualified)>
    Public Sub BootstrapQualificationHonorsBothBoundaries(successful As Integer, requested As Integer, expected As PsmBootstrapIntervalStatus)
        Dim estimates = Enumerable.Range(0, successful).Select(Function(i) CDbl(i)).ToArray()
        Assert.AreEqual(expected, PsmBootstrapRunner.QualifyInterval(estimates, requested, True))
    End Sub

    <TestMethod>
    Public Sub BootstrapLeavesOneOrZeroSuccessesDiagnosticOnly()
        Dim data = Input({0.0R, 1.0R}, {5.0R, 8.0R})
        For Each requested In {2, 4}
            Dim result = PsmBootstrapRunner.BootstrapRetainedWeighting(data, WeightOptions(), 3.0R, requested, 12345, CancellationToken.None)
            Dim successful = If(requested = 2, 0, 1)
            Assert.AreEqual(successful, result.ReplicationsUsed)
            Assert.AreEqual(requested - successful, result.FailureCounts(PsmBootstrapFailure.MissingArm))
            Assert.AreEqual(PsmBootstrapIntervalStatus.InsufficientSuccesses, result.IntervalStatus)
            Assert.IsTrue(Double.IsNaN(result.PercentileLower95) AndAlso Double.IsNaN(result.PercentileUpper95))
            Assert.IsTrue(Double.IsNaN(result.BootstrapStandardError))
            Dim table = PsmAdvancedTables.BootstrapTable(result)
            Assert.IsNull(table(1, 4))
            Assert.IsNull(table(1, 5))
        Next
        Dim equalEstimates = Enumerable.Repeat(3.0R, 100).ToArray()
        Assert.AreEqual(PsmBootstrapIntervalStatus.Degenerate, PsmBootstrapRunner.QualifyInterval(equalEstimates, 100, True))
        Assert.AreEqual(PsmBootstrapIntervalStatus.UnsupportedTarget, PsmBootstrapRunner.QualifyInterval(equalEstimates, 100, False))
    End Sub

    <TestMethod>
    Public Sub BootstrapQualifiedQuantilesMatchIndependentCaseDifferences()
        Dim y = {0.0R, 2.0R, 5.0R, 7.0R, 1.0R, 4.0R, 6.0R, 10.0R}
        Dim data = Input({0.0R, 0, 0, 0, 1, 1, 1, 1}, y)
        Dim result = PsmBootstrapRunner.BootstrapRetainedWeighting(data, WeightOptions(), 1.75R, 200, 812, CancellationToken.None)
        Dim rng As New Random(812)
        Dim derived As New List(Of Double)
        For draw As Integer = 1 To 200
            Dim control As New List(Of Double)
            Dim treated As New List(Of Double)
            For i As Integer = 1 To 8
                Dim row = rng.Next(8)
                If row < 4 Then control.Add(y(row)) Else treated.Add(y(row))
            Next
            If treated.Count > 0 AndAlso control.Count > 0 Then derived.Add(treated.Average() - control.Average())
        Next
        Assert.AreEqual(PsmBootstrapIntervalStatus.Qualified, result.IntervalStatus)
        Assert.AreEqual(derived.Count, result.ReplicationsUsed)
        For i As Integer = 0 To derived.Count - 1
            Assert.AreEqual(derived(i), result.ReplicateEstimates(i), 0.000000000001R)
        Next
        derived.Sort()
        For Each tail In {0.025R, 0.975R}
            Dim position = (derived.Count - 1) * tail
            Dim lower = CInt(Math.Floor(position))
            Dim expected = derived(lower) + (position - lower) * (derived(lower + 1) - derived(lower))
            Assert.AreEqual(expected, If(tail < 0.5R, result.PercentileLower95, result.PercentileUpper95), 0.000000000001R)
        Next
    End Sub

    Private Shared Function WeightOptions() As PsmOptions
        Return New PsmOptions With {.ScoreMethod = PsmScoreMethod.Supplied, .MatchingMethod = PsmMatchingMethod.None,
            .Estimand = PsmEstimand.ATO, .NormalizeWeightsToSampleSize = False}
    End Function

    Private Shared Function Input(treatment As Double(), outcome As Double()) As PsmInputData
        Dim x(treatment.Length - 1, 0) As Double
        For row As Integer = 0 To treatment.Length - 1
            x(row, 0) = row
        Next
        Return New PsmInputData With {.Treatment = treatment, .Outcome = outcome, .Covariates = x,
            .SuppliedPropensityScores = Enumerable.Repeat(0.5R, treatment.Length).ToArray()}
    End Function
End Class
