Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.survival
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FineGrayTests
    Private Shared Function Hand() As CompetingRiskObservation()
        Return {New CompetingRiskObservation(1, 1, 0), New CompetingRiskObservation(2, -1, 1),
            New CompetingRiskObservation(3, 0, 2), New CompetingRiskObservation(3, 0, 3),
            New CompetingRiskObservation(4, 0, 4), New CompetingRiskObservation(4, 0, 5)}
    End Function

    Private Shared Function Design() As Double(,)
        Return {{1.0}, {0.0}, {0.0}, {1.0}, {0.0}, {1.0}}
    End Function

    <TestMethod>
    Public Sub EstimatedCensoringVarianceMatchesHandReferenceAndTransformsUnits()
        Dim data = Hand()
        Dim fit = FineGrayModel.Fit(data, Design(), 0)
        Assert.IsTrue(fit.CoefficientInferenceAvailable, fit.CovarianceReason)
        Assert.AreEqual(0.3485352968396674, fit.CopyCoefficientCovariance()(0, 0), 1.0E-12)
        Dim scaled = FineGrayModel.Fit(data, {{17.0}, {7.0}, {7.0}, {17.0}, {7.0}, {17.0}}, 0)
        Assert.IsTrue(scaled.CoefficientInferenceAvailable, scaled.CovarianceReason)
        Assert.AreEqual(fit.CopyCoefficientCovariance()(0, 0) / 100, scaled.CopyCoefficientCovariance()(0, 0), 1.0E-14)
        Dim grouped = FineGrayModel.Fit(data, Design(), 0, {0, 0, 1, 0, 1, 0})
        Assert.AreEqual(FineGrayFitStatus.Completed, grouped.Status)
        Assert.IsFalse(grouped.CoefficientInferenceAvailable)
        StringAssert.Contains(grouped.CovarianceReason, "Grouped censoring")
        Assert.IsNull(grouped.CopyCoefficientCovariance())
        data(1) = New CompetingRiskObservation(2, 1, 1)
        Dim uncensored = FineGrayModel.Fit(data, Design(), 0, {0, 0, 1, 0, 1, 0})
        Assert.IsTrue(uncensored.CoefficientInferenceAvailable, uncensored.CovarianceReason)
    End Sub

    <TestMethod>
    Public Sub GraysTestUsesObservedGroupsAndRefusesNonestimableCases()
        Dim data = Hand(), group = {1, 0, 0, 1, 0, 1}
        Dim gray = GrayTest.Compare(data, group, 0)
        Assert.AreEqual(0.477469412115786, gray.Statistic.Value, 1.0E-12)
        Assert.AreEqual(1, gray.DegreesOfFreedom.Value)
        Assert.AreEqual(0.489570810389151, gray.PValue.Value, 1.0E-12)
        Assert.AreEqual(0.0, gray.Scores.Sum(), 1.0E-12)
        Dim matrix = gray.CopyCovariance()
        Assert.AreEqual(matrix(0, 0), -matrix(0, 1), 1.0E-12)
        Dim reversed = GrayTest.Compare(data.Reverse().ToArray(), group.Reverse().Select(Function(level) If(level = 0, 900, 2)).ToArray(), 0)
        Assert.AreEqual(gray.Statistic.Value, reversed.Statistic.Value, 1.0E-12)
        Assert.IsFalse(GrayTest.Compare(data, group, 3).PValue.HasValue)
        Assert.IsFalse(GrayTest.Compare(data, {1, 1, 1, 1, 1, 1}, 0).PValue.HasValue)
        Dim simultaneous = data.Select(Function(row) New CompetingRiskObservation(0, 0, row.SourceIndex)).ToArray()
        Assert.IsFalse(GrayTest.Compare(simultaneous, group, 0).PValue.HasValue)
    End Sub

    <TestMethod>
    Public Sub HandControlUsesThePriorCompetitorAndOneDenominatorPerTie()
        Dim data = Hand(), x = Design(), ratio = 5 / Math.Sqrt(63)
        Dim fit = FineGrayModel.Fit(data, x, 0)
        Assert.AreEqual(FineGrayFitStatus.Completed, fit.Status)
        Assert.AreEqual(ratio, fit.HazardRatios(0), 1.0E-12)
        Assert.AreEqual(Math.Log(ratio), fit.Coefficients(0), 1.0E-12)
        Assert.AreEqual(0, fit.Score(0), 1.0E-12)
        Assert.AreEqual(2 + 2.8 * ratio, fit.Baseline(0).Denominator, 1.0E-12)
        Assert.AreEqual(1 + 1.8 * ratio, fit.Baseline(1).Denominator, 1.0E-12)
        Assert.AreEqual(2, fit.Baseline(0).Events)
        Assert.AreEqual(4, fit.Baseline(0).AtRisk)
        Assert.AreEqual(0.5313730334031141, fit.Baseline(0).Jump, 1.0E-12)
        Assert.AreEqual(0.9372539331937718, fit.Baseline(1).Jump, 1.0E-12)
        Assert.AreEqual(1.468626966596886, fit.Baseline(1).CumulativeHazard, 1.0E-12)
        Assert.AreEqual(0.7697586026125159, fit.Predict({0.0}, 4).Value, 1.0E-12)
        Assert.AreEqual(0.6035272747809773, fit.Predict({1.0}, 4).Value, 1.0E-12)
        Assert.AreEqual(0.0, fit.Predict({1.0}, 2.99).Value)
        Assert.AreEqual(fit.Predict({1.0}, 3), fit.Predict({1.0}, 3.5))
        Assert.IsFalse(fit.Predict({1.0}, 5).HasValue)
        Dim weights As New List(Of Double)
        Dim equation = FineGrayModel.Evaluate(data, x, 0, {0.0}, audit:=Sub(time, members)
            weights.Add(members.Single(Function(row) row.SourceIndex = 0).Weight)
        End Sub)
        CollectionAssert.AreEqual({0.8, 0.8}, weights)
        Assert.AreEqual(-0.4523809523809524, equation.Score(0), 1.0E-12)
        Assert.AreEqual(4.8, equation.Baseline(0).Denominator, 1.0E-12)
        data(0) = New CompetingRiskObservation(1, -1, 0)
        Assert.AreEqual(0.0, FineGrayModel.Fit(data, x, 0).Coefficients(0), 1.0E-12)
    End Sub

    <TestMethod>
    Public Sub WithholdsDependentsOnInvalidRankSeparationOrIterationLimits()
        Dim data = Hand()
        Dim duplicate = Hand()
        duplicate(0) = New CompetingRiskObservation(1, 1, 1)
        Dim invalid = FineGrayModel.Fit(duplicate, Design(), 0)
        Dim noTarget = FineGrayModel.Fit(data, Design(), 2)
        Dim useConstant = FineGrayModel.Fit(data, New Double(5, 0) {}, 0)
        Dim stopped = FineGrayModel.Fit(data, Design(), 0, maximumIterations:=0)
        Dim separated = FineGrayModel.Fit(data, {{0.0}, {0.0}, {1.0}, {1.0}, {1.0}, {1.0}}, 0)
        CollectionAssert.AreEqual({FineGrayFitStatus.InvalidInput, FineGrayFitStatus.NoTargetEvents, FineGrayFitStatus.RankOrConditioning,
            FineGrayFitStatus.IterationLimit, FineGrayFitStatus.MonotoneLikelihood},
            {invalid.Status, noTarget.Status, useConstant.Status, stopped.Status, separated.Status})
        For Each result In {invalid, noTarget, useConstant, stopped, separated}
            Assert.AreEqual(0, result.Coefficients.Count)
            Assert.AreEqual(0, result.Baseline.Count)
            Assert.IsNull(result.CopyInformation())
            Assert.ThrowsException(Of InvalidOperationException)(Function() result.Predict({0.0}, 0))
        Next
    End Sub

    <TestMethod>
    Public Sub PreservesAdjacentTimesAndRefusesAnUnsupportedPositiveGroupTail()
        Dim data = Hand(), x = Design()
        data(0) = New CompetingRiskObservation(0, 1, 0)
        data(1) = New CompetingRiskObservation(1, -1, 1)
        data(2) = New CompetingRiskObservation(1, 0, 2)
        Dim later = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(1.0) + 1)
        data(3) = New CompetingRiskObservation(later, 0, 3)
        Dim all = FineGrayModel.Fit(data, x, 0)
        Assert.AreEqual(1.0, all.Baseline(0).Time)
        Assert.AreEqual(later, all.Baseline(1).Time)
        Dim zero = FineGrayModel.Fit(data, x, 0, {0, 0, 1, 1, 1, 1})
        Assert.AreEqual(FineGrayFitStatus.Completed, zero.Status)
        Dim unknown = FineGrayModel.Fit(data, x, 0, {0, 1, 1, 1, 1, 1})
        Assert.AreEqual(FineGrayFitStatus.UnsupportedCensoringSupport, unknown.Status)
    End Sub

    <TestMethod>
    Public Sub EnforcesWorkBudgetAndCooperativeOptimizationCancellation()
        Dim small = FineGrayModel.Fit(Hand(), Design(), 0)
        Assert.AreEqual(FineGrayFitStatus.Completed, small.Status)
        Dim count = FineGrayModel.MaximumSubjects + 1
        Dim large = Enumerable.Range(0, count).Select(Function(i) New CompetingRiskObservation(i, 0, i)).ToArray()
        Assert.AreEqual(FineGrayFitStatus.WorkLimit, FineGrayModel.Fit(large, New Double(count - 1, 0) {}, 0).Status)
        Using cancel As New CancellationTokenSource
            Assert.ThrowsException(Of OperationCanceledException)(Function() FineGrayModel.Fit(Hand(), Design(), 0,
                cancellation:=cancel.Token, progress:=New CancelAt(cancel, 25)))
        End Using
    End Sub

    <TestMethod>
    Public Sub TailArithmeticPreservesSmallPositivePredictionsAndFlagsUnderflow()
        Dim fit = FineGrayModel.Fit(Hand(), Design(), 0)
        Dim expected = 1.4686269665968859 * Math.Exp(50 * fit.Coefficients(0))
        Dim small = fit.Predict({50.0}, 4).Value
        Assert.IsTrue(small > 0)
        Assert.AreEqual(expected, small, 1.0E-9 * expected)
        Assert.AreEqual(1.0, fit.Predict({-2000.0}, 4).Value)
        Assert.IsFalse(fit.Predict({2000.0}, 4).HasValue)
        Assert.ThrowsException(Of ArgumentException)(Function() fit.Predict({Double.NaN}, 4))
    End Sub

    <TestMethod>
    <DataRow(0.0), DataRow(100.0), DataRow(137.0), DataRow(138.0), DataRow(140.0), DataRow(200.0), DataRow(-200.0)>
    Public Sub TranslationKeepsTheFitAndChangesTheZeroDesignBaseline(offset As Double)
        Dim data = Hand(), x = Design(), ratio = 5 / Math.Sqrt(63), beta = Math.Log(ratio)
        For i = 0 To x.GetLength(0) - 1
            x(i, 0) += offset
        Next
        Dim fit = FineGrayModel.Fit(data, x, 0)
        Assert.AreEqual(FineGrayFitStatus.Completed, fit.Status, fit.Reason)
        Assert.AreEqual(beta, fit.Coefficients(0), 1.0E-12)
        Assert.AreEqual(ratio, fit.HazardRatios(0), 1.0E-12)
        Assert.AreEqual(-5.091031663998728, fit.LogLikelihood.Value, 1.0E-12)
        Assert.AreEqual(0.0, fit.Score(0), 1.0E-12)
        Assert.AreEqual(0.9960629311003486, fit.CopyInformation()(0, 0), 1.0E-12)
        Dim baselineMultiplier = Math.Exp(-offset * beta)
        AssertRelative((2 + 2.8 * ratio) / baselineMultiplier, fit.Baseline(0).Denominator)
        AssertRelative((1 + 1.8 * ratio) / baselineMultiplier, fit.Baseline(1).Denominator)
        AssertRelative(0.5313730334031141 * baselineMultiplier, fit.Baseline(0).Jump)
        AssertRelative(0.9372539331937718 * baselineMultiplier, fit.Baseline(1).Jump)
        AssertRelative(1.4686269665968859 * baselineMultiplier, fit.Baseline(1).CumulativeHazard)
        Assert.AreEqual(0.0, fit.Predict({offset}, 2.5).Value)
        Assert.AreEqual(fit.Predict({offset}, 3), fit.Predict({offset}, 3.5))
        Assert.AreEqual(0.7697586026125159, fit.Predict({offset}, 4).Value, 1.0E-12)
        Assert.AreEqual(0.6035272747809773, fit.Predict({offset + 1}, 4).Value, 1.0E-12)
        Assert.IsFalse(fit.Predict({offset}, 5).HasValue)
    End Sub

    <TestMethod>
    <DataRow(2000.0), DataRow(-2000.0)>
    Public Sub RefusesAnUnrepresentableOriginalBaselineAfterConverging(offset As Double)
        Dim x = Design()
        For i = 0 To x.GetLength(0) - 1
            x(i, 0) += offset
        Next
        Dim fit = FineGrayModel.Fit(Hand(), x, 0)
        Assert.AreEqual(FineGrayFitStatus.NumericalFailure, fit.Status)
        StringAssert.Contains(fit.Reason, "zero-design baseline or denominator")
        Assert.IsTrue(fit.Iterations > 0)
        Assert.AreEqual(0, fit.Coefficients.Count)
        Assert.AreEqual(0, fit.Baseline.Count)
    End Sub

    <TestMethod>
    Public Sub DistinguishesRepresentableVariationFromNumericRangeLimits()
        Dim data = Hand()
        Dim wide = Design(), subnormal = Design(), adjacent = Design(), constant = Design()
        Const low As Double = 4503599627370496.0
        For i = 0 To wide.GetLength(0) - 1
            wide(i, 0) = If(wide(i, 0) = 0, -Double.MaxValue, Double.MaxValue)
            subnormal(i, 0) *= Double.Epsilon
            adjacent(i, 0) += low
            constant(i, 0) += 9007199254740992.0
        Next
        Dim extreme = FineGrayModel.Fit(data, wide, 0)
        StringAssert.Contains(extreme.Reason, "original-unit information")
        Assert.AreEqual(FineGrayFitStatus.NumericalFailure, extreme.Status)
        Assert.AreEqual(FineGrayFitStatus.NumericalFailure, FineGrayModel.Fit(data, subnormal, 0).Status)
        Assert.AreEqual(FineGrayFitStatus.RankOrConditioning, FineGrayModel.Fit(data, constant, 0).Status)
        data(0) = New CompetingRiskObservation(1, -1, 0)
        Dim fit = FineGrayModel.Fit(data, adjacent, 0)
        Assert.AreEqual(FineGrayFitStatus.Completed, fit.Status)
        Assert.AreEqual(0.0, fit.Coefficients(0))
        Assert.AreEqual(1.0, fit.Predict({Double.MinValue}, 4).Value / fit.Predict({low}, 4).Value)
    End Sub

    Private Shared Sub AssertRelative(expected As Double, actual As Double)
        Assert.IsTrue(actual > 0)
        Assert.AreEqual(1.0, actual / expected, 1.0E-9)
    End Sub

    Private NotInheritable Class CancelAt
        Implements IProgressReporter
        Private ReadOnly _source As CancellationTokenSource
        Private ReadOnly _threshold As Integer
        Friend Sub New(source As CancellationTokenSource, threshold As Integer)
            _source = source
            _threshold = threshold
        End Sub
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            If percent >= _threshold Then _source.Cancel()
        End Sub
    End Class
End Class
