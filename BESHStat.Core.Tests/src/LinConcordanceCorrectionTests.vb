Option Explicit On
Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.Agreement
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class LinConcordanceCorrectionTests
    <DataTestMethod>
    <DataRow(1.0R)>
    <DataRow(-1.0R)>
    Public Sub ExactEndpointsKeepPointAndPercentileWithoutFisherInference(sign As Double)
        Dim x = {-4.0R, -1.0R, 1.0R, 4.0R}
        Dim y = x.Select(Function(value) sign * value).ToArray()
        Dim fit = New LinConcordanceCorrelation(x, y, "X", "Y").Fit()
        Assert.AreEqual(sign, fit.ConcordanceCI.Estimate)
        Assert.IsTrue(Double.IsNaN(fit.ConcordanceCI.LowerLimit))
        Assert.IsTrue(Double.IsNaN(fit.HypothesisTest.TestStatistics1))
        Assert.IsTrue(Double.IsNaN(fit.HypothesisTest.Pvalue))
        Dim opts As New LinConcordanceOptions With {.CiMethod = AgreementCiMethod.BootstrapPercentile, .BootstrapReplicates = 200}
        Dim boot = New LinConcordanceCorrelation(x, y, "X", "Y", opts).Fit(randomSeed:=173)
        Assert.AreEqual(sign, boot.ConcordanceCI.LowerLimit)
        If sign > 0.0R Then
            Assert.AreEqual(1.0R, boot.ConcordanceCI.UpperLimit)
        Else
            ' Reflected draws need equal means as well as an exact negative
            ' Pearson direction. Unbalanced draws can be interior.
            Assert.IsTrue(boot.ConcordanceCI.UpperLimit > -1.0R AndAlso boot.ConcordanceCI.UpperLimit < 0.0R)
        End If
    End Sub

    <TestMethod>
    Public Sub ExactDrawEndpointsSurviveBothQuantileMethods()
        Dim x = {1.0R, 2.0R, 3.0R, 4.0R, 5.0R, 6.0R}
        Dim y = {1.0R, 2.0R, 3.0R, 4.0R, 5.0R, 8.0R}
        Dim opts As New LinConcordanceOptions With {.CiMethod = AgreementCiMethod.BootstrapPercentile, .BootstrapReplicates = 200}
        Dim boot = LinConcordanceCorrelation.BootstrapConcordanceResamplingResult(x, y, opts, randomSeed:=173)
        Assert.AreEqual(67, boot.ResampledStatistics.Count(Function(value) value = 1.0R))
        For Each method In {AgreementCiMethod.BootstrapPercentile, AgreementCiMethod.BootstrapBCa}
            opts.CiMethod = method
            Dim fit = New LinConcordanceCorrelation(x, y, "X", "Y", opts).Fit(randomSeed:=173)
            Assert.AreEqual(81.0R / 88.0R, fit.ConcordanceCI.Estimate, 0.000000000000005R)
            Assert.AreEqual(1.0R, fit.ConcordanceCI.UpperLimit)
        Next
    End Sub

    <TestMethod>
    Public Sub IncompleteOmissionsKeepObservedFitAndBootstrapError()
        Dim opts As New LinConcordanceOptions With {.CiMethod = AgreementCiMethod.BootstrapBCa, .BootstrapReplicates = 200}
        Dim minimum As New LinConcordanceCorrelation({1.0R, 3.0R, 8.0R}, {2.0R, 7.0R, 6.0R}, "X", "Y", opts)
        Dim min = minimum.Fit(randomSeed:=173).ConcordanceCI
        Assert.AreEqual(0.523809523809524R, min.Estimate, 0.000000000000003R)
        Assert.IsTrue(min.StdErr > 0.0R AndAlso Double.IsNaN(min.LowerLimit))
        StringAssert.Contains(minimum.FittedIntervalUnavailableReason, "0 valid, 3 failed of 3 expected")

        Dim incomplete As New LinConcordanceCorrelation({0.0R, 0.0R, 0.0R, 1.0R}, {0.0R, 1.0R, 2.0R, 3.0R}, "X", "Y", opts)
        Dim partialFit = incomplete.Fit(randomSeed:=173)
        Assert.AreEqual(0.287425149700599R, partialFit.ConcordanceCI.Estimate, 0.000000000000003R)
        Assert.IsTrue(Double.IsNaN(partialFit.ConcordanceCI.UpperLimit) AndAlso partialFit.HypothesisTest.Pvalue > 0.0R)
        StringAssert.Contains(incomplete.FittedIntervalUnavailableReason, "3 valid, 1 failed of 4 expected")
    End Sub

    <DataTestMethod>
    <DataRow(1.0E154R)>
    <DataRow(1.0E-200R)>
    Public Sub SharedUnitScalingPreservesSampleMoments(scale As Double)
        Dim x = {3.0R, 5.0R, 8.0R, 9.0R, 13.0R, 16.0R}.Select(Function(value) scale * value).ToArray()
        Dim y = {4.0R, 4.0R, 9.0R, 12.0R, 10.0R, 19.0R}.Select(Function(value) scale * value).ToArray()
        Dim fit = New LinConcordanceCorrelation(x, y, "X", "Y").Fit()
        Assert.AreEqual(0.893514811849480R, fit.ConcordanceCI.Estimate, 0.000000000000004R)
        Assert.AreEqual(0.910060593807R, fit.PearsonR, 0.000000000001R)
        Assert.AreEqual(0.981819032633R, fit.BiasCorrectionFactor, 0.000000000001R)
        Assert.AreEqual(0.2981668360R, fit.ConcordanceCI.LowerLimit, 0.0000000001R)
        Assert.AreEqual(0.9883685329R, fit.ConcordanceCI.UpperLimit, 0.0000000001R)
    End Sub

    <TestMethod>
    Public Sub CommonLargeOriginPreservesTheExactMeanDifference()
        Const origin As Double = 1.0E16R
        Dim x = {origin, origin + 4.0R, origin + 8.0R, origin + 12.0R}
        Dim y = {origin + 2.0R, origin + 10.0R, origin + 14.0R, origin + 26.0R}
        Dim forward = New LinConcordanceCorrelation(x, y, "X", "Y").Fit()
        Dim reverse = New LinConcordanceCorrelation(y, x, "Y", "X").Fit()
        Assert.AreEqual(0.576850094876660R, forward.ConcordanceCI.Estimate, 0.000000000000004R)
        Assert.AreEqual(forward.ConcordanceCI.Estimate, reverse.ConcordanceCI.Estimate, 0.000000000000004R)
        Assert.AreEqual(-forward.LocationShift, reverse.LocationShift)
        Assert.AreEqual(1.0R, forward.ScaleShift * reverse.ScaleShift, 0.000000000000004R)
        Dim small = New LinConcordanceCorrelation({1.0R, 2.0R, 3.0R}, {4.0R, 5.0R, 6.0R}, "X", "Y").Fit()
        Assert.AreEqual(2.0R / 11.0R, small.ConcordanceCI.Estimate, 0.000000000000004R)
    End Sub

    <TestMethod>
    Public Sub FisherStyleProbabilityRetainsSmallTailsAndSubnormals()
        Dim opts As New LinConcordanceOptions With {.NullConcordance = -0.99R}
        Dim x = {1.0R, 2.0R, 3.0R, 4.0R, 5.0R, 6.0R}
        Dim y = {1.0R, 2.0R, 3.0R, 4.0R, 5.0R, 7.15R}
        Dim fit = New LinConcordanceCorrelation(x, y, "X", "Y", opts).Fit()
        Assert.AreEqual(8.1910483415174884R, fit.HypothesisTest.TestStatistics1, 0.000000000001R)
        Assert.AreEqual(1.0R, fit.HypothesisTest.Pvalue / 2.5896054425518014E-16R, 0.000000000005R)
        Assert.AreEqual(Double.Epsilon, AgreementHelpers.TwoSidedNormalProbability(-38.49291800061871R))
        Assert.AreEqual(Double.Epsilon, AgreementHelpers.TwoSidedNormalProbability(38.503402647931395R))
        Assert.AreEqual(0.0R, AgreementHelpers.TwoSidedNormalProbability(38.5034026479314R))
        Assert.AreEqual(0.0R, AgreementHelpers.TwoSidedNormalProbability(38.6R))
        Assert.AreEqual(1.0R, AgreementHelpers.TwoSidedNormalProbability(0.0R))
    End Sub
End Class
