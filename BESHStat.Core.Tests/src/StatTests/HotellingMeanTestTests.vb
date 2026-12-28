Option Explicit On
Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.parametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HotellingMeanTestTests
    Private Shared ReadOnly Sample As Double(,) = {{1.0R, 9.0R}, {3.0R, 8.0R}, {5.0R, 10.0R}, {7.0R, 12.0R}, {9.0R, 11.0R}}
    Private Shared ReadOnly Partner As Double(,) = {{4.0R, 8.0R}, {5.0R, 10.0R}, {4.0R, 10.0R}, {3.0R, 9.0R}, {4.0R, 13.0R}}
    Private Shared ReadOnly Other As Double(,) = {{3.0R, 9.0R}, {3.0R, 11.0R}, {5.0R, 9.0R}, {5.0R, 11.0R}}
    Private Const Tolerance As Double = 1.0E-10R

    <TestMethod>
    Public Sub OneSampleTestsNonzeroNullAndCentersBoundsOnTheMean()
        Dim result = HotellingMeanTest.Fit(Sample, hypothesis:={4.0R, 10.0R})
        VerifyPrimary(result, 25.0R / 18.0R, 25.0R / 48.0R, 3, 0.639500875304872R)
        Assert.AreEqual(4, result.ResidualDf)
        VerifyCoordinate(result.Coordinates(0), 4.0R, 5.0R, -2.1375418722586943R, 12.137541872258694R)
        VerifyCoordinate(result.Coordinates(1), 10.0R, 10.0R, 6.431229063870653R, 13.568770936129347R)
        VerifyCovariance(result.SampleCovariance, 10.0R, 4.0R, 2.5R)
        VerifyCovariance(result.EstimateCovariance, 2.0R, 0.8R, 0.5R)
        Assert.AreEqual(0.7071067811865475R, result.Coordinates(0).MarginalT.Value, Tolerance)
        Assert.AreEqual(0.5185185185185185R, result.Coordinates(0).MarginalProbability.Value, Tolerance)
        Dim detached = result.EstimateCovariance
        detached(0, 0) = 999.0R
        Assert.AreEqual(2.0R, result.EstimateCovariance(0, 0), Tolerance)
    End Sub

    <TestMethod>
    Public Sub PairedFitsIndividualDifferencesAndReversesTheirBounds()
        Dim fit = HotellingMeanTest.Fit(Sample, HotellingMeanTestMode.Paired, Partner)
        VerifyPrimary(fit, 40.0R / 99.0R, 5.0R / 33.0R, 3, 0.865591623411277R)
        VerifyCoordinate(fit.Coordinates(0), 0.0R, 1.0R, -6.9800144093107805R, 8.98001440931078R)
        VerifyCoordinate(fit.Coordinates(1), 0.0R, 0.0R, -4.788008645586467R, 4.788008645586467R)
        VerifyCovariance(fit.SampleCovariance, 12.5R, 0.75R, 4.5R)
        VerifyCovariance(fit.EstimateCovariance, 2.5R, 0.15R, 0.9R)
        VerifyReverse(fit, HotellingMeanTest.Fit(Partner, HotellingMeanTestMode.Paired, Sample))
    End Sub

    <TestMethod>
    Public Sub IndependentPoolsUnequalSampleSizesAndQualifiesAncillaryTests()
        Dim fit = HotellingMeanTest.Fit(Sample, HotellingMeanTestMode.Independent, Other)
        VerifyPrimary(fit, 49.0R / 81.0R, 7.0R / 27.0R, 6, 0.779842752160030R)
        Assert.AreEqual(5, fit.FirstCount)
        Assert.AreEqual(4, fit.SecondCount)
        Assert.AreEqual(7, fit.ResidualDf)
        VerifyCoordinate(fit.Coordinates(0), 0.0R, 1.0R, -4.826274007337721R, 6.826274007337721R)
        VerifyCoordinate(fit.Coordinates(1), 0.0R, 0.0R, -3.2864617728718386R, 3.2864617728718386R)
        VerifyCovariance(fit.SampleCovariance, 44.0R / 7.0R, 16.0R / 7.0R, 2.0R)
        VerifyCovariance(fit.EstimateCovariance, 99.0R / 35.0R, 36.0R / 35.0R, 0.9R)
        Assert.IsFalse(fit.Coordinates(0).MarginalT.HasValue)
        Assert.AreEqual(0.6388415672913116R, fit.Unequal.TSquared, Tolerance)
        Assert.AreEqual(6.989289697706647R, fit.Unequal.DenominatorDf, Tolerance)
        Assert.AreEqual(0.7682858784966891R, fit.Unequal.UpperTailProbability, Tolerance)
        Assert.AreEqual(3.4449953893211394R, fit.BoxMStatistic.Value, Tolerance)
        Assert.AreEqual(0.5036066491092457R, fit.BoxMProbability.Value, Tolerance)
        VerifyReverse(fit, HotellingMeanTest.Fit(Other, HotellingMeanTestMode.Independent, Sample))
    End Sub

    <TestMethod>
    Public Sub AlignedTranslationPermutationAndSevereRescalingPreserveTheTest()
        Dim baseline = HotellingMeanTest.Fit(Sample, hypothesis:={4.0R, 10.0R})
        Dim translated(4, 1) As Double, rescaled(4, 1) As Double
        For row = 0 To 4
            translated(row, 0) = 1.0E12R + Sample(row, 0)
            translated(row, 1) = -2.0E12R + Sample(row, 1)
            rescaled(row, 0) = Sample(row, 1) * -1.0E-120R
            rescaled(row, 1) = Sample(row, 0) * 1.0E120R
        Next
        Dim shiftedFit = HotellingMeanTest.Fit(translated, hypothesis:={1.0E12R + 4.0R, -2.0E12R + 10.0R})
        Dim rescaledFit = HotellingMeanTest.Fit(rescaled, hypothesis:={-1.0E-119R, 4.0E120R})
        For Each fit In {shiftedFit, rescaledFit}
            VerifyPrimary(fit, baseline.Primary.TSquared, baseline.Primary.FStatistic, 3, baseline.Primary.UpperTailProbability)
        Next
        Assert.AreEqual(baseline.Coordinates(1).Upper, rescaledFit.Coordinates(0).Lower / -1.0E-120R, Tolerance)
        Assert.AreEqual(baseline.Coordinates(0).Lower, rescaledFit.Coordinates(1).Lower / 1.0E120R, Tolerance)
    End Sub

    <TestMethod>
    Public Sub UnivariateReducesToSquaredTAndTinyUpperTailRemainsPositive()
        Dim fit = HotellingMeanTest.Fit(New Double(,) {{1.0R}, {3.0R}, {5.0R}, {7.0R}, {9.0R}}, hypothesis:={4.0R})
        Assert.AreEqual(1, fit.Primary.NumeratorDf)
        Assert.AreEqual(4.0R, fit.Primary.DenominatorDf)
        Assert.AreEqual(fit.Coordinates(0).MarginalT.Value ^ 2, fit.Primary.TSquared, Tolerance)
        Assert.AreEqual(fit.Coordinates(0).MarginalProbability.Value, fit.Primary.UpperTailProbability, Tolerance)
        VerifyCoordinate(fit.Coordinates(0), 4.0R, 5.0R, 1.0735136770448857R, 8.926486322955114R)
        Dim tail = HotellingMeanTest.Fit(Sample, hypothesis:={1.0E60R, 10.0R}).Primary.UpperTailProbability
        Assert.IsTrue(tail > 0.0R)
        Assert.AreEqual(1.0R, tail / 4.8875220715614245E-180R, Tolerance)
    End Sub

    <TestMethod>
    Public Sub EqualGroupMeansKeepValidPooledInferenceAndOmitUndefinedApproximation()
        Dim first As Double(,) = {{-2.0R, 0.0R}, {0.0R, -2.0R}, {2.0R, 0.0R}, {0.0R, 2.0R}}
        Dim second As Double(,) = {{-1.0R, -1.0R}, {-1.0R, 1.0R}, {1.0R, -1.0R}, {1.0R, 1.0R}}
        Dim fit = HotellingMeanTest.Fit(first, HotellingMeanTestMode.Independent, second)
        VerifyPrimary(fit, 0.0R, 0.0R, 5, 1.0R)
        Assert.IsNull(fit.Unequal)
        Assert.IsTrue(fit.BoxMProbability.HasValue)
    End Sub

    <TestMethod>
    Public Sub RejectsSingularCovarianceWithNoStatisticalSubstitution()
        Dim singular As Double(,) = {{1.0R, 1.0R}, {3.0R, 3.0R}, {5.0R, 5.0R}, {7.0R, 7.0R}, {9.0R, 9.0R}}
        Assert.ThrowsException(Of ArgumentException)(Sub() HotellingMeanTest.Fit(singular))
        Dim nearly As Double(,) = {{1.0R, 1.00009R}, {3.0R, 3.00008R}, {5.0R, 5.0001R}, {7.0R, 7.00012R}, {9.0R, 9.00011R}}
        Dim fit = HotellingMeanTest.Fit(nearly, hypothesis:={4.0R, 4.000095R})
        ' The condition number is approximately 4.4e11. Covariance rounding
        ' amplifies residual errors in the directional solve.
        Assert.AreEqual(0.5555577108389116R, fit.Primary.TSquared, 2.0E-4R)
    End Sub

    <TestMethod>
    Public Sub RejectsInvalidDimensionsAlphaAndNonfiniteCellsAndHonorsCancellation()
        Assert.ThrowsException(Of ArgumentException)(Sub() HotellingMeanTest.Fit(Sample, hypothesis:={1.0R}))
        Assert.ThrowsException(Of ArgumentException)(Sub() HotellingMeanTest.Fit(Sample, HotellingMeanTestMode.Paired, Other))
        Assert.ThrowsException(Of ArgumentException)(Sub() HotellingMeanTest.Fit(New Double(,) {{1.0R, 2.0R}, {3.0R, 4.0R}}))
        For Each alpha In {0.0R, 1.0R, Double.NaN}
            Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() HotellingMeanTest.Fit(Sample, alpha:=alpha))
        Next
        Dim invalid = DirectCast(Sample.Clone(), Double(,))
        invalid(1, 0) = Double.PositiveInfinity
        Assert.ThrowsException(Of ArgumentException)(Sub() HotellingMeanTest.Fit(invalid))
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() HotellingMeanTest.Fit(Sample, cancellation:=New CancellationToken(True)))
    End Sub

    Private Shared Sub VerifyPrimary(fit As HotellingMeanTestResult, tSquared As Double, f As Double, df As Integer, probability As Double)
        Assert.AreEqual(2, fit.Primary.NumeratorDf)
        Assert.AreEqual(CDbl(df), fit.Primary.DenominatorDf)
        Assert.AreEqual(tSquared, fit.Primary.TSquared, Tolerance)
        Assert.AreEqual(f, fit.Primary.FStatistic, Tolerance)
        Assert.AreEqual(probability, fit.Primary.UpperTailProbability, Tolerance)
    End Sub

    Private Shared Sub VerifyCoordinate(result As HotellingMeanCoordinate, hypothesis As Double, estimate As Double, lower As Double, upper As Double)
        Assert.AreEqual(hypothesis, result.Hypothesis, Tolerance)
        Assert.AreEqual(estimate, result.Estimate, Tolerance)
        Assert.AreEqual(estimate - hypothesis, result.Contrast, Tolerance)
        Assert.AreEqual(lower, result.Lower, Tolerance)
        Assert.AreEqual(upper, result.Upper, Tolerance)
    End Sub

    Private Shared Sub VerifyCovariance(matrix As Double(,), s11 As Double, s12 As Double, s22 As Double)
        Assert.AreEqual(s11, matrix(0, 0), Tolerance)
        Assert.AreEqual(s12, matrix(0, 1), Tolerance)
        Assert.AreEqual(s12, matrix(1, 0), Tolerance)
        Assert.AreEqual(s22, matrix(1, 1), Tolerance)
    End Sub

    Private Shared Sub VerifyReverse(fit As HotellingMeanTestResult, reverse As HotellingMeanTestResult)
        VerifyPrimary(reverse, fit.Primary.TSquared, fit.Primary.FStatistic, CInt(fit.Primary.DenominatorDf), fit.Primary.UpperTailProbability)
        For i = 0 To fit.Coordinates.Count - 1
            Dim coordinate = fit.Coordinates(i)
            VerifyCoordinate(reverse.Coordinates(i), 0.0R, -coordinate.Estimate, -coordinate.Upper, -coordinate.Lower)
        Next
    End Sub
End Class
