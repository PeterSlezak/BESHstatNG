Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.Agreement
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public NotInheritable Class DemingCorrectionTests
    Private Shared ReadOnly ReferenceValues As Double() = {1, 2, 4, 7, 9, 13, 16, 20}
    Private Shared ReadOnly TestValues As Double() = {5, 4, 11, 12, 18, 22, 25, 31}

    <TestMethod>
    Public Sub LeadingDirectionPreservesNegativeAssociationAcrossPointAndIntervalPaths()
        Dim model = Regression({1, 2, 3}, {5, 3, 1})
        Dim fit = model.FitPointEstimate()
        Assert.AreEqual(-2.0R, fit.Slope, 0.000000000001R)
        Assert.AreEqual(7.0R, fit.Intercept, 0.000000000001R)
        Assert.AreEqual(-2.0R, model.DemingAnalyticalCI().SlopeCI.LowerLimit, 0.000000000001R)
        Assert.AreEqual(0.0R, model.Result.ResidualSD, 0.000000000001R)
        Assert.AreEqual(-2.0R, model.DemingAnalyticalCI_MCR().SlopeCI.UpperLimit, 0.000000000001R)
        Assert.AreEqual(-2.0R, model.FitJackknifeCI().SlopeCI.Estimate, 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub NearHorizontalDirectionRetainsCovarianceAfterRationalization()
        Dim model = Regression({-3, -1, 1, 3}, {1, 2, 2, 1.00000001R}, lambda:=4.0R)
        Assert.AreEqual(1.87499998391724E-9, model.FitPointEstimate().Slope, 2.0E-16)
        Assert.AreEqual(1.87499998391724E-9, model.DemingAnalyticalCI().SlopeCI.Estimate, 2.0E-16)
    End Sub

    <TestMethod>
    Public Sub ZeroCovarianceSelectsHorizontalOnlyForDominantReferenceVariation()
        Assert.AreEqual(0.0R, Regression({-2, 0, 0, 2}, {0, 1, -1, 0}).FitPointEstimate().Slope)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() Regression({-1, 0, 0, 1}, {0, 2, -2, 0}).FitPointEstimate())
        Assert.ThrowsException(Of InvalidOperationException)(Sub() Regression({-1, 0, 0, 1}, {0, 1, -1, 0}).FitPointEstimate())
    End Sub

    <DataTestMethod>
    <DataRow(1.0R, 1.985207230845292R)>
    <DataRow(4.0R, 1.995643261013669R)>
    Public Sub ConstrainedClassicalFitUsesUncenteredErrorRatio(lambda As Double, expected As Double)
        Dim x As Double() = {1, 2, 3}, y As Double() = {3, 3, 6}
        Dim model = Regression(x, y, lambda, fitIntercept:=False)
        Dim result = model.Fit()
        Assert.AreEqual(expected, result.SlopeCI.Estimate, 0.000000000001R)
        Assert.AreEqual(0.0R, result.InterceptCI.Estimate)
        Assert.IsTrue(Double.IsNaN(result.InterceptCI.LowerLimit))
        Assert.IsTrue(Double.IsNaN(result.InterceptCI.UpperLimit))
        Assert.IsTrue(Double.IsNaN(result.InterceptCI.StdErr))
        Dim expectedResidual = Math.Sqrt(x.Select(Function(value, i) (y(i) - expected * value) ^ 2).Sum() /
            ((x.Length - 1) * (1.0R + expected * expected)))
        Assert.AreEqual(expectedResidual, result.ResidualSD, 0.000000000001R)
    End Sub

    <TestMethod>
    Public Sub WeightedOriginChecksGlobalRatherThanLocallyAttractiveMinimum()
        Dim model = Regression({4, 3, -5, -5}, {2, -3, 1, -5}, fitIntercept:=False,
            sdX:={0.5R, 0.5R, 4, 2}, sdY:={2, 0.25R, 1, 2})
        Dim result = model.FitPointEstimate()
        Assert.AreEqual(-0.859289489618R, result.Slope, 0.000000001R)
        Assert.AreEqual(0.0R, result.Intercept)
        Dim rescaled = Regression({4, 3, -5, -5}, {2, -3, 1, -5}, fitIntercept:=False,
            sdX:={50000000, 50000000, 400000000, 200000000}, sdY:={200000000, 25000000, 100000000, 200000000})
        Assert.AreEqual(result.Slope, rescaled.FitPointEstimate().Slope, 0.000000001R)
        Dim anchor = Regression(ReferenceValues, TestValues, fitIntercept:=False,
            sdX:={0.3R, 0.8R, 0.6R, 0.9R, 0.4R, 1.1R, 1.0R, 1.3R},
            sdY:={0.8R, 0.3R, 1.1R, 0.6R, 1.2R, 0.9R, 1.6R, 0.6R})
        Assert.AreEqual(1.7607497610047347R, anchor.FitPointEstimate().Slope, 0.000000001R)
    End Sub

    <TestMethod>
    Public Sub WeightedOriginRejectsVerticalAndExactlyTiedMinima()
        Dim tied = Regression({1, 1, 2, 2}, {2, -2, 1, -1}, fitIntercept:=False, sdX:={2, 2, 1, 1}, sdY:={1, 1, 2, 2})
        Assert.ThrowsException(Of InvalidOperationException)(Sub() tied.FitPointEstimate())
        Dim vertical = Regression({0, 0, 0}, {1, 2, 3}, fitIntercept:=False, sdX:={1, 1, 1}, sdY:={1, 1, 1})
        Assert.ThrowsException(Of InvalidOperationException)(Sub() vertical.FitPointEstimate())
    End Sub

    <TestMethod>
    Public Sub CenteredAnalyticalSlopeUncertaintySurvivesLargeTranslation()
        Dim original = Regression(ReferenceValues, TestValues, lambda:=4)
        Dim translated = Regression(ReferenceValues.Select(Function(value) value + 1000000000.0R).ToArray(),
            TestValues.Select(Function(value) value - 1000000000.0R).ToArray(), lambda:=4)
        Dim baseline = original.DemingAnalyticalCI()
        Dim shifted = translated.DemingAnalyticalCI()
        Assert.AreEqual(0.089737367952952R, shifted.SlopeCI.StdErr, 0.000000000003R)
        Assert.AreEqual(baseline.SlopeCI.LowerLimit, shifted.SlopeCI.LowerLimit, 0.000000000003R)
        Assert.AreEqual(baseline.SlopeCI.UpperLimit, shifted.SlopeCI.UpperLimit, 0.000000000003R)
        Dim expectedTranslatedInterceptSE = Math.Sqrt(0.9880864513962695R ^ 2 +
            (1000000000.0R ^ 2 + 2.0R * 1000000000.0R * ReferenceValues.Average()) * 0.08973736795295179R ^ 2)
        Assert.AreEqual(expectedTranslatedInterceptSE, shifted.InterceptCI.StdErr, 0.00001R)
    End Sub

    <DataTestMethod>
    <DataRow(199, 200, False)>
    <DataRow(200, 200, True)>
    <DataRow(200, 222, True)>
    <DataRow(200, 223, False)>
    <DataRow(225, 250, True)>
    <DataRow(224, 250, False)>
    Public Sub BootstrapEligibilityUsesBothExactLimits(usable As Integer, requested As Integer, available As Boolean)
        Assert.AreEqual(available, DemingResamplingDiagnostics.MeetsBootstrapThreshold(usable, requested))
    End Sub

    <TestMethod>
    Public Sub BootstrapCountsEverySeededAttemptAndKeepsPointWhenIntervalFails()
        Dim model = Regression({1, 2, 3}, {4, 7, 10}, lambda:=4, ci:=AgreementCiMethod.BootstrapPercentile, draws:=200)
        Dim result = model.Fit(randomSeed:=127)
        Dim census = model.FittedResamplingDiagnostics
        Assert.AreEqual(127, census.SeedUsed)
        Assert.AreEqual(200, census.Requested)
        Assert.AreEqual(200, census.Attempted)
        Assert.AreEqual(179, census.Usable)
        Assert.AreEqual(21, census.Rejected)
        Assert.IsFalse(census.IntervalAvailable)
        Assert.AreEqual(3.0R, result.SlopeCI.Estimate, 0.000000000001R)
        Assert.IsTrue(Double.IsNaN(result.SlopeCI.LowerLimit))
        Assert.AreEqual(model.IntervalUnavailableReason, census.Reason)
    End Sub

    <TestMethod>
    Public Sub BelowMinimumBootstrapRequestIsRejectedBeforeDrawing()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() Regression(ReferenceValues, TestValues, ci:=AgreementCiMethod.BootstrapBCa, draws:=199))
    End Sub

    <TestMethod>
    Public Sub BcaWithholdsUnidentifiedAccelerationDespiteFullBootstrapCount()
        Dim x As Double() = {1, 2, 4, 7, 9, 13, 16, 20, 23, 28, 30, 34}
        Dim y = x.Select(Function(value) 1.0R + 3.0R * value).ToArray()
        Dim model = Regression(x, y, lambda:=4, ci:=AgreementCiMethod.BootstrapBCa, draws:=200)
        Dim result = model.Fit(randomSeed:=127)
        Dim census = model.FittedResamplingDiagnostics
        Assert.AreEqual(200, census.Usable)
        Assert.AreEqual(12, census.JackknifeUsable)
        Assert.IsFalse(census.IntervalAvailable)
        Assert.AreEqual(3.0R, result.SlopeCI.Estimate, 0.000000000001R)
        Assert.IsTrue(Double.IsNaN(result.SlopeCI.LowerLimit))
        StringAssert.Contains(census.Reason, "acceleration")
    End Sub

    <TestMethod>
    Public Sub BcaStrictLessRankDoesNotCountPermutationsOfObservedPairs()
        Dim model = Regression({1, 2, 3, 4}, {4, 8, 10, 15}, lambda:=4, ci:=AgreementCiMethod.BootstrapBCa, draws:=200)
        Dim result = model.Fit(randomSeed:=16)
        Assert.AreEqual(200, model.FittedResamplingDiagnostics.Usable)
        Assert.IsTrue(model.FittedResamplingDiagnostics.IntervalAvailable)
        Assert.AreEqual(2.0R, result.SlopeCI.LowerLimit, 0.000002R)
        Assert.AreEqual(4.0R, result.SlopeCI.UpperLimit, 0.000002R)
        Assert.AreEqual(-5.0R, result.InterceptCI.LowerLimit, 0.000002R)
        Assert.AreEqual(1.1752249435372126R, result.InterceptCI.UpperLimit, 0.000002R)
    End Sub

    <DataTestMethod>
    <DataRow(0.0R)>
    <DataRow(-8.0R)>
    Public Sub BcaRankRecognizesEqualCoefficientsAcrossDifferentPairedMultisets(testTranslation As Double)
        Dim y As Double() = {4, 0, 2, -1}
        Dim model = Regression({4, 6, 8, 9}, y.Select(Function(value) value + testTranslation).ToArray(),
            ci:=AgreementCiMethod.BootstrapBCa, draws:=300)
        Dim result = model.Fit(randomSeed:=127)
        Assert.AreEqual(295, model.FittedResamplingDiagnostics.Usable)
        Assert.IsTrue(model.FittedResamplingDiagnostics.IntervalAvailable)
        Assert.AreEqual(-8.12310562561766R, result.SlopeCI.LowerLimit, 0.000002R)
        Assert.AreEqual(-1.0R / 3.0R, result.SlopeCI.UpperLimit, 0.000002R)
        Assert.AreEqual(-6.0R + testTranslation, result.InterceptCI.LowerLimit, 0.000002R)
        Assert.AreEqual(26.0R + testTranslation, result.InterceptCI.UpperLimit, 0.000002R)
    End Sub

    <TestMethod>
    Public Sub BcaInterceptRankDistinguishesCancellationFromAGenuinelyLowerValue()
        Assert.IsFalse(WeightedDemingRegression.BcaEstimateIsBelow(-1.0E-14, 0.0R, arithmeticScale:=8.0R))
        Assert.IsTrue(WeightedDemingRegression.BcaEstimateIsBelow(-1.0E-10, 0.0R, arithmeticScale:=8.0R))
    End Sub

    <DataTestMethod>
    <DataRow(1.0R)>
    <DataRow(1.0E-100)>
    <DataRow(-1.0E100)>
    Public Sub BcaKeepsGenuinelyLowerCoefficientsBeyondRelativeRoundoff(observed As Double)
        Const machineEpsilon As Double = 2.2204460492503131E-16
        Dim near = observed - 8.0R * machineEpsilon * Math.Abs(observed)
        Dim lower = observed - 32.0R * machineEpsilon * Math.Abs(observed)
        Assert.IsFalse(WeightedDemingRegression.BcaEstimateIsBelow(near, observed))
        Assert.IsTrue(WeightedDemingRegression.BcaEstimateIsBelow(lower, observed))
        Assert.IsFalse(WeightedDemingRegression.BcaEstimateIsBelow(observed, observed))
    End Sub

    <DataTestMethod>
    <DataRow(1.0R)>
    <DataRow(0.0000000001R)>
    Public Sub BcaRetainsIdentifiedMatchedDrawIntervalAtDifferentUnits(units As Double)
        Dim x As Double() = {1, 2, 4, 7, 9, 13, 16, 20, 23, 28, 30, 34}
        Dim y As Double() = {4, 5, 11, 12, 18, 22, 25, 31, 39, 43, 46, 55}
        Dim model = Regression(x, y.Select(Function(value) value * units).ToArray(),
            lambda:=4.0R / (units * units), ci:=AgreementCiMethod.BootstrapBCa, draws:=200)
        Dim result = model.Fit(randomSeed:=127)
        Assert.IsTrue(model.FittedResamplingDiagnostics.IntervalAvailable)
        Assert.AreEqual(1.4056524195821234R, result.SlopeCI.LowerLimit / units, 0.000002R)
        Assert.AreEqual(1.5687719291561284R, result.SlopeCI.UpperLimit / units, 0.000002R)
    End Sub

    Private Shared Function Regression(x As Double(), y As Double(), Optional lambda As Double = 1.0R,
                                       Optional fitIntercept As Boolean = True,
                                       Optional sdX As Double() = Nothing, Optional sdY As Double() = Nothing,
                                       Optional ci As AgreementCiMethod = AgreementCiMethod.Jackknife,
                                       Optional draws As Integer = 2000) As WeightedDemingRegression
        Dim options As New DemingOptions With {.VarianceModel = If(sdX Is Nothing, DemingVarianceModel.ConstantLambda, DemingVarianceModel.KnownPointwiseSD),
            .Lambda = lambda, .FitIntercept = fitIntercept, .SDx = sdX, .SDy = sdY, .CiMethod = ci, .BootstrapReplicates = draws}
        Return New WeightedDemingRegression(x, y, "Reference", "Test", options)
    End Function
End Class
