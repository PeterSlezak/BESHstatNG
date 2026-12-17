Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG, BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Core.Reporting
Imports BESHStatNG.Core.Multivariate
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class PublicInferencePolicyTests
    Private Shared Function InterceptFit(family As Family, values() As Double, weights() As Double) As GLM
        Dim data(values.Length - 1, 0) As Double
        For i As Integer = 0 To values.Length - 1 : data(i, 0) = values(i) : Next
        Dim link As Link = If(TypeOf family Is Gaussian, DirectCast(New Identity(), Link), DirectCast(New Log(), Link))
        If TypeOf family Is Binomial Then link = New Logit()
        Dim model As New GLM(family, link) With {.bHosmerLemeshow = False, .bReturnCov = True}
        model.data(data, Weights:=weights)
        model.settingInputs(0.05, 1000, 0.000000000001)
        model.Fit(1)
        Assert.IsTrue(model.Converged)
        Return model
    End Function

    <TestMethod>
    Public Sub GaussianPrecisionHasIndependentNormalizationAndSeparateMLDispersion()
        Dim y() As Double = {1, 2, 5, 999}, w() As Double = {1, 2, 4, 0}
        Dim model = InterceptFit(New Gaussian(), y, w)
        Dim legacy As Long = BitConverter.DoubleToInt64Bits(model.AIC)
        Dim r = model.GetPriorWeightReportV1(WeightMeaningV1.Precision)
        Dim mean As Double = 25.0 / 7.0, rss As Double = (1 - mean) ^ 2 + 2 * (2 - mean) ^ 2 + 4 * (5 - mean) ^ 2
        Dim phi As Double = rss / 3, expected As Double = 0
        For i As Integer = 0 To 2
            expected -= (Math.Log(2 * Math.PI * phi / w(i)) + w(i) * (y(i) - mean) ^ 2 / phi) / 2
        Next
        Assert.AreEqual(phi, r.MLDispersion, 0.0000000001)
        Assert.AreEqual(expected, r.LogLikelihood, 0.0000000001)
        Assert.AreEqual(3, r.PositiveObservations)
        Assert.AreEqual(2.0, r.ResidualDf)
        Assert.AreEqual(3, r.LegacyResidualDf)
        Assert.AreEqual(-2 * expected + 4, r.AIC, 0.0000000001)
        Assert.AreEqual(legacy, BitConverter.DoubleToInt64Bits(model.AIC), "Opt-in report must not replace legacy AIC.")
    End Sub

    <DataTestMethod>
    <DataRow("Poisson")>
    <DataRow("Binomial")>
    <DataRow("NegativeBinomial")>
    <DataRow("Gaussian")>
    <DataRow("Gamma")>
    Public Sub IntegerFrequencyIsLiteralIndependentReplication(familyName As String)
        Dim y() As Double = If(familyName = "Binomial", New Double() {0, 1, 0, 1}, New Double() {1, 2, 5, 3})
        Dim w() As Double = {1, 2, 4, 3}
        Dim expanded = y.SelectMany(Function(value, index) Enumerable.Repeat(value, CInt(w(index)))).ToArray()
        Dim weighted = InterceptFit(FamilyUtils.createFamily(familyName, 0.7), y, w)
        Dim replicated = InterceptFit(FamilyUtils.createFamily(familyName, 0.7), expanded, Enumerable.Repeat(1.0, expanded.Length).ToArray())
        Dim a = weighted.GetPriorWeightReportV1(WeightMeaningV1.Frequency)
        Dim b = replicated.GetPriorWeightReportV1(WeightMeaningV1.Frequency)
        If familyName = "Poisson" Then
            Assert.AreEqual("NONUNIT_PRIOR_DESCRIPTIVE_ONLY", a.Status)
            Assert.IsTrue(Double.IsNaN(a.LogLikelihood))
            Assert.IsTrue(Double.IsNaN(a.AIC))
            Assert.AreEqual(4.0, a.EffectiveObservations)
            Assert.AreEqual(3.0, a.ResidualDf)
            Assert.AreEqual(replicated.PredictedResponses(0), weighted.PredictedResponses(0), 0.0000001)
            Return
        End If
        Assert.AreEqual(b.LogLikelihood, a.LogLikelihood, 0.0000001)
        Assert.AreEqual(b.MLDispersion, a.MLDispersion, 0.0000001)
        Assert.AreEqual(b.AIC, a.AIC, 0.000001)
        Assert.AreEqual(10.0, a.EffectiveObservations)
        Assert.AreEqual(b.EstimatedParameters, a.EstimatedParameters)
    End Sub

    <DataTestMethod>
    <DataRow("Poisson")>
    <DataRow("Binomial")>
    <DataRow("NegativeBinomial")>
    Public Sub FractionalPriorPowerCannotClaimOrdinaryAICOrLR(familyName As String)
        Dim y() As Double = If(familyName = "Binomial", New Double() {0, 1, 0, 1}, New Double() {1, 2, 5, 3})
        Dim model = InterceptFit(FamilyUtils.createFamily(familyName, 0.7), y, New Double() {0.5, 1.5, 2.25, 0})
        Dim r = model.GetPriorWeightReportV1(WeightMeaningV1.PriorPower)
        If familyName = "Poisson" Then
            Assert.AreEqual("UNAVAILABLE_NONUNIT_PRIOR_WEIGHTS", r.LikelihoodKind)
            Assert.IsTrue(Double.IsNaN(r.LogLikelihood))
        Else
            Assert.AreEqual("POWER_LIKELIHOOD", r.LikelihoodKind)
        End If
        Assert.IsTrue(Double.IsNaN(r.AIC))
        StringAssert.Contains(r.AICStatus, "UNSUPPORTED")
        StringAssert.Contains(r.LRStatus, "UNAVAILABLE")
        Assert.AreEqual("UNSUPPORTED_NONINTEGER_FREQUENCY", model.GetPriorWeightReportV1(WeightMeaningV1.Frequency).Status)
        Assert.AreEqual("UNSUPPORTED_PRECISION_FOR_COUNT_FAMILY", model.GetPriorWeightReportV1(WeightMeaningV1.Precision).Status)
    End Sub

    <TestMethod>
    Public Sub GammaPrecisionAndFrequencyAreDifferentDefinedLikelihoods()
        Dim model = InterceptFit(New Gamma(), New Double() {1, 2, 5, 3}, New Double() {1, 2, 4, 3})
        Dim a = model.GetPriorWeightReportV1(WeightMeaningV1.Precision)
        Dim b = model.GetPriorWeightReportV1(WeightMeaningV1.Frequency)
        Assert.AreEqual("AVAILABLE_AT_ACTUAL_FIT", a.Status)
        Assert.AreEqual("AVAILABLE_AT_ACTUAL_FIT", b.Status)
        Assert.IsTrue(Math.Abs(a.LogLikelihood - b.LogLikelihood) > 0.1)
        Assert.AreEqual("UNSUPPORTED_POWER_FOR_CONTINUOUS_FAMILY", model.GetPriorWeightReportV1(WeightMeaningV1.PriorPower).Status)
    End Sub

    <TestMethod>
    Public Sub TinyPositiveStationaryNbMeanIsNotAutomaticallyAnActiveFace()
        Dim model As New GLM(New NegativeBinomial(0.3), New Identity()) With {.bHosmerLemeshow = False}
        model.data(New Double(,) {{0}, {1}}, Weights:=New Double() {1.0E+12, 1})
        model.settingInputs(0.05, 1000, 0.000000000001)
        model.Fit(1)
        Dim r = model.GetBoundaryInferenceV1()
        Assert.IsTrue(model.Converged)
        Assert.IsTrue(model.PredictedResponses(0) > 0 AndAlso model.PredictedResponses(0) < 0.000000001)
        Assert.AreEqual("INTERIOR_MEAN_INFERENCE_CONDITIONAL_ON_MODEL", r.MeanStatus)
        Assert.IsFalse(Double.IsNaN(model.results.Coeffs_SEs(0)))
    End Sub

    <DataTestMethod>
    <DataRow("SPD", False, False)><DataRow("SPD", False, True)><DataRow("SPD", True, False)><DataRow("SPD", True, True)>
    <DataRow("NEAR", False, False)><DataRow("NEAR", False, True)><DataRow("NEAR", True, False)><DataRow("NEAR", True, True)>
    <DataRow("IDENTITY", False, False)><DataRow("IDENTITY", False, True)><DataRow("IDENTITY", True, False)><DataRow("IDENTITY", True, True)>
    <DataRow("ALL_ONE", False, False)><DataRow("ALL_ONE", False, True)><DataRow("ALL_ONE", True, False)><DataRow("ALL_ONE", True, True)>
    <DataRow("DUPLICATE", False, False)><DataRow("DUPLICATE", False, True)><DataRow("DUPLICATE", True, False)><DataRow("DUPLICATE", True, True)>
    <DataRow("INDEFINITE", False, False)><DataRow("INDEFINITE", False, True)><DataRow("INDEFINITE", True, False)><DataRow("INDEFINITE", True, True)>
    Public Sub ImageDomain24WitnessesRespectScalingAndPermutation(kind As String, scaled As Boolean, permuted As Boolean)
        Dim r(3, 3) As Double
        For i As Integer = 0 To 3
            For j As Integer = 0 To 3
                r(i, j) = If(i = j, 1.0, If(kind = "NEAR", 1 - 0.000000001, If(kind = "ALL_ONE", 1.0, If(kind = "IDENTITY", 0.0, 0.5))))
            Next
        Next
        If kind = "DUPLICATE" Then r = New Double(,) {{1, 1, 0.4, 0.3}, {1, 1, 0.4, 0.3}, {0.4, 0.4, 1, 0.2}, {0.3, 0.3, 0.2, 1}}
        If kind = "INDEFINITE" Then r(0, 1) = 2 : r(1, 0) = 2
        Dim scales() As Double = If(scaled, New Double() {0.2, 2, 5, 10}, New Double() {1, 1, 1, 1})
        Dim order() As Integer = If(permuted, New Integer() {2, 0, 3, 1}, New Integer() {0, 1, 2, 3})
        Dim s(3, 3) As Double, corr(3, 3) As Double
        For i As Integer = 0 To 3
            For j As Integer = 0 To 3
                corr(i, j) = r(order(i), order(j))
                s(i, j) = corr(i, j) * scales(order(i)) * scales(order(j))
            Next
        Next
        If kind = "SPD" OrElse kind = "NEAR" Then
            Dim result = FactorAnalysisAdvancedExtraction.ExtractImageFactors(s, corr, 1, epsilon:=0.000000000001)
            Assert.IsTrue(result.Converged)
            For i As Integer = 0 To 3
                Assert.AreEqual(1.0, result.CorrelationScaleWorkingMatrix(i, i), 0)
                Assert.IsTrue(result.Communalities(i) >= 0)
                For j As Integer = 0 To 3
                    Assert.IsTrue(Math.Abs(result.CorrelationScaleWorkingMatrix(i, j)) <= 1.000000001)
                Next
            Next
        Else
            Assert.ThrowsException(Of ImageDomainExceptionV1)(Sub() FactorAnalysisAdvancedExtraction.ExtractImageFactors(s, corr, 1))
        End If
    End Sub
End Class
