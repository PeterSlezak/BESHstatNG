Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports BESHStatNG.Core.Agreement
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class BlandAltmanCorrectionTests
    Private Shared ReadOnly Reference() As Double = {10, 20, 30, 40, 50, 60}
    Private Shared ReadOnly Measurements() As Double = {9, 21, 39, 51, 69, 81}
    Private Shared ReadOnly Balanced() As Object = {"A", "A", "B", "B", "C", "C"}

    <TestMethod>
    Public Sub RepeatedAnalyticalUsesSubjectMeanVarianceAndKeepsWithinLimitsAsEstimates()
        Dim opts = Options(Balanced, AgreementCiMethod.Analytical)
        Dim result = New BlandAltmanAgreement(Reference, Measurements, "Reference", "Test", opts).Fit()
        Assert.AreEqual(10.0, result.BiasCI.Estimate, 1.0E-12)
        Assert.AreEqual(5.773502691896258, result.BiasCI.StdErr, 1.0E-12)
        Assert.AreEqual(-14.84137711719546, result.BiasCI.LowerLimit, 4.0E-7)
        Assert.AreEqual(7.228141417748734, result.LowerLoACI.Estimate, 1.0E-12)
        Assert.AreEqual(12.771858582251266, result.UpperLoACI.Estimate, 1.0E-12)
        Assert.IsTrue(Double.IsNaN(result.LowerLoACI.LowerLimit))
        Assert.IsTrue(Double.IsNaN(result.UpperLoACI.UpperLimit))
        StringAssert.Contains(result.Notes, "2 degrees of freedom")
        StringAssert.Contains(result.Notes, "new subject")
    End Sub

    <TestMethod>
    Public Sub UnequalReplicationIncludesSingletonInPairWeightedClusterBias()
        Dim x As Double() = {10, 12, 14, 20, 18, 22, 24, 26, 28}
        Dim differences As Double() = {2, 1, 6, 4, 1, 16, 5, 8, 1}
        Dim ids As Object() = {"A", "B", "A", "C", "B", "S", "C", "A", "B"}
        Dim y = x.Select(Function(value, index) value + differences(index)).ToArray()
        Dim result = New BlandAltmanAgreement(x, y, "Reference", "Test", Options(ids, AgreementCiMethod.Analytical)).Fit()
        Assert.AreEqual(44.0 / 9.0, result.BiasCI.Estimate, 1.0E-12)
        Dim expected = Math.Sqrt(84872.0 / 19683.0)
        Assert.AreEqual(expected, result.BiasCI.StdErr, 1.0E-12)
        Assert.AreEqual(3, result.SubjectCount)
        Assert.AreEqual(1, result.ExcludedSubjectCount)
        StringAssert.Contains(result.Notes, "4 independent contributing subjects")
        StringAssert.Contains(result.Notes, "3 degrees of freedom")
    End Sub

    <DataTestMethod>
    <DataRow(AgreementCiMethod.Jackknife)>
    <DataRow(AgreementCiMethod.BootstrapBCa)>
    Public Sub PartialOmissionsPreserveCompleteBiasAndWithholdBothLimits(method As AgreementCiMethod)
        Dim opts = Options({"A", "A", "B", "B", "C", "D"}, method)
        Dim model = New BlandAltmanAgreement(Reference, Measurements, "Reference", "Test", opts)
        Dim result = model.Fit(173)
        Assert.IsFalse(Double.IsNaN(result.BiasCI.LowerLimit))
        If method = AgreementCiMethod.Jackknife Then Assert.AreEqual(4.962106407565239, result.BiasCI.StdErr, 1.0E-12)
        Assert.IsTrue(Double.IsNaN(result.LowerLoACI.LowerLimit))
        Assert.IsTrue(Double.IsNaN(result.UpperLoACI.UpperLimit))
        Assert.AreEqual((4, 2), model.FittedJackknifeCounts.Value)
        StringAssert.Contains(result.Notes, "Bias: 4 successful, 0 failed")
    End Sub

    <TestMethod>
    Public Sub ModeResolvesMissingIdsBeforeRetentionAndTrendUsesEffectiveMode()
        Dim noIds = Options(Nothing, AgreementCiMethod.Analytical)
        Dim ex = Assert.ThrowsException(Of InvalidOperationException)(
            Sub()
                Dim result = New BlandAltmanAgreement(Reference, Measurements, "Reference", "Test", noIds).Fit()
            End Sub)
        StringAssert.Contains(ex.Message, "usable subject ID range")
        noIds.Mode = RepeatedBlandAltmanMode.Auto
        noIds.CheckProportionalBias = False
        Dim ordinary = New BlandAltmanAgreement(Reference, Measurements, "Reference", "Test", noIds).Fit()
        Assert.AreEqual(6, ordinary.ObservationCount)
        Assert.IsNull(ordinary.ProportionalBias)
        StringAssert.Contains(ordinary.Notes, "no subject ID range")
        Dim descriptive = New BlandAltmanAgreement(Reference, Measurements, "Reference", "Test",
            Options(Balanced, AgreementCiMethod.Analytical)).Fit().ProportionalBias
        Assert.IsFalse(Double.IsNaN(descriptive.TestStatistics1))
        Assert.IsTrue(Double.IsNaN(descriptive.TestStatistics2))
        Assert.IsTrue(Double.IsNaN(descriptive.DF1))
        Assert.IsTrue(Double.IsNaN(descriptive.Pvalue))
    End Sub

    <TestMethod>
    Public Sub ScaleTransformsPreserveExtremeAndSubnormalRepresentableTargets()
        AssertTransform(1.0E308, 1.1E308, BlandAltmanScale.PercentOfMean, 9.523809523809524, 1.05E308, 1.0E-12)
        AssertTransform(1.0E308, 1.0E-300, BlandAltmanScale.LogRatio, -1399.97173654038, 5.0E307, 7.0E-12)
        AssertTransform(Double.Epsilon, 2.0 * Double.Epsilon, BlandAltmanScale.PercentOfMean, 200.0 / 3.0,
            2.0 * Double.Epsilon, 1.0E-13)
        AssertTransform(-1.0E308, 1.0E308, BlandAltmanScale.PercentOfReference, -200.0, 0.0, 1.0E-13)
        AssertTransform(1.0, 1.0000000000000002, BlandAltmanScale.LogRatio, 2.2204460492503128E-16, 1.0, 1.0E-30)
    End Sub

    <TestMethod>
    Public Sub FractionalExactTrendLacksInferenceWithoutSuppressingNearbyFits()
        Dim opts = Options(Nothing, AgreementCiMethod.Analytical)
        opts.Mode = RepeatedBlandAltmanMode.SimplePairs
        Dim x As Double() = {1, 3, 7, 9, 13}
        Dim y As Double() = {4, 8, 16, 20, 28}
        Dim exact = New BlandAltmanAgreement(x, y, "Reference", "Test", opts).Fit().ProportionalBias
        Assert.AreEqual(2.0 / 3.0, exact.TestStatistics1, 1.0E-15)
        Assert.IsTrue(Double.IsNaN(exact.TestStatistics2))
        Assert.IsTrue(Double.IsNaN(exact.Pvalue))
        y(2) += 1.0E-12
        Dim nearby = New BlandAltmanAgreement(x, y, "Reference", "Test", opts).Fit().ProportionalBias
        Assert.IsFalse(Double.IsNaN(nearby.TestStatistics2))
    End Sub

    <TestMethod>
    Public Sub LargeOffsetTrendPreservesSlopeAndFittedAnchorWhenTheAxisMeanRounds()
        Dim opts = Options(Nothing, AgreementCiMethod.Analytical)
        opts.Mode = RepeatedBlandAltmanMode.SimplePairs
        Dim x As Double() = {1.0E16, 1.0E16 + 4.0, 1.0E16 + 8.0, 1.0E16 + 12.0}
        Dim y As Double() = {1.0E16 + 4.0, 1.0E16 + 12.0, 1.0E16 + 20.0, 1.0E16 + 28.0}
        Dim model = New BlandAltmanAgreement(x, y, "Reference", "Test", opts)
        Dim fit = model.Fit()
        Assert.AreEqual(2.0 / 3.0, fit.ProportionalBias.TestStatistics1, 1.0E-15)
        Assert.IsTrue(Double.IsNaN(fit.ProportionalBias.Pvalue))
        Dim anchor = model.FittedTrendAnchor.Value
        Assert.AreEqual(4.0, anchor.Y, 1.0E-13)
        Assert.AreEqual(16.0, anchor.Y + fit.ProportionalBias.TestStatistics1 * (fit.PlotX.Last() - anchor.X), 1.0E-13)
    End Sub

    Private Shared Function Options(ids As Object(), method As AgreementCiMethod) As BlandAltmanOptions
        Return New BlandAltmanOptions With {.Mode = RepeatedBlandAltmanMode.RepeatedBySubject, .SubjectIds = ids,
            .CiMethod = method, .BootstrapReplicates = 200, .AllowFallbackToSimple = True}
    End Function

    Private Shared Sub AssertTransform(x As Double, y As Double, scale As BlandAltmanScale,
                                       expected As Double, expectedAxis As Double, tolerance As Double)
        Dim difference As Double, axis As Double, detail As String = Nothing
        Assert.IsTrue(BlandAltmanAgreement.TryTransformPair(x, y, New BlandAltmanOptions With {.Scale = scale},
            difference, axis, detail), detail)
        Assert.AreEqual(expected, difference, tolerance)
        Assert.AreEqual(expectedAxis, axis, Math.Abs(expectedAxis) * 2.0E-15)
    End Sub
End Class
