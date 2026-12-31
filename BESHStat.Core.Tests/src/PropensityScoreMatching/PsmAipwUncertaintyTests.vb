Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.CausalInference
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PsmAipwUncertaintyTests
    Private Const Tolerance As Double = 1.0E-12

    <TestMethod>
    Public Sub AttUncertaintyIsInvariantToATreatedOutcomeShift()
        Dim options As New PsmOptions With {.Estimand = PsmEstimand.ATT, .ScoreMethod = PsmScoreMethod.Supplied,
            .LogisticRidgePenalty = 0.0R}
        Dim input = BalancedInput()
        Dim baseline = PsmDoublyRobustEstimator.EstimateAipw(input, input.SuppliedPropensityScores, options).Effect
        input.Outcome = {7.0R, 9.0R, 9.0R, 7.0R, 4.0R, 6.0R, 4.0R, 6.0R}
        Dim shifted = PsmDoublyRobustEstimator.EstimateAipw(input, input.SuppliedPropensityScores, options).Effect
        Console.WriteLine($"ATT estimate/SE: {baseline.Estimate:R}/{baseline.StandardError:R} to {shifted.Estimate:R}/{shifted.StandardError:R}")
        Assert.AreEqual(0.0R, baseline.Estimate, Tolerance)
        Assert.AreEqual(3.0R, shifted.Estimate, Tolerance)
        Assert.AreEqual(Math.Sqrt(4.0R / 7.0R), baseline.StandardError, Tolerance)
        Assert.AreEqual(Math.Sqrt(4.0R / 7.0R), shifted.StandardError, Tolerance)
        Assert.AreEqual(baseline.LowerConfidenceLimit + 3.0R, shifted.LowerConfidenceLimit, Tolerance)
        Assert.AreEqual(baseline.UpperConfidenceLimit + 3.0R, shifted.UpperConfidenceLimit, Tolerance)
    End Sub

    <TestMethod>
    Public Sub AtcAndUnequalArmReversalUseTheirOwnArmDenominators()
        Dim balanced = BalancedInput()
        Dim baseline = Effect(balanced, PsmEstimand.ATC)
        balanced.Outcome = {4.0R, 6.0R, 6.0R, 4.0R, 1.0R, 3.0R, 1.0R, 3.0R}
        Dim shifted = Effect(balanced, PsmEstimand.ATC)
        Assert.AreEqual(0.0R, baseline.Estimate, Tolerance)
        Assert.AreEqual(3.0R, shifted.Estimate, Tolerance)
        Assert.AreEqual(Math.Sqrt(4.0R / 7.0R), shifted.StandardError, Tolerance)
        Assert.AreEqual(baseline.LowerConfidenceLimit + 3.0R, shifted.LowerConfidenceLimit, Tolerance)
        Assert.AreEqual(baseline.UpperConfidenceLimit + 3.0R, shifted.UpperConfidenceLimit, Tolerance)

        ' Four treated rows and six controls. All scores are 1/3 and both outcome slopes are zero.
        ' The residuals on four treated and four control rows have absolute value 1.
        ' ATT denominator mean is 4/10. The control residual multiplier is 1/2.
        Dim input As New PsmInputData With {
            .Treatment = {1, 1, 1, 1, 0, 0, 0, 0, 0, 0},
            .Covariates = New Double(,) {{-1}, {-1}, {1}, {1}, {-1}, {-1}, {1}, {1}, {-1}, {1}},
            .Outcome = {7, 9, 9, 7, 4, 6, 4, 6, 5, 5},
            .SuppliedPropensityScores = Enumerable.Repeat(1.0R / 3.0R, 10).ToArray()}
        Dim att = Effect(input, PsmEstimand.ATT)
        Assert.AreEqual(3.0R, att.Estimate, Tolerance)
        Assert.AreEqual(Math.Sqrt(25.0R / 72.0R), att.StandardError, Tolerance)
        input.Treatment = input.Treatment.Select(Function(t) 1.0R - t).ToArray()
        input.SuppliedPropensityScores = input.SuppliedPropensityScores.Select(Function(e) 1.0R - e).ToArray()
        Dim reversed = Effect(input, PsmEstimand.ATC)
        Assert.AreEqual(-3.0R, reversed.Estimate, Tolerance)
        Assert.AreEqual(att.StandardError, reversed.StandardError, Tolerance)
        Assert.AreEqual(-att.UpperConfidenceLimit, reversed.LowerConfidenceLimit, Tolerance)
    End Sub

    <TestMethod>
    Public Sub OverlapUsesRowMassAndAteKeepsItsUnchangedVariance()
        Dim input = BalancedInput()
        input.SuppliedPropensityScores = {0.5R, 0.25R, 0.25R, 0.5R, 0.5R, 0.25R, 0.25R, 0.5R}
        Dim baseline = Effect(input, PsmEstimand.ATO)
        input.Outcome = {7, 9, 9, 7, 4, 6, 4, 6}
        AssertOverlap(input, 23.0R / 7.0R, 14200.0R / 16807.0R)
        Dim shifted = Effect(input, PsmEstimand.ATO)
        Assert.AreEqual(2.0R / 7.0R, baseline.Estimate, Tolerance)
        Assert.AreEqual(baseline.StandardError, shifted.StandardError, Tolerance)
        Assert.AreEqual(baseline.LowerConfidenceLimit + 3.0R, shifted.LowerConfidenceLimit, Tolerance)
        Dim ate = Effect(input, PsmEstimand.ATE)
        Assert.AreEqual(3.5R, ate.Estimate, Tolerance)
        Assert.AreEqual(223.0R / 252.0R, ate.StandardError ^ 2, Tolerance)

        ' The separately pinned 25/7 control uses the opposite order for the last two control outcomes.
        input.Outcome = {7, 9, 9, 7, 4, 6, 6, 4}
        AssertOverlap(input, 25.0R / 7.0R, 13568.0R / 16807.0R)
    End Sub

    <TestMethod>
    Public Sub InvalidContributionRejectsWholeCohortAndInvalidVarianceKeepsPoint()
        Dim input = BalancedInput()
        Dim options As New PsmOptions With {.Estimand = PsmEstimand.ATT, .ScoreMethod = PsmScoreMethod.Supplied}
        input.SuppliedPropensityScores(3) = Double.NaN
        Dim invalid = PsmDoublyRobustEstimator.EstimateAipw(input, input.SuppliedPropensityScores, options)
        Assert.IsNull(invalid.Effect)
        Assert.IsNull(invalid.IndividualContributions)
        CollectionAssert.Contains(invalid.Warnings, PsmDoublyRobustEstimator.InvalidContribution)
        Assert.AreEqual("No doubly robust effect estimate available", PsmAdvancedTables.DoublyRobustEffectTable(invalid)(0, 0))

        input.SuppliedPropensityScores(3) = 0.5R
        input.Outcome = {-1.0E155, 1.0E155, 1.0E155, -1.0E155, -1.0E155, 1.0E155, -1.0E155, 1.0E155}
        Dim large = PsmDoublyRobustEstimator.EstimateAipw(input, input.SuppliedPropensityScores, options)
        Assert.AreEqual(0.0R, large.Effect.Estimate, Tolerance)
        CollectionAssert.Contains(large.Warnings, PsmDoublyRobustEstimator.InvalidUncertainty)
        Dim table = PsmAdvancedTables.DoublyRobustEffectTable(large)
        Assert.AreEqual(0.0R, table(1, 2))
        For col = 3 To 5
            Assert.IsNull(table(1, col))
        Next

        input = BalancedInput()
        Dim fit = PsmComprehensiveBackend.Fit(input, New PsmComprehensiveFitOptions With {
            .RunMethod = PsmBackendRunMethod.WeightingOnly, .StandardOptions = New PsmOptions With {.Estimand = PsmEstimand.ATT}})
        Assert.AreEqual(0.0R, fit.DoublyRobustResult.Effect.Estimate, Tolerance)
        Assert.IsTrue(Double.IsNaN(fit.DoublyRobustResult.Effect.StandardError))
        CollectionAssert.Contains(fit.Warnings, PsmDoublyRobustEstimator.FittedScoreUncertainty)
    End Sub

    Private Shared Sub AssertOverlap(input As PsmInputData, estimate As Double, variance As Double)
        Dim options As New PsmOptions With {.Estimand = PsmEstimand.ATO, .ScoreMethod = PsmScoreMethod.Supplied}
        Dim result = PsmDoublyRobustEstimator.EstimateAipw(input, input.SuppliedPropensityScores, options)
        Dim masses = input.SuppliedPropensityScores.Select(Function(e) e * (1.0R - e)).ToArray()
        Assert.AreEqual(7.0R / 4.0R, masses.Sum(), Tolerance)
        Assert.AreEqual(estimate, result.Effect.Estimate, Tolerance)
        Assert.AreEqual(variance, result.Effect.StandardError ^ 2, Tolerance)
        Assert.AreEqual(estimate, result.IndividualContributions.Average(), Tolerance)
        Dim centered = result.IndividualContributions.Select(Function(value, i) value - estimate * masses(i) * 32.0R / 7.0R)
        Assert.AreEqual(0.0R, centered.Sum(), Tolerance)
    End Sub

    Private Shared Function Effect(input As PsmInputData, target As PsmEstimand) As PsmEffectResult
        Return PsmDoublyRobustEstimator.EstimateAipw(input, input.SuppliedPropensityScores, New PsmOptions With {
            .Estimand = target, .ScoreMethod = PsmScoreMethod.Supplied}).Effect
    End Function

    Private Shared Function BalancedInput() As PsmInputData
        Return New PsmInputData With {.Treatment = {1.0R, 1.0R, 1.0R, 1.0R, 0.0R, 0.0R, 0.0R, 0.0R},
            .Outcome = {4.0R, 6.0R, 6.0R, 4.0R, 4.0R, 6.0R, 4.0R, 6.0R},
            .Covariates = New Double(,) {{-1}, {-1}, {1}, {1}, {-1}, {-1}, {1}, {1}},
            .CovariateNames = {"x"}, .SuppliedPropensityScores = {0.5R, 0.5R, 0.5R, 0.5R, 0.5R, 0.5R, 0.5R, 0.5R}}
    End Function
End Class
