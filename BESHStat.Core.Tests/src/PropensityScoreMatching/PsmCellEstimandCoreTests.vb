Option Strict On

Imports System
Imports System.Linq
Imports BESHStatNG.Core.CausalInference
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PsmCellEstimandCoreTests
    Private Const Tolerance As Double = 0.000000000001R

    <TestMethod>
    Public Sub CellEstimandsShareTheDerivedTargetMassAcrossCemAndSubclassEffects()
        Dim input = StrataFixture()
        Dim scores = input.SuppliedPropensityScores
        Dim targets As PsmEstimand() = {PsmEstimand.ATT, PsmEstimand.ATC, PsmEstimand.ATE, PsmEstimand.ATO, PsmEstimand.ATM}
        'The two cells contribute their treated size, control size, half total size,
        'harmonic overlap mass T*C/(T+C), or smaller arm size, respectively.
        Dim firstMass As Double() = {4, 1, 2.5R, 0.8R, 1}
        Dim secondMass As Double() = {2, 3, 2.5R, 1.2R, 2}
        Dim effects As Double() = {14.0R / 3, 27.0R / 4, 11.0R / 2, 6.0R, 19.0R / 3}
        For i As Integer = 0 To targets.Length - 1
            Dim estimand = targets(i)
            Dim options As New PsmOptions With {.Estimand = estimand, .SubclassificationStrata = 2}
            Dim subclasses = PsmSubclassificationEngine.BuildDesignSubclasses(input, scores, options)
            Assert.AreEqual(2, subclasses.Count)
            Assert.AreEqual(0.5R, subclasses(0).UpperScore, Tolerance)
            Assert.AreEqual((4, 1), (subclasses(0).TreatedN, subclasses(0).ControlN))
            Assert.AreEqual((2, 3), (subclasses(1).TreatedN, subclasses(1).ControlN))
            Assert.AreEqual(firstMass(i) / (firstMass(i) + secondMass(i)), subclasses(0).Weight, Tolerance)
            Assert.AreEqual(effects(i), PsmSubclassificationEngine.EstimateEffect(subclasses, options).Estimate, Tolerance)

            Dim memberships As Integer() = Nothing
            Dim subclassWeights = PsmSubclassificationEngine.BuildSubclassWeights(input, scores, subclasses, estimand, memberships)
            CollectionAssert.AreEqual({1, 1, 1, 1, 1, 2, 2, 2, 2, 2}, memberships)
            Dim spec As New PsmCoarseningSpec With {.Estimand = estimand, .CutPoints = {New Double() {0.5R}, New Double() {1.0R}},
                .NormalizeWeightsToSampleSize = False}
            Dim cem = PsmAdvancedMatching.BuildCoarsenedExactWeights(input, scores, spec)
            CollectionAssert.AreEqual(memberships, cem.RowStratumIds)
            Assert.AreEqual((4, 1), (cem.Strata(0).TreatedN, cem.Strata(0).ControlN))
            Assert.AreEqual((2, 3), (cem.Strata(1).TreatedN, cem.Strata(1).ControlN))
            Assert.AreEqual(effects(i), PsmAdvancedMatching.EstimateCoarsenedExactEffect(input, cem, estimand).Estimate, Tolerance)
            Dim expected As Double() = {firstMass(i) / 4, firstMass(i) / 4, firstMass(i) / 4, firstMass(i) / 4, firstMass(i),
                secondMass(i) / 2, secondMass(i) / 2, secondMass(i) / 3, secondMass(i) / 3, secondMass(i) / 3}
            CheckWeights(expected, subclassWeights)
            CheckWeights(expected, cem.Weights)
        Next
    End Sub

    <TestMethod>
    Public Sub CellNormalizationPreservesBalanceSharesAndReportsEffectiveWeights()
        Dim input = StrataFixture()
        Dim scores = input.SuppliedPropensityScores
        Dim options As New PsmOptions With {.Estimand = PsmEstimand.ATO, .SubclassificationStrata = 2}
        Dim subclasses = PsmSubclassificationEngine.BuildDesignSubclasses(input, scores, options)
        Dim memberships As Integer() = Nothing
        Dim weights = PsmSubclassificationEngine.BuildSubclassWeights(input, scores, subclasses, options.Estimand, memberships, normalize:=True)
        Dim spec As New PsmCoarseningSpec With {.Estimand = PsmEstimand.ATO, .CutPoints = {New Double() {0.5R}, New Double() {1.0R}}}
        Dim cem = PsmAdvancedMatching.BuildCoarsenedExactWeights(input, scores, spec)
        Dim expected As Double() = {0.6R, 0.6R, 0.6R, 0.6R, 1.6R, 1.8R, 1.8R, 0.8R, 0.8R, 0.8R}
        CheckWeights(expected, weights)
        CheckWeights(expected, cem.Weights)
        Assert.AreEqual(expected(0), cem.Strata(0).WeightTreated, Tolerance)
        Assert.AreEqual(expected(4), cem.Strata(0).WeightControl, Tolerance)
        Assert.AreEqual(expected(5), cem.Strata(1).WeightTreated, Tolerance)
        Assert.AreEqual(expected(7), cem.Strata(1).WeightControl, Tolerance)
        Dim diagnostic = PsmAdvancedDiagnostics.ComputeWeightDiagnostics(input, weights)
        Dim t = diagnostic.Single(Function(row) row.GroupName = "Treated")
        Dim c = diagnostic.Single(Function(row) row.GroupName = "Control")
        Assert.AreEqual(6.0R, t.SumWeights, Tolerance)
        Assert.AreEqual(4.0R, c.SumWeights, Tolerance)
        Assert.AreEqual(50.0R / 11, t.EffectiveSampleSize, Tolerance)
        Assert.AreEqual(25.0R / 7, c.EffectiveSampleSize, Tolerance)
        Dim balance = PsmBalanceDiagnostics.ComputeBalance(input, weights, PsmBalanceSample.AfterWeighting, options)
        Dim rowBalance = balance.Single(Function(row) row.VariableName = "Cell")
        Assert.AreEqual(0.6R, rowBalance.TreatedMean, Tolerance)
        Assert.AreEqual(0.6R, rowBalance.ControlMean, Tolerance)
        Assert.AreEqual(0.0R, rowBalance.StandardizedMeanDifference, Tolerance)
        Dim love = PsmAdvancedDiagnostics.BuildLovePlotRows(New PsmResult With {.Options = options, .Balance = balance})
        Assert.AreEqual(0.0R, love.Single(Function(row) row.VariableName = "Cell").SmdAfterWeighting, Tolerance)
        Assert.IsTrue(Double.IsNaN(love.Single(Function(row) row.VariableName = "Constant").SmdAfterWeighting))
    End Sub

    <TestMethod>
    Public Sub CellMassAvoidsIntegerOverflowAndOneArmCellsCarryZeroWeight()
        Dim large = PsmAdvancedMatching.ComputeCemCellWeights(Integer.MaxValue, Integer.MaxValue, PsmEstimand.ATO)
        Assert.AreEqual(0.5R, large.Item1, Tolerance)
        Assert.AreEqual(0.5R, large.Item2, Tolerance)
        Dim input As New PsmInputData With {.Treatment = {1, 0, 1}, .Covariates = {{0}, {0}, {1}},
            .SuppliedPropensityScores = {0.25R, 0.375R, 0.875R}, .Outcome = {6, 3, 100}}
        Dim spec As New PsmCoarseningSpec With {.Estimand = PsmEstimand.ATO, .CutPoints = {New Double() {0.5R}},
            .NormalizeWeightsToSampleSize = False, .DropUnmatchedStrata = False}
        Dim cem = PsmAdvancedMatching.BuildCoarsenedExactWeights(input, input.SuppliedPropensityScores, spec)
        CollectionAssert.AreEqual({1, 1, 2}, cem.RowStratumIds)
        CheckWeights({0.5R, 0.5R, 0.0R}, cem.Weights)
        Assert.IsFalse(cem.Strata(1).Retained)
        StringAssert.Contains(String.Join(" ", cem.Warnings), "assigned zero weight")
        Assert.AreEqual(3.0R, PsmAdvancedMatching.EstimateCoarsenedExactEffect(input, cem, PsmEstimand.ATO).Estimate, Tolerance)
    End Sub

    <TestMethod>
    Public Sub ContinuousScoreOverlapWeightsKeepTheOriginalBinaryAtoEstimand()
        Dim input As New PsmInputData With {.Treatment = {1, 0, 1, 0}, .Outcome = {8, 5, 13, 9},
            .Covariates = {{1}, {2}, {3}, {4}}, .SuppliedPropensityScores = {0.2R, 0.3R, 0.7R, 0.8R}}
        Dim options As New PsmOptions With {.Estimand = PsmEstimand.ATO, .NormalizeWeightsToSampleSize = False}
        Dim weights = PsmWeightEngine.ComputeBalancingWeights(input, input.SuppliedPropensityScores, options)
        CheckWeights({0.8R, 0.3R, 0.3R, 0.8R}, weights)
        Assert.AreEqual(16.0R / 11, PsmOutcomeAnalysis.EstimateWeightedEffect(input, weights, options).Estimate, Tolerance)
    End Sub

    Private Shared Sub CheckWeights(expected As Double(), actual As Double())
        Assert.AreEqual(expected.Length, actual.Length)
        For i As Integer = 0 To expected.Length - 1
            Assert.AreEqual(expected(i), actual(i), Tolerance, $"Row {i + 1}")
        Next
    End Sub

    Private Shared Function StrataFixture() As PsmInputData
        Return New PsmInputData With {
            .SuppliedPropensityScores = {0.1R, 0.15R, 0.2R, 0.25R, 0.3R, 0.7R, 0.75R, 0.8R, 0.85R, 0.9R},
            .Treatment = {1, 1, 1, 1, 0, 1, 1, 0, 0, 0}, .Outcome = {4, 4, 6, 6, 2, 13, 15, 5, 6, 7},
            .Covariates = {{0, 1}, {0, 1}, {0, 1}, {0, 1}, {0, 1}, {1, 1}, {1, 1}, {1, 1}, {1, 1}, {1, 1}},
            .CovariateNames = {"Cell", "Constant"}
        }
    End Function
End Class
