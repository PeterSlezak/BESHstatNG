Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports BESHStatNG.Core.Agreement
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class KappaCorrectionTests
    <TestMethod>
    Public Sub BcaUsesStrictExactRanksAndCompleteOmissionsWithUnchangedPercentileDraws()
        Dim table As Double(,) = {{8, 1, 1}, {2, 5, 1}, {0, 3, 9}}
        Dim model = TableModel(table, KappaWeightingScheme.Quadratic, AgreementCiMethod.BootstrapBCa)
        Dim bca = model.Fit(randomSeed:=127)
        Dim percentile = TableModel(table, KappaWeightingScheme.Quadratic, AgreementCiMethod.BootstrapPercentile).Fit(randomSeed:=127)

        Assert.AreEqual(478.0 / 643.0, bca.KappaCI.Estimate, 1.0E-13)
        Assert.AreEqual(0.4466069817254214, bca.KappaCI.LowerLimit, 4.0E-8)
        Assert.AreEqual(0.8875269568382629, bca.KappaCI.UpperLimit, 4.0E-8)
        Assert.AreEqual(0.48410907094491534, percentile.KappaCI.LowerLimit, 1.0E-13)
        Assert.AreEqual(0.8937972569017061, percentile.KappaCI.UpperLimit, 1.0E-13)
        Assert.AreEqual(percentile.KappaCI.StdErr, bca.KappaCI.StdErr, 1.0E-14)
        Assert.IsNull(model.FittedIntervalUnavailableReason)
        Assert.AreEqual(127, model.FittedBootstrapSeed.Value)
        StringAssert.Contains(model.FittedNotes(), "BCa bootstrap ranks below estimate = 96; tied with estimate = 1.")
        StringAssert.Contains(model.FittedNotes(), "Jackknife omissions attempted = 30; undefined omissions = 0.")
        StringAssert.Contains(model.FittedNotes(), "Bootstrap attempts = 200; undefined draws = 0.")
    End Sub

    <TestMethod>
    Public Sub BcaCountsEqualCoefficientsAcrossDistinctTablesAndDoesNotReplaceInvalidDraws()
        Dim model = TableModel(New Double(,) {{1, 1}, {1, 1}}, KappaWeightingScheme.Unweighted, AgreementCiMethod.BootstrapBCa)
        Dim result = model.Fit(randomSeed:=127)
        Assert.AreEqual(-0.8023890557811794, result.KappaCI.LowerLimit, 4.0E-8)
        Assert.AreEqual(0.5, result.KappaCI.UpperLimit, 1.0E-13)
        StringAssert.Contains(model.FittedNotes(), "BCa bootstrap ranks below estimate = 66; tied with estimate = 53.")
        StringAssert.Contains(model.FittedNotes(), "Bootstrap attempts = 200; undefined draws = 4.")
        StringAssert.Contains(model.FittedNotes(), "Bootstrap replicates used = 196 of 200.")
    End Sub

    <TestMethod>
    Public Sub BcaDeclinesUnidentifiedBiasOrAccelerationAndKeepsBootstrapStandardError()
        Dim model = TableModel(New Double(,) {{3, 0}, {0, 3}}, KappaWeightingScheme.Unweighted, AgreementCiMethod.BootstrapBCa)
        Dim result = model.Fit(randomSeed:=127)
        Assert.AreEqual(1.0, result.KappaCI.Estimate)
        Assert.AreEqual(0.0, result.KappaCI.StdErr)
        Assert.IsTrue(Double.IsNaN(result.KappaCI.LowerLimit))
        Assert.IsTrue(Double.IsNaN(result.KappaCI.UpperLimit))
        StringAssert.Contains(model.FittedIntervalUnavailableReason, "bias correction is undefined")
    End Sub

    <TestMethod>
    Public Sub JackknifeWithAnUndefinedOmissionRetainsKappaAndCountsButNoIntervalOrStandardError()
        Dim model = TableModel(New Double(,) {{2, 0}, {0, 1}}, KappaWeightingScheme.Unweighted, AgreementCiMethod.Jackknife)
        Dim result = model.Fit()
        Assert.AreEqual(1.0, result.KappaCI.Estimate)
        Assert.AreEqual(1.0, result.ConfusionMatrix(1, 1))
        Assert.IsTrue(Double.IsNaN(result.KappaCI.StdErr))
        Assert.IsTrue(Double.IsNaN(result.KappaCI.LowerLimit))
        Assert.IsTrue(Double.IsNaN(result.KappaCI.UpperLimit))
        Assert.IsTrue(Double.IsNaN(result.HypothesisTest.Pvalue))
        StringAssert.Contains(model.FittedIntervalUnavailableReason, "required leave-one-out kappa is undefined")
        StringAssert.Contains(model.FittedNotes(), "Jackknife omissions attempted = 3; undefined omissions = 1.")
        StringAssert.Contains(model.FittedNotes(), "Jackknife replicates used = 2 of 3.")
    End Sub

    <TestMethod>
    Public Sub JackknifeSmallSampleFallbackRemainsAvailableAndFractionalCountsRemainAnalytical()
        Dim small = TableModel(New Double(,) {{1, 0}, {0, 1}}, KappaWeightingScheme.Unweighted, AgreementCiMethod.Jackknife)
        Dim smallResult = small.Fit()
        Assert.AreEqual(1.0, smallResult.KappaCI.LowerLimit)
        Assert.AreEqual(1.0, smallResult.KappaCI.UpperLimit)
        StringAssert.Contains(small.FittedNotes(), "analytical delta-method interval was used instead")
        Assert.IsNull(small.FittedIntervalUnavailableReason)

        Dim fractional As Double(,) = {{2.5, 1}, {1, 2.5}}
        Dim analytical = TableModel(fractional, KappaWeightingScheme.Unweighted).Fit()
        Assert.AreEqual(3.0 / 7.0, analytical.KappaCI.Estimate, 1.0E-13)
        Assert.IsTrue(analytical.KappaCI.StdErr > 0.0)
        Dim jackknife = TableModel(fractional, KappaWeightingScheme.Unweighted, AgreementCiMethod.Jackknife)
        Dim result = jackknife.Fit()
        Assert.AreEqual(analytical.KappaCI.Estimate, result.KappaCI.Estimate)
        Assert.AreEqual(analytical.KappaCI.StdErr, result.KappaCI.StdErr)
        Assert.AreEqual(analytical.KappaCI.LowerLimit, result.KappaCI.LowerLimit)
        Assert.AreEqual(analytical.KappaCI.UpperLimit, result.KappaCI.UpperLimit)
        Assert.AreEqual(analytical.HypothesisTest.Pvalue, result.HypothesisTest.Pvalue)
        Assert.IsNull(jackknife.FittedIntervalUnavailableReason)
        StringAssert.Contains(jackknife.FittedNotes(), "Fractional counts")
        StringAssert.Contains(jackknife.FittedNotes(), "analytical delta-method interval was used instead")
    End Sub

    <TestMethod>
    Public Sub IdenticalNonzeroOmissionChangesGiveAnExactSingletonInterval()
        Dim cycle(6, 6) As Double
        For row As Integer = 0 To 6
            cycle(row, (row + 1) Mod 7) = 1.0R
        Next
        Dim kappa = TableModel(cycle, KappaWeightingScheme.Unweighted, AgreementCiMethod.Jackknife).Fit()
        Assert.AreEqual(-1.0R / 6.0R, kappa.KappaCI.Estimate, 1.0E-15R)
        Assert.AreEqual(0.0R, kappa.KappaCI.StdErr)
        Assert.AreEqual(kappa.KappaCI.Estimate, kappa.KappaCI.LowerLimit)
        Assert.AreEqual(kappa.KappaCI.Estimate, kappa.KappaCI.UpperLimit)
        Assert.IsTrue(Double.IsNaN(kappa.HypothesisTest.TestStatistics1))
        Assert.IsTrue(Double.IsNaN(kappa.HypothesisTest.Pvalue))
    End Sub

    <TestMethod>
    Public Sub WaldTailRetainsRepresentableProbabilitiesAndUnderflowsOnlyAtTheTrueBoundary()
        Dim ordinary = TableModel(New Double(,) {{80, 20}, {20, 80}}, KappaWeightingScheme.Unweighted).Fit()
        Assert.AreEqual(10.606601717798213, ordinary.HypothesisTest.TestStatistics1, 1.0E-12)
        Assert.AreEqual(2.776649386030585E-26, ordinary.HypothesisTest.Pvalue, 1.0E-38)

        Dim subnormal = TableModel(New Double(,) {{634, 109}, {109, 634}}, KappaWeightingScheme.Unweighted).Fit()
        Assert.AreEqual(Double.Epsilon, subnormal.HypothesisTest.Pvalue)
        Assert.IsTrue(subnormal.HypothesisTest.TestStatistics1 > 38.0)
        Dim underflow = TableModel(New Double(,) {{635, 109}, {109, 635}}, KappaWeightingScheme.Unweighted).Fit()
        Assert.AreEqual(0.0, underflow.HypothesisTest.Pvalue)
        Assert.IsTrue(underflow.HypothesisTest.TestStatistics1 > subnormal.HypothesisTest.TestStatistics1)
    End Sub

    <TestMethod>
    Public Sub CustomAnalyticalBoundsAreOrderedOutsideTheStandardWeightDomain()
        Dim negative = TableModel(New Double(,) {{0, 20, 0}, {0, 0, 0}, {0, 0, 80}}, KappaWeightingScheme.Custom,
            weights:=New Double(,) {{1, 0, 1}, {0, 1, 1}, {1, 1, 1}}).Fit()
        Assert.AreEqual(-4.0, negative.KappaCI.Estimate, 1.0E-13)
        Assert.AreEqual(1.0, negative.KappaCI.StdErr, 1.0E-13)
        Assert.AreEqual(-5.959963984540054, negative.KappaCI.LowerLimit, 1.0E-7)
        Assert.AreEqual(-2.040036015459946, negative.KappaCI.UpperLimit, 1.0E-7)

        Dim positive = TableModel(New Double(,) {{40, 10}, {10, 40}}, KappaWeightingScheme.Custom,
            weights:=New Double(,) {{1.5, 0}, {0, 1.5}}).Fit()
        Assert.AreEqual(1.8, positive.KappaCI.Estimate, 1.0E-13)
        Assert.AreEqual(0.24, positive.KappaCI.StdErr, 1.0E-13)
        Assert.IsTrue(positive.KappaCI.LowerLimit > 1.0)
        Assert.IsTrue(positive.KappaCI.UpperLimit > positive.KappaCI.LowerLimit)
    End Sub

    <TestMethod>
    Public Sub CustomNearUnitExpectedAgreementKeepsPositiveAnalyticalInfluence()
        Dim gap = Math.Pow(2.0, -30.0)
        Dim result = TableModel(New Double(,) {{25, 7}, {7, 25}}, KappaWeightingScheme.Custom,
            weights:=New Double(,) {{1, 1 - gap}, {1 - gap, 1}}).Fit()
        Assert.AreEqual(0.5625, result.KappaCI.Estimate, 1.0E-13)
        Assert.AreEqual(0.10334966058846057, result.KappaCI.StdErr, 1.0E-13)
    End Sub

    <TestMethod>
    Public Sub ExactZeroAnalyticalInfluenceRetainsSingletonIntervalWithoutWaldInference()
        Dim identity = TableModel(New Double(,) {{1, 0, 0, 0}, {0, 1, 0, 0}, {0, 0, 1, 0}, {0, 0, 0, 1}},
                                  KappaWeightingScheme.Linear).Fit()
        Assert.AreEqual(1.0, identity.KappaCI.Estimate)
        Assert.AreEqual(0.0, identity.KappaCI.StdErr)
        Assert.AreEqual(identity.KappaCI.Estimate, identity.KappaCI.LowerLimit)
        Assert.AreEqual(identity.KappaCI.Estimate, identity.KappaCI.UpperLimit)
        Assert.IsTrue(Double.IsNaN(identity.HypothesisTest.TestStatistics1))
        Assert.IsTrue(Double.IsNaN(identity.HypothesisTest.Pvalue))

        Dim nonidentity As Double(,) = {{0, 1, 0}, {0, 0, 1}, {1, 0, 0}}
        Dim cycle = TableModel(nonidentity, KappaWeightingScheme.Unweighted).Fit()
        Assert.AreEqual(-0.5, cycle.KappaCI.Estimate, 1.0E-14)
        Assert.AreEqual(0.0, cycle.KappaCI.StdErr)
        Assert.AreEqual(cycle.KappaCI.Estimate, cycle.KappaCI.LowerLimit)
        Assert.AreEqual(cycle.KappaCI.Estimate, cycle.KappaCI.UpperLimit)
        Assert.IsTrue(Double.IsNaN(cycle.HypothesisTest.TestStatistics1))
        Assert.IsTrue(Double.IsNaN(cycle.HypothesisTest.Pvalue))

        Dim bootstrap = TableModel(nonidentity, KappaWeightingScheme.Unweighted, AgreementCiMethod.BootstrapPercentile).Fit(randomSeed:=127)
        Assert.AreEqual(-0.5, bootstrap.KappaCI.LowerLimit, 1.0E-14)
        Assert.AreEqual(0.0, bootstrap.KappaCI.UpperLimit, 1.0E-14)
        Assert.AreEqual(0.13997633742335736, bootstrap.KappaCI.StdErr, 1.0E-14)
        Assert.AreEqual(0.0003542216956841874, bootstrap.HypothesisTest.Pvalue, 1.0E-12)
    End Sub

    Private Shared Function TableModel(counts As Double(,), weighting As KappaWeightingScheme,
                                       Optional ci As AgreementCiMethod = AgreementCiMethod.Analytical,
                                       Optional weights As Double(,) = Nothing) As WeightedKappaAgreement
        Dim labels(counts.GetLength(0) - 1) As Object
        For i = 0 To labels.Length - 1
            labels(i) = i
        Next
        Return New WeightedKappaAgreement(counts, labels, New KappaOptions With {
            .Weighting = weighting, .CiMethod = ci, .Alpha = 0.05, .BootstrapReplicates = 200, .CustomWeights = weights
        })
    End Function
End Class
