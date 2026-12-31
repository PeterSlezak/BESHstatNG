Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.CausalInference
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public NotInheritable Class PsmFinalInferenceCoreTests
    <TestMethod>
    Public Sub AtcUsesEquallyWeightedControlSetsAndWithholdsReuseUncertainty()
        Dim input = Fixture()
        ' Control 14 averages treated rows 12 and 13, while control 15 has row 13 only.
        Dim links = New List(Of PsmMatchLink) From {Link(1, 0, 2), Link(1, 1, 2), Link(2, 1, 3)}
        Dim effect = PsmOutcomeAnalysis.EstimateMatchedEffect(input, links, New PsmOptions With {.Estimand = PsmEstimand.ATC})
        Assert.AreEqual(4.75R, effect.Estimate, 1.0E-12)
        Assert.AreEqual(11.75R, effect.TreatedMean, 1.0E-12)
        Assert.AreEqual(7.0R, effect.ControlMean, 1.0E-12)
        Assert.AreEqual(4.0R / 2.5R, effect.EffectiveTreatedN, 1.0E-12)
        Assert.AreEqual(2.0R, effect.EffectiveControlN, 1.0E-12)
        Assert.IsTrue(Double.IsNaN(effect.StandardError))
        Assert.IsTrue(Double.IsNaN(effect.LowerConfidenceLimit))
        Assert.IsTrue(Double.IsNaN(effect.UpperConfidenceLimit))
        Assert.IsTrue(effect.Warnings.Count > 0)
    End Sub

    <TestMethod>
    Public Sub IndependentPairsRetainPairedAttAndGammaOneSignBound()
        Dim input = Fixture()
        Dim links = New List(Of PsmMatchLink) From {Link(1, 0, 2), Link(2, 1, 3)}
        Dim effect = PsmOutcomeAnalysis.EstimateMatchedEffect(input, links, New PsmOptions With {.Estimand = PsmEstimand.ATT})
        Assert.AreEqual(3.5R, effect.Estimate, 1.0E-12)
        Assert.AreEqual(0.5R, effect.StandardError, 1.0E-12)
        Dim result = PsmSensitivityAnalysis.RosenbaumMatchedPairs(input, links, maxGamma:=1.0R)
        Assert.AreEqual(1.0R, result.Rows(0).Gamma, 1.0E-12)
        ' Two positive independent signs have probability 1/4; the two-sided bound is 1/2.
        Assert.AreEqual(0.5R, result.Rows(0).UpperBoundPValue, 1.0E-12)
    End Sub

    Private Shared Function Fixture() As PsmInputData
        Return New PsmInputData With {.Treatment = {1.0R, 1.0R, 0.0R, 0.0R}, .Outcome = {8.0R, 13.0R, 5.0R, 9.0R},
            .Ids = {"12", "13", "14", "15"}, .Covariates = {{0.0R}, {1.0R}, {2.0R}, {3.0R}}}
    End Function

    Private Shared Function Link(setId As Integer, treated As Integer, control As Integer) As PsmMatchLink
        Return New PsmMatchLink With {.SetId = setId, .TreatedRowIndex = treated, .ControlRowIndex = control}
    End Function
End Class
