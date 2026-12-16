Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports BESHStatNG.Core.SampleSizeCalc
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ReliabilitySizingCorrectionTests
    <DataTestMethod>
    <DataRow(0.0R, 0.6R, 536870913, 0.05R, 0.2R, 2)>
    <DataRow(0.5R, 0.51R, 100000000, 0.05R, 0.2R, 7695)>
    <DataRow(0.0R, 0.8R, 3, 1.0E-18R, 0.2R, 42)>
    <DataRow(0.0R, 0.8R, 3, 0.05R, 1.0E-18R, 68)>
    <DataRow(0.0R, 0.003R, 2, 0.05R, 0.2485873939082922R, 600001)>
    <DataRow(0.0R, 0.003R, 2, 0.05R, 0.08768448024323738R, 1000000)>
    <DataRow(0.0R, 0.8R, 3, 0.05R, 0.011516571444459155R, 10)>
    <DataRow(0.0R, 0.8R, 3, 0.05R, 0.011516571444459157R, 9)>
    Public Sub IccUsesTheFirstEligibleIntegerAndWidenedDegrees(rho0 As Double, rho1 As Double, measurements As Integer,
                                                              alpha As Double, beta As Double, expected As Integer)
        Dim result = SampleSizeCalculator.CalculateIccHypothesisTestSampleSize(rho0, rho1, measurements, alpha, beta)
        Assert.AreEqual(expected, result.NumberOfSubjects)
        Assert.AreEqual(measurements, result.NumberOfObservationsPerSubject)
        Dim law As New IccPlanningPower(measurements, rho0, rho1, alpha)
        Assert.IsTrue(law.MeetsTarget(expected, beta))
        If expected > 2 Then Assert.IsFalse(law.MeetsTarget(expected - 1, beta))
    End Sub

    <TestMethod>
    Public Sub IccUsesMissProbabilityEvenWhenPowerRoundsToOne()
        Dim result = SampleSizeCalculator.CalculateIccHypothesisTestSampleSize(0.0R, 0.8R, 3, 0.05R, 1.0E-18R)
        Assert.AreEqual(1.0R, result.AchievedPower)
        Dim law As New IccPlanningPower(3, 0.0R, 0.8R, 0.05R)
        Assert.AreEqual(3.19819831658E-17R, Math.Exp(law.AtCount(62, False)), 1.0E-27R)
        Assert.AreEqual(1.18099243031E-18R, Math.Exp(law.AtCount(67, False)), 1.0E-28R)
        Assert.AreEqual(6.09663111898E-19R, Math.Exp(law.AtCount(68, False)), 1.0E-28R)
    End Sub

    <TestMethod>
    Public Sub IccBeyondTheInclusiveCapacityRemainsUnavailable()
        Assert.ThrowsException(Of InvalidOperationException)(
            Sub() SampleSizeCalculator.CalculateIccHypothesisTestSampleSize(0.0R, 0.003R, 2, 0.05R, 0.0876842413384682R))
    End Sub

    <DataTestMethod>
    <DataRow(1.0R, 1.0R, 1.96R, 1.0E-18R, 267, 0.9984884387R)>
    <DataRow(1.0E-200R, 0.5R, 1.0E200R, 0.05R, 11, 0.4982269936349654R)>
    <DataRow(1.0R, 0.0037450248806728415R, 1.96R, 0.05R, 800001, 0.0037450237103487946R)>
    <DataRow(1.0R, 0.003349652679498328R, 1.96R, 0.05R, 1000000, 0.003349651842082161R)>
    Public Sub LoAPrecisionUsesStableWidthsAndProbesTheCap(sd As Double, target As Double, multiplier As Double,
                                                         alpha As Double, expected As Integer, referenceWidth As Double)
        Dim result = SampleSizeCalculator.CalculateBlandAltmanLoASampleSize(sd, target, alpha, multiplier)
        Assert.AreEqual(expected, result.NumberOfPairs)
        Assert.IsTrue(result.AchievedHalfWidth <= target)
        Assert.IsTrue(TSampleSizeCriterion.LoAWidthAt(expected - 1, sd, alpha, multiplier) > target)
        Assert.AreEqual(referenceWidth, result.AchievedHalfWidth, 2.0E-10R * referenceWidth)
    End Sub

    <TestMethod>
    Public Sub LoASubnormalSearchPreservesTheUnitScaleCriterion()
        Dim sd = 2.0R * Double.Epsilon
        Dim result = SampleSizeCalculator.CalculateBlandAltmanLoASampleSize(sd, sd, 0.05R)
        Assert.AreEqual(15, result.NumberOfPairs)
        Assert.AreEqual(sd, result.AchievedHalfWidth)
        Dim inUnits = SampleSizeCalculator.CalculateBlandAltmanLoASampleSize(1.0R, 1.0R, 0.05R)
        Assert.AreEqual(inUnits.NumberOfPairs, result.NumberOfPairs)
        Assert.AreEqual(1.6649621045R, TSampleSizeCriterion.LoAWidthAt(7, 1.0R, 0.05R, 1.96R), 5.0E-11R)
        Assert.AreEqual(1.0114181066R, TSampleSizeCriterion.LoAWidthAt(14, 1.0R, 0.05R, 1.96R), 5.0E-11R)
        Assert.AreEqual(0.9684054312R, inUnits.AchievedHalfWidth, 5.0E-11R)
    End Sub

    <TestMethod>
    Public Sub LoARetainsAValidCountWhenTheWidthRoundsToZero()
        Dim result = SampleSizeCalculator.CalculateBlandAltmanLoASampleSize(Double.Epsilon, Double.Epsilon, 0.5R, 0.0001R)
        Assert.AreEqual(3, result.NumberOfPairs)
        Assert.AreEqual(0.0R, result.AchievedHalfWidth)
    End Sub

    <DataTestMethod>
    <DataRow(4.893940436034442R, 4)>
    <DataRow(4.893940436034443R, 3)>
    Public Sub LoAResolvesAdjacentRepresentableTargets(target As Double, expected As Integer)
        Dim result = SampleSizeCalculator.CalculateBlandAltmanLoASampleSize(1.0R, target, 0.05R)
        Assert.AreEqual(expected, result.NumberOfPairs)
        Assert.IsTrue(result.AchievedHalfWidth <= target)
        If expected = 3 Then Assert.AreEqual(target, result.AchievedHalfWidth)
    End Sub

    <DataTestMethod>
    <DataRow(&H344F410DA54ADL, &HFFFFFFFFFFFFBL)>
    <DataRow(&H344F410DA54AEL, &H10000000000000L)>
    <DataRow(&H344F410DA54AFL, &H10000000000005L)>
    Public Sub LoAWidthRoundsAcrossTheNormalRepresentationBoundary(sdBits As Long, widthBits As Long)
        Dim sd = BitConverter.Int64BitsToDouble(sdBits)
        Dim result = SampleSizeCalculator.CalculateBlandAltmanLoASampleSize(sd, 1.0R, 0.05R)
        Assert.AreEqual(3, result.NumberOfPairs)
        Assert.AreEqual(widthBits, BitConverter.DoubleToInt64Bits(result.AchievedHalfWidth))
    End Sub

    <TestMethod>
    Public Sub LoABeyondTheInclusiveCapacityRemainsUnavailable()
        Assert.ThrowsException(Of InvalidOperationException)(
            Sub() SampleSizeCalculator.CalculateBlandAltmanLoASampleSize(1.0R, 0.0033496510046672513R, 0.05R))
    End Sub
End Class
