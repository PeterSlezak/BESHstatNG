Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports BESHStatNG.Core.SampleSizeCalc
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class SurvivalSizingCorrectionTests
    <DataTestMethod>
    <DataRow(300.0R, 0.025R, 0.99R, 1.01R, 1, 3, 2)>
    <DataRow(4.0R, 0.01R, 0.8R, 1.864R, 18, 43, 23)>
    <DataRow(2.0R, 0.01R, 0.975R, 2.568R, 81, 211, 82)>
    Public Sub CorrectedLogRankFindsFirstAdequateRoundedAllocation(hazardRatio As Double, controlFraction As Double,
                                                                  experimentalFraction As Double, ratio As Double,
                                                                  events As Integer, controls As Integer, experimental As Integer)
        Dim result = SampleSizeCalculator.CalculateLogRankSampleSize(hazardRatio, controlFraction, experimentalFraction, ratio, 0.05R, 0.2R)
        Assert.AreEqual(events, result.RequiredEvents)
        Assert.AreEqual(controls, result.NumberOfControls)
        Assert.AreEqual(experimental, result.NumberOfExperimental)
        Assert.AreEqual(controls + experimental, result.TotalNumberOfSubjects)

        ' Independently inspect the resulting and immediately preceding rounded designs.
        Dim critical = 1.959963984540054R + 0.8416212335729143R
        Dim target = Math.Pow(critical / Math.Log(hazardRatio), 2)
        Dim precedingExperimental = experimental - 1
        Dim precedingControl = Math.Ceiling(ratio * precedingExperimental)
        Assert.IsTrue(AllocationInformation(controls, experimental, controlFraction, experimentalFraction) >= target)
        Assert.IsTrue(AllocationInformation(precedingControl, precedingExperimental, controlFraction, experimentalFraction) < target)
    End Sub

    <TestMethod>
    Public Sub AdequateLogRankRetainsPublishedEnrollmentAndIntegerAllocation()
        Dim result = SampleSizeCalculator.CalculateLogRankSampleSize(0.7R, 0.57R, 0.21R, 1.7R, 0.01R, 0.1R)
        Assert.AreEqual(502, result.RequiredEvents)
        Assert.AreEqual(1150, SurvivalPlanningNumerics.LogRankInitialEnrollment(result.RequiredEvents, 1.7R, 0.57R, 0.21R))
        Assert.AreEqual(725, result.NumberOfControls)
        Assert.AreEqual(426, result.NumberOfExperimental)
        Assert.AreEqual(1151, result.TotalNumberOfSubjects)
    End Sub

    <TestMethod>
    Public Sub QualifyingLegacyNominalRoundingIsPreservedAtAnAdjacentAllocationRatio()
        Dim ratio = Math.BitDecrement(0.5R)
        Dim result = SampleSizeCalculator.CalculateLogRankSampleSize(0.75R, 0.4R, 0.3R, ratio, 0.05R, 0.2R)
        Assert.AreEqual(427, result.RequiredEvents)
        Assert.AreEqual(427, result.NumberOfControls)
        Assert.AreEqual(854, result.NumberOfExperimental)
        Assert.AreEqual(1281, result.TotalNumberOfSubjects)
    End Sub

    <TestMethod>
    Public Sub LogRankNominalSearchHonorsTheIntegerCapacityBeforeAddingAnArm()
        Dim safe = SurvivalPlanningNumerics.AllocateLogRank(1073741823, 1.0R, 0.5R, 0.5R, 1.0R, 1.0R)
        Assert.AreEqual(1073741823, safe.Control)
        Assert.AreEqual(1073741823, safe.Experimental)
        Assert.AreEqual(2147483646, safe.Total)
        Assert.ThrowsException(Of OverflowException)(
            Sub() SurvivalPlanningNumerics.AllocateLogRank(1073741824, 1.0R, 0.5R, 0.5R, 1.0R, 1.0R))
    End Sub

    <DataTestMethod>
    <DataRow(True, 0.975R)>
    <DataRow(False, 0.95R)>
    Public Sub SurvivalEntryPointsRejectTheSignedQuantileBoundaryAndAcceptTheInteriorNeighbor(twoSided As Boolean, boundary As Double)
        Const alpha As Double = 0.05R
        Dim lowerBeta = Math.BitDecrement(boundary)
        Dim higherBeta = Math.BitIncrement(boundary)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() SampleSizeCalculator.CalculateLogRankSampleSize(2.0R, 0.4R, 0.4R, 1.0R, alpha, boundary, twoSided))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() SampleSizeCalculator.CalculateCoxEventCountBinaryCovariate(2.0R, 1.0R, alpha, higherBeta, twoSided:=twoSided))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, alpha, boundary, twoSided:=twoSided))

        Dim logRank = SampleSizeCalculator.CalculateLogRankSampleSize(2.0R, 0.4R, 0.4R, 1.0R, alpha, lowerBeta, twoSided)
        Dim binary = SampleSizeCalculator.CalculateCoxEventCountBinaryCovariate(2.0R, 1.0R, alpha, lowerBeta, twoSided:=twoSided)
        Dim continuous = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, alpha, lowerBeta, twoSided:=twoSided)
        Assert.AreEqual(1, logRank.RequiredEvents)
        Assert.AreEqual(1, binary.RequiredEvents)
        Assert.AreEqual(1, continuous.RequiredEvents)
    End Sub

    <DataTestMethod>
    <DataRow(5.0E-17R, 0.2R, 178)>
    <DataRow(0.05R, 5.0E-17R, 220)>
    <DataRow(Double.Epsilon, 0.2R, 3220)>
    <DataRow(0.05R, Double.Epsilon, 3402)>
    Public Sub CoxUsesTheTinyDirectNormalTailWithoutRoundingItsComplementToOne(alpha As Double, beta As Double, expected As Integer)
        Dim result = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, alpha, beta)
        Assert.AreEqual(expected, result.RequiredEvents)
        Assert.AreEqual(0, result.EstimatedNumberOfSubjects)
        Assert.IsTrue(Double.IsNaN(result.OverallEventProportion))
    End Sub

    <TestMethod>
    Public Sub OneSidedPowerIsDistinguishedWhenRoundedComplementsCoincide()
        Dim beta = Math.BitDecrement(1.0R)
        Dim accepted = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, 7.0E-17R, beta, twoSided:=False)
        Assert.AreEqual(1, accepted.RequiredEvents)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, 1.3E-16R, beta, twoSided:=False))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, 1.0E-16R, beta, twoSided:=False))

        Dim nearCancellation = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(
            2.0R, 1.0E155R, 0.16494947983319797R, 0.835050520166802R, twoSided:=False)
        Assert.AreEqual(1, nearCancellation.RequiredEvents)
        Assert.IsTrue(Double.IsNaN(nearCancellation.EffectiveVariance))

        Dim lowDeviation = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(
            2.0R, 1.0E-17R, 0.16494947983319797R, 0.835050520166802R, twoSided:=False)
        Assert.AreEqual(305, lowDeviation.RequiredEvents)
    End Sub

    <TestMethod>
    Public Sub BelowRoundedBetaBoundaryTheBinary64WidthControlsThePlanningCount()
        Dim beta = Math.BitDecrement(0.975R)
        Dim nearBoundary = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0E-16R, 0.05R, beta)
        Assert.AreEqual(1060, nearBoundary.RequiredEvents)
    End Sub

    <TestMethod>
    Public Sub OneSidedMedianNeighborsKeepTheRepresentablePositiveGap()
        Dim belowHalf = Math.BitDecrement(0.5R)
        Dim first = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, 0.5R, belowHalf, twoSided:=False)
        Dim second = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, belowHalf, 0.5R, twoSided:=False)
        Dim third = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, belowHalf, belowHalf, twoSided:=False)
        Assert.AreEqual(1, first.RequiredEvents)
        Assert.AreEqual(1, second.RequiredEvents)
        Assert.AreEqual(1, third.RequiredEvents)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(
            Sub() SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(2.0R, 1.0R, 0.5R, 0.5R, twoSided:=False))
    End Sub

    <TestMethod>
    Public Sub CoxRetainsAValidEventCountWhenDimensionalVarianceCannotBeRepresented()
        Dim eventOnly = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(1.25R, 1.0E155R, 0.05R, 0.2R)
        Dim enrollment = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(1.25R, Double.MaxValue, 0.05R, 0.2R,
            overallEventProportion:=0.5R)
        Assert.AreEqual(1, eventOnly.RequiredEvents)
        Assert.AreEqual(0, eventOnly.EstimatedNumberOfSubjects)
        Assert.IsTrue(Double.IsNaN(eventOnly.EffectiveVariance))
        Assert.AreEqual(1, enrollment.RequiredEvents)
        Assert.AreEqual(2, enrollment.EstimatedNumberOfSubjects)
        Assert.IsTrue(Double.IsNaN(enrollment.EffectiveVariance))

        Assert.ThrowsException(Of OverflowException)(
            Sub() SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(1.25R, Double.Epsilon, 0.05R, 0.2R))
        Assert.ThrowsException(Of OverflowException)(
            Sub() SampleSizeCalculator.CalculateCoxEventCountBinaryCovariate(1.25R, Double.MaxValue, 0.05R, 0.2R))
    End Sub

    <TestMethod>
    Public Sub OrdinaryCoxCountsAndRepresentableDiagnosticFieldsRemainAvailable()
        Dim binary = SampleSizeCalculator.CalculateCoxEventCountBinaryCovariate(0.68R, 1.4R, 0.01R, 0.1R, 0.3R, 0.225R)
        Dim continuous = SampleSizeCalculator.CalculateCoxEventCountContinuousCovariate(1.45R, 0.65R, 0.01R, 0.1R, 0.26R, 0.62R)
        Assert.AreEqual(588, binary.RequiredEvents)
        Assert.AreEqual(2614, binary.EstimatedNumberOfSubjects)
        Assert.AreEqual(1.4R / (2.4R * 2.4R), binary.EffectiveVariance, 1.0E-15R)
        Assert.AreEqual(345, continuous.RequiredEvents)
        Assert.AreEqual(557, continuous.EstimatedNumberOfSubjects)
        Assert.AreEqual(0.4225R, continuous.EffectiveVariance, 1.0E-15R)
    End Sub

    Private Shared Function AllocationInformation(control As Double, experimental As Double,
                                                   controlFraction As Double, experimentalFraction As Double) As Double
        Dim expected = control * controlFraction + experimental * experimentalFraction
        Dim total = control + experimental
        Return expected * control * experimental / (total * total)
    End Function
End Class
