Option Explicit On
Option Strict On

Imports System
Imports BESHStatNG.Core.nonparametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FriedmanFApproximationTests
    <DataTestMethod>
    <DataRow(False, False)>
    <DataRow(True, False)>
    <DataRow(False, True)>
    Public Sub StatisticEqualToBlockCountCanHaveOrdinaryFiniteF(reverseBlocks As Boolean, reverseTreatments As Boolean)
        Dim data As Double(,) = {{2, 2, 2}, {1, 1, 2}, {1, 2, 2}}
        Dim reordered(2, 2) As Double
        For row = 0 To 2
            For column = 0 To 2
                reordered(row, column) = data(If(reverseBlocks, 2 - row, row), If(reverseTreatments, 2 - column, column))
            Next
        Next
        Dim test As New Friedman(reordered, {"A", "B", "C"})
        Dim result = test.compute()

        Assert.AreEqual(3.0, result.TestStatistics1)
        Assert.AreEqual(0.22313016014842982, result.Pvalue, 1.0E-14)
        Assert.AreEqual(2.0, result.TestStatistics2)
        Assert.AreEqual(0.25, result.Pvalue2, 1.0E-15)
        Assert.AreEqual(Friedman.FApproximationStatus.Finite, test.FApproximation.Status)
        Assert.AreEqual(2.0, test.FApproximation.NumeratorDf.Value)
        Assert.AreEqual(4.0, test.FApproximation.DenominatorDf.Value)
        Assert.AreEqual(result.TestStatistics2, test.FApproximation.Statistic.Value)
        Assert.AreEqual(result.Pvalue2, test.FApproximation.UpperTailProbability.Value)
    End Sub

    <TestMethod>
    Public Sub TrueMaximumHasExplicitLimitWithTiesAndWithTwoTreatments()
        Dim tied As New Friedman(New Double(,) {{3, 3, 7}, {1, 1, 2}, {0, 0, 9}}, {"A", "B", "C"})
        Dim twoTreatments As New Friedman(New Double(,) {{1, 2}, {4, 5}}, {"A", "B"})
        For Each model In New Friedman() {tied, twoTreatments}
            Dim result = model.compute()
            Assert.AreEqual(Friedman.FApproximationStatus.Limit, model.FApproximation.Status)
            Assert.IsFalse(model.FApproximation.Statistic.HasValue)
            Assert.AreEqual(0.0, model.FApproximation.UpperTailProbability.Value)
            Assert.IsTrue(Double.IsPositiveInfinity(result.TestStatistics2))
            Assert.AreEqual(0.0, result.Pvalue2)
        Next
    End Sub

    <TestMethod>
    Public Sub RecomputeClearsPriorLimitWhenAllBlocksBecomeTied()
        Dim data As Double(,) = {{1, 2}, {3, 4}}
        Dim model As New Friedman(data, {"A", "B"})
        model.compute()
        Dim initial = model.FApproximation
        data(0, 1) = data(0, 0)
        data(1, 1) = data(1, 0)
        Dim result = model.compute()

        Assert.AreEqual(Friedman.FApproximationStatus.Limit, initial.Status)
        Assert.AreEqual(Friedman.FApproximationStatus.Unavailable, model.FApproximation.Status)
        Assert.IsFalse(model.FApproximation.Statistic.HasValue)
        Assert.IsFalse(model.FApproximation.UpperTailProbability.HasValue)
        Assert.IsTrue(model.FApproximation.UnavailableReason.Contains("All blocks are tied."))
        Assert.IsTrue(Double.IsNaN(result.TestStatistics2))
        Assert.IsTrue(Double.IsNaN(result.Pvalue2))
        CollectionAssert.AreEqual(New Double() {3.0, 3.0}, model.SumRanks)
    End Sub

    <TestMethod>
    Public Sub NearMaximumFinishesWithPositiveFiniteFTail()
        Dim data(39, 2) As Double
        For row = 0 To 39
            data(row, 0) = If(row = 39, 2.0, 1.0)
            data(row, 1) = If(row = 39, 1.0, 2.0)
            data(row, 2) = 3.0
        Next
        Dim model As New Friedman(data, {"A", "B", "C"})
        Dim result = model.compute()

        Assert.AreEqual(Friedman.FApproximationStatus.Finite, model.FApproximation.Status)
        Assert.AreEqual(1561.0, result.TestStatistics2, 1.0E-9)
        Assert.AreEqual(1.0, result.Pvalue2 / 1.23265161897681E-63, 2.0E-12)
    End Sub

    <TestMethod>
    Public Sub RoundedQAboveMaximumDoesNotEraseRealResidualRankVariation()
        Const treatmentCount As Integer = 400000
        Dim data(1, treatmentCount - 1) As Double
        For column = 0 To treatmentCount - 1
            data(0, column) = column
            data(1, column) = column
        Next
        data(1, 0) = 1.0
        data(1, 1) = 0.0
        Dim model As New Friedman(data, Nothing)
        Dim result = model.compute()

        ' Two blocks with one adjacent swap. Residual rank squares are 1.
        ' Total centered rank squares are k(k^2 - 1) / 6.
        Dim expected As Double = CDbl(10666666666599999D)
        Assert.AreEqual(Friedman.FApproximationStatus.Finite, model.FApproximation.Status)
        Assert.AreEqual(1.0, result.TestStatistics2 / expected, 2.0E-15)
        Assert.AreEqual(0.0, result.Pvalue2)
    End Sub

    <TestMethod>
    Public Sub LargerRoundedMaximumRetainsFiniteFOnTheFriedmanRoute()
        Const treatmentCount As Integer = 500000
        Dim data(1, treatmentCount - 1) As Double
        For column = 0 To treatmentCount - 1
            data(0, column) = column
            data(1, column) = column
        Next
        data(1, 0) = 1.0R
        data(1, 1) = 0.0R
        Dim model As New Friedman(data, Nothing)
        Dim result = model.ComputeFriedman()
        Assert.AreEqual(Friedman.FApproximationStatus.Finite, model.FApproximation.Status)
        Assert.AreEqual(CDbl(20833333333249999D), result.TestStatistics2)
        Assert.AreEqual(0.0R, result.Pvalue2)
    End Sub

    <TestMethod>
    Public Sub RecoveryDoesNotChangeTheLegacyCochranComputation()
        Dim binary(39, 2) As Double
        For block = 0 To 39
            binary(block, 2) = 1.0R
        Next
        Dim model As New Friedman(binary, {"A", "B", "C"})
        Dim legacy = model.compute()
        Dim recovered = model.ComputeFriedman()
        Dim legacyAgain = model.compute()
        Assert.AreEqual(80.0R, legacy.TestStatistics1)
        Assert.AreEqual(80.0R, recovered.TestStatistics1)
        Assert.AreEqual(80.0R, legacyAgain.TestStatistics1)
        Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(legacy.Pvalue))
        Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(legacyAgain.Pvalue))
        Assert.AreEqual(1.0R, recovered.Pvalue / 4.24835425529159E-18, 5.0E-10)

        Dim ordinary As New Friedman(New Double(,) {{0, 0, 1}, {0, 1, 0}, {1, 1, 0}, {0, 1, 1}}, {"A", "B", "C"})
        Assert.AreEqual(&H3FDE3B40EBEFCD78L, BitConverter.DoubleToInt64Bits(ordinary.compute().Pvalue))
        Assert.AreEqual(&H3FDE3B40EBEFCD78L, BitConverter.DoubleToInt64Bits(ordinary.ComputeFriedman().Pvalue))
    End Sub

    <TestMethod>
    Public Sub FriedmanRetainsAnAlreadyPositiveTailAtTheCancellationBoundary()
        Dim data(31, 2) As Double
        For block = 0 To 31
            data(block, 0) = 1.0R
            data(block, 1) = 2.0R
            data(block, 2) = 3.0R
        Next
        Dim model As New Friedman(data, {"A", "B", "C"})
        Dim historical = model.compute()
        Dim corrected = model.ComputeFriedman()
        Assert.AreEqual(1.2656542480726785E-14, historical.Pvalue)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(historical.Pvalue), BitConverter.DoubleToInt64Bits(corrected.Pvalue))
    End Sub
End Class
