Option Explicit On
Option Strict On

Imports System
Imports System.Threading
Imports BESHStatNG.Core.nonparametric
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class BlockedOmnibusCorrectionTests
    <TestMethod>
    Public Sub CochranUsesDirectTailAndPreservesLegacyFriedmanRoute()
        Dim ordinary As Double(,) = {{1, 0, 0}, {1, 1, 0}, {1, 0, 1}, {0, 1, 0}, {1, 1, 1}, {0, 0, 0}}
        Dim model As New Friedman(ordinary, {"A", "B", "C"})
        Dim corrected = model.ComputeCochranQ()
        Assert.AreEqual(1.5R, corrected.TestStatistics1)
        Assert.AreEqual(Math.Exp(-0.75R), corrected.Pvalue, 1.0E-16R)
        Assert.AreEqual(&H3FDE3B40EBEFCD78L, BitConverter.DoubleToInt64Bits(model.compute().Pvalue))

        Dim extreme(39, 2) As Double
        For row = 0 To 39
            extreme(row, 2) = 1.0R
        Next
        Dim tail = New Friedman(extreme, {"A", "B", "C"}).ComputeCochranQ()
        Assert.AreEqual(80.0R, tail.TestStatistics1)
        Assert.AreEqual(1.0R, tail.Pvalue / 4.248354255291589E-18R, 1.0E-13R)
    End Sub

    <TestMethod>
    Public Sub DirectUpperTailRetainsSubnormalAndTrueZero()
        Assert.AreEqual(1L, BitConverter.DoubleToInt64Bits(BlockedChiSquareTail.Survival(1490.0R, 2)))
        Assert.AreEqual(0.0R, BlockedChiSquareTail.Survival(1492.0R, 2))
        Assert.AreEqual(1.0R, BlockedChiSquareTail.Survival(1400.0R, 2) / 9.85967654375977E-305R, 2.0E-13R)
        Assert.AreEqual(1.0R, BlockedChiSquareTail.Survival(80.0R, 4) / 1.7418252446695514E-16R, 2.0E-13R)
    End Sub

    <TestMethod>
    Public Sub SkillingsRequiresAllSelectedTreatmentsAndReportsSingletonSupport()
        Dim missing = Double.NaN
        Dim isolated = SkillingsMackAnalysis.Compute({{1.0R, 2.0R, missing}, {2.0R, 1.0R, missing}, {missing, missing, 5.0R}})
        Assert.AreEqual("disconnected", isolated.Status)
        Assert.AreEqual(1, isolated.Rank)
        Assert.IsTrue(Double.IsNaN(isolated.Test.TestStatistics1))
        StringAssert.Contains(isolated.Explain({"X", "X", "X"}, {7, 8, 9}), "singleton blocks: X (column 9)")
        Dim connected = SkillingsMackAnalysis.Compute({{1.0R, 2.0R, missing}, {2.0R, 1.0R, missing}, {missing, 4.0R, 5.0R}})
        Assert.AreEqual("available", connected.Status)
        Assert.AreEqual(2, connected.Rank)
        Assert.AreEqual(1.0R, connected.Test.TestStatistics1, 1.0E-13R)
        Assert.ThrowsException(Of OperationCanceledException)(
            Sub() SkillingsMackAnalysis.Compute({{1.0R, 2.0R}}, New CancellationToken(True)))
    End Sub
End Class
