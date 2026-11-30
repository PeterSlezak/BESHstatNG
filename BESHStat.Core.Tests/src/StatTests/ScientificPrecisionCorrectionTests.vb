Option Strict On
Option Explicit On
Imports BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core.assumptions
Imports BESHStatNG.Core.contingencytable

<TestClass>
Public Class ScientificPrecisionCorrectionTests
    <TestMethod>
    Public Sub ShapiroSmallSamples_MatchIndependentR()
        Dim message As String = Nothing
        Dim four = Assumptions.ShapiroWilk(New Double() {1, 4, 9, 16}, message)
        Dim five = Assumptions.ShapiroWilk(New Double() {1, 4, 9, 16, 25}, message)
        Assert.AreEqual(0.9621240375975, four.TestStatistics1, 0.0000000001)
        Assert.AreEqual(0.949824534655559, five.TestStatistics1, 0.0000000001)
    End Sub

    <DataTestMethod>
    <DataRow(-1.0, 0.0, 1.0)>
    <DataRow(10000000000.0, 10000000001.0, 10000000002.0)>
    <DataRow(0.0, 0.000000001, 0.000000002)>
    Public Sub ShapiroThreeSymmetricValues_HaveProbabilityOne(a As Double, b As Double, c As Double)
        Dim message As String = Nothing
        Dim result = Assumptions.ShapiroWilk(New Double() {a, b, c}, message)
        Assert.AreEqual(1.0, result.TestStatistics1, 0.000000000001)
        Assert.AreEqual(1.0, result.Pvalue, 0.0000001)
        Assert.IsFalse(Double.IsNaN(result.Pvalue))
    End Sub

    <TestMethod>
    Public Sub CornfieldPositiveCells_HaveReciprocalSymmetry()
        Dim first = ContingencyTable.OddsRatio(New Integer(,) {{30, 10}, {70, 90}}).Item2
        Dim reversed = ContingencyTable.OddsRatio(New Integer(,) {{10, 30}, {90, 70}}).Item2
        Assert.AreEqual(1.0 / first.UpperLimit, reversed.LowerLimit, 0.0000000001)
        Assert.AreEqual(1.0 / first.LowerLimit, reversed.UpperLimit, 0.0000000001)
    End Sub
End Class
