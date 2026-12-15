Option Explicit On
Option Strict On

Imports BESHStatNG.Core.contingencytable
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ContingencyScientificTests
    <DataTestMethod, DataRow(0, 5, 2, 9), DataRow(5, 0, 9, 2), DataRow(0, 2, 5, 9), DataRow(9, 2, 5, 0)>
    Public Sub FisherIncludesMathematicalTies(a As Integer, b As Integer, c As Integer, d As Integer)
        Dim result = FisherExact2x2(a, b, c, d)
        Assert.AreEqual(1.0, result.Pvalue)
        Assert.AreEqual(11.0 / 24.0, result.PvalueLowerSide, 2.0E-15)
    End Sub

    <TestMethod>
    Public Sub FisherPreservesProbabilityFilteredTailAndSampleLimit()
        Dim result = FisherExact2x2(1, 1, 1, 5)
        Assert.AreEqual(12.0 / 28.0, result.PvalueLowerSide, 2.0E-15)
        Assert.AreEqual(13.0 / 28.0, result.Pvalue, 2.0E-15)
        Assert.AreEqual(6.0 / 28.0, result.pValueExactLowerSide, 2.0E-15)
        Assert.AreEqual(41.0 / 14858.0, FisherExact2x2(1, 9, 11, 3).Pvalue, 2.0E-15)
        AssertRelative(7.399507995628054E-300, FisherExact2x2(0, 500, 500, 0).Pvalue)
        Assert.IsNull(FisherExact2x2(0, 500, 501, 0))
    End Sub

    <TestMethod>
    Public Sub NetworkToleranceNeverInflatesObservedMass()
        Dim tiedLeast = New FisherExactEngine(New Integer(,) {{0, 0, 1}, {2, 2, 0}})
        tiedLeast.Run()
        Assert.AreEqual(1.0 / 5.0, tiedLeast.PObserved, 2.0E-13)
        Assert.AreEqual(1.0 / 5.0, tiedLeast.PValue, 2.0E-13)
        Dim ordinary = New FisherExactEngine(New Integer(,) {{1, 2, 0}, {2, 0, 3}})
        ordinary.Run()
        Assert.AreEqual(3.0 / 56.0, ordinary.PObserved, 2.0E-13)
        Assert.AreEqual(1.0 / 7.0, ordinary.PValue, 2.0E-13)
    End Sub

    <TestMethod>
    Public Sub PearsonAndOrdinalPositiveSmallTails()
        AssertRelative(1.79583278480074E-219, Chi2TESTindependence(New Integer(,) {{0, 500}, {500, 0}}).Item1.Pvalue)
        Dim counts As Integer(,) = {{80, 20}, {20, 80}}
        AssertRelative(2.15197367124989E-17, Chi2TESTindependence(counts).Item1.Pvalue)
        For Each measure In OrdinalAssociationDetailed(counts).Measures
            AssertRelative(2.77664938603E-26, measure.PValue)
        Next
    End Sub

    <TestMethod>
    Public Sub OrdinalLargeProductsAndUnavailableSomersInference()
        Dim large = OrdinalAssociationDetailed(New Integer(,) {{50000, 50001}, {50001, 50000}})
        Assert.AreEqual(-1.0 / 100001.0, large.Measures(0).Estimate, 2.0E-15)
        Assert.AreEqual(0.9964317981856383, large.Measures(0).PValue, 2.0E-8)
        Dim somers = OrdinalAssociationDetailed(New Integer(,) {{0, 0, 1}, {2, 2, 0}}).Measures(3)
        Assert.AreEqual(-1.0, somers.Estimate)
        Assert.AreEqual(0.0, somers.StandardError)
        Assert.IsTrue(Double.IsNaN(somers.PValue))
        Assert.IsTrue(Double.IsNaN(somers.LowerLimit))
        Assert.IsTrue(Double.IsNaN(somers.UpperLimit))
        StringAssert.Contains(somers.LegacyInterval, "positive asymptotic standard error")
    End Sub

    <TestMethod>
    Public Sub TrendRetainsEmptyGroupPositionsAndCountsOnlyEstimableDepartureDf()
        Dim trend = CochranArmitage(New Integer(,) {{1, 2}, {0, 0}, {2, 0}, {0, 3}})
        Assert.AreEqual(392.0 / 1665.0, trend.TestStatistics1, 2.0E-14)
        Assert.AreEqual(0.627522498597516, trend.Pvalue, 2.0E-14)
        Assert.AreEqual(8192.0 / 1665.0, trend.TestStatistics2, 2.0E-14)
        Assert.AreEqual(0.026545671406813614, trend.Pvalue2, 2.0E-14)
        Assert.AreEqual(1.0, trend.DF2)
        Dim twoGroups = CochranArmitage(New Integer(,) {{1, 2}, {0, 0}, {0, 3}})
        Assert.IsFalse(Double.IsNaN(twoGroups.Pvalue))
        Assert.IsTrue(Double.IsNaN(twoGroups.Pvalue2))
    End Sub

    <TestMethod>
    Public Sub MantelHaenszelUsesOriginalMarginsAndRetainsHistoricalAdjustments()
        Dim eligible = MantelHaenszel(New Double(,) {{12, 8}, {5, 15}})
        Dim mixed = MantelHaenszel(New Double(,) {{0, 0}, {0, 0}, {12, 8}, {5, 15}, {1, 0}, {0, 0}})
        Assert.AreEqual(4.5, mixed.Item2.Estimate)
        Assert.AreEqual(eligible.Item1.TestStatistics1, mixed.Item1.TestStatistics1)
        Assert.AreEqual(eligible.Item1.Pvalue, mixed.Item1.Pvalue)
        Assert.AreEqual(eligible.Item2.LowerLimit, mixed.Item2.LowerLimit)
        Assert.IsTrue(Double.IsNaN(MantelHaenszel(New Double(,) {{1, 0}, {0, 0}}).Item1.Pvalue))
        Assert.AreEqual(0.0707070707070707, MantelHaenszel(New Double(,) {{0, 5}, {4, 3}}).Item2.Estimate, 2.0E-15)
        Dim large = MantelHaenszel(New Double(,) {{80, 20}, {20, 80}, {90, 30}, {25, 60}})
        Assert.AreEqual(109.46124513326444, large.Item1.TestStatistics1, 2.0E-13)
        AssertRelative(1.28594298019465E-25, large.Item1.Pvalue)
    End Sub

    Private Shared Sub AssertRelative(expected As Double, actual As Double)
        Assert.IsTrue(actual > 0.0, $"Expected a positive tail of {expected:R}, got {actual:R}.")
        Assert.AreEqual(1.0, actual / expected, 1.0E-8)
    End Sub
End Class
