Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports BESHStatNG, BESHStatNG.Core
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PairedDifferencePlotTests
    <TestMethod>
    Public Sub SnapshotPreservesAdmittedOrderRowsAndCallerValues()
        Dim values = {3.0R, -2.0R, 5.0R, 2.0R}, rows = {12, 15, 16, 17}
        Dim plot = PairedDifferencePlotData.Prepare(values, "Before", "After", rows)
        Assert.IsTrue(plot.Available, plot.Diagnostic)
        CollectionAssert.AreEqual(values, plot.Differences)
        CollectionAssert.AreEqual(rows, plot.SourceRows)
        Assert.AreEqual("Difference: Before - After", plot.Label)
        Assert.AreEqual(4, plot.Series.Groups(0).Aggregate.N)
        Assert.AreEqual(2.0R, plot.Series.Groups(0).Aggregate.Mean)
        values(0) = 999 : rows(0) = 999
        Dim copy = plot.Differences : copy(0) = 888
        Dim rowCopy = plot.SourceRows : rowCopy(0) = 888
        Assert.AreEqual(3.0R, plot.Differences(0)) : Assert.AreEqual(12, plot.SourceRows(0))
    End Sub

    <TestMethod>
    Public Sub ReversingDifferenceDirectionReflectsExistingQuartilesWhiskersAndOutliers()
        Dim values = {1.0R, 2.0R, 3.0R, 4.0R, 50.0R}
        Dim positive = PairedDifferencePlotData.Prepare(values, "A", "B")
        Dim negative = PairedDifferencePlotData.Prepare(values.Select(Function(value) -value).ToArray(), "B", "A")
        Assert.IsTrue(positive.Available, positive.Diagnostic) : Assert.IsTrue(negative.Available, negative.Diagnostic)
        Dim group = positive.Series.Groups(0), swapped = negative.Series.Groups(0)
        Assert.AreEqual(-group.Aggregate.UQuartile, swapped.Aggregate.LQuartile)
        Assert.AreEqual(-group.Aggregate.Median, swapped.Aggregate.Median)
        Assert.AreEqual(-group.Aggregate.LQuartile, swapped.Aggregate.UQuartile)
        Assert.AreEqual(group.UpperWhiskerLength, swapped.LowerWhiskerLength)
        Assert.AreEqual(group.LowerWhiskerLength, swapped.UpperWhiskerLength)
        CollectionAssert.AreEqual(New Double() {50.0R}, group.Aggregate.LargeOutliers)
        CollectionAssert.AreEqual(New Double() {-50.0R}, swapped.Aggregate.SmallOutliers)
    End Sub

    <DataTestMethod>
    <DataRow(-10.0R, -4.0R)> <DataRow(2.0R, 8.0R)> <DataRow(-2.0R, 3.0R)>
    <DataRow(0.0R, 0.0R)> <DataRow(4.0R, 4.0R)> <DataRow(-4.0R, -4.0R)>
    Public Sub AxisEnclosesZeroAndEveryObservation(first As Double, last As Double)
        Dim plot = PairedDifferencePlotData.Prepare({first, last, first, last}, "X", "Y")
        Assert.IsTrue(plot.Available, plot.Diagnostic)
        Assert.IsTrue(plot.Axis.Min <= Math.Min(0.0R, first))
        Assert.IsTrue(plot.Axis.Max >= Math.Max(0.0R, last))
        Assert.IsTrue(plot.Axis.Scale > 0.0R)
    End Sub

    <TestMethod>
    Public Sub DuplicateLabelsRetainFirstSecondIdentityAndUnknownRowsStayUnknown()
        Dim plot = PairedDifferencePlotData.Prepare({1.0R, 2.0R}, "Reading", "Reading")
        Assert.IsTrue(plot.Available, plot.Diagnostic)
        StringAssert.Contains(plot.Label, "[first]") : StringAssert.Contains(plot.Label, "[second]")
        Assert.IsNull(plot.SourceRows)
    End Sub

    <TestMethod>
    Public Sub SingletonTiesAndRowOrderReversalUseTheStandardBoxContract()
        For Each values In {New Double() {2}, New Double() {2, 2}, New Double() {1, 1, 2, 2, 3, 3}}
            Dim plot = PairedDifferencePlotData.Prepare(values, "First", "Second")
            Assert.IsTrue(plot.Available, plot.Diagnostic)
            CollectionAssert.AreEqual(values, plot.Differences)
            Dim reversed = PairedDifferencePlotData.Prepare(values.Reverse().ToArray(), "First", "Second")
            Assert.IsTrue(reversed.Available, reversed.Diagnostic)
            Assert.AreEqual(plot.Series.Groups(0).Aggregate.LQuartile, reversed.Series.Groups(0).Aggregate.LQuartile)
            Assert.AreEqual(plot.Series.Groups(0).Aggregate.Median, reversed.Series.Groups(0).Aggregate.Median)
            Assert.AreEqual(plot.Series.Groups(0).Aggregate.UQuartile, reversed.Series.Groups(0).Aggregate.UQuartile)
        Next
    End Sub

    <TestMethod>
    Public Sub NonfiniteOrUnrepresentableGeometryIsPlotOnlyUnavailable()
        For Each values In {New Double() {}, New Double() {Double.NaN, 2}, New Double() {Double.PositiveInfinity, 1}, New Double() {-Double.MaxValue, Double.MaxValue}}
            Dim plot = PairedDifferencePlotData.Prepare(values, "X", "Y")
            Assert.IsFalse(plot.Available)
            Assert.IsNull(plot.Series) : Assert.IsNull(plot.Axis)
            StringAssert.Contains(plot.Diagnostic, "unavailable")
        Next
        Assert.IsFalse(PairedDifferencePlotData.Prepare({1.0R, 2.0R}, "X", "Y", {4}).Available)
    End Sub
End Class
