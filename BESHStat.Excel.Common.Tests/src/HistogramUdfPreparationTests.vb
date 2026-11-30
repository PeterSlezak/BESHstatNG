Option Explicit On
Option Strict On
Imports System
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HistogramUdfPreparationTests
    <DataTestMethod> <DataRow("(Sturges)")> <DataRow("(Doane)")> <DataRow("(Scott)")> <DataRow("(Freedman-Diaconis)")>
    Public Sub RawGroupedSpillsKeepAuthoritativeMidpointsCountsAndInputOrder(rule As String)
        Dim groups As Double()() = {Nothing, New Double() {}, New Double() {7, 0, 6, 1, 5, 2, 4, 3}, New Double() {10, 14, 11, 15, 12, 16, 13, 17}}
        Dim names As String() = {"skip", "empty", " A ", "B"}
        Dim parts = PlotDataUDFsReports38.BuildHistogramPartsPrepared(groups, names, rule, False)
        Assert.AreEqual(2, parts.Count)
        For group = 0 To parts.Count - 1
            Dim partition = HistogramBinningCore.ComputeWithEdges(groups(group + 2), rule, False), bins = partition.Bins
            Dim part = parts(group)
            Assert.AreEqual(bins.GetLength(0) + 1, part.GetLength(0))
            Assert.AreEqual(3, part.GetLength(1))
            CollectionAssert.AreEqual(New Object() {"Group", "BinMidpoint", "Frequency"}, Enumerable.Range(0, 3).Select(Function(column) part(0, column)).ToArray())
            For row = 0 To bins.GetLength(0) - 1
                Assert.AreEqual(names(group + 2), part(row + 1, 0))
                Assert.AreEqual(GetType(Double), part(row + 1, 1).GetType())
                Assert.AreEqual(GetType(Integer), part(row + 1, 2).GetType())
                Assert.AreEqual(bins(row, 0), part(row + 1, 1)) : Assert.AreEqual(bins(row, 1), part(row + 1, 2))
            Next
            Assert.AreEqual(groups(group + 2).Length, Enumerable.Range(1, part.GetLength(0) - 1).Sum(Function(row) CInt(part(row, 2))))
        Next
        CollectionAssert.AreEqual(New Double() {7, 0, 6, 1, 5, 2, 4, 3}, groups(2))
        CollectionAssert.AreEqual(New Double() {10, 14, 11, 15, 12, 16, 13, 17}, groups(3))
        Dim stacked = PlotDataUDFsReports38.StackHomogeneousTablesPrepared(parts)
        Assert.AreEqual(parts.Sum(Function(part) part.GetLength(0) - 1) + 1, stacked.GetLength(0))
    End Sub

    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")>
    Public Sub RawSturgesWorkedExampleRetainsNumericCellIdentities(culture As String)
        Dim previous = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim parts = PlotDataUDFsReports38.BuildHistogramPartsPrepared(New Double()() {New Double() {0, 1, 2, 3, 4, 5, 6, 7}}, {"A"}, "(Sturges)", False)
            CollectionAssert.AreEqual(New Object() {"Group", "BinMidpoint", "Frequency", "A", 0.875R, 2, "A", 2.625R, 2, "A", 4.375R, 2, "A", 6.125R, 2}, parts(0).Cast(Of Object)().ToArray())
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

    <TestMethod>
    Public Sub RawOneBinNormalUsesTheoreticalWidthAndUnchangedCurveCoordinates()
        Dim values As Double() = {5, 2}
        Dim partition = HistogramBinningCore.ComputeWithEdges(values, "(Scott)", False)
        Assert.AreEqual(1, partition.Bins.GetLength(0))
        Assert.IsTrue(partition.BinWidth > 1)
        Dim parts = PlotDataUDFsReports38.BuildHistogramNormalPartsPrepared(New Double()() {values}, {"A"}, "(Scott)", False)
        Dim unitCurve = HistogramBinningCore.GaussOverlayComputation(DirectCast(values.Clone(), Double()), New Double() {0, 1})
        Assert.AreEqual(101, parts(0).GetLength(0))
        For row = 0 To 99
            Assert.AreEqual(unitCurve(row, 0), CDbl(parts(0)(row + 1, 1)))
            Dim expected = unitCurve(row, 1) * partition.BinWidth
            Assert.AreEqual(expected, CDbl(parts(0)(row + 1, 2)), Math.Abs(expected) * 0.000000000000004R)
        Next
        CollectionAssert.AreEqual(New Double() {5, 2}, values)
    End Sub

    <TestMethod>
    Public Sub RawBinsSurviveUndefinedFitWhileNormalRetainsExplicitFailure()
        Dim groups As Double()() = {New Double() {4, 4, 4}}
        Dim bins = PlotDataUDFsReports38.BuildHistogramPartsPrepared(groups, {"constant"}, "(Freedman-Diaconis)", False)
        Assert.AreEqual(2, bins(0).GetLength(0)) : Assert.AreEqual(3, bins(0)(1, 2))
        Assert.ThrowsException(Of InvalidOperationException)(Sub() PlotDataUDFsReports38.BuildHistogramNormalPartsPrepared(groups, {"constant"}, "(Freedman-Diaconis)", False))
        Assert.AreEqual(0, PlotDataUDFsReports38.BuildHistogramNormalPartsPrepared(New Double()() {New Double() {4}}, {"singleton"}, "(Sturges)", False).Count)
    End Sub

    <DataTestMethod> <DataRow("(Sturges)")> <DataRow("(Doane)")> <DataRow("(Scott)")> <DataRow("(Freedman-Diaconis)")>
    Public Sub ExplicitPrettyPreparationUsesExistingDelegateContracts(rule As String)
        Dim values As Double() = {0, 1, 2, 3, 4, 5, 6, 7, 12, 15, 20, 28}
        Dim expected = PlotDataUDFsReports38.BuildHistogramPartsPrepared(New Double()() {DirectCast(values.Clone(), Double())}, {"A"}, rule, AddressOf HistogramBinningCore.HistogramBinsComputation)
        Dim actual = PlotDataUDFsReports38.BuildHistogramPartsPrepared(New Double()() {DirectCast(values.Clone(), Double())}, {"A"}, rule, True)
        CollectionAssert.AreEqual(expected(0), actual(0))
        expected = PlotDataUDFsReports38.BuildHistogramNormalPartsPrepared(New Double()() {DirectCast(values.Clone(), Double())}, {"A"}, rule, AddressOf HistogramBinningCore.HistogramBinsComputation, AddressOf HistogramBinningCore.GaussOverlayComputation)
        actual = PlotDataUDFsReports38.BuildHistogramNormalPartsPrepared(New Double()() {DirectCast(values.Clone(), Double())}, {"A"}, rule, True)
        CollectionAssert.AreEqual(expected(0), actual(0))
    End Sub
End Class
