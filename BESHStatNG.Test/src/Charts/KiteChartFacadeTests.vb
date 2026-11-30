Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG

''' <summary>Windows API compatibility checks without Excel automation.</summary>
<TestClass>
Public Class KiteChartFacadeTests
    <TestMethod>
    <TestCategory("Kite-Compatibility")>
    Public Sub Compute_ForwardsGeometryAndResults()
        Dim source As Double(,) = {{2, 4}, {4, 2}}
        Dim actual As KiteChartResult = Global.BESHStatNG.Core.KiteChartCore.Compute(source)
        Dim expectedHalfWidths As Double()() = {New Double() {0.0R, 0.2R, 0.4R, 0.0R}, New Double() {0.0R, 0.4R, 0.2R, 0.0R}}
        Dim expectedUpperBoundaries As Double()() = {New Double() {2.0R, 2.2R, 2.4R, 2.0R}, New Double() {1.0R, 1.4R, 1.2R, 1.0R}}
        Assert.AreEqual(4, actual.PlottedCategoryCount)
        Assert.AreEqual(2, actual.Series.Length)
        For index As Integer = 0 To actual.Series.Length - 1
            CollectionAssert.AreEqual(expectedHalfWidths(index), actual.Series(index).HalfWidths)
            CollectionAssert.AreEqual(expectedUpperBoundaries(index), actual.Series(index).UpperBoundary)
        Next
    End Sub

    <TestMethod>
    <TestCategory("Kite-Compatibility")>
    Public Sub Compute_PreservesOptionalParameterNamesAndTypes()
        Dim optionSet As New KiteChartOptions With {
            .ScaleMode = KiteScaleMode.PerSeriesMaximum,
            .ValueTransform = KiteValueTransform.SquareRoot,
            .AddZeroEndpoints = False}
        Dim actual As KiteChartResult = Global.BESHStatNG.Core.KiteChartCore.Compute(
            New Double(,) {{1, 4}, {9, 16}},
            seriesNames:=New String() {"First", "Second"},
            categoryLabels:=New String() {"before", "after"},
            options:=optionSet)
        Assert.AreEqual(2, actual.PlottedCategoryCount)
        Assert.AreEqual("First", actual.Series(0).Name)
        Assert.AreEqual("before", actual.Categories(0))
        Assert.AreEqual(KiteValueTransform.SquareRoot, actual.Options.ValueTransform)
        Assert.AreEqual(2, actual.Series.Length)
    End Sub
End Class
