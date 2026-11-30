Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG

''' <summary>Checks the existing Windows entry point forwards correctly to Core.</summary>
<TestClass>
Public Class CategoricalHistogramFacadeTests
    <TestMethod>
    <TestCategory("CategoricalHistogram-Compatibility")>
    Public Sub Compute_ForwardsGroupedCountsAndPlotOptions()
        Dim values As Double() = {0, 1, 2, 3, 4, 5, 6, 7}
        Dim groups As Object() = {"A", "B", "A", "B", "A", "B", "A", "B"}
        Dim options As New CategoricalHistogramOptions With {
            .PlotType = CategoricalHistogramPlotType.StackedBar,
            .BinningRule = CategoricalHistogramBinningRule.Sturges}
        Dim actual = Global.BESHStatNG.Core.CategoricalHistogramCore.Compute(values, groups, options)
        Dim expectedNames As String() = {"A", "B"}
        Dim expectedPlotValues As Double() = {0.0625R, 0.0625R, 0.0625R, 0.0625R}
        Assert.AreEqual(2, actual.GroupCount)
        Assert.AreEqual(4, actual.BinCount)
        Assert.AreEqual(2.0R, actual.BinWidth)
        CollectionAssert.AreEqual(New Double() {1.0R, 3.0R, 5.0R, 7.0R}, actual.BinMidpoints)
        For i As Integer = 0 To 1
            Assert.AreEqual(expectedNames(i), actual.Series(i).Name)
            CollectionAssert.AreEqual(expectedPlotValues, actual.Series(i).PlotValues)
        Next
    End Sub

    <TestMethod>
    <TestCategory("CategoricalHistogram-Compatibility")>
    Public Sub Compute_ForwardsMissingAndComparativeOptions()
        Dim values As Double() = {0, 1, Double.NaN, 3, 4}
        Dim groups As Object() = {"A", "B", "A", Nothing, "B"}
        Dim options As New CategoricalHistogramOptions With {
            .PlotType = CategoricalHistogramPlotType.Comparative,
            .ComparativeOrientation = CategoricalHistogramComparativeOrientation.Horizontal}
        Dim actual = Global.BESHStatNG.Core.CategoricalHistogramCore.Compute(values, groups, options)
        Assert.AreEqual(2, actual.ExcludedObservationCount)
        Assert.AreEqual(3, actual.UsableObservationCount)
        Assert.AreEqual(CategoricalHistogramComparativeOrientation.Horizontal, actual.Options.ComparativeOrientation)
        CollectionAssert.AreEqual(New Double() {50.0R, 50.0R}, actual.Series(1).PerGroupPercent)
    End Sub
End Class
