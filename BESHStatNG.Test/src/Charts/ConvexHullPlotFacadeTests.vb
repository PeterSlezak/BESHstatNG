Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Globalization
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG

''' <summary>Framework-side regression checks for the existing ConvexHullPlot public entry points.</summary>
<TestClass>
Public Class ConvexHullPlotFacadeTests
    <DataTestMethod>
    <DataRow("en-US", "number")>
    <DataRow("sk-SK", "číslo")>
    Public Sub NativeHullBindsOwnSeriesWithDistinctTypedGroupCaptions(language As String, numberCaption As String)
        Dim originalCulture = CultureInfo.CurrentCulture
        Dim originalUiCulture = CultureInfo.CurrentUICulture
        Try
            Dim culture = CultureInfo.GetCultureInfo(language)
            CultureInfo.CurrentCulture = culture
            CultureInfo.CurrentUICulture = culture
            Dim result = ConvexHullPlotCore.ComputeGrouped(
                {0.0R, 4.0R, 0.0R, 10.0R, 14.0R, 10.0R, 20.0R, 30.0R},
                {0.0R, 0.0R, 3.0R, 2.0R, 2.0R, 5.0R, 0.0R, 0.0R},
                New Object() {1.0R, 1.0R, 1.0R, "1", "1", "1", "A", "a"})
            Dim mock As New LegacyInteropChartCommandTests.NativeCommands
            ConvexHullPlotExcel.AddChart(mock.Native(Of Microsoft.Office.Interop.Excel.Worksheet)(), result,
                New ConvexHullPlotAppearance With {.ShowLegend = True, .YAxisMinimum = -1.0R})
            Dim calls = mock.Events
            Dim configured = calls.IndexOf("Axis.set_MinimumScale")
            Dim placed = calls.IndexOf("Axis.set_Crosses")
            Dim legend = calls.IndexOf("Chart.set_HasLegend")
            Assert.IsTrue(configured >= 0 AndAlso placed > configured AndAlso legend > placed,
                          "The grouped Hull configures its axes, then places bottom ticks before configuring the legend.")
            Assert.AreEqual(-1.0R, mock.AxisValues("-2:set_MinimumScale"))
            Assert.AreEqual(CDbl(Microsoft.Office.Interop.Excel.XlAxisCrosses.xlAxisCrossesMinimum), mock.AxisValues("-2:set_Crosses"))
            Assert.AreEqual(CDbl(Microsoft.Office.Interop.Excel.XlTickLabelPosition.xlTickLabelPositionLow), mock.AxisValues("-1:set_TickLabelPosition"))
            Assert.AreEqual(CDbl(Microsoft.Office.Interop.Excel.XlTickMark.xlTickMarkOutside), mock.AxisValues("-1:set_MajorTickMark"))
            Dim numeric = $"1 ({numberCaption})"
            CollectionAssert.AreEqual(New String() {numeric, numeric & " hull", "1 (text)", "1 (text) hull", "A", "a"},
                mock.Series.Select(Function(series) series.Name).ToArray())
            CollectionAssert.AreEqual(New Integer() {8, 1, 3, 2},
                New Integer() {mock.Series(0).Marker, mock.Series(2).Marker, mock.Series(4).Marker, mock.Series(5).Marker})
            LegacyInteropChartCommandTests.Bits({0.0R, 4.0R, 0.0R}, mock.Series(0).X)
            LegacyInteropChartCommandTests.Bits({0.0R, 0.0R, 3.0R}, mock.Series(0).Y)
            LegacyInteropChartCommandTests.Bits({0.0R, 4.0R, 0.0R, 0.0R}, mock.Series(1).X)
            LegacyInteropChartCommandTests.Bits({0.0R, 0.0R, 3.0R, 0.0R}, mock.Series(1).Y)
            LegacyInteropChartCommandTests.Bits({10.0R, 14.0R, 10.0R, 10.0R}, mock.Series(3).X)
            LegacyInteropChartCommandTests.Bits({2.0R, 2.0R, 5.0R, 2.0R}, mock.Series(3).Y)
            Assert.AreEqual(0, mock.Deletes)
            StringAssert.Contains(mock.Description, numeric)
            StringAssert.Contains(mock.Description, "1 (text)")
        Finally
            CultureInfo.CurrentCulture = originalCulture
            CultureInfo.CurrentUICulture = originalUiCulture
        End Try
    End Sub

    <TestMethod>
    <TestCategory("ConvexHull-Compatibility")>
    Public Sub Compute_ForwardsOptionsAndGeometry()
        Dim x As Double() = {0, 2, 2, 0}
        Dim y As Double() = {0, 0, 2, 2}
        Dim options As New ConvexHullPlotOptions With {.PaddingPercentX = 5}
        Dim actual As ConvexHullPlotResult = Global.BESHStatNG.Core.ConvexHullPlotCore.Compute(x, y, options)
        Dim expectedHullX As Double() = {-0.1R, 0.0R, 0.1R, 1.9R, 2.0R, 2.1R, 2.1R, 2.0R, 1.9R, 0.1R, 0.0R, -0.1R, -0.1R}
        Assert.AreEqual(1, actual.Groups.Length)
        Assert.AreEqual(4.3999999999999986R, actual.Groups(0).Area)
        CollectionAssert.AreEqual(expectedHullX, actual.Groups(0).ClosedHullX)
    End Sub

    <TestMethod>
    <TestCategory("ConvexHull-Compatibility")>
    Public Sub ComputeGrouped_RetainsGroupOrderAndMissingBehavior()
        Dim x As Double() = {0, 1, 2, 3}
        Dim y As Double() = {0, 1, 2, 3}
        Dim categories As Object() = {"B", "A", "B", Nothing}
        Dim actual As ConvexHullPlotResult = Global.BESHStatNG.Core.ConvexHullPlotCore.ComputeGrouped(x, y, categories)
        Assert.AreEqual(1, actual.OmittedObservationCount)
        Assert.AreEqual(2, actual.Groups.Length)
        Assert.AreEqual("B", actual.Groups(0).Name)
        Assert.AreEqual("A", actual.Groups(1).Name)
    End Sub
End Class
