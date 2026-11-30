Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG

''' <summary>Framework-side regression checks for the existing ConvexHullPlot public entry points.</summary>
<TestClass>
Public Class ConvexHullPlotFacadeTests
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
