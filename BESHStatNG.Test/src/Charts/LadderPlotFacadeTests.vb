Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG

''' <summary>Framework compatibility checks for the existing LadderPlot entry points.</summary>
<TestClass>
Public Class LadderPlotFacadeTests
    <TestMethod>
    <TestCategory("Ladder-Compatibility")>
    Public Sub Compute_ForwardsDTOAndJitter()
        Dim first As Double() = {2, 2, 5}
        Dim second As Double() = {4, 6, 7}
        Dim options As New LadderPlotOptions With {.HorizontalJitterFraction = 0.1R}
        Dim actual As LadderPlotResult = Global.BESHStatNG.Core.LadderPlotCore.Compute(first, second, options)
        Assert.AreEqual(3, actual.ObservationCount)
        Assert.AreEqual(1, actual.FirstCollisionGroupCount)
        Assert.AreEqual(0.9R, actual.Observations(0).FirstXPosition)
        Assert.AreEqual(7.0R, actual.MaximumValue)
        Assert.AreEqual(LadderPlotCore.FirstBaseXPosition, LadderPlot.FirstBaseXPosition)
    End Sub

    <TestMethod>
    <TestCategory("Ladder-Compatibility")>
    Public Sub ComputeWithGroups_AndLabelsForwardUnchanged()
        Dim first As Double() = {1, 2}
        Dim second As Double() = {4, 5}
        Dim labels As String() = {"row A", "row B"}
        Dim groups As String() = {"X", "Y"}
        Dim actual As LadderPlotResult = Global.BESHStatNG.Core.LadderPlotCore.ComputeWithGroups(first, second, labels, groups)
        Assert.AreEqual(2, actual.GroupCount)
        Assert.AreEqual("S:Y", actual.GroupLevels(1).GroupKey)
        Assert.AreEqual("row A", actual.Observations(0).RecordLabel)
        Assert.AreEqual("row B", Global.BESHStatNG.Core.LadderPlotCore.ComputeWithLabels(first, second, labels).Observations(1).RecordLabel)
    End Sub
End Class
