Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG

''' <summary>Windows-host API forwarder checks; calculation tests live in Core.Tests.</summary>
<TestClass>
Public Class SankeyPlotFacadeTests
    <TestMethod>
    <TestCategory("Sankey-Compatibility")>
    Public Sub Compute_ReturnsCoreOwnedTypesAndMatchingLayout()
        Dim sources As String() = {"A", "A", "B"}
        Dim targets As String() = {"B", "B", "C"}
        Dim weights As Double() = {2, 3, 1}
        Dim expectedValues As Double() = {5.0R, 1.0R}
        Dim expectedSourceTops As Double() = {0.0R, 0.4R}
        Dim actual As SankeyPlotResult = Global.BESHStatNG.Core.SankeyPlotCore.Compute(sources, targets, weights)
        Assert.AreEqual(3, actual.NodeCount)
        Assert.AreEqual(2, actual.LinkCount)
        Assert.AreEqual(3, actual.StageCount)
        Assert.AreEqual(0.2R, actual.WeightScale)
        For i As Integer = 0 To actual.Links.Length - 1
            Assert.AreEqual(expectedValues(i), actual.Links(i).Value)
            Assert.AreEqual(expectedSourceTops(i), actual.Links(i).SourceTop)
        Next
    End Sub

    <TestMethod>
    <TestCategory("Sankey-Compatibility")>
    Public Sub ComputeStaged_OptionsAndStagesForwarded()
        Dim stages As Object(,) = {{"A", Nothing, "C"}, {"A", "B", "C"}}
        Dim options As New SankeyPlotOptions With {.ConnectAcrossMissingStages = True,
                                                   .NodeOrder = SankeyNodeOrderMode.FirstAppearance}
        Dim names As String() = {"Before", "Middle", "After"}
        Dim actual As SankeyPlotResult = Global.BESHStatNG.Core.SankeyPlotCore.ComputeStaged(stages, stageNames:=names, options:=options)
        Assert.AreEqual(3, actual.LinkCount)
        Assert.AreEqual(3, actual.RawLinkCount)
        Assert.AreEqual(2, actual.UsableObservationCount)
        CollectionAssert.AreEqual(names, actual.StageNames)
    End Sub
End Class
