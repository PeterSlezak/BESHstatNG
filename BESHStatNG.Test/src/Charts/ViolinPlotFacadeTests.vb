Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG

''' <summary>Framework integration checks for the existing violin calculation entry point.</summary>
<TestClass>
Public Class ViolinPlotFacadeTests
    <TestMethod>
    <TestCategory("Violin-Compatibility")>
    Public Sub Compute_ForwardsGroupingAndNumericalOptions()
        Dim values As Double() = {1, 2, 4, 3, 8}
        Dim groups As Object() = {"B", "A", "B", "A", "B"}
        Dim options As New ViolinPlotOptions With {
            .BandwidthRule = ViolinBandwidthRule.Manual, .ManualBandwidth = 0.7R,
            .GridPoints = 64, .ScaleMode = ViolinScaleMode.Count}
        Dim actual As ViolinPlotResult = Global.BESHStatNG.Core.ViolinPlotCore.Compute(values, groups, options)
        Dim expectedHalfWidths As Double() = {
            0.3999999675291841R, 0.39503204725982383R, 0.38045637874768345R, 0.35737057259443944R,
            0.32745780316825673R, 0.29280235317940068R, 0.25567648417547939R, 0.21833251549123747R,
            0.18282967968350694R, 0.15091555743171781R, 0.12396916987602098R, 0.103000034250084R,
            0.088687301223195375R, 0.081437313238995238R, 0.081437313239016096R, 0.088687301223292214R,
            0.10300003425041175R, 0.12396916987708057R, 0.15091555743505256R, 0.18282967969373987R,
            0.21833251552185604R, 0.25567648426481526R, 0.29280235343357192R, 0.32745780387341122R,
            0.35737057450209408R, 0.38045638378005947R, 0.39503206020488846R, 0.40000000000000008R,
            0.39497258342122743R, 0.38031432626193651R, 0.35709350307935445R, 0.32695072660771479R,
            0.29190604004294357R, 0.2541354803736493R, 0.2157510369278364R, 0.17861431457155641R,
            0.14420540696663089R, 0.11355692224977512R, 0.087251521997442918R, 0.065472063501520072R,
            0.048087883985981725R, 0.034759237312942198R, 0.025043723693151429R, 0.018492465733065847R,
            0.014728336577549236R, 0.013502519482780176R, 0.014728336568376023R, 0.018492465702775674R,
            0.025043723603914499R, 0.034759237058799949R, 0.048087883280835589R, 0.065472061593867537R,
            0.087251516965067596R, 0.11355690930471045R, 0.14420537449581503R, 0.17861423514970312R,
            0.2157508474996202R, 0.25413503981152546R, 0.29190504090033259R, 0.3269485170485194R,
            0.35708873831269161R, 0.38030430700601092R, 0.39495203932035117R, 0.39995892319618004R}
        Assert.AreEqual(2, actual.GroupCount)
        Assert.AreEqual("B", actual.Series(0).Name)
        Assert.AreEqual("A", actual.Series(1).Name)
        Assert.AreEqual(0.7R, actual.Series(0).Bandwidth)
        CollectionAssert.AreEqual(expectedHalfWidths, actual.Series(0).ScaledHalfWidths)
    End Sub

    <TestMethod>
    <TestCategory("Violin-Compatibility")>
    Public Sub Compute_ForwarderPreservesMissingRowBehavior()
        Dim values As Double() = {1, Double.NaN, 5, 7}
        Dim groups As Object() = {"A", "A", Nothing, "B"}
        Dim actual As ViolinPlotResult = Global.BESHStatNG.Core.ViolinPlotCore.Compute(values, groups)
        Assert.AreEqual(2, actual.ExcludedObservationCount)
        Assert.AreEqual(2, actual.UsableObservationCount)
        Assert.AreEqual(2, actual.GroupCount)
    End Sub
End Class
