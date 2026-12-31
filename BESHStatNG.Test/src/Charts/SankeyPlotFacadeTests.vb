Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Globalization
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common

''' <summary>Windows-host API forwarder checks; calculation tests live in Core.Tests.</summary>
<TestClass>
Public Class SankeyPlotFacadeTests
    <TestMethod>
    Public Sub RawDialogCellsAndNativeFreeformRouteUseSharedSankeyRules()
        Dim previous As CultureInfo = CultureInfo.CurrentCulture
        Try
            For Each language As String In {"en-US", "sk-SK"}
                Dim slovak = language = "sk-SK"
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(language)
                Dim raw(,) As Object = {{"1,5"}, {"0,5"}, {1000.0R}, {0}, {Nothing}}
                Dim weights = Ui01SankeyPlot.ReadSankeyWeights(raw, 8, 4, slovak)
                CollectionAssert.AreEqual(New Double() {1.5R, 0.5R, 1000.0R, 0.0R}, weights.Take(4).ToArray())
                Assert.IsTrue(Double.IsNaN(weights(4)))
                For Each invalid In {"1,000", "1.000", "1,2,3", "1e-400"}
                    Dim fault = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                        Sub() Ui01SankeyPlot.ReadSankeyWeights(New Object(,) {{invalid}}, 8, 4, slovak))
                    StringAssert.Contains(fault.Message, "D8")
                Next
                Dim stageFault = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                    Sub() SankeyWorksheetConversion.ReadStage("1,5", SankeyWorksheetRole.SourceStage, 8, 4, slovak))
                StringAssert.Contains(stageFault.Message, "D8")
                Assert.AreEqual(20, SankeyWorksheetConversion.ReadStage("2e1", SankeyWorksheetRole.TargetStage, 8, 5, slovak))
                Dim categories(,) As Object = {{"1,5", "T"}, {15.0R, "T"}, {1.5R, "T"}}
                Ui01SankeyPlot.AdmitCategories(categories, 8, 1, SankeyWorksheetRole.StagedCategory, slovak)
                Dim admitted = SankeyPlotCore.ComputeStaged(categories)
                Assert.AreEqual(3, admitted.NodeCount)
                CollectionAssert.AreEquivalent(New Double() {2, 1}, admitted.Links.Select(Function(l) l.Value).ToArray())
                Dim ambiguous(,) As Object = {{"1,000", "T"}}
                Dim categoryFault = Assert.ThrowsException(Of SpreadsheetInputValidationException)(
                    Sub() Ui01SankeyPlot.AdmitCategories(ambiguous, 8, 1, SankeyWorksheetRole.StagedCategory, slovak))
                StringAssert.Contains(categoryFault.Message, "A8")
            Next

            Dim paths(,) As Object = {{"A", Nothing, "C"}, {"D", "B", "E"}}
            Dim graph = SankeyPlotCore.ComputeStaged(paths, {8.0R, 2.0R}, options:=New SankeyPlotOptions With {
                .ConnectAcrossMissingStages = True, .NodeOrder = SankeyNodeOrderMode.FirstAppearance})
            Dim a = graph.Nodes.Single(Function(n) n.Label = "A")
            Dim b = graph.Nodes.Single(Function(n) n.Label = "B")
            Dim c = graph.Nodes.Single(Function(n) n.Label = "C")
            Dim link = graph.Links.Single(Function(l) l.Value = 8.0R)
            Dim route = SankeyMeasuredGeometryCore.SankeyRibbonRoute(a, c, link, {40, 350, 660},
                SankeyMeasuredGeometryCore.SankeyNodeCeilings(graph), 18, 0.5R, 20, 300, 0.75R, 0.5R)
            Assert.AreEqual(3, route.Length)
            Assert.IsTrue(route(1).SourceX < 340.625R AndAlso route(1).TargetX > 359.375R)
            Assert.IsTrue(route(1).TargetBottom + 0.625R < 20 + 300 * b.Y)
            Assert.AreEqual(8 * graph.WeightScale * 300, route(1).TargetBottom - route(1).TargetTop, 0.000000000001R)
            Console.WriteLine("Windows point geometry: slab x={0:R}..{1:R}, lower edge={2:R}, B top={3:R}",
                route(1).SourceX, route(1).TargetX, route(1).TargetBottom, 20 + 300 * b.Y)
        Finally
            CultureInfo.CurrentCulture = previous
        End Try
    End Sub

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
