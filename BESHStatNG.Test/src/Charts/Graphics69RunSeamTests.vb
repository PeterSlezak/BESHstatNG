Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Batch30Fixtures

<TestClass>
Public Class Graphics69RunSeamTests

    Private Class RunRecorder
        Public ReadOnly Log As New List(Of String)
        Public ReadOnly OwnedStore As New List(Of Object)
        Public ReadOnly Sizes As New Dictionary(Of Object, Double())
        Public ReadOnly Deleted As New List(Of Object)
        Public AnchorBefore As Double() = {100.0R, 200.0R}
        Public AnchorAfter As Double() = {900.0R, 1200.0R}
        Public Consent As Boolean = True
        Public ConsentAsked As Integer
        Public FailCreateOrdinaryAt As Integer = -1
        Public FailCreateDetrendedAt As Integer = -1
        Public FailMoveAt As Integer = -1
        Public FailWrite As Boolean
        Public GetSizeFaultOn As Integer = -1 ' 1-based index among successfully created charts
        Public GetSizeFault As String = "throw" ' throw | short | nonfinite | nonpositive
        Public AnchorAfterFault As String = "ok" ' ok | throw | nothing | short | nonfinite
        Public ReadOnly CallbackDeleted As New List(Of Object)
        Private createdCount As Integer
        Public ReadOnly UserChart As New Object()

        Public Sub New()
            OwnedStore.Add(UserChart) ' pre-existing unrelated chart that must never be deleted
        End Sub

        Public Function Callbacks() As graphics.NormalPlotChartRun69.Callbacks
            Return New graphics.NormalPlotChartRun69.Callbacks(
                Function(i As Integer, l As Double, t As Double) As Object
                    createdCount += 1
                    If i = FailCreateOrdinaryAt Then
                        ' failure AFTER allocation: the callback owns and cleans its own object
                        Log.Add("createOrdinaryFault:" & i)
                        Dim fo As New Object()
                        OwnedStore.Add(fo) : Sizes(fo) = {480.0R, 300.0R}
                        CallbackDeleted.Add(fo)
                        Throw New InvalidOperationException("ordinary creation fault after allocation")
                    End If
                    Log.Add("createOrdinary:" & i & ":" & l & ":" & t)
                    Dim o As New Object()
                    OwnedStore.Add(o) : Sizes(o) = {480.0R, 300.0R}
                    Return o
                End Function,
                Function(i As Integer, l As Double, t As Double) As Object
                    createdCount += 1
                    If i = FailCreateDetrendedAt Then
                        Log.Add("createDetrendedFault:" & i)
                        Dim fo As New Object()
                        OwnedStore.Add(fo) : Sizes(fo) = {480.0R, 300.0R}
                        CallbackDeleted.Add(fo)
                        Throw New InvalidOperationException("detrended creation fault after ownership")
                    End If
                    Log.Add("createDetrended:" & i & ":" & l & ":" & t)
                    Dim o As New Object()
                    OwnedStore.Add(o) : Sizes(o) = {480.0R, 300.0R}
                    Return o
                End Function,
                Sub()
                    Log.Add("write")
                    If FailWrite Then Throw New InvalidOperationException("report write fault")
                End Sub,
                Function() As Boolean
                    ConsentAsked += 1 : Log.Add("consent")
                    Return Consent
                End Function,
                Function(afterWrite As Boolean) As Double()
                    Log.Add(If(afterWrite, "anchorAfter", "anchorBefore"))
                    If afterWrite Then
                        Select Case AnchorAfterFault
                            Case "throw" : Throw New InvalidOperationException("final anchor fault")
                            Case "nothing" : Return Nothing
                            Case "short" : Return New Double() {900.0R}
                            Case "nonfinite" : Return New Double() {Double.NaN, 1200.0R}
                        End Select
                    End If
                    Return If(afterWrite, AnchorAfter, AnchorBefore)
                End Function,
                Function(co As Object) As Double()
                    If createdCount = GetSizeFaultOn Then
                        Select Case GetSizeFault
                            Case "throw" : Throw New InvalidOperationException("size readback fault")
                            Case "short" : Return New Double() {1.0R}
                            Case "nonfinite" : Return New Double() {Double.NaN, 300.0R}
                            Case "nonpositive" : Return New Double() {480.0R, 0.0R}
                        End Select
                    End If
                    Return Sizes(co)
                End Function,
                Sub(co As Object, l As Double, t As Double, w As Double, h As Double)
                    Dim idx = OwnedStore.IndexOf(co)
                    Log.Add("move:" & idx & ":" & l & ":" & t & ":" & w & ":" & h)
                    If idx = FailMoveAt Then Throw New InvalidOperationException("move fault")
                End Sub,
                Sub(co As Object)
                    Log.Add("delete:" & OwnedStore.IndexOf(co))
                    Deleted.Add(co)
                End Sub)
        End Function
    End Class

    Private Class SurfaceRecorder
        Implements graphics.IDetrendedChartSurface69
        Public ReadOnly Rendered As New List(Of graphics.DetrendedNormalPlotPlan69)
        Public ReadOnly Owned As New List(Of Object)
        Public Function Render(plan As graphics.DetrendedNormalPlotPlan69, left As Double, top As Double, width As Double, height As Double) As Object Implements graphics.IDetrendedChartSurface69.Render
            Rendered.Add(plan)
            Dim o As New Object() : Owned.Add(o)
            Return o
        End Function
    End Class

    Private Shared Function RefLine(x0 As Double, y0 As Double, x1 As Double, y1 As Double) As Double(,)
        Dim m(1, 1) As Double
        m(0, 0) = x0 : m(0, 1) = y0 : m(1, 0) = x1 : m(1, 1) = y1
        Return m
    End Function

    Private Shared Function SpecFromCore(x() As Double, y() As Double, line(,) As Double, score As String, lineMethod As String) As DetrendedNormalPlotSpec68
        Return DetrendedNormalPlotSpec68.Build(DetrendedNormalPlot68.Build(NormalPlotSeriesData.Project(New NormalPlotObservationOrder(x), Nothing, y, score, line, lineMethod)))
    End Function

    Private Shared Function Plan(name As String) As graphics.DetrendedNormalPlotPlan69
        Return graphics.DetrendedNormalPlotPlan69.Build(SpecFromCore({1.0R, 2.0R, 3.0R}, {4.0R, 4.0R, 8.0R}, RefLine(1, 3, 3, 7), "Blom", "OLS"), name)
    End Function

    ' ---------- C1: dispatch route mapping, all eight flag combinations ----------

    <DataTestMethod>
    <DataRow(0, 0, 0, 0, False)><DataRow(0, 0, 1, 1, True)><DataRow(0, 1, 0, 3, True)><DataRow(0, 1, 1, 3, True)>
    <DataRow(1, 0, 0, 2, True)><DataRow(1, 0, 1, 2, True)><DataRow(1, 1, 0, 3, True)><DataRow(1, 1, 1, 3, True)>
    Public Sub RouteMappingAllEightCombinations(ordinary As Integer, detrended As Integer, descriptive As Integer, expectedRoute As Integer, expectedValid As Boolean)
        Dim s = New graphics.NormalPlotChartSelection69(ordinary = 1, detrended = 1, descriptive = 1)
        Assert.AreEqual(CType(expectedRoute, graphics.NormalPlotRoute69), s.Route)
        Assert.AreEqual(expectedValid, s.Validate() = "")
    End Sub

    <TestMethod>
    Public Sub DescriptiveOnlyRouteWritesReportAndCreatesNoCharts()
        Dim rec As New RunRecorder()
        Dim s = New graphics.NormalPlotChartSelection69(False, False, True)
        Assert.AreEqual(graphics.NormalPlotRoute69.DescriptiveOnly, s.Route)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"v"}, Nothing, rec.Callbacks())
        Assert.IsFalse(r.Declined)
        Assert.AreEqual(0, r.Created.Count) : Assert.AreEqual(0, r.Placed.Count) : Assert.AreEqual(0, r.Notices.Count)
        CollectionAssert.AreEqual({"consent", "write"}, rec.Log.ToArray()) ' no charts -> final anchor is never read
        Assert.AreEqual(1, rec.ConsentAsked)
        Assert.AreEqual(0, rec.Deleted.Count)
    End Sub

    <TestMethod>
    Public Sub DescriptiveOnlyDeclinedConsentCreatesAndWritesNothing()
        Dim rec As New RunRecorder() With {.Consent = False}
        Dim s = New graphics.NormalPlotChartSelection69(False, False, True)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"v"}, Nothing, rec.Callbacks())
        Assert.IsTrue(r.Declined)
        CollectionAssert.AreEqual({"consent"}, rec.Log.ToArray())
        Assert.AreEqual(0, r.Created.Count)
    End Sub

    ' ---------- C4: combined route ordering, placement, ownership, faults ----------

    <TestMethod>
    Public Sub CombinedBothChartsTwoVariablesCreateBeforeWriteThenMoveWith24ptStacking()
        Dim rec As New RunRecorder()
        Dim s = New graphics.NormalPlotChartSelection69(True, True, False)
        Dim plans = {Plan("a"), Plan("b")}
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a", "b"}, plans, rec.Callbacks())
        Assert.IsFalse(r.Declined)
        Assert.AreEqual(4, r.Created.Count)
        ' creation order: per variable ordinary then detrended, at the pre-write anchor (+i*24)
        CollectionAssert.AreEqual(
            {"anchorBefore", "createOrdinary:0:100:200", "createDetrended:0:100:200",
             "createOrdinary:1:100:224", "createDetrended:1:100:224",
             "anchorAfter",
             "move:1:900:1200:480:300", "move:2:900:1524:480:300", "move:3:900:1848:480:300", "move:4:900:2172:480:300"},
            rec.Log.ToArray())
        Assert.AreEqual(4, r.Placed.Count)
        Assert.AreEqual(0, rec.ConsentAsked) ' no report -> no consent prompt
        Assert.IsFalse(rec.Log.Contains("write"))
        ' created entries carry kind/order and captured dimensions
        Assert.IsFalse(r.Created(0).IsDetrended) : Assert.IsTrue(r.Created(1).IsDetrended)
        Assert.AreEqual(0, r.Created(0).VariableIndex) : Assert.AreEqual(1, r.Created(3).VariableIndex)
        Assert.AreEqual(480.0R, r.Created(0).Width) : Assert.AreEqual(300.0R, r.Created(0).Height)
        Assert.AreEqual(0, r.Notices.Count)
    End Sub

    <TestMethod>
    Public Sub CombinedWithDescriptiveAsksConsentFirstThenWritesThenMoves()
        Dim rec As New RunRecorder()
        Dim s = New graphics.NormalPlotChartSelection69(True, True, True)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a"}, {Plan("a")}, rec.Callbacks())
        Assert.IsFalse(r.Declined)
        CollectionAssert.AreEqual(
            {"consent", "anchorBefore", "createOrdinary:0:100:200", "createDetrended:0:100:200", "write", "anchorAfter",
             "move:1:900:1200:480:300", "move:2:900:1524:480:300"},
            rec.Log.ToArray())
        Assert.AreEqual(2, r.Created.Count) : Assert.AreEqual(2, r.Placed.Count)
    End Sub

    <TestMethod>
    Public Sub DeclinedConsentCreatesAndWritesNothing()
        Dim rec As New RunRecorder() With {.Consent = False}
        Dim s = New graphics.NormalPlotChartSelection69(True, True, True)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a"}, {Plan("a")}, rec.Callbacks())
        Assert.IsTrue(r.Declined)
        CollectionAssert.AreEqual({"consent"}, rec.Log.ToArray())
        Assert.AreEqual(0, r.Created.Count) : Assert.AreEqual(0, rec.Deleted.Count)
    End Sub

    <TestMethod>
    Public Sub CreationFaultAfterOwnershipKeepsOtherValidOutputs()
        Dim rec As New RunRecorder() With {.FailCreateDetrendedAt = 1}
        Dim s = New graphics.NormalPlotChartSelection69(True, True, False)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a", "b"}, {Plan("a"), Plan("b")}, rec.Callbacks())
        Assert.IsFalse(r.Declined)
        Assert.AreEqual(3, r.Created.Count) : Assert.AreEqual(3, r.Placed.Count)
        Assert.AreEqual(1, r.Notices.Count)
        Assert.IsTrue(r.Notices(0).Contains("b") AndAlso r.Notices(0).Contains("Detrended"))
        Assert.AreEqual(0, rec.Deleted.Count) ' the create callback owns its own incomplete cleanup
        Assert.IsTrue(rec.Log.Contains("createDetrendedFault:1"))
    End Sub

    <TestMethod>
    Public Sub WriteFailureDeletesOnlyProvisionalChartsAndRethrows()
        Dim rec As New RunRecorder() With {.FailWrite = True}
        Dim s = New graphics.NormalPlotChartSelection69(True, False, True)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.NormalPlotChartRun69.Execute(s, {"a"}, Nothing, rec.Callbacks()))
        Assert.AreEqual(1, rec.Deleted.Count)
        Assert.AreNotSame(rec.UserChart, rec.Deleted(0)) ' never the pre-existing user chart
        Assert.AreEqual(0, rec.Log.FindAll(Function(x) x.StartsWith("move")).Count)
    End Sub

    <TestMethod>
    Public Sub MoveFailureDeletesOnlyTheIncompleteChartAndPreservesTheRest()
        Dim rec As New RunRecorder() With {.FailMoveAt = 1}
        Dim s = New graphics.NormalPlotChartSelection69(True, False, False)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a", "b"}, Nothing, rec.Callbacks())
        Assert.IsFalse(r.Declined)
        Assert.AreEqual(2, r.Created.Count) : Assert.AreEqual(1, r.Placed.Count)
        Assert.AreEqual(1, rec.Deleted.Count)
        Assert.AreNotSame(rec.UserChart, rec.Deleted(0))
        Assert.AreEqual(1, r.Notices.Count)
        Assert.IsTrue(r.Notices(0).Contains("placement"))
    End Sub

    <TestMethod>
    Public Sub UnavailableDetrendedPlanSkipsOnlyThatChartWithDiagnostic()
        Dim rec As New RunRecorder()
        Dim unavailable = graphics.DetrendedNormalPlotPlan69.Build(SpecFromCore({2.0R, 2.0R, 2.0R}, {1, 2, 3}, RefLine(2, 0, 2, 1), "Blom", "OLS"), "b")
        Assert.IsFalse(unavailable.Available)
        Dim s = New graphics.NormalPlotChartSelection69(True, True, False)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a", "b"}, {Plan("a"), unavailable}, rec.Callbacks())
        Assert.AreEqual(3, r.Created.Count) ' ordinary a, detrended a, ordinary b
        Assert.IsTrue(r.Created(1).IsDetrended)
        Assert.AreEqual(1, r.Notices.Count)
        Assert.IsTrue(r.Notices(0).Contains("b") AndAlso r.Notices(0).Contains(unavailable.Diagnostic))
        Assert.AreEqual(3, r.Placed.Count)
    End Sub

    <TestMethod>
    Public Sub RepeatedInvocationsAreIndependentAndNeverTouchExistingObjects()
        Dim rec As New RunRecorder()
        Dim s = New graphics.NormalPlotChartSelection69(True, True, False)
        Dim r1 = graphics.NormalPlotChartRun69.Execute(s, {"a"}, {Plan("a")}, rec.Callbacks())
        Dim logAfterFirst = rec.Log.ToList()
        Dim r2 = graphics.NormalPlotChartRun69.Execute(s, {"a"}, {Plan("a")}, rec.Callbacks())
        Assert.AreEqual(2, r1.Created.Count) : Assert.AreEqual(2, r2.Created.Count)
        CollectionAssert.AreEqual(logAfterFirst, rec.Log.Take(logAfterFirst.Count).ToArray())
        Assert.AreEqual(2 * logAfterFirst.Count, rec.Log.Count)
        Assert.AreEqual(0, rec.Deleted.Count)
        Assert.IsFalse(rec.Deleted.Contains(rec.UserChart))
    End Sub

    ' ---------- C4 exception-safety: post-allocation faults, size readback, final anchor ----------

    <TestMethod>
    Public Sub OrdinaryCreationFaultAfterAllocationIsCallbackOwnedAndNotDoubleDeleted()
        Dim rec As New RunRecorder() With {.FailCreateOrdinaryAt = 0}
        Dim s = New graphics.NormalPlotChartSelection69(True, True, False)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a"}, {Plan("a")}, rec.Callbacks())
        Assert.IsFalse(r.Declined)
        Assert.AreEqual(1, r.Created.Count) ' only the detrended chart survived
        Assert.IsTrue(r.Created(0).IsDetrended)
        Assert.AreEqual(1, r.Placed.Count)
        Assert.AreEqual(1, rec.CallbackDeleted.Count) ' the callback cleaned its own incomplete chart
        Assert.AreEqual(0, rec.Deleted.Count) ' the run never double-deletes a callback-owned fault
        Assert.AreEqual(1, r.Notices.Count)
        Assert.IsTrue(r.Notices(0).Contains("a") AndAlso r.Notices(0).Contains("Normal Q-Q Plot") AndAlso Not r.Notices(0).Contains("Detrended"))
        Assert.IsTrue(rec.Log.Contains("createOrdinaryFault:0"))
    End Sub

    <DataTestMethod>
    <DataRow("throw")><DataRow("short")><DataRow("nonfinite")><DataRow("nonpositive")>
    Public Sub SizeReadbackFaultAfterOrdinaryCreationDeletesOwnedChartOnce(fault As String)
        Dim rec As New RunRecorder() With {.GetSizeFaultOn = 1, .GetSizeFault = fault}
        Dim s = New graphics.NormalPlotChartSelection69(True, True, False)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a"}, {Plan("a")}, rec.Callbacks())
        Assert.AreEqual(1, r.Created.Count) ' detrended only
        Assert.IsTrue(r.Created(0).IsDetrended)
        Assert.AreEqual(1, r.Placed.Count)
        Assert.AreEqual(1, rec.Deleted.Count) ' the allocated ordinary chart is released exactly once
        Assert.AreNotSame(rec.UserChart, rec.Deleted(0))
        Assert.AreEqual(1, r.Notices.Count)
        Assert.IsTrue(r.Notices(0).Contains("size readback"), r.Notices(0))
    End Sub

    <TestMethod>
    Public Sub MalformedSizeOnDetrendedDeletesOnlyThatChartAndKeepsOrdinary()
        Dim rec As New RunRecorder() With {.GetSizeFaultOn = 2, .GetSizeFault = "short"}
        Dim s = New graphics.NormalPlotChartSelection69(True, True, False)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a"}, {Plan("a")}, rec.Callbacks())
        Assert.AreEqual(1, r.Created.Count)
        Assert.IsFalse(r.Created(0).IsDetrended)
        Assert.AreEqual(1, r.Placed.Count)
        Assert.AreEqual(1, rec.Deleted.Count)
        Assert.AreNotSame(rec.UserChart, rec.Deleted(0))
        Assert.IsTrue(r.Notices(0).Contains("Detrended"))
    End Sub

    <TestMethod>
    Public Sub FinalAnchorThrowRemovesAllProvisionalChartsAndKeepsWrittenTable()
        Dim rec As New RunRecorder() With {.AnchorAfterFault = "throw"}
        Dim s = New graphics.NormalPlotChartSelection69(True, True, True)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a"}, {Plan("a")}, rec.Callbacks()) ' must not throw
        Assert.IsFalse(r.Declined)
        Assert.AreEqual(2, r.Created.Count)
        Assert.AreEqual(0, r.Placed.Count)
        Assert.AreEqual(2, rec.Deleted.Count)
        Assert.IsFalse(rec.Deleted.Contains(rec.UserChart))
        Assert.IsTrue(rec.Log.Contains("write")) ' the report table was written and preserved
        Assert.AreEqual(1, r.Notices.Count)
        Assert.IsTrue(r.Notices(0).Contains("placement"), r.Notices(0))
        Assert.AreEqual(0, rec.Log.FindAll(Function(x) x.StartsWith("move")).Count)
    End Sub

    <DataTestMethod>
    <DataRow("nothing")><DataRow("short")><DataRow("nonfinite")>
    Public Sub MalformedFinalAnchorRemovesProvisionalChartsWithoutThrowing(fault As String)
        Dim rec As New RunRecorder() With {.AnchorAfterFault = fault}
        Dim s = New graphics.NormalPlotChartSelection69(True, False, False)
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"a", "b"}, Nothing, rec.Callbacks())
        Assert.AreEqual(2, r.Created.Count) : Assert.AreEqual(0, r.Placed.Count)
        Assert.AreEqual(2, rec.Deleted.Count)
        Assert.IsFalse(rec.Deleted.Contains(rec.UserChart))
        Assert.AreEqual(1, r.Notices.Count)
        Assert.IsTrue(r.Notices(0).Contains("placement"), r.Notices(0))
    End Sub

    <TestMethod>
    Public Sub NoChartRouteNeverReadsTheFinalAnchor()
        Dim rec As New RunRecorder()
        Dim unavailable = graphics.DetrendedNormalPlotPlan69.Build(SpecFromCore({2.0R, 2.0R, 2.0R}, {1, 2, 3}, RefLine(2, 0, 2, 1), "Blom", "OLS"), "b")
        Dim s = New graphics.NormalPlotChartSelection69(False, True, False) ' detrended-only, plan unavailable -> zero charts
        Dim r = graphics.NormalPlotChartRun69.Execute(s, {"b"}, {unavailable}, rec.Callbacks())
        Assert.AreEqual(0, r.Created.Count) : Assert.AreEqual(0, r.Placed.Count)
        Assert.AreEqual(0, rec.Deleted.Count)
        Assert.AreEqual(1, r.Notices.Count)
        Assert.AreEqual(0, rec.Log.FindAll(Function(x) x = "anchorAfter").Count) ' final anchor never read without charts
        Assert.AreEqual(1, rec.Log.FindAll(Function(x) x = "anchorBefore").Count) ' pre-write anchor still read once
    End Sub

    ' ---------- C2: one spec/plan per selected variable ----------

    <TestMethod>
    Public Sub BuildPlansOnceBuildsSpecExactlyOncePerSelectedVariableIncludingUnavailable()
        Dim np0 As New graphics.NormalPlot({4.0R, 1, 4, 2, 1}, "v0")
        Dim np1 As New graphics.NormalPlot({2.0R, 2.0R, 2.0R}, "v1")
        Dim np2 As New graphics.NormalPlot({3.0R, 1, 2}, "v2")
        np0.compute("Blom") : np0.computeRefLIne("OLS")
        np1.compute("Blom") ' no reference line yet -> detrended spec unavailable, still built once
        np2.compute("Blom") : np2.computeRefLIne("OLS")
        Dim list As New List(Of graphics.NormalPlot) From {np0, np1, np2}
        Dim plans = graphics.DetrendedNormalPlotChart69.BuildPlansOnce(list, {"v0", "v1", "v2"}, True)
        Assert.AreEqual(3, plans.Length)
        Assert.IsTrue(plans(0).Available) : Assert.IsFalse(plans(1).Available) : Assert.IsTrue(plans(2).Available)
        Assert.AreEqual(1, np0.DetrendedSpecBuildCount)
        Assert.AreEqual(1, np1.DetrendedSpecBuildCount)
        Assert.AreEqual(1, np2.DetrendedSpecBuildCount)
        ' unselected: nothing is built
        Dim plansNone = graphics.DetrendedNormalPlotChart69.BuildPlansOnce(list, {"v0", "v1", "v2"}, False)
        Assert.IsTrue(plansNone.All(Function(p) p Is Nothing))
        Assert.AreEqual(1, np0.DetrendedSpecBuildCount) ' unchanged
    End Sub

    <TestMethod>
    Public Sub RendererReceivesTheExactPreparedPlan()
        Dim np As New graphics.NormalPlot({4.0R, 1, 4, 2, 1}, "v")
        np.compute("Blom") : np.computeRefLIne("OLS")
        Dim plan = graphics.DetrendedNormalPlotChart69.BuildPlansOnce(New List(Of graphics.NormalPlot) From {np}, {"v"}, True)(0)
        Dim rec As New SurfaceRecorder()
        Dim owned = graphics.DetrendedNormalPlotChart69.RenderDetrendedChart(rec, plan, 12.5, 40.25)
        Assert.AreSame(rec.Owned(0), owned)
        Assert.AreSame(plan, rec.Rendered(0))
        Assert.AreEqual(1, np.DetrendedSpecBuildCount)
    End Sub

    ' ---------- C3: axis scale validation/enclosure correction in the 69 plan only ----------

    <TestMethod>
    Public Sub LegacyScalerCharacterizationShowsNonEnclosingOutputs()
        ' Documents the unchanged legacy helper behavior that the 69 plan must correct.
        Dim pos = Global.BESHStatNG.Core.ChartAxisScalingCore.Compute(9.99R, 19.99R)
        Assert.IsTrue(pos.Min > 9.99R, "legacy scale clips 9.99 (expected characterization)")
        Dim neg = Global.BESHStatNG.Core.ChartAxisScalingCore.Compute(-19.99R, -9.99R)
        Assert.IsTrue(neg.Max < -9.99R, "legacy scale clips -9.99 (expected characterization)")
    End Sub

    <TestMethod>
    Public Sub PlanCorrectsNonEnclosingPositiveXScaleAndCoversZeroLine()
        Dim plan = graphics.DetrendedNormalPlotPlan69.Build(SpecFromCore({9.99R, 12.5R, 19.99R}, {1.0R, 2.0R, 3.0R}, RefLine(9.99R, 0, 19.99R, 10), "Blom", "OLS"), "e")
        Assert.IsTrue(plan.Available, plan.Diagnostic)
        Assert.IsTrue(plan.XScale.Min <= 9.99R AndAlso plan.XScale.Max >= 19.99R AndAlso plan.XScale.Scale > 0 AndAlso plan.XScale.Max > plan.XScale.Min)
        EqualBits({9.99R, 19.99R}, plan.ZeroLineX)
        Assert.IsTrue(plan.XScale.Min <= plan.ZeroLineX(0) AndAlso plan.XScale.Max >= plan.ZeroLineX(1))
        EqualBits({9.99R, 12.5R, 19.99R}, plan.SeriesX)
    End Sub

    <TestMethod>
    Public Sub PlanCorrectsNonEnclosingNegativeXScale()
        Dim plan = graphics.DetrendedNormalPlotPlan69.Build(SpecFromCore({-19.99R, -12.5R, -9.99R}, {1.0R, 2.0R, 3.0R}, RefLine(-19.99R, 0, -9.99R, 10), "Blom", "OLS"), "e")
        Assert.IsTrue(plan.Available, plan.Diagnostic)
        Assert.IsTrue(plan.XScale.Min <= -19.99R AndAlso plan.XScale.Max >= -9.99R AndAlso plan.XScale.Scale > 0 AndAlso plan.XScale.Max > plan.XScale.Min)
    End Sub

    <TestMethod>
    Public Sub PlanYScaleEnclosesZeroAndAllDeltasForSignedAndAllZeroResiduals()
        Dim example = graphics.DetrendedNormalPlotPlan69.Build(SpecFromCore({1.0R, 2.0R, 3.0R}, {4.0R, 4.0R, 8.0R}, RefLine(1, 3, 3, 7), "Blom", "OLS"), "e")
        EqualBits({1, -1, 1}, example.SeriesY)
        Assert.IsTrue(example.YScale.Min <= -1 AndAlso example.YScale.Max >= 1 AndAlso example.YScale.Min <= 0 AndAlso example.YScale.Max >= 0 AndAlso example.YScale.Max > example.YScale.Min AndAlso example.YScale.Scale > 0)
        Dim zeroPlan = graphics.DetrendedNormalPlotPlan69.Build(SpecFromCore({1.0R, 2.0R, 3.0R}, {3.0R, 5.0R, 7.0R}, RefLine(1, 3, 3, 7), "Blom", "OLS"), "z")
        EqualBits({0, 0, 0}, zeroPlan.SeriesY)
        Assert.IsTrue(zeroPlan.YScale.Min <= 0 AndAlso zeroPlan.YScale.Max >= 0 AndAlso zeroPlan.YScale.Max > zeroPlan.YScale.Min AndAlso zeroPlan.YScale.Scale > 0)
        EqualBits({0, 0}, zeroPlan.ZeroLineY)
        Assert.IsTrue(zeroPlan.YScale.Min <= 0 AndAlso zeroPlan.YScale.Max >= 0)
    End Sub

    <TestMethod>
    Public Sub BuildScaleExtremeFiniteSpanStaysFiniteAndEnclosing()
        Dim s = graphics.DetrendedNormalPlotPlan69.BuildScale(-1.7E+308, 1.7E+308)
        Assert.IsNotNull(s)
        Assert.IsTrue(Not Double.IsNaN(s.Min) AndAlso Not Double.IsInfinity(s.Min) AndAlso Not Double.IsNaN(s.Max) AndAlso Not Double.IsInfinity(s.Max))
        Assert.IsTrue(s.Min <= -1.7E+308 AndAlso s.Max >= 1.7E+308 AndAlso s.Max > s.Min AndAlso s.Scale > 0 AndAlso Not Double.IsInfinity(s.Scale))
    End Sub

    <TestMethod>
    Public Sub BuildScaleUnavailableOnNonfiniteExtentAndRetainsLegacyWhenEnclosing()
        Assert.IsNull(graphics.DetrendedNormalPlotPlan69.BuildScale(Double.NaN, 1.0R))
        Assert.IsNull(graphics.DetrendedNormalPlotPlan69.BuildScale(0.0R, Double.PositiveInfinity))
        Dim legacy = Global.BESHStatNG.Core.ChartAxisScalingCore.Compute(0.0R, 10.0R)
        Assert.IsTrue(graphics.DetrendedNormalPlotPlan69.ScaleEncloses(legacy, 0.0R, 10.0R))
        Dim kept = graphics.DetrendedNormalPlotPlan69.BuildScale(0.0R, 10.0R)
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(legacy.Min), BitConverter.DoubleToInt64Bits(kept.Min))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(legacy.Max), BitConverter.DoubleToInt64Bits(kept.Max))
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(legacy.Scale), BitConverter.DoubleToInt64Bits(kept.Scale))
        ' the reproduced clipping cases are corrected to enclosing scales
        Dim pos = graphics.DetrendedNormalPlotPlan69.BuildScale(9.99R, 19.99R)
        Assert.IsTrue(pos.Min <= 9.99R AndAlso pos.Max >= 19.99R AndAlso pos.Scale > 0)
        Dim neg = graphics.DetrendedNormalPlotPlan69.BuildScale(-19.99R, -9.99R)
        Assert.IsTrue(neg.Min <= -19.99R AndAlso neg.Max >= -9.99R AndAlso neg.Scale > 0)
    End Sub
End Class
