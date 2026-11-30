Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common
Imports StatisticalPlotReferenceFixtures

<TestClass>
Public Class DetrendedNormalChartDetrendedAdapterTests

    Private Class DetrendedChartRecorder
        Implements graphics.IDetrendedChartSurface
        Public ReadOnly Rendered As New List(Of graphics.DetrendedNormalPlotPlan)
        Public ReadOnly Lefts As New List(Of Double)
        Public ReadOnly Tops As New List(Of Double)
        Public ReadOnly Widths As New List(Of Double)
        Public ReadOnly Heights As New List(Of Double)
        Public ReadOnly Owned As New List(Of Object)

        Public Function Render(plan As graphics.DetrendedNormalPlotPlan, left As Double, top As Double, width As Double, height As Double) As Object Implements graphics.IDetrendedChartSurface.Render
            Rendered.Add(plan) : Lefts.Add(left) : Tops.Add(top) : Widths.Add(width) : Heights.Add(height)
            Dim handle As New Object()
            Owned.Add(handle)
            Return handle
        End Function
    End Class

    Private Shared Function RefLine(x0 As Double, y0 As Double, x1 As Double, y1 As Double) As Double(,)
        Dim m(1, 1) As Double
        m(0, 0) = x0 : m(0, 1) = y0 : m(1, 0) = x1 : m(1, 1) = y1
        Return m
    End Function

    Private Shared Function SpecFromCore(x() As Double, y() As Double, line(,) As Double, score As String, lineMethod As String) As DetrendedNormalPlotSpec
        Return DetrendedNormalPlotSpec.Build(DetrendedNormalPlot.Build(NormalPlotSeriesData.Project(New NormalPlotObservationOrder(x), Nothing, y, score, line, lineMethod)))
    End Function

    <DataTestMethod>
    <DataRow("Blom", "SPSS")><DataRow("Blom", "OLS")><DataRow("Blom", "R")>
    <DataRow("Rankit", "SPSS")><DataRow("Rankit", "OLS")><DataRow("Rankit", "R")>
    <DataRow("Van Der Waerden", "SPSS")><DataRow("Van Der Waerden", "OLS")><DataRow("Van Der Waerden", "R")>
    Public Sub WindowsRouteAllNineCombinationsMatchDetrendedSpecAndStoredLine(method As String, line As String)
        Dim values = {4.0, 1, 4, 2, 1}
        Dim np As New graphics.NormalPlot(values, "v1")
        np.compute(method) : np.computeRefLIne(line)

        ' The Windows route builds the reviewed 68 spec from the completed legacy snapshot;
        ' no second score/line computation happens (identical to core Build of the same snapshot).
        Dim spec = np.DetrendedSpec()
        Dim coreSpec = DetrendedNormalPlotSpec.Build(DetrendedNormalPlot.Build(np.PlotSeries()))
        Assert.IsTrue(spec.Available, spec.Diagnostic)
        EqualBits(coreSpec.X, spec.X) : EqualBits(coreSpec.Delta, spec.Delta)
        CollectionAssert.AreEqual(np.PlotSeries().SortedToSource, spec.SourceOrdinals)
        Assert.AreEqual(method, spec.ScoreMethod) : Assert.AreEqual(line, spec.LineMethod)
        EqualBits({spec.X(0), spec.X(spec.X.Length - 1)}, spec.ZeroLineX)
        EqualBits({0, 0}, spec.ZeroLineY)

        ' Independent residual check against the actual stored line endpoints (68 convention,
        ' endpoints reuse the stored y exactly).
        Dim series = np.PlotSeries(), rl = series.ReferenceLine
        Dim x0 = rl(0, 0), x1 = rl(1, 0), y0 = rl(0, 1), y1 = rl(1, 1), dx = x1 - x0, dy = y1 - y0
        For i As Integer = 0 To series.X.Length - 1
            Dim expectedRef As Double
            If series.X(i) = x0 Then
                expectedRef = y0
            ElseIf series.X(i) = x1 Then
                expectedRef = y1
            Else
                expectedRef = y0 + dy * ((series.X(i) - x0) / dx)
            End If
            Dim expectedDelta = series.Y(i) - expectedRef
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(expectedDelta), BitConverter.DoubleToInt64Bits(spec.Delta(i)), "slot " & i)
        Next

        ' The pure plan carries the same copied points and a finite axis range that includes
        ' zero and every delta.
        Dim plan = np.DetrendedPlan()
        Assert.IsTrue(plan.Available, plan.Diagnostic)
        EqualBits(spec.X, plan.SeriesX) : EqualBits(spec.Delta, plan.SeriesY)
        EqualBits(spec.ZeroLineX, plan.ZeroLineX) : EqualBits(spec.ZeroLineY, plan.ZeroLineY)
        Assert.AreEqual("Detrended Normal Q-Q Plot", plan.ChartTitle)
        Assert.IsTrue(plan.ChartSubtitle.Contains("v1"))
        Assert.IsTrue(plan.ChartSubtitle.Contains(method))
        Assert.IsTrue(plan.ChartSubtitle.Contains(line))
        Assert.AreEqual("Observed: v1", plan.XAxisTitle)
        Assert.IsTrue(plan.YAxisTitle.Contains("Deviation from normal"))
        Assert.IsTrue(Not Double.IsNaN(plan.XScale.Min) AndAlso Not Double.IsInfinity(plan.XScale.Min))
        Assert.IsTrue(Not Double.IsNaN(plan.XScale.Max) AndAlso Not Double.IsInfinity(plan.XScale.Max))
        Assert.IsTrue(Not Double.IsNaN(plan.YScale.Min) AndAlso Not Double.IsInfinity(plan.YScale.Min))
        Assert.IsTrue(Not Double.IsNaN(plan.YScale.Max) AndAlso Not Double.IsInfinity(plan.YScale.Max))
        Assert.IsTrue(plan.XScale.Min <= plan.SeriesX.Min() AndAlso plan.XScale.Max >= plan.SeriesX.Max())
        Assert.IsTrue(plan.YScale.Min <= 0 AndAlso plan.YScale.Max >= 0)
        Assert.IsTrue(plan.YScale.Min <= plan.SeriesY.Min() AndAlso plan.YScale.Max >= plan.SeriesY.Max())
        Assert.IsTrue(plan.YScale.Max > plan.YScale.Min)
        Assert.IsTrue(plan.XScale.Max > plan.XScale.Min)
    End Sub

    <TestMethod>
    Public Sub RecorderRouteExercisesProductionRenderPathAndGuardsUnavailable()
        Dim np As New graphics.NormalPlot({4.0, 1, 4, 2, 1}, "v1")
        np.compute("Blom") : np.computeRefLIne("OLS")
        Dim rec As New DetrendedChartRecorder()
        Dim plan = np.DetrendedPlan()
        Dim owned = graphics.DetrendedNormalPlotChart.RenderDetrendedChart(rec, plan, 12.5, 40.25)
        Assert.AreSame(rec.Owned(0), owned)
        Assert.AreEqual(1, rec.Rendered.Count)
        EqualBits(plan.SeriesX, rec.Rendered(0).SeriesX)
        EqualBits(plan.SeriesY, rec.Rendered(0).SeriesY)
        Assert.AreEqual(12.5, rec.Lefts(0)) : Assert.AreEqual(40.25, rec.Tops(0))
        Assert.AreEqual(plan.Width, rec.Widths(0)) : Assert.AreEqual(plan.Height, rec.Heights(0))

        ' An unavailable spec never yields a false empty/zero plot: render is guarded.
        Dim badSpec = SpecFromCore({2.0R, 2.0R, 2.0R}, {1.0R, 2.0R, 3.0R}, RefLine(2, 0, 2, 1), "Blom", "OLS")
        Assert.IsFalse(badSpec.Available)
        Dim badPlan = graphics.DetrendedNormalPlotPlan.Build(badSpec, "c")
        Assert.IsFalse(badPlan.Available)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.DetrendedNormalPlotChart.RenderDetrendedChart(rec, badPlan, 0, 0))
        Assert.AreEqual(1, rec.Rendered.Count)
    End Sub

    <TestMethod>
    Public Sub PlanAxisBoundsIncludeZeroForSignedAndAllZeroResiduals()
        ' Documented 68 example: sorted X=1,2,3, line (1,3),(3,7), scores 4,4,8 -> deltas +1,-1,+1.
        Dim example = graphics.DetrendedNormalPlotPlan.Build(SpecFromCore({1.0R, 2.0R, 3.0R}, {4.0R, 4.0R, 8.0R}, RefLine(1, 3, 3, 7), "Blom", "OLS"), "e")
        Assert.IsTrue(example.Available, example.Diagnostic)
        EqualBits({1, -1, 1}, example.SeriesY)
        EqualBits({1, 3}, example.ZeroLineX) : EqualBits({0, 0}, example.ZeroLineY)

        ' All-zero residuals stay available and still get a nondegenerate Y range around zero.
        Dim zeroPlan = graphics.DetrendedNormalPlotPlan.Build(SpecFromCore({1.0R, 2.0R, 3.0R}, {3.0R, 5.0R, 7.0R}, RefLine(1, 3, 3, 7), "Blom", "OLS"), "z")
        Assert.IsTrue(zeroPlan.Available, zeroPlan.Diagnostic)
        EqualBits({0, 0, 0}, zeroPlan.SeriesY)
        ' Zero is included at the boundary and the range stays nondegenerate.
        Assert.IsTrue(zeroPlan.YScale.Min <= 0 AndAlso zeroPlan.YScale.Max >= 0 AndAlso zeroPlan.YScale.Max > zeroPlan.YScale.Min)

        ' Negative-only residuals: Y bounds still include zero and all points.
        Dim negPlan = graphics.DetrendedNormalPlotPlan.Build(SpecFromCore({1.0R, 2.0R, 3.0R}, {2.0R, 4.0R, 6.0R}, RefLine(1, 3, 3, 7), "Blom", "OLS"), "n")
        EqualBits({-1, -1, -1}, negPlan.SeriesY)
        Assert.IsTrue(negPlan.YScale.Min <= -1 AndAlso negPlan.YScale.Max >= 0)

        ' Positive-only residuals.
        Dim posPlan = graphics.DetrendedNormalPlotPlan.Build(SpecFromCore({1.0R, 2.0R, 3.0R}, {5.0R, 6.0R, 9.0R}, RefLine(1, 3, 3, 7), "Blom", "OLS"), "p")
        EqualBits({2, 1, 2}, posPlan.SeriesY)
        Assert.IsTrue(posPlan.YScale.Min <= 0 AndAlso posPlan.YScale.Max >= 2)

        ' X bounds include every observed point.
        Assert.IsTrue(example.XScale.Min <= 1 AndAlso example.XScale.Max >= 3)

        ' Unavailable/missing specs propagate diagnostics with no partial plan data.
        Dim bad = graphics.DetrendedNormalPlotPlan.Build(SpecFromCore({2.0R, 2.0R, 2.0R}, {1, 2, 3}, RefLine(2, 0, 2, 1), "Blom", "OLS"), "c")
        Assert.IsFalse(bad.Available) : Assert.IsTrue(bad.Diagnostic <> "")
        Assert.AreEqual(0, bad.SeriesX.Length) : Assert.AreEqual(0, bad.SeriesY.Length)
        Assert.IsNull(bad.XScale) : Assert.IsNull(bad.YScale)
        Assert.IsFalse(graphics.DetrendedNormalPlotPlan.Build(Nothing, "x").Available)
    End Sub

    <TestMethod>
    Public Sub SelectionValidationRules()
        Assert.AreNotEqual("", New graphics.NormalPlotChartSelection(False, False, False).Validate())
        Assert.AreEqual("", New graphics.NormalPlotChartSelection(False, False, True).Validate())
        Assert.AreEqual("", New graphics.NormalPlotChartSelection(True, False, False).Validate())
        Assert.AreEqual("", New graphics.NormalPlotChartSelection(False, True, False).Validate())
        Assert.AreEqual("", New graphics.NormalPlotChartSelection(True, True, True).Validate())
        Dim s = New graphics.NormalPlotChartSelection(True, False, True)
        Assert.IsTrue(s.AnyChart) : Assert.IsTrue(s.AnyOutput) : Assert.IsFalse(s.Detrended) : Assert.IsTrue(s.Ordinary) : Assert.IsTrue(s.Descriptive)
    End Sub

    <TestMethod>
    Public Sub DesignerDefaultsAndTagIsolation()
        Using f As New UibyID(HelpTopic.NormalPlot)
            Assert.IsTrue(f.ckNormalPlot.Checked)
            Assert.IsFalse(f.ckDetrendedNormalPlot.Checked)
            Assert.AreEqual("Normal Q-Q Plot", f.ckNormalPlot.Text)
            Assert.AreEqual("Detrended Normal Q-Q Plot", f.ckDetrendedNormalPlot.Text)
            Assert.IsTrue(f.grpCharts_NormalPlot.Controls.Contains(f.ckNormalPlot))
            Assert.IsTrue(f.grpCharts_NormalPlot.Controls.Contains(f.ckDetrendedNormalPlot))
            Assert.IsTrue(f.TabPage_OptionsNormalPlot.Controls.Contains(f.grpCharts_NormalPlot))
            Assert.AreSame(f.TabControl1, f.TabPage_OptionsNormalPlot.Parent)
            ' Existing Normal Plot option defaults are preserved.
            Assert.IsTrue(f.ckDescriptive_NormalPlot.Checked)
            Assert.IsTrue(f.optBlom.Checked) : Assert.IsTrue(f.optSPSS.Checked)
            Assert.IsFalse(f.optRankit.Checked) : Assert.IsFalse(f.optOLS.Checked) : Assert.IsFalse(f.optR.Checked)
        End Using
        ' The Friend constructor does not run the public constructor's Excel-dependent tab
        ' hiding, so tag-based tab visibility itself stays covered by the existing GuiWiring46
        ' tests (unchanged by this batch). Here verify the new controls are Designer-wired
        ' inside the Normal Plot options tab for any tag and keep their defaults.
        Using g As New UibyID(HelpTopic.Histogram)
            Assert.IsTrue(g.TabPage_OptionsNormalPlot.Controls.Contains(g.grpCharts_NormalPlot))
            Assert.IsTrue(g.ckNormalPlot.Checked)
            Assert.IsFalse(g.ckDetrendedNormalPlot.Checked)
            Assert.AreEqual("Normal Q-Q Plot", g.ckNormalPlot.Text)
            Assert.AreEqual("Detrended Normal Q-Q Plot", g.ckDetrendedNormalPlot.Text)
        End Using
    End Sub
End Class
