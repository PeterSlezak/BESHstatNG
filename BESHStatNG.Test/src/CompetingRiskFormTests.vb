Option Explicit On
Option Strict On

Imports System
Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.IO
Imports System.Linq
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass, DoNotParallelize>
Public Class CompetingRiskFormTests
    <TestMethod>
    Public Sub CifRendererCommandsUseEditableStepsAndCleanOnlyOwnedCharts()
        Dim curve = CumulativeIncidenceSeries.Create("Ženy | Príčina 1", 4,
            {New KeyValuePair(Of Double, Double)(3, 0.3), New KeyValuePair(Of Double, Double)(4, 0.6)})
        Dim plot = New CumulativeIncidencePlot("Observed CIF by group", "days", {curve})
        Dim areas = Global.BESHStatNG.graphics.CumulativeIncidencePlotExcel.Placement(
            New OutputRectangle(1, 1, 10, 4), 2, New OutputTargetFacts())
        Dim owned As New List(Of RecordedCifChart)
        Dim deleted As New List(Of Integer)
        Dim failure = Assert.ThrowsException(Of InvalidOperationException)(
            Sub() Global.BESHStatNG.graphics.CumulativeIncidencePlotExcel.Render(areas, {plot, plot}, Sub() Return,
                Function(bounds)
                    Dim item As New RecordedCifChart(owned.Count, bounds, deleted)
                    owned.Add(item)
                    Return item
                End Function))
        Assert.AreEqual("Second chart description failed.", failure.Message)
        Assert.IsTrue(failure.Data.Contains("OwnedChartCleanupFailure"))
        CollectionAssert.AreEqual({1, 0}, deleted.ToArray())
        Assert.AreEqual(2, owned.Count)
        Assert.AreEqual(6, owned(0).Bounds.StartColumn)
        Assert.AreEqual(23, owned(1).Bounds.StartRow)
        Assert.AreEqual(InteropExcel.XlChartType.xlXYScatterLinesNoMarkers, owned(0).Kind)
        CollectionAssert.AreEqual({0.0, 3.0, 3.0, 4.0, 4.0}, owned(0).Times)
        CollectionAssert.AreEqual({0.0, 0.0, 0.3, 0.3, 0.6}, owned(0).Probabilities)
        CollectionAssert.AreEqual({0.0, 0.0, 1.0, 0.2}, owned(0).AxisScales)
        StringAssert.Contains(owned(0).Description, "Ženy | Príčina 1 through 4 days")
    End Sub

    Private NotInheritable Class RecordedCifChart
        Implements Global.BESHStatNG.graphics.ICumulativeIncidenceChart

        Private ReadOnly index As Integer
        Private ReadOnly deleted As List(Of Integer)
        Friend ReadOnly Bounds As OutputRectangle
        Friend Kind As InteropExcel.XlChartType
        Friend Times As Double()
        Friend Probabilities As Double()
        Friend AxisScales As Double()
        Friend Description As String

        Friend Sub New(index As Integer, bounds As OutputRectangle, deleted As List(Of Integer))
            Me.index = index
            Me.Bounds = bounds
            Me.deleted = deleted
        End Sub

        Public Sub SetType(chartType As InteropExcel.XlChartType) Implements Global.BESHStatNG.graphics.ICumulativeIncidenceChart.SetType
            Kind = chartType
        End Sub

        Public Sub AddSeries(name As String, x As Double(), y As Double(), marker As InteropExcel.XlMarkerStyle, smooth As Boolean,
                             color As Integer, weight As Single, dash As Integer) Implements Global.BESHStatNG.graphics.ICumulativeIncidenceChart.AddSeries
            Assert.AreEqual("Ženy | Príčina 1", name)
            Assert.AreEqual(InteropExcel.XlMarkerStyle.xlMarkerStyleNone, marker)
            Assert.IsFalse(smooth)
            Assert.AreEqual(2.25F, weight)
            Assert.AreEqual(1, dash)
            Times = x
            Probabilities = y
        End Sub

        Public Sub SetTitles(title As String, legend As Boolean, timeTitle As String, probabilityTitle As String) Implements Global.BESHStatNG.graphics.ICumulativeIncidenceChart.SetTitles
            Assert.AreEqual("Observed CIF by group", title)
            Assert.IsTrue(legend)
            Assert.AreEqual("Time (days)", timeTitle)
            Assert.AreEqual("Cumulative incidence probability", probabilityTitle)
        End Sub

        Public Sub SetAxes(timeMinimum As Double, probabilityMinimum As Double, probabilityMaximum As Double,
                           probabilityTick As Double) Implements Global.BESHStatNG.graphics.ICumulativeIncidenceChart.SetAxes
            AxisScales = {timeMinimum, probabilityMinimum, probabilityMaximum, probabilityTick}
        End Sub

        Public Sub SetDescription(description As String) Implements Global.BESHStatNG.graphics.ICumulativeIncidenceChart.SetDescription
            If index = 1 Then Throw New InvalidOperationException("Second chart description failed.")
            Me.Description = description
        End Sub

        Public Sub Delete() Implements Global.BESHStatNG.graphics.ICumulativeIncidenceChart.Delete
            deleted.Add(index)
            If index = 1 Then Throw New InvalidOperationException("Second chart cleanup failed.")
        End Sub
    End Class

    <TestMethod>
    Public Sub RibbonAalenJohansenWritesTypedTextControlThroughTheWorksheetBoundary()
        Sta(Sub()
                Dim workbook As New SyntheticCompetingRiskWorkbook(New Object(,) {
                    {"ID", "Time", "Status"}, {"=S01", 0.0, "censored"}, {"S02", 1.0, "target"},
                    {"S03", 1.0, "other"}, {"S04", 1.0, "censored"}, {"S05", 2.0, "censored"},
                    {"S06", 3.0, "target"}, {"S07", 3.0, "target"}, {"S08", 3.0, "other"},
                    {"S09", 4.0, "other"}, {"S10", 4.0, "censored"}})
                Dim form As Ui4KMandLogRank = Nothing
                Dim ribbon As New Global.BESHStatNG.Ribbon With {
                    .ConfigureCompetingRiskForm = Sub(window)
                                                     form = DirectCast(window, Ui4KMandLogRank)
                                                     SetOffscreen(form)
                                                     form.CompetingRiskWorksheets = workbook.Bridge
                                                 End Sub}
                ribbon.OnbtmAalenJohansenPressed(Nothing)
                Using form
                    form.RefEdit1_SurvivalTime.Address = "Time"
                    form.RefEdit2_Censor.Address = "Status"
                    form.AjIdRange.Address = "ID"
                    form.TabMultipage.SelectedTab = form.TabPageAalenJohansen
                    form.AjDiscover.PerformClick()
                    ConfirmCodes(form.AjStatusMap, False)
                    form.AjStatusMap.Rows.Cast(Of DataGridViewRow)().Single(Function(row) Not row.IsNewRow AndAlso
                        CStr(row.Cells(0).Value) = "target").Cells(1).Value = "=Target"
                    For Each route In {"range", "worksheet", "workbook", "overlap", "protected", "merged", "declined",
                                       "source-changed", "changed-consent", "outside-grid", "missing", "partial"}
                        workbook.BeginScenario(route)
                        form.optWorksheet.Checked = route = "worksheet"
                        form.optWorkbook.Checked = route = "workbook"
                        form.optOutputRange.Checked = Not form.optWorksheet.Checked AndAlso Not form.optWorkbook.Checked
                        form.RefEditOutput.Address = If(route = "missing", "", "K15")
                        form.btCompute.PerformClick()
                        PumpUntil(Function() form.btCompute.Text <> "Cancel")
                        If route = "range" OrElse route = "worksheet" OrElse route = "workbook" Then
                            Assert.AreEqual(4, workbook.Blocks.Count, form.AjMessage.Text)
                            Dim values = workbook.Values("competing-risk-incidence")
                            CollectionAssert.AreEqual({10, 9, 6, 5, 2}, Enumerable.Range(1, 5).Select(Function(row) CInt(values(row, 2))).ToArray())
                            Assert.AreEqual(7.0 / 45, CDbl(values(5, 6)), 1.0E-12)
                            Assert.AreEqual(19.0 / 45, CDbl(values(5, 9)), 1.0E-12)
                            Assert.AreEqual(19.0 / 45, CDbl(values(5, 12)), 1.0E-12)
                            Assert.IsTrue(workbook.Blocks.Any(Function(block) block.Model.Values.Cast(Of Object)().Contains("=Target")))
                            Assert.AreEqual(If(route = "range", 0, 1), workbook.Creations)
                        ElseIf route = "partial" Then
                            Assert.AreEqual(1, workbook.Blocks.Count, form.AjMessage.Text)
                        Else
                            Assert.AreEqual(0, workbook.Blocks.Count, form.AjMessage.Text)
                            Assert.AreEqual(0, workbook.Creations)
                        End If
                        workbook.Trace("AJ", 0, form.AjMessage.Text)
                    Next
                    workbook.BeginScenario("cancel")
                    workbook.BeforeOpenOutput = Sub() form.btCompute.PerformClick()
                    form.btCompute.PerformClick()
                    PumpUntil(Function() form.btCompute.Text <> "Cancel")
                    Assert.AreEqual(0, workbook.Blocks.Count)
                    Assert.AreEqual(0, workbook.Creations)
                    StringAssert.Contains(form.AjMessage.Text, "Cancelled")
                    workbook.Trace("AJ", 0, form.AjMessage.Text)
                End Using
            End Sub)
    End Sub

    <TestMethod>
    Public Sub RibbonFineGrayFitsTypedFactorAndReusesFitForProfileHorizons()
        Sta(Sub()
                Dim workbook As New SyntheticCompetingRiskWorkbook(New Object(,) {
                    {"ID", "Time", "Status", "x", "Group"}, {"A", 1.0, "other", "Treated", "G"},
                    {"B", 2.0, "censored", "Control", "G"}, {"C", 3.0, "target", "Control", "G"},
                    {"D", 3.0, "target", "Treated", "G"}, {"E", 4.0, "target", "Control", "G"},
                    {"F", 4.0, "target", "Treated", "G"}})
                Dim form As Ui4Cox = Nothing
                Dim ribbon As New Global.BESHStatNG.Ribbon With {
                    .ConfigureCompetingRiskForm = Sub(window)
                                                     form = DirectCast(window, Ui4Cox)
                                                     SetOffscreen(form)
                                                     form.CompetingRiskWorksheets = workbook.Bridge
                                                     form.PopulateVariableChoices(AddressOf workbook.DiscoverColumns)
                                                 End Sub}
                ribbon.OnbtmFineGrayPressed(Nothing)
                Using form
                    form.lbAllColumns.SelectedItem = "Time | VarE"
                    form.btAddTime.PerformClick()
                    form.lbAllColumns.ClearSelected()
                    form.lbAllColumns.SelectedItem = "Status | VarF"
                    form.btAddCensorting.PerformClick()
                    form.lbAllColumns.ClearSelected()
                    form.lbAllColumns.SelectedItem = "x | VarG"
                    form.btAddX.PerformClick()
                    form.TabControl1.SelectedTab = form.TabPage2
                    form.lbSelectedVariables.SelectedIndex = 0
                    form.btAddEffectCategoricalFactor.PerformClick()
                    form.TabControl1.SelectedTab = form.TabPageFineGray
                    form.FgSubject.SelectedItem = "ID | VarD"
                    form.FgCensorGroup.SelectedItem = "Group | VarH"
                    form.FgReferences.Rows.Add("G", "Control", False)
                    form.FgDiscover.PerformClick()
                    ConfirmCodes(form.FgStatusMap, True)
                    form.FgProfileRange.Address = "Profiles"
                    form.FgHorizons.Text = "2 4 5"
                    workbook.BeginScenario("worksheet")
                    ClickWithoutContext(AddressOf form.btCalculate.PerformClick)
                    PumpUntil(Function() form.btCalculate.Enabled)
                    Dim firstFit = form.CompletedFineGrayFit
                    Assert.IsNotNull(firstFit, form.FgMessage.Text)
                    Assert.AreEqual(1, workbook.Creations, form.FgMessage.Text)
                    Assert.AreEqual(Math.Log(5 / Math.Sqrt(63)), CDbl(workbook.Values("fine-gray-coefficients")(1, 1)), 1.0E-12)
                    Dim analysed = workbook.Values("fine-gray-data")
                    Assert.AreEqual(7, analysed.GetLength(0))
                    Assert.AreEqual(12, CInt(analysed(1, 0)))
                    Assert.AreEqual("A", analysed(1, 1))
                    Assert.AreEqual("other", analysed(1, 3))
                    Assert.AreEqual("G", analysed(1, 4))
                    Assert.AreEqual("Treated", analysed(1, 5))
                    Assert.AreEqual(1.0, CDbl(analysed(1, 6)))
                    CollectionAssert.AreEqual({"create", "sheet:Data", "write:fine-gray-data", "sheet:" & WindowsFineGrayWorkbook.ReportName},
                        workbook.WorkbookEvents.Take(4).ToArray())
                    Assert.AreEqual(WindowsFineGrayWorkbook.ReportName, workbook.ActiveSheet)
                    Dim predictions = workbook.Values("fine-gray-predictions")
                    Assert.AreEqual("=P0", CStr(predictions(1, 0)))
                    Assert.AreEqual(0.0, CDbl(predictions(1, 3)))
                    Assert.AreEqual(0.7697586026125159, CDbl(predictions(2, 3)), 1.0E-12)
                    Assert.IsNull(predictions(3, 3))
                    Assert.AreEqual(0.6035272747809773, CDbl(predictions(5, 3)), 1.0E-12)
                    workbook.Trace("FG", 1, form.FgMessage.Text)

                    form.FgHorizons.Text = "4"
                    workbook.BeginScenario("worksheet")
                    form.btCalculate.PerformClick()
                    PumpUntil(Function() form.btCalculate.Enabled)
                    Assert.AreSame(firstFit, form.CompletedFineGrayFit)
                    Assert.AreEqual(3, workbook.Values("fine-gray-predictions").GetLength(0))
                    workbook.Trace("FG", 1, form.FgMessage.Text)

                    form.FgComparisonGroup.SelectedItem = "x | VarG"
                    form.FgGrayTest.Checked = True
                    form.FgObservedPlot.Checked = True
                    form.FgPredictedPlot.Checked = True
                    form.FgConfidence.Value = 90D
                    workbook.BeginScenario("worksheet")
                    form.btCalculate.PerformClick()
                    PumpUntil(Function() form.btCalculate.Enabled)
                    Assert.AreSame(firstFit, form.CompletedFineGrayFit)
                    Assert.AreEqual(0.489570810389151, CDbl(workbook.Values("competing-risk-gray-tests")(1, 4)), 1.0E-12)
                    Assert.AreEqual(2, workbook.Plots.Count)
                    Assert.AreEqual("Observed CIF by group", workbook.Plots(0).Title)
                    Assert.AreEqual("Fine–Gray predicted CIF by profile", workbook.Plots(1).Title)
                    CollectionAssert.AreEqual({0.0, 3.0, 3.0, 4.0, 4.0}, workbook.Plots(1).Series(0).Times.ToArray())
                    Assert.AreEqual(0.7697586026125159, workbook.Plots(1).Series(0).Probabilities.Last(), 1.0E-12)

                    workbook.BeginScenario("chart-blocked")
                    form.btCalculate.PerformClick()
                    PumpUntil(Function() form.btCalculate.Enabled)
                    Assert.AreEqual(0, workbook.Creations)
                    Assert.AreEqual(0, workbook.Blocks.Count)
                    Assert.AreEqual(0, workbook.Plots.Count)

                    workbook.BeginScenario("chart-fault")
                    form.btCalculate.PerformClick()
                    PumpUntil(Function() form.btCalculate.Enabled)
                    Assert.AreEqual(0, workbook.Blocks.Count)
                    Assert.AreEqual(1, workbook.Closed)
                    Assert.AreSame(firstFit, form.CompletedFineGrayFit)
                    StringAssert.Contains(form.FgMessage.Text, "incomplete workbook was closed")
                    Assert.AreEqual(0, workbook.Plots.Count)

                    workbook.BeginScenario("protected")
                    form.btCalculate.PerformClick()
                    PumpUntil(Function() form.btCalculate.Enabled)
                    Assert.AreEqual(0, workbook.Creations)
                    Assert.AreEqual(0, workbook.Blocks.Count)
                    workbook.Trace("FG", 1, form.FgMessage.Text)

                    workbook.BeginScenario("interrupt")
                    workbook.BeforeOpenOutput = Sub() form.btInterrupt.PerformClick()
                    form.btCalculate.PerformClick()
                    PumpUntil(Function() form.btCalculate.Enabled)
                    Assert.AreEqual(0, workbook.Creations)
                    Assert.AreEqual(0, workbook.Blocks.Count)
                    StringAssert.Contains(form.FgMessage.Text, "Cancelled")
                    workbook.Trace("FG", 1, form.FgMessage.Text)
                End Using
            End Sub)
    End Sub

    <TestMethod>
    Public Sub FineGrayNewWorkbookKeepsNumericFitAcrossOutputOnlyChanges()
        Sta(Sub()
                Dim saved = AppGlobals.gSettings
                Try
                    AppGlobals.gSettings = New BeshStatNgSettings()
                    Dim workbook As New SyntheticCompetingRiskWorkbook(New Object(,) {
                        {"ID", "Time", "Status", "x", "Gray group"}, {"001", 1.0, 2.0, 1.0, 1.0},
                        {"=B", 2.0, 0.0, 0.0, 0.0}, {"C", 3.0, 1.0, 0.0, 0.0},
                        {"D", 3.0, 1.0, 1.0, 1.0}, {"E", 4.0, 1.0, 0.0, 0.0},
                        {"F", 4.0, 1.0, 1.0, 1.0}, {"missing", 5.0, 0.0, Nothing, 2.0}})
                    workbook.NumericProfiles()
                    Dim form As Ui4Cox = Nothing
                    Dim ribbon As New Global.BESHStatNG.Ribbon With {
                        .ConfigureCompetingRiskForm = Sub(window)
                            form = DirectCast(window, Ui4Cox)
                            SetOffscreen(form)
                            form.CompetingRiskWorksheets = workbook.Bridge
                            form.PopulateVariableChoices(AddressOf workbook.DiscoverColumns)
                        End Sub}
                    ribbon.OnbtmFineGrayPressed(Nothing)
                    Using form
                        form.lbAllColumns.SelectedItem = "Time | VarE"
                        form.btAddTime.PerformClick()
                        form.lbAllColumns.ClearSelected()
                        form.lbAllColumns.SelectedItem = "Status | VarF"
                        form.btAddCensorting.PerformClick()
                        form.lbAllColumns.ClearSelected()
                        form.lbAllColumns.SelectedItem = "x | VarG"
                        form.btAddX.PerformClick()
                        form.TabControl1.SelectedTab = form.TabPage2
                        form.lbSelectedVariables.SelectedIndex = 0
                        form.btAddEffect.PerformClick()
                        form.TabControl1.SelectedTab = form.TabPageFineGray
                        form.FgSubject.SelectedItem = "ID | VarD"
                        form.FgComparisonGroup.SelectedItem = "Gray group | VarH"
                        form.FgSkipMissing.Checked = True
                        form.FgDiscover.PerformClick()
                        ConfirmCodes(form.FgStatusMap, True)
                        form.FgGrayTest.Checked = True
                        form.FgObservedPlot.Checked = True
                        form.FgPredictedPlot.Checked = True
                        form.FgProfileRange.Address = "Profiles"
                        form.FgHorizons.Text = "2 3 4 5"
                        workbook.BeginScenario("full")
                        form.btCalculate.PerformClick()
                        PumpUntil(Function() form.btCalculate.Enabled)
                        Dim fit = form.CompletedFineGrayFit
                        Assert.IsNotNull(fit, form.FgMessage.Text)
                        Assert.AreEqual(1, workbook.TrainingReads)
                        Assert.AreEqual(1, workbook.Creations, form.FgMessage.Text)
                        Dim data = workbook.Values("fine-gray-data")
                        Assert.AreEqual(7, data.GetLength(0))
                        CollectionAssert.AreEqual({12, 13, 14, 15, 16, 17},
                            Enumerable.Range(1, 6).Select(Function(i) CInt(data(i, 0))).ToArray())
                        Assert.AreEqual("001", data(1, 1))
                        Assert.AreEqual("=B", data(2, 1))
                        Assert.IsInstanceOfType(data(1, 3), GetType(Double))
                        Assert.AreEqual(2.0, CDbl(data(1, 3)))
                        Dim statuses = workbook.Values("fine-gray-statuses")
                        Dim statusCounts = Enumerable.Range(1, 3).ToDictionary(Function(i) CInt(statuses(i, 1)),
                            Function(i) CInt(statuses(i, 4)))
                        CollectionAssert.AreEqual({1, 4, 1}, Enumerable.Range(0, 3).Select(Function(code) statusCounts(code)).ToArray())
                        Dim beta = workbook.Values("fine-gray-coefficients")
                        Assert.AreEqual(-0.4621294507616660, CDbl(beta(1, 1)), 1.0E-12)
                        Assert.AreEqual(0.6299407883487120, CDbl(beta(1, 2)), 1.0E-12)
                        Dim baseline = workbook.Values("fine-gray-baseline")
                        Assert.AreEqual(0.5313730334031141, CDbl(baseline(1, 4)), 1.0E-12)
                        Assert.AreEqual(0.9372539331937718, CDbl(baseline(2, 4)), 1.0E-12)
                        Assert.AreEqual(0.7697586026125159, CDbl(workbook.Values("fine-gray-predictions")(3, 3)), 1.0E-12)
                        Assert.AreEqual(0.6035272747809773, CDbl(workbook.Values("fine-gray-predictions")(7, 3)), 1.0E-12)
                        Assert.AreEqual(0.489570810389151, CDbl(workbook.Values("competing-risk-gray-tests")(1, 4)), 1.0E-12)
                        Assert.AreEqual(2, workbook.Plots.Count)
                        Dim fullCells = workbook.Blocks.Sum(Function(block) CLng(block.Model.Values.Length))
                        Dim cohortCells = CLng(data.Length)
                        Dim lastReportBlock = workbook.Blocks.Last()
                        For Each cut In {cohortCells - 1, cohortCells, cohortCells + 4, fullCells - 1, fullCells}
                            AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetOutputCells = cut}
                            workbook.BeginScenario("accepted")
                            form.btCalculate.PerformClick()
                            PumpUntil(Function() form.btCalculate.Enabled)
                            Assert.AreSame(fit, form.CompletedFineGrayFit)
                            Assert.AreEqual(0, workbook.TrainingReads, "Output edits must not reacquire training data.")
                            Assert.AreEqual(cut, workbook.Blocks.Sum(Function(block) CLng(block.Model.Values.Length)), form.FgMessage.Text)
                            Assert.AreEqual(If(cut = fullCells, 2, 0), workbook.Plots.Count)
                            Assert.AreEqual(If(cut = fullCells, "create", "confirm"), workbook.WorkbookEvents(0))
                            If cut = fullCells - 1 Then
                                StringAssert.Contains(form.FgMessage.Text,
                                    $"First omission: {WindowsFineGrayWorkbook.ReportName}, row {lastReportBlock.EndRow}, column {lastReportBlock.EndColumn}")
                            End If
                            workbook.Trace("FG numeric output " & cut.ToString(), 1, form.FgMessage.Text)
                        Next
                        workbook.Trace("FG numeric exact fit", 1, form.FgMessage.Text)
                        AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetOutputCells = cohortCells}
                        workbook.BeginScenario("source-changed")
                        form.btCalculate.PerformClick()
                        PumpUntil(Function() form.btCalculate.Enabled)
                        Assert.AreEqual(0, workbook.Creations)
                        Assert.AreEqual(0, workbook.Blocks.Count)
                        workbook.BeginScenario("declined")
                        form.btCalculate.PerformClick()
                        PumpUntil(Function() form.btCalculate.Enabled)
                        Assert.AreEqual(0, workbook.Creations)
                        Assert.AreEqual(0, workbook.Blocks.Count)
                        Assert.AreSame(fit, form.CompletedFineGrayFit)
                        workbook.BeginScenario("stale")
                        workbook.BeforeFineGrayConfirm = Sub()
                            AppGlobals.gSettings = New BeshStatNgSettings With {.WorksheetOutputCells = 3}
                        End Sub
                        form.btCalculate.PerformClick()
                        PumpUntil(Function() form.btCalculate.Enabled)
                        Assert.AreEqual(0, workbook.Creations)
                        AppGlobals.gSettings = New BeshStatNgSettings()
                        workbook.BeginScenario("partial")
                        form.btCalculate.PerformClick()
                        PumpUntil(Function() form.btCalculate.Enabled)
                        Assert.AreEqual(1, workbook.Closed)
                        Assert.AreEqual(0, workbook.Blocks.Count)
                        Assert.AreEqual(0, workbook.TrainingReads)
                    End Using
                Finally
                    AppGlobals.gSettings = saved
                End Try
            End Sub)
    End Sub

    <TestMethod>
    Public Sub FineGrayWatchedSourceUsesMetadataWithoutRereadingPayload()
        Dim checks As New List(Of String)
        Dim capture As New CompetingRiskCapture With {
            .Verify = Sub() checks.Add("payload"),
            .VerifySelection = Sub() checks.Add("selection")}
        capture.CheckCurrent(True)
        capture.CheckCurrent(True)
        capture.CheckCurrent(False)
        CollectionAssert.AreEqual({"selection", "selection", "payload"}, checks)
        capture.VerifySelection = Sub() Throw New ArgumentException("Stale selection.")
        Assert.ThrowsException(Of ArgumentException)(Sub() capture.CheckCurrent(True))
        CollectionAssert.AreEqual({"selection", "selection", "payload"}, checks)
    End Sub

    Private Shared Sub ClickWithoutContext(click As Action)
        Dim previous = SynchronizationContext.Current
        Try
            SynchronizationContext.SetSynchronizationContext(Nothing)
            click.Invoke()
            Assert.IsNull(SynchronizationContext.Current, "The host context must be restored immediately.")
        Finally
            SynchronizationContext.SetSynchronizationContext(previous)
        End Try
    End Sub

    <TestMethod>
    Public Sub GroupedNumericAalenJohansenResumesOnOwnerWithoutHostContext()
        Sta(Sub()
                Dim cells(238, 2) As Object
                cells(0, 0) = "survt"
                cells(0, 1) = "status"
                cells(0, 2) = "clinic"
                For row = 1 To 238
                    Dim clinic = If(row <= 119, 1, 2)
                    Dim visit = 1 + (row - 1) Mod 119
                    cells(row, 0) = CDbl(visit)
                    cells(row, 1) = If(visit <= clinic, 1.0, 0.0)
                    cells(row, 2) = CDbl(clinic)
                Next
                Dim workbook As New SyntheticCompetingRiskWorkbook(cells)
                Using form As New Ui4KMandLogRank("Aalen–Johansen", HelpTopic.AalenJohansen)
                    SetOffscreen(form)
                    form.CompetingRiskWorksheets = workbook.Bridge
                    form.Show()
                    form.RefEdit1_SurvivalTime.Address = "survt"
                    form.RefEdit2_Censor.Address = "status"
                    form.RefEdit3_GroupID.Address = "clinic"
                    form.optWorksheet.Checked = True
                    form.AjHeaders.Checked = True
                    form.AjSkipMissing.Checked = True
                    form.TabMultipage.SelectedTab = form.TabPageAalenJohansen
                    form.AjDiscover.PerformClick()
                    For Each item As DataGridViewRow In form.AjStatusMap.Rows
                        If item.IsNewRow Then Continue For
                        item.Cells(2).Value = CStr(item.Cells(0).Value) = "0"
                        item.Cells(3).Value = CStr(item.Cells(0).Value) = "1"
                    Next
                    workbook.BeginScenario("worksheet")
                    ClickWithoutContext(AddressOf form.btCompute.PerformClick)
                    PumpUntil(Function() form.btCompute.Text <> "Cancel")
                    Assert.IsTrue(form.TabMultipage.Enabled)
                    Assert.AreEqual(1, workbook.Creations, form.AjMessage.Text)
                    Assert.AreEqual(4, workbook.Blocks.Count, form.AjMessage.Text)
                    Dim audit = workbook.Values("competing-risk-incidence")
                    Assert.AreEqual(239, audit.GetLength(0))
                    Dim final = {CDbl(audit(119, 9)), CDbl(audit(238, 9))}
                    Assert.AreEqual(1.0 / 119, final.Min(), 1.0E-12)
                    Assert.AreEqual(2.0 / 119, final.Max(), 1.0E-12)
                    workbook.BeginScenario("publish-error")
                    ClickWithoutContext(AddressOf form.btCompute.PerformClick)
                    PumpUntil(Function() form.btCompute.Text <> "Cancel")
                    Assert.IsTrue(form.TabMultipage.Enabled)
                    Assert.AreEqual(0, workbook.Creations)
                    Assert.AreEqual(0, workbook.Blocks.Count)
                    StringAssert.Contains(form.AjMessage.Text, "Synthetic destination error")
                End Using
            End Sub)
    End Sub

    <TestMethod>
    Public Sub NativeWholeColumnsKeepPhysicalRowsAndCoverEveryTransfer()
        Dim references = (New String() {"D", "C", "B"}).Select(Function(letter)
            Return SpreadsheetRangeReference.FromAddress(letter & "1:" & letter & "1048576", "cox2", "Book")
        End Function).ToArray()
        Dim selections = New String() {"'cox2'!$D:$D", "'cox2'!$C:$C", "'cox2'!$B:$B"}
        Dim aj = Ui4KMandLogRank.OrderedSurvivalReference(selections, "Book")
        Dim characterColumns As Integer
        Dim km = Ui4KMandLogRank.BuildSurvivalInputReference(selections(0), selections(1), selections(2), "", "Book", characterColumns)
        For Each reference In {aj, km}
            Dim columns = WindowsInputRanges.Columns(reference).Select(Function(col)
                Return WindowsInputRanges.LocalColumnSelection(col, 1048576, 16384, True)
            End Function).ToArray()
            Dim aligned = ExcelDnaDataImporter.PlanImportSelections({columns}, {True},
                Function(index, address) If(address = "D:D", 239, 238), limits:=InputSizeLimits.NativeWorksheet)
            Assert.IsTrue(aligned(0).All(Function(address) address.EndsWith("239", StringComparison.Ordinal)))
            Dim boundedSelections = columns.Select(
                Function(address)
                    Dim selection = WindowsInputRanges.Areas(address, "cox2")(0)
                    Dim letter = SpreadsheetRangeAddress.ColumnLetters(selection.StartColumn)
                    Return "'cox2'!" & letter & "1:" & letter & "239"
                End Function).ToArray()
            Dim boundedPlan = ExcelDnaDataImporter.PlanImportSelections({boundedSelections}, {True},
                Function(index, address)
                    Throw New AssertFailedException("A bounded selection must not query whole-column occupancy.")
                End Function,
                limits:=InputSizeLimits.NativeWorksheet)
            For index = 0 To aligned(0).Length - 1
                Dim fromWhole = WindowsInputRanges.Areas(aligned(0)(index), "cox2")(0)
                Dim fromBounded = WindowsInputRanges.Areas(boundedPlan(0)(index), "cox2")(0)
                Assert.AreEqual(fromWhole.StartColumn, fromBounded.StartColumn)
                Assert.AreEqual(fromWhole.StartRow, fromBounded.StartRow)
                Assert.AreEqual(fromWhole.EndRow, fromBounded.EndRow)
            Next
        Next
        Dim budget As New InputAcquisitionBudget(InputSizeLimits.NativeWorksheet)
        For i = 1 To 65
            budget.AddRange(1048576, 1)
        Next
        Assert.AreEqual(65L * 1048576, budget.TotalCells)
        Dim planned = ExcelDnaDataImporter.PlanImportSelections({New String() {"D:D", "C:C", "B:B"}},
            {True}, Function(index, address) 1048576, limits:=InputSizeLimits.NativeWorksheet)
        CollectionAssert.AreEqual({"D1:D1048576", "C1:C1048576", "B1:B1048576"}, planned(0))
        For Each area In references
            Dim nextRow = 1
            For Each part In ExcelDnaSharedApplicationAdapter.WorksheetBlocks(area)
                Assert.AreEqual(area.StartColumn, part.StartColumn)
                Assert.AreEqual(nextRow, part.StartRow)
                Assert.IsTrue(part.RowCount > 0 AndAlso part.RowCount <= InputSizeLimits.NativeWorksheet.MaxChunkCells)
                nextRow += part.RowCount
            Next
            Assert.AreEqual(1048577, nextRow)
        Next
        Dim bounded As New InputAcquisitionBudget()
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() bounded.AddRange(1048576, 1))
    End Sub

    <TestMethod>
    Public Sub NativePreparationOverOneHundredThousandCellsKeepsAllObservations()
        Dim cells(33334, 2) As Object
        cells(0, 0) = "Time"
        cells(0, 1) = "Status"
        cells(0, 2) = "Clinic"
        For row = 1 To 33334
            cells(row, 0) = 1.0
            cells(row, 1) = If(row = 33334, 1.0, 0.0)
            cells(row, 2) = 1.0
        Next
        Dim captured = RangeSet(cells)
        Dim addresses = captured.Ranges.Select(Function(area) area.Address).ToArray()
        Dim operation As New WindowsImportOperation(1, Function(role)
            Return ExcelDnaDataImporter.ImportPhysicalSelection(String.Join(",", addresses), addresses, Function(selection) captured)
        End Function, Nothing, {addresses}, limits:=InputSizeLimits.NativeWorksheet)
        Dim source = Ui4KMandLogRank.SurvivalSourceAreas(operation)
        Assert.IsTrue(WindowsCompetingRiskWorkflow.SameTraining(captured, source))
        Dim options = WindowsCompetingRiskWorkflow.FirstEvent(StatusMap(), 0, 1, -1, 2, True, True, "days")
        Assert.IsFalse(CompetingRiskPreparation.Prepare(source, options).Success)
        Dim output = WindowsCompetingRiskWorkflow.AalenJohansen(source, options,
            {SpreadsheetCellValue.NumberCell(1)}, CancellationToken.None)
        Dim audit = Table(output, "competing-risk-incidence")
        Assert.AreEqual(33334, CInt(audit(1, 2)))
        Assert.AreEqual(1.0 / 33334, CDbl(audit(1, 9)), 1.0E-12)
    End Sub

    Private Shared Sub ConfirmCodes(grid As DataGridView, onlyTarget As Boolean)
        Assert.AreEqual(4, grid.Rows.Count, "Three observed typed values and the new-row placeholder.")
        For Each row As DataGridViewRow In grid.Rows
            If row.IsNewRow Then Continue For
            Dim code = CStr(row.Cells(0).Value)
            row.Cells(2).Value = code = "censored" OrElse code = "0"
            row.Cells(3).Value = code = "target" OrElse code = "1" OrElse (Not onlyTarget AndAlso (code = "other" OrElse code = "2"))
        Next
    End Sub

    Private Shared Sub PumpUntil(done As Func(Of Boolean))
        Dim elapsed = Diagnostics.Stopwatch.StartNew()
        While Not done() AndAlso elapsed.Elapsed < TimeSpan.FromSeconds(10)
            Application.DoEvents()
            Thread.Sleep(1)
        End While
        Assert.IsTrue(done(), "The form operation did not complete.")
    End Sub

    Private Shared Sub SetOffscreen(form As Form)
        form.ShowInTaskbar = False
        form.StartPosition = FormStartPosition.Manual
        form.Location = New Point(-4000, -4000)
    End Sub

    Private NotInheritable Class SyntheticCompetingRiskWorkbook
        Private ReadOnly ownerThread As Integer = Thread.CurrentThread.ManagedThreadId
        Private ReadOnly training As SpreadsheetRangeSetData
        Private profiles As SpreadsheetRangeData
        Private scenario As String
        Private writer As RecordingCompetingRiskWriter
        Private artifacts As String()
        Private changed As Boolean
        Private readCount As Integer
        Private consentCount As Integer
        Friend Property Creations As Integer
        Friend Property BeforeOpenOutput As Action
        Friend Property TrainingReads As Integer
        Friend Property Closed As Integer
        Friend Property ActiveSheet As String
        Friend Property BeforeFineGrayConfirm As Action
        Friend ReadOnly WorkbookEvents As New List(Of String)
        Private ReadOnly fineWriters As New Dictionary(Of String, RecordingCompetingRiskWriter)(StringComparer.Ordinal)
        Private ReadOnly fineArtifacts As New List(Of String)

        Friend Sub New(cells As Object(,))
            training = RangeSet(cells)
            profiles = WindowsSpreadsheetTransport.Capture(New Object(,) {{"Profile", "x"}, {"=P0", "Control"}, {"P1", "Treated"}},
                SpreadsheetRangeReference.FromAddress("L2:M4", "Profiles", "Synthetic")).Data
        End Sub

        Friend Sub NumericProfiles()
            profiles = WindowsSpreadsheetTransport.Capture(New Object(,) {{"Profile", "x"}, {"P0", 0.0}, {"P1", 1.0}},
                SpreadsheetRangeReference.FromAddress("L2:M4", "Profiles", "Synthetic")).Data
        End Sub

        Friend ReadOnly Property Bridge As New CompetingRiskWorksheetBridge With {
            .ReadRanges = AddressOf ReadRanges, .ReadColumns = AddressOf ReadColumns, .OpenOutput = AddressOf OpenOutput,
            .OpenFineGrayWorkbook = AddressOf OpenFineGray}

        Friend Function DiscoverColumns(list As ListBox, numericOnly As Boolean) As Dictionary(Of String, VarColumnInfo)
            Return UIprocedures.DiscoverVariableHeaders(4, training.Ranges.Count, 16, 7, 100, list, numericOnly,
                Function(column) False, Function(column) training.Ranges(column - 4).Rows(0)(0).TextValue,
                Function(column, rows, numeric) If(numeric AndAlso column <> 5, 0, 6))
        End Function

        Private Function ReadRanges(pickers As IReadOnlyList(Of Excel2007RefEdit), statusArea As Integer,
                                    token As CancellationToken) As CompetingRiskCapture
            Dim areas = pickers.Select(Function(picker)
                If picker.Address = "Profiles" Then Return profiles
                Return training.Ranges.Single(Function(area) area.Rows(0)(0).TextValue = picker.Address)
            End Function).ToList()
            Return CaptureAreas(areas, token)
        End Function

        Private Function ReadColumns(columns As Integer(), statusArea As Integer, token As CancellationToken) As CompetingRiskCapture
            TrainingReads += 1
            Return CaptureAreas(columns.Select(Function(column) training.Ranges(column - 4)).ToList(), token)
        End Function

        Private Function CaptureAreas(areas As List(Of SpreadsheetRangeData), token As CancellationToken) As CompetingRiskCapture
            token.ThrowIfCancellationRequested()
            Return New CompetingRiskCapture With {
                .Data = New SpreadsheetRangeSetData With {.Ranges = areas}, .SheetIdentity = "synthetic-training",
                .Verify = Sub()
                              token.ThrowIfCancellationRequested()
                              If changed Then Throw New ArgumentException("Selected source cells changed.")
                          End Sub
            }
        End Function

        Friend Sub BeginScenario(name As String)
            scenario = name
            writer = New RecordingCompetingRiskWriter With {.FailAt = If(name = "partial", 2, 0)}
            artifacts = Array.Empty(Of String)()
            changed = False
            Creations = 0
            readCount = 0
            consentCount = 0
            BeforeOpenOutput = Nothing
            Plots.Clear()
            fineWriters.Clear()
            fineArtifacts.Clear()
            WorkbookEvents.Clear()
            Closed = 0
            ActiveSheet = Nothing
            TrainingReads = 0
            BeforeFineGrayConfirm = Nothing
        End Sub

        Private Function OpenFineGray() As DetachedWorkbookHost
            Assert.AreEqual(ownerThread, Thread.CurrentThread.ManagedThreadId)
            BeforeOpenOutput?.Invoke()
            If scenario = "protected" OrElse scenario = "chart-blocked" Then Throw New ArgumentException("Synthetic destination unavailable.")
            Return New DetachedWorkbookHost With {
                .Confirm = Function(notice)
                               consentCount += 1
                               WorkbookEvents.Add("confirm")
                               BeforeFineGrayConfirm?.Invoke()
                               If scenario = "source-changed" Then changed = True
                               Return scenario <> "declined"
                           End Function,
                .Create = Function()
                              Creations += 1
                              WorkbookEvents.Add("create")
                              Return New OwnedReportWorkbook With {
                                  .AddSheet = Function(name)
                                                  WorkbookEvents.Add("sheet:" & name)
                                                  Dim sink As New RecordingCompetingRiskWriter With {
                                                      .FailAt = If(name <> "Data" AndAlso scenario = "partial", 1, 0)}
                                                  fineWriters.Add(name, sink)
                                                  Return sink
                                              End Function,
                                  .ObserveBlock = Sub(sink, placement)
                                                      fineArtifacts.Add(placement.Artifact.Id)
                                                      WorkbookEvents.Add("write:" & placement.Artifact.Id)
                                                  End Sub,
                                  .Draw = Sub(sink, areas, completed, checkpoint)
                                              checkpoint()
                                              Assert.AreSame(fineWriters(WindowsFineGrayWorkbook.ReportName), sink)
                                              Assert.IsTrue(DirectCast(sink, RecordingCompetingRiskWriter).Blocks.All(Function(block) block.EndColumn < areas(0).StartColumn))
                                              If scenario = "chart-fault" Then Throw New ArgumentException("Simulated rendering failure.")
                                              Plots.AddRange(completed)
                                              WorkbookEvents.Add("charts")
                                          End Sub,
                                  .Disclosure = Function(sink, area, notice)
                                                    WorkbookEvents.Add("note")
                                                    Return True
                                                End Function,
                                  .Activate = Sub(sink)
                                                  ActiveSheet = fineWriters.Single(Function(item) item.Value Is sink).Key
                                                  WorkbookEvents.Add("active:" & ActiveSheet)
                                              End Sub,
                                  .CloseUnsaved = Sub()
                                                      Closed += 1
                                                      fineWriters.Clear()
                                                      fineArtifacts.Clear()
                                                      Plots.Clear()
                                                      WorkbookEvents.Add("close")
                                                  End Sub}
                          End Function}
        End Function

        Private Function OpenOutput(source As CompetingRiskCapture, prediction As CompetingRiskCapture, kind As Integer,
                                    address As String, current As Func(Of Boolean)) As CompetingRiskOutputLease
            BeforeOpenOutput?.Invoke()
            source.Verify.Invoke()
            Dim destination = If(kind = 0, SpreadsheetOutputDestination.CurrentWorksheet,
                If(kind = 1, SpreadsheetOutputDestination.NewWorksheet, SpreadsheetOutputDestination.NewWorkbook))
            Dim lifecycle As New WindowsDocumentLifecycle
            Dim session As New StatisticalOutputSession(New OptionalChartInputGuard(lifecycle, current),
                Function()
                    If kind <> 0 Then Creations += 1
                    Return writer
                End Function)
            Return New CompetingRiskOutputLease(session, Function()
                Assert.AreEqual(ownerThread, Thread.CurrentThread.ManagedThreadId, "Output must run on the Excel form thread.")
                If scenario = "publish-error" Then Throw New ArgumentException("Synthetic destination error")
                If kind = 0 AndAlso String.IsNullOrEmpty(address) Then Throw New ArgumentException("Choose the output range.")
                Dim target As New SpreadsheetOutputTarget With {.Destination = destination, .WorksheetName = "Output",
                    .StartRow = If(scenario = "outside-grid", 1048576, 15), .StartColumn = 11}
                Dim sink As New ExcelDnaSharedOutputHost With {
                    .Target = Function(actual) target,
                    .Identities = Function(actual) Tuple.Create("synthetic-book", "synthetic-output"),
                    .Revalidate = Sub()
                                      source.Verify.Invoke()
                                      If prediction IsNot Nothing Then prediction.Verify.Invoke()
                                  End Sub,
                    .Inspect = Function(actual, intent)
                                   readCount += 1
                                   artifacts = intent.Regions.Select(Function(region) region.ArtifactId).ToArray()
                                   If scenario = "declined" OrElse scenario = "source-changed" OrElse scenario = "changed-consent" Then
                                       Return New WriteInspection(intent, OutputOccupancy.Occupied,
                                           If(scenario = "changed-consent", readCount.ToString(), "same"), {artifacts(0)}, hasValues:=True)
                                   End If
                                   Return New WriteInspection(intent, OutputOccupancy.Empty, "same", Nothing)
                               End Function,
                    .Confirm = Function(observation)
                                   consentCount += 1
                                   changed = scenario = "source-changed"
                                   Return scenario <> "declined"
                               End Function
                }
                Return New CompetingRiskDestination With {
                    .Target = target, .WriterHost = sink,
                    .Inspect = Function(bounds) New OutputTargetFacts(protectedSheet:=scenario = "protected",
                       mergedConflict:=bounds IsNot Nothing AndAlso scenario = "merged", resolvedWorksheetName:="Output"),
                    .SourceBounds = If(scenario = "overlap", {New OutputRectangle(15, 11, 20, 12)}, Array.Empty(Of OutputRectangle)()),
                    .InspectChartAreas = Sub(areas)
                                             If scenario = "chart-blocked" Then Throw New ArgumentException("Occupied chart area.")
                                         End Sub,
                    .InspectWriterChartAreas = Sub(actual, areas)
                                                   Assert.AreSame(writer, actual)
                                               End Sub,
                    .RenderCharts = Sub(actual, areas, completed, checkpoint)
                                        checkpoint()
                                        Assert.AreSame(writer, actual)
                                        Assert.AreEqual(ownerThread, Thread.CurrentThread.ManagedThreadId)
                                        Assert.IsTrue(writer.Blocks.All(Function(block) block.StartColumn < areas(0).StartColumn))
                                        If scenario = "chart-fault" Then Throw New ArgumentException("Simulated rendering failure.")
                                        Plots.AddRange(completed)
                                    End Sub
                }
            End Function)
        End Function

        Friend ReadOnly Property Blocks As List(Of ResultTableOutputBlock)
            Get
                Return If(fineWriters.Count = 0, writer.Blocks, fineWriters.Values.SelectMany(Function(sink) sink.Blocks).ToList())
            End Get
        End Property

        Friend ReadOnly Property Plots As New List(Of CumulativeIncidencePlot)

        Friend Function Values(id As String) As Object(,)
            Dim index = If(fineWriters.Count = 0, Array.IndexOf(artifacts, id), fineArtifacts.IndexOf(id))
            Assert.IsTrue(index >= 0 AndAlso index < Blocks.Count, id)
            Return Blocks(index).Model.Values
        End Function

        Friend Sub Trace(method As String, distinctFits As Integer, message As String)
            Dim directory = Environment.GetEnvironmentVariable("BESHSTAT_COMPETING_RISK_SCREENSHOTS")
            If String.IsNullOrEmpty(directory) Then Return
            IO.Directory.CreateDirectory(directory)
            File.AppendAllText(Path.Combine(directory, "windows-workflow.tsv"),
                String.Join(vbTab, {method, scenario, "synthetic-training", distinctFits.ToString(), consentCount.ToString(),
                    readCount.ToString(), Creations.ToString(), Blocks.Count.ToString(), String.Join(",", If(fineArtifacts.Count = 0, artifacts, fineArtifacts.ToArray())),
                    TrainingReads.ToString(), Closed.ToString(), ActiveSheet, String.Join(",", WorkbookEvents),
                    message.Replace(vbCr, " ").Replace(vbLf, " ")}) & vbLf)
        End Sub
    End Class
    <TestMethod>
    Public Sub FineGrayPopulationKeepsTextWorksheetRoles()
        Sta(Sub()
                Using fg As New Ui4Cox(HelpTopic.FineGray), cox As New Ui4Cox(HelpTopic.CoxRegression)
                    Dim headers = {"ID", "Time", "Status", "x", "Group", "Empty"}
                    Dim read As Func(Of ListBox, Boolean, Dictionary(Of String, VarColumnInfo)) =
                        Function(list, numericOnly)
                            Return UIprocedures.DiscoverVariableHeaders(1, headers.Length, 16, 7, 100, list, numericOnly,
                                Function(column) False, Function(column) headers(column - 1),
                                Function(column, rows, numeric) If(column = 6 OrElse (numeric AndAlso column <> 2), 0, 6))
                        End Function
                    fg.PopulateVariableChoices(read)
                    cox.PopulateVariableChoices(read)
                    CollectionAssert.AreEqual({"ID | VarA", "Time | VarB", "Status | VarC", "x | VarD", "Group | VarE"},
                        fg.lbAllColumns.Items.Cast(Of String)().ToArray())
                    CollectionAssert.AreEqual({"Time | VarB"}, cox.lbAllColumns.Items.Cast(Of String)().ToArray())
                    Assert.IsTrue(fg.FgSubject.Items.Contains("ID | VarA"))
                    Assert.IsTrue(fg.FgCensorGroup.Items.Contains("Group | VarE"))
                    Assert.AreEqual("Pooled (default)", fg.FgCensorGroup.Items(0).ToString())
                    Assert.AreEqual("(None)", fg.FgSubject.Items(0).ToString())
                    Assert.AreEqual(0, fg.FgCensorGroup.SelectedIndex)
                    fg.FgSubject.SelectedItem = "ID | VarA"
                    fg.FgCensorGroup.SelectedItem = "Group | VarE"
                    fg.PopulateVariableChoices(read)
                    Assert.AreEqual(-1, fg.FgSubject.SelectedIndex, "Review after reload")
                    Assert.AreEqual(-1, fg.FgCensorGroup.SelectedIndex, "Review after reload")
                End Using
            End Sub)
    End Sub

    <TestMethod>
    Public Sub StatusDiscoveryDoesNotCarryRolesAcrossRanges()
        Sta(Sub()
                Using form As New Ui4KMandLogRank("Aalen–Johansen", HelpTopic.AalenJohansen)
                    Dim grid = form.AjStatusMap, selector = form.AjStatusType, binding = form.AalenJohansenStatusBinding
                    Dim rows As Object(,) = {{"Status"}, {0.0}, {1.0}, {2.0}}
                    Dim first = WindowsSpreadsheetTransport.Capture(rows, SpreadsheetRangeReference.FromAddress("A1:A4", "Data", "Book")).Data
                    Dim second = WindowsSpreadsheetTransport.Capture(rows, SpreadsheetRangeReference.FromAddress("B1:B4", "Data", "Book")).Data
                    WindowsCompetingRiskWorkflow.Discover(grid, selector, first, 0, True, binding, "sheet-1")
                    grid.Rows(1).Cells(1).Value = "Prior clinical meaning"
                    grid.Rows(1).Cells(3).Value = True
                    grid.Rows.Add("9", "Absent cause", False, False)
                    WindowsCompetingRiskWorkflow.Discover(grid, selector, first, 0, True, binding, "sheet-1")
                    Assert.AreEqual("Prior clinical meaning", CStr(grid.Rows(1).Cells(1).Value))
                    Assert.AreEqual("Absent cause", CStr(grid.Rows(3).Cells(1).Value))
                    WindowsCompetingRiskWorkflow.Discover(grid, selector, second, 0, True, binding, "sheet-1")
                    Assert.AreEqual("1", CStr(grid.Rows(1).Cells(1).Value))
                    Assert.IsFalse(CBool(grid.Rows(1).Cells(3).Value))
                    grid.Rows(1).Cells(3).Value = True
                    Dim text As Object(,) = {{"Status"}, {"01"}, {"1"}, {" 1 "}, {"a"}, {"A"}}
                    Dim recoded = WindowsSpreadsheetTransport.Capture(text, SpreadsheetRangeReference.FromAddress("B1:B6", "Data", "Book")).Data
                    Assert.ThrowsException(Of ArgumentException)(Sub() binding.RequireSource(grid, recoded, True, "sheet-1", False, True))
                    WindowsCompetingRiskWorkflow.Discover(grid, selector, recoded, 0, True, binding, "sheet-1")
                    Assert.AreEqual(1, selector.SelectedIndex)
                    CollectionAssert.AreEqual({"01", "1", " 1 ", "a", "A"}, grid.Rows.Cast(Of DataGridViewRow)().
                        Where(Function(row) Not row.IsNewRow).Select(Function(row) CStr(row.Cells(0).Value)).ToArray())
                    Assert.ThrowsException(Of ArgumentException)(Sub() binding.RequireSource(grid, recoded, True, "replacement", False, False))
                    Assert.AreEqual(1, grid.Rows.Count, "Only the new-row placeholder survives.")
                End Using
            End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(100)> <DataRow(125)> <DataRow(150)>
    Public Sub FreshCompetingRiskPagesFitTheirParentsAtSimulatedScale(percent As Integer)
        Sta(Sub()
                Using aj As New Ui4KMandLogRank("Aalen–Johansen", HelpTopic.AalenJohansen),
                      fg As New Ui4Cox(HelpTopic.FineGray)
                    Realize(aj)
                    Realize(fg)
                    aj.TabMultipage.SelectedTab = aj.TabPageAalenJohansen
                    fg.TabControl1.SelectedTab = fg.TabPageFineGray
                    For index = 0 To 11
                        aj.AjStatusMap.Rows.Add(index.ToString(), "Cause " & index.ToString(), index = 0, index > 0)
                        fg.FgStatusMap.Rows.Add(index.ToString(), "Cause " & index.ToString(), index = 0, index = 1)
                        fg.FgReferences.Rows.Add("D", "A long reference level", False)
                    Next
                    For Each combo In {fg.FgSubject, fg.FgCensorGroup}
                        combo.Items.Add("A long worksheet column heading | VarD")
                        combo.SelectedIndex = 0
                    Next
                    If percent <> 100 Then
                        Dim scale As Single = percent / 100.0F
                        aj.Scale(New SizeF(scale, scale))
                        fg.Scale(New SizeF(scale, scale))
                    End If
                    Application.DoEvents()
                    Snapshot(aj, "windows-aj-options-" & percent.ToString())
                    Snapshot(fg, "windows-fg-options-" & percent.ToString())
                    CheckPageBounds(aj.TabPageAalenJohansen)
                    CheckPageBounds(fg.TabPageFineGray)
                    fg.TabControl1.SelectedTab = fg.TabPageFineGrayResults
                    CheckPageBounds(fg.TabPageFineGrayResults)
                    aj.TabMultipage.SelectedTab = aj.TabPage1
                    fg.TabControl1.SelectedTab = fg.TabPage1
                    Snapshot(aj, "windows-aj-input-" & percent.ToString())
                    Snapshot(fg, "windows-fg-input-" & percent.ToString())
                    fg.TabControl1.SelectedIndex = 1
                    Snapshot(fg, "windows-fg-model-" & percent.ToString())
                End Using
            End Sub)
    End Sub

    Private Shared Sub CheckPageBounds(parent As Control)
        For Each child As Control In parent.Controls
            Assert.IsTrue(parent.ClientRectangle.Contains(child.Bounds),
                parent.Name & " " & parent.ClientRectangle.ToString() & " clips " & child.Name & " " & child.Bounds.ToString())
            If TypeOf child Is GroupBox Then CheckPageBounds(child)
            Dim grid = TryCast(child, DataGridView)
            If grid IsNot Nothing Then CheckGridWidth(grid)
        Next
    End Sub
    <TestMethod>
    Public Sub AalenJohansenTabStaysFixedAndLegacyModesCannotEnterIt()
        Sta(Sub()
                Using aj As New Ui4KMandLogRank("Aalen–Johansen", HelpTopic.AalenJohansen),
                      km As New Ui4KMandLogRank("Kaplan-Meier Plot", HelpTopic.KaplanMeierPlot),
                      logrank As New Ui4KMandLogRank("Logrank Test", HelpTopic.LogrankTest)
                    For Each form In {aj, km, logrank}
                        Dim handle = form.TabMultipage.Handle
                        Assert.AreSame(form.TabPage1, form.TabMultipage.SelectedTab, "Initial page")
                        Assert.AreSame(form.AjMapGroup, form.AjStatusMap.Parent)
                        Assert.IsFalse(form.AjStatusMap.AutoGenerateColumns)
                        Assert.AreEqual(4, form.AjStatusMap.Columns.Count)
                    Next
                    CollectionAssert.AreEqual({aj.TabPage1, aj.TabPageAalenJohansen}, aj.TabMultipage.TabPages.Cast(Of TabPage)().ToArray())
                    Assert.IsNull(aj.TabPage_OptionsLogRank.Parent)
                    Assert.IsNull(aj.TabPage_OptionsKM.Parent)
                    For Each form In {km, logrank}
                        CollectionAssert.AreEqual({form.TabPage1, form.TabPage_OptionsLogRank, form.TabPage_OptionsKM},
                            form.TabMultipage.TabPages.Cast(Of TabPage)().ToArray())
                        Assert.IsNull(form.TabPageAalenJohansen.Parent)
                    Next
                    Assert.AreEqual("Event status", aj.lblCensor.Text)
                    Assert.AreEqual("input units", aj.AjTimeUnit.Text)
                    Assert.IsFalse(aj.RefEdit4_StrataID.Visible)
                    Realize(aj)
                    aj.TabMultipage.SelectedTab = aj.TabPage_OptionsLogRank
                    Assert.AreSame(aj.TabPage1, aj.TabMultipage.SelectedTab, "AJ rejects legacy options")
                    aj.TabMultipage.SelectedTab = aj.TabPageAalenJohansen
                    Application.DoEvents()
                    Dim before = Geometry(aj.TabPageAalenJohansen)
                    aj.AjStatusMap.Rows.Add("0", "Censored", True, False)
                    aj.AjStatusMap.Rows.Add("1", "Cause 1", False, True)
                    aj.AjStatusMap.Rows.Add("2", "Cause 2", False, True)
                    Dim selected As SpreadsheetCellValue() = Nothing
                    Dim map = WindowsCompetingRiskWorkflow.ReadMap(aj.AjStatusMap, True, False, selected)
                    Assert.AreEqual(2, map.Causes.Count)
                    Assert.AreEqual(2, selected.Length)
                    CheckGeometry(before, aj.TabPageAalenJohansen)
                    CheckGridWidth(aj.AjStatusMap)
                    Snapshot(aj, "windows-aalen-johansen")
                    For Each form In {km, logrank}
                        form.TabMultipage.SelectedTab = form.TabPageAalenJohansen
                        Assert.AreSame(form.TabPage1, form.TabMultipage.SelectedTab, "Legacy modes reject AJ options")
                    Next
                    Assert.AreEqual(CInt(HelpTopic.AalenJohansen), CInt(aj.Tag))
                End Using
            End Sub)
    End Sub

    <TestMethod>
    Public Sub FineGrayTabKeepsCoxOptionsAndAcceptsOnlyAnExplicitTarget()
        Sta(Sub()
                Using fg As New Ui4Cox(HelpTopic.FineGray), cox As New Ui4Cox(HelpTopic.CoxRegression)
                    Dim fgHandle = fg.TabControl1.Handle, coxHandle = cox.TabControl1.Handle
                    CollectionAssert.AreEqual({fg.TabPage1, fg.TabPage2, fg.TabPageFineGray, fg.TabPageFineGrayResults},
                        fg.TabControl1.TabPages.Cast(Of TabPage)().ToArray())
                    CollectionAssert.AreEqual({cox.TabPage1, cox.TabPage2, cox.TabPage3_Options},
                        cox.TabControl1.TabPages.Cast(Of TabPage)().ToArray())
                    Assert.IsNull(fg.TabPage3_Options.Parent)
                    Assert.IsNull(cox.TabPageFineGray.Parent)
                    Assert.IsNull(cox.TabPageFineGrayResults.Parent)
                    Assert.AreSame(fg.TabPage1, fg.TabControl1.SelectedTab, "Initial page")
                    Assert.AreEqual("Fine–Gray Regression", fg.Text)
                    Assert.AreEqual("Event status *", fg.lblCensor.Text)
                    Assert.AreEqual("input units", fg.FgTimeUnit.Text)
                    Assert.IsFalse(fg.lbStrata.Enabled)
                    Assert.IsFalse(fg.btn2Interactions.Enabled)
                    Assert.IsTrue(cox.btn2Interactions.Enabled)
                    Realize(fg)
                    fg.TabControl1.SelectedTab = fg.TabPage3_Options
                    Assert.AreSame(fg.TabPage1, fg.TabControl1.SelectedTab, "FG rejects Cox options")
                    cox.TabControl1.SelectedTab = cox.TabPageFineGray
                    Assert.AreSame(cox.TabPage1, cox.TabControl1.SelectedTab, "Cox rejects FG options")
                    fg.TabControl1.SelectedTab = fg.TabPageFineGray
                    Application.DoEvents()
                    Dim before = Geometry(fg.TabPageFineGray)
                    fg.FgStatusMap.Rows.Add("c", "Censor", True, False)
                    fg.FgStatusMap.Rows.Add(" event ", "Event", False, True)
                    fg.FgStatusMap.Rows.Add("Event", "Competitor", False, False)
                    Dim selected As SpreadsheetCellValue() = Nothing
                    Dim map = WindowsCompetingRiskWorkflow.ReadMap(fg.FgStatusMap, False, True, selected)
                    Assert.AreEqual(" event ", selected.Single().TextValue)
                    Assert.AreEqual(2, map.Causes.Count)
                    fg.FgReferences.Rows.Add("D", "reference", False)
                    fg.FgHorizons.Text = "0 1 4"
                    CheckGeometry(before, fg.TabPageFineGray)
                    Assert.AreEqual(3, fg.FgReferences.Columns.Count)
                    Assert.IsFalse(fg.FgReferences.AutoGenerateColumns)
                    CheckGridWidth(fg.FgStatusMap)
                    CheckGridWidth(fg.FgReferences)
                    Snapshot(fg, "windows-fine-gray")
                End Using
            End Sub)
    End Sub

    <TestMethod>
    Public Sub NativeTypedAalenJohansenPathKeepsAllFailuresWhenOnlyOneCauseIsShown()
        Dim data As Object(,) = {{"ID", "Time", "Status"}, {"S01", 0.0, 0.0}, {"S02", 1.0, 1.0}, {"S03", 1.0, 2.0},
            {"S04", 1.0, 0.0}, {"S05", 2.0, 0.0}, {"S06", 3.0, 1.0}, {"S07", 3.0, 1.0}, {"S08", 3.0, 2.0},
            {"S09", 4.0, 2.0}, {"S10", 4.0, 0.0}}
        Dim options = WindowsCompetingRiskWorkflow.FirstEvent(StatusMap(), 1, 2, 0, -1, True, True, "days")
        Dim output = WindowsCompetingRiskWorkflow.AalenJohansen(RangeSet(data), options, {SpreadsheetCellValue.NumberCell(1)}, CancellationToken.None)
        Dim incidence = Table(output, "competing-risk-incidence")
        CollectionAssert.AreEqual({10, 9, 6, 5, 2}, Enumerable.Range(1, 5).Select(Function(row) CInt(incidence(row, 2))).ToArray())
        Assert.AreEqual(7.0 / 45, CDbl(incidence(5, 6)), 1.0E-12)
        Assert.AreEqual(19.0 / 45, CDbl(incidence(5, 9)), 1.0E-12)
        Dim layout = OutputLayoutPlanner.Create(output, New SpreadsheetOutputTarget With {.StartRow = 10, .StartColumn = 11})
        Assert.AreEqual(4, layout.Placements.Where(Function(item) item.Bounds IsNot Nothing).Count())
        Assert.IsTrue(layout.UsedBounds.StartColumn = 11)
        CheckSafeWorksheetWrites(output)
    End Sub

    <DataTestMethod>
    <DataRow(0.0, 1.4686269665968859)> <DataRow(200.0, 2.0275220056761980E40)> <DataRow(-200.0, 1.0637937151741223E-40)>
    Public Sub NativeFineGrayUsesTheOriginalUnitFitAndItsDetachedPredictions(shift As Double, expectedBaseline As Double)
        Dim data As Object(,) = {{"ID", "Time", "Status", "x"}, {"A", 1.0, 2.0, 1.0 + shift}, {"B", 2.0, 0.0, shift},
            {"C", 3.0, 1.0, shift}, {"D", 3.0, 1.0, 1.0 + shift}, {"E", 4.0, 1.0, shift}, {"F", 4.0, 1.0, 1.0 + shift}}
        Dim options As New FineGrayInputOptions(WindowsCompetingRiskWorkflow.FirstEvent(StatusMap(), 1, 2, 0, -1, True, True, "days"),
            SpreadsheetCellValue.NumberCell(1), {3})
        Dim fit = WindowsCompetingRiskWorkflow.FitFineGray(RangeSet(data), options, CancellationToken.None)
        Dim profileSource = WindowsSpreadsheetTransport.Capture(New Object(,) {{"Profile", "x"}, {"=P0", shift}, {"P1", 1.0 + shift}},
            SpreadsheetRangeReference.FromAddress("L2:M4", "Profiles", "Synthetic")).Data
        Dim projected = FineGrayApplicationService.Project(fit, CompetingRiskWorksheetWorkflow.Prediction(profileSource, {4.0, 5.0}))
        Assert.AreSame(fit, projected.Model)
        Assert.IsTrue(projected.CoefficientInferenceAvailable)
        Assert.AreEqual(Math.Log(5 / Math.Sqrt(63)), CDbl(Table(projected.Output, "fine-gray-coefficients")(1, 1)), 1.0E-12)
        Assert.AreEqual(1.0, CDbl(Table(projected.Output, "fine-gray-baseline")(2, 5)) / expectedBaseline, 1.0E-9)
        Dim predictions = Table(projected.Output, "fine-gray-predictions")
        Assert.AreEqual("=P0", CStr(predictions(1, 0)))
        Assert.AreEqual(0.7697586026125159, CDbl(predictions(1, 3)), 1.0E-12)
        Assert.IsNull(predictions(2, 3))
        Assert.AreEqual(0.6035272747809773, CDbl(predictions(3, 3)), 1.0E-12)
        CheckSafeWorksheetWrites(projected.Output)
    End Sub

    Private Shared Sub CheckSafeWorksheetWrites(document As OutputDocument)
        For Each state In {"empty", "declined", "changed", "protected", "write-fault", "stale", "cancelled"}
            Dim destination As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet,
                .WorksheetName = "Output", .StartRow = 10, .StartColumn = 11}
            Dim written As New RecordingCompetingRiskWriter With {.FailAt = If(state = "write-fault", 2, 0)}
            Dim acquisitions = 0, inspections = 0, confirmations = 0
            Dim input As New WindowsDocumentLifecycle
            Dim guard As New OptionalChartInputGuard(input, Function() True)
            Dim host As New ExcelDnaSharedOutputHost With {
                .Revalidate = Sub()
                                  If state = "stale" Then Throw New DocumentLifecycleException(DocumentInvalidationReason.WorkbookClosed)
                                  If state = "cancelled" Then Throw New OperationCanceledException()
                              End Sub,
                .Target = Function(writer) destination,
                .Identities = Function(writer) Tuple.Create("synthetic-book", "synthetic-output"),
                .Inspect = Function(writer, intent)
                               inspections += 1
                               Assert.AreEqual("Output", intent.WorksheetName)
                               If state = "protected" Then Return New WriteInspection(intent, OutputOccupancy.Rejected, "protected", Nothing)
                               If state = "declined" Then Return New WriteInspection(intent, OutputOccupancy.Occupied, "occupied",
                                   {intent.Regions(0).ArtifactId}, hasValues:=True)
                               Return New WriteInspection(intent, OutputOccupancy.Empty,
                                   If(state = "changed", inspections.ToString(), "same"), Nothing)
                           End Function,
                .Confirm = Function(observation)
                               confirmations += 1
                               Return False
                           End Function
            }
            Using session As New StatisticalOutputSession(guard, Function()
                                                                     acquisitions += 1
                                                                     Return written
                                                                 End Function)
                If state = "stale" Then
                    Assert.ThrowsException(Of DocumentLifecycleException)(
                        Sub() WindowsCompetingRiskWorkflow.WritePrepared(document, session, host))
                    Assert.AreEqual(0, acquisitions)
                    Continue For
                End If
                If state = "cancelled" Then
                    Assert.ThrowsException(Of OperationCanceledException)(
                        Sub() WindowsCompetingRiskWorkflow.WritePrepared(document, session, host))
                    Assert.AreEqual(0, acquisitions)
                    Continue For
                End If
                Dim result = WindowsCompetingRiskWorkflow.WritePrepared(document, session, host)
                Assert.AreEqual(1, acquisitions)
                Select Case state
                    Case "empty"
                        Assert.AreEqual(OutputWriteState.Completed, result.State)
                        Assert.AreEqual(2, inspections)
                        Dim artifacts = document.Artifacts.OfType(Of OutputTableArtifact)().ToArray()
                        CollectionAssert.AreEqual(artifacts.Select(Function(artifact) artifact.Id).ToArray(),
                            result.ConfirmedWritten.Select(Function(region) region.ArtifactId).ToArray())
                        Assert.AreEqual(artifacts.Length, written.Blocks.Count)
                        For index = 0 To artifacts.Length - 1
                            CollectionAssert.AreEqual(artifacts(index).Model.Values.Cast(Of Object)().ToArray(),
                                written.Blocks(index).Model.Values.Cast(Of Object)().ToArray())
                        Next
                    Case "declined"
                        Assert.AreEqual(1, confirmations)
                        Assert.AreEqual(OutputWriteState.CancelledByUser, result.State)
                    Case "changed", "protected"
                        Assert.AreEqual(OutputWriteState.RejectedBeforeWrite, result.State)
                    Case "write-fault"
                        Assert.AreEqual(OutputWriteState.PartiallyWritten, result.State)
                        Assert.AreEqual(1, result.ConfirmedWritten.Count)
                        Assert.IsTrue(result.MutationMayHaveOccurred)
                        Assert.IsFalse(result.RollbackSucceeded)
                End Select
                If state = "declined" OrElse state = "changed" OrElse state = "protected" Then
                    Assert.AreEqual(0, written.Blocks.Count)
                    Assert.IsFalse(result.MutationMayHaveOccurred)
                End If
            End Using
        Next
    End Sub

    <DataTestMethod>
    <DataRow("violin", 0, -1)> <DataRow("violin", 1, -1)> <DataRow("violin", 2, -1)>
    <DataRow("ratios", 0, 52)> <DataRow("ratios", 1, -1)> <DataRow("ratios", 2, -1)>
    <DataRow("short", 0, 51)> <DataRow("decline-extract", 2, 51)>
    <DataRow("table", 1, 52)> <DataRow("overwrite", 0, -1)> <DataRow("changed", 0, -1)>
    <DataRow("input-only", 1, 52)> <DataRow("both", 0, 51)> <DataRow("blocked", 0, -1)>
    <DataRow("histogram", 0, -1)> <DataRow("histogram", 1, 52)> <DataRow("histogram", 2, 51)>
    <DataRow("histogram-write-fault", 1, -1)> <DataRow("histogram-place-fault", 2, -1)>
    <DataRow("histogram-box-fault", 0, -1)>
    Public Sub PlannedPublicationPromptsOnlyForRealDecisionsAndOwnsTheEarlyHistogram(
            scenario As String, destinationKind As Integer, maximum As Integer)
        Dim events As New List(Of String)
        Dim previews As New List(Of String)
        Dim opts As New TwoByTwoReportOptions With {.Fisher = True, .ChiSquare = True, .Association = True,
            .Liddell = True, .OddsRatio = True, .RiskRatio = True}
        Dim report = Ui82x2.PrepareRatioReport(Nothing, 12, 8, 6, 14, opts, False)
        Dim document = If(scenario = "violin", New OutputDocument(Array.Empty(Of OutputArtifact)()),
                          StatisticalOutputSession.DescribeTables(report.ToLegacyTables()))
        Dim drawings As New List(Of NativeWorksheetDrawing)
        Dim writer As New RecordingCompetingRiskWriter With {
            .FailAt = If(scenario = "histogram-write-fault", 1, 0),
            .BeforeTransfer = Sub() events.Add("write")}
        Dim histogram = scenario.StartsWith("histogram", StringComparison.Ordinal)
        Dim owned As OwnedWorksheetDrawing = Nothing
        Dim fullCells = If(scenario = "violin", 0, 52)
        If histogram Then
            Dim sample As New MultiGroupsUnpairedData With {
                .X = {New Double() {1, 2, 2, 5}, New Double() {2, 4, 6}}, .varNames = {"G1", "G2"}}
            Dim prepared = WindowsMannWhitneyChart.Prepare(sample, True, True, True, True, 0.05)
            document = StatisticalOutputSession.DescribeTables(prepared.Tables)
            fullCells = document.Artifacts.OfType(Of OutputTableArtifact)().
                Sum(Function(table) table.Model.RowCount * table.Model.ColumnCount)
            maximum = If(maximum = 52, fullCells, If(maximum = 51, fullCells - 1, maximum))
            drawings.Add(New NativeWorksheetDrawing("Box plot",
                Sub(sheet, area, notice)
                    events.Add("box")
                    If scenario = "histogram-box-fault" Then Throw New InvalidOperationException()
                End Sub))
            drawings.Add(UibyID.MannWhitneyHistogramDrawing(prepared.Histogram,
                Function(sheet, area)
                    events.Add("create")
                    CategoricalHistogramExcel.BindPreparedSeries(prepared.Histogram, New CategoricalHistogramAppearance(),
                        Sub(name, categories, values, chartKind, fill, transparency, outline, weight)
                            CollectionAssert.AreEqual(prepared.Histogram.BinMidpoints, categories)
                            Assert.IsTrue(values.All(Function(value) If(name = "G1 [sample 1]", value >= 0, value <= 0)))
                            events.Add("bind " & name)
                        End Sub)
                    owned = New OwnedWorksheetDrawing(Nothing,
                        Sub(finalArea)
                            Assert.AreSame(area, finalArea)
                            events.Add("move")
                            If scenario = "histogram-place-fault" Then Throw New InvalidOperationException()
                        End Sub, Sub() events.Add("discard"))
                    Return owned
                End Function))
        ElseIf scenario = "violin" Then
            drawings.Add(New NativeWorksheetDrawing("Violin plot", Sub(sheet, area, notice) events.Add("violin")))
        ElseIf scenario <> "table" Then
            For Each spec In Ui82x2.PrepareRatioPlots(report, opts)
                Dim plot = spec
                drawings.Add(New NativeWorksheetDrawing(plot.Title, Sub(sheet, area, notice) events.Add(plot.Key)))
            Next
        End If
        Dim target As New SpreadsheetOutputTarget With {.Destination = CType(destinationKind, SpreadsheetOutputDestination),
            .StartRow = 10, .StartColumn = 4, .WorksheetName = "Output"}
        Dim omittedPosition As Tuple(Of Integer, Integer) = Nothing
        Dim sheetValues As New Dictionary(Of Tuple(Of Integer, Integer), Object)
        If scenario = "short" Then
            Dim full = WorksheetOutputPrefix.Create(document, target, Nothing)
            Dim omitted = full.Layout.Placements.Last().Bounds
            omittedPosition = Tuple.Create(omitted.EndRow, omitted.EndColumn)
            sheetValues.Add(omittedPosition, "Keep this cell")
            writer.RecordTransfer =
                Sub(block)
                    For row = 0 To block.Model.RowCount - 1
                        For column = 0 To block.Model.ColumnCount - 1
                            sheetValues(Tuple.Create(block.StartRow + row, block.StartColumn + column)) = block.Model.Values(row, column)
                        Next
                    Next
                End Sub
        End If
        Dim inspectionCount As Integer
        Dim inspect As Func(Of WriteIntent, WriteInspection) =
            Function(intent)
                inspectionCount += 1
                Dim occupied = scenario = "overwrite"
                Return New WriteInspection(intent, If(occupied, OutputOccupancy.Occupied, OutputOccupancy.Empty),
                    If(scenario = "changed", inspectionCount.ToString(), "same"),
                    If(occupied, {intent.Regions(0).ArtifactId}, Nothing), hasValues:=occupied)
            End Function
        Dim destination As New CompetingRiskDestination With {
            .Target = target, .Inspect = Function(area) New OutputTargetFacts(resolvedWorksheetName:="Output"),
            .DescribeIdentities = Function() Tuple.Create("test-book", "test-sheet"), .InspectRetained = inspect,
            .WriterHost = New ExcelDnaSharedOutputHost With {
                .Revalidate = Sub() events.Add("verify"),
                .Confirm = Function(observed)
                    events.Add("overwrite")
                    Return False
                End Function},
            .InspectChartAreas = Sub(areas)
                If scenario = "blocked" Then Throw New ArgumentException("Existing drawing.")
            End Sub,
            .InspectWriterChartAreas = Sub(actual, areas)
                Assert.AreSame(writer, actual)
            End Sub,
            .InspectOwnedChartArea = Sub(actual, bounds, provisional)
                Assert.AreSame(owned, provisional)
                Assert.AreSame(writer, actual)
                events.Add("owned-check")
            End Sub,
            .MarkExtract = Function(actual, bounds, notice)
                events.Add("disclosure")
                Return True
            End Function}
        Dim input = If(scenario = "input-only" OrElse scenario = "both", "Input truncated. Read 4 of 6 cells.", Nothing)
        Dim outcome As WriteResult = Nothing
        Using session As New StatisticalOutputSession(New OptionalChartInputGuard(New WindowsDocumentLifecycle(), Function() True),
            Function()
                events.Add("acquire")
                Return writer
            End Function)
            WindowsCompetingRiskWorkflow.Write(document, session, Function() destination,
                outputCells:=If(maximum < 0, CType(Nothing, Long?), maximum), inputWarning:=input, drawings:=drawings,
                confirmProjection:=Function(preview)
                    Assert.IsFalse(events.Contains("acquire"))
                    previews.Add(preview)
                    Return scenario <> "decline-extract"
                End Function, observeWrite:=Sub(result) outcome = result)
        End Using
        Dim declined = scenario = "decline-extract" OrElse scenario = "overwrite"
        Dim stale = scenario = "changed"
        Dim truncated = maximum >= 0 AndAlso maximum < fullCells
        Assert.AreEqual(If(truncated OrElse scenario = "blocked", 1, 0), previews.Count)
        If truncated Then StringAssert.Contains(previews(0), $"{maximum} of {fullCells}")
        If scenario = "both" Then StringAssert.Contains(previews(0), input)
        Assert.AreEqual(If(scenario = "overwrite", 1, 0), events.Where(Function(value) value = "overwrite").Count())
        Assert.AreEqual(If(declined OrElse stale, 0, 1), events.Where(Function(value) value = "acquire").Count())
        Dim cells = writer.Blocks.Sum(Function(block) block.Model.RowCount * block.Model.ColumnCount)
        Dim written = Not declined AndAlso Not stale AndAlso scenario <> "violin" AndAlso scenario <> "histogram-write-fault"
        Assert.AreEqual(If(written, If(truncated, maximum, fullCells), 0), cells)
        If omittedPosition IsNot Nothing Then
            Assert.AreEqual("Keep this cell", CStr(sheetValues(omittedPosition)))
            Assert.AreEqual(52, sheetValues.Count, "There are 51 newly written values and one unchanged sentinel.")
        End If
        If declined Then Assert.AreEqual(OutputWriteState.CancelledByUser, outcome.State)
        If stale Then Assert.AreEqual(OutputWriteState.RejectedBeforeWrite, outcome.State)
        If written AndAlso input IsNot Nothing Then Assert.IsTrue(events.Contains("disclosure"))
        If histogram Then
            CollectionAssert.AreEqual({"create", "bind G1 [sample 1]", "bind G2 [sample 2]", "write"},
                events.Where(Function(value) value = "create" OrElse value.StartsWith("bind ", StringComparison.Ordinal) OrElse value = "write").Take(4).ToArray())
            If written Then
                Assert.IsTrue(events.LastIndexOf("write") < events.IndexOf("box"))
                Assert.IsTrue(events.LastIndexOf("write") < events.IndexOf("owned-check"))
                If scenario = "histogram-box-fault" Then
                    Assert.IsFalse(events.Contains("move"))
                Else
                    Assert.IsTrue(events.IndexOf("box") < events.LastIndexOf("owned-check"))
                    Assert.IsTrue(events.LastIndexOf("owned-check") < events.IndexOf("move"))
                End If
            Else
                Assert.IsFalse(events.Contains("box"))
                Assert.IsFalse(events.Contains("move"))
            End If
            Assert.AreEqual(scenario <> "histogram", events.Contains("discard"))
        ElseIf scenario = "violin" Then
            Assert.AreEqual(1, events.Where(Function(value) value = "violin").Count())
        ElseIf written AndAlso scenario <> "blocked" AndAlso scenario <> "table" Then
            CollectionAssert.AreEqual({"odds-ratio", "risk-ratio"},
                events.Where(Function(value) value.EndsWith("-ratio", StringComparison.Ordinal)).ToArray())
        End If
    End Sub

    Private NotInheritable Class RecordingCompetingRiskWriter
        Inherits ExcelDnaResultWriter

        Friend ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Friend Property FailAt As Integer
        Friend Property BeforeTransfer As System.Action
        Friend Property RecordTransfer As Action(Of ResultTableOutputBlock)

        Friend Overrides Sub EnsureOutputWorksheet()
            Assert.IsTrue(WriteLiteralText)
        End Sub

        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                      format As String, alpha As Double?, autoFit As Boolean,
                                                      Optional plannedBounds As OutputRectangle = Nothing)
            BeforeTransfer?.Invoke()
            If Blocks.Count + 1 = FailAt Then Throw New InvalidOperationException("Synthetic write fault.")
            Assert.IsFalse(autoFit)
            Assert.AreEqual(block.StartRow, plannedBounds.StartRow)
            Assert.AreEqual(block.StartColumn, plannedBounds.StartColumn)
            Assert.AreEqual(block.EndRow, plannedBounds.EndRow)
            Assert.AreEqual(block.EndColumn, plannedBounds.EndColumn)
            RecordTransfer?.Invoke(block)
            Blocks.Add(block)
        End Sub
    End Class

    Private Shared Function RangeSet(data As Object(,)) As SpreadsheetRangeSetData
        Dim source As New SpreadsheetRangeSetData()
        For column = 0 To data.GetLength(1) - 1
            Dim values(data.GetLength(0) - 1, 0) As Object
            For row = 0 To data.GetLength(0) - 1
                values(row, 0) = data(row, column)
            Next
            Dim letter = SpreadsheetRangeAddress.ColumnLetters(4 + column)
            Dim address = letter & "11:" & letter & (10 + data.GetLength(0)).ToString()
            source.Ranges.Add(WindowsSpreadsheetTransport.Capture(values,
                SpreadsheetRangeReference.FromAddress(address, "Training", "Synthetic")).Data)
        Next
        Return source
    End Function

    Private Shared Function StatusMap() As CompetingRiskStatusMap
        Return New CompetingRiskStatusMap(New CompetingRiskStatusDefinition(SpreadsheetCellValue.NumberCell(0), "Censored"),
            {New CompetingRiskStatusDefinition(SpreadsheetCellValue.NumberCell(1), "Target"),
             New CompetingRiskStatusDefinition(SpreadsheetCellValue.NumberCell(2), "Competitor")})
    End Function

    Private Shared Function Table(output As OutputDocument, id As String) As Object(,)
        Return output.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(item) item.Id = id).Model.Values
    End Function

    Private Shared Function Geometry(control As Control) As String()
        Dim entries As New List(Of String) From {control.Name & ":" & control.Bounds.ToString() & ":" & control.TabIndex.ToString()}
        Dim grid = TryCast(control, DataGridView)
        If grid IsNot Nothing Then
            ' Scrollbars and editing children belong to WinForms, and change with grid row count.
            For Each column As DataGridViewColumn In grid.Columns
                entries.Add(column.Name & ":" & column.Width.ToString() & ":" & column.DisplayIndex.ToString())
            Next
        Else
            entries.AddRange(control.Controls.Cast(Of Control)().SelectMany(AddressOf Geometry))
        End If
        Return entries.ToArray()
    End Function

    Private Shared Sub CheckGeometry(before As String(), page As TabPage)
        Dim after = Geometry(page)
        Assert.AreEqual(before.Length, after.Length, page.Name)
        For index = 0 To before.Length - 1
            Assert.AreEqual(before(index), after(index), page.Name)
        Next
    End Sub

    Private Shared Sub CheckGridWidth(grid As DataGridView)
        Dim viewWidth = grid.ClientSize.Width - SystemInformation.VerticalScrollBarWidth
        Assert.IsTrue(grid.Columns.GetColumnsWidth(DataGridViewElementStates.Visible) <= viewWidth, grid.Name)
    End Sub

    Private Shared Sub Realize(form As Form)
        If String.IsNullOrEmpty(Environment.GetEnvironmentVariable("BESHSTAT_COMPETING_RISK_SCREENSHOTS")) Then Return
        form.ShowInTaskbar = False
        form.StartPosition = FormStartPosition.Manual
        form.Location = New Point(-4000, -4000)
        form.Show()
        Application.DoEvents()
    End Sub

    Private Shared Sub Snapshot(form As Form, name As String)
        Dim directory = Environment.GetEnvironmentVariable("BESHSTAT_COMPETING_RISK_SCREENSHOTS")
        If String.IsNullOrEmpty(directory) Then Return
        IO.Directory.CreateDirectory(directory)
        Using image As New Bitmap(form.Width, form.Height)
            form.DrawToBitmap(image, New Rectangle(0, 0, image.Width, image.Height))
            image.Save(Path.Combine(directory, name & ".png"), ImageFormat.Png)
        End Using
        File.WriteAllText(Path.Combine(directory, name & ".txt"), "DeviceDpi=" & form.DeviceDpi.ToString())
    End Sub

    Private Shared Sub Sta(action As Action)
        Dim failure As Exception = Nothing
        Dim thread As New Thread(Sub()
                                     Try
                                         ' Keep the outer WinForms message loop active during each asynchronous operation.
                                         Using context As New ApplicationContext(), dispatch As New Control()
                                             Dim handle = dispatch.Handle
                                             dispatch.BeginInvoke(New Action(Sub()
                                                 Try
                                                     action()
                                                 Catch ex As Exception
                                                     failure = ex
                                                 Finally
                                                     context.ExitThread()
                                                 End Try
                                             End Sub))
                                             Application.Run(context)
                                         End Using
                                     Catch ex As Exception
                                         failure = ex
                                     End Try
                                 End Sub)
        thread.SetApartmentState(ApartmentState.STA)
        thread.IsBackground = True
        thread.Start()
        Assert.IsTrue(thread.Join(TimeSpan.FromSeconds(45)), "STA form check timed out.")
        If failure IsNot Nothing Then Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub
End Class
