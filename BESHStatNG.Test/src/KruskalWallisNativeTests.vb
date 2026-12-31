Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class KruskalWallisNativeTests
    Private Const OmnibusTitle As String = "Kruskal-Wallis Test"
    Private Const DunnTitle As String = "Dunn post hoc"
    Private Const ConoverTitle As String = "Conover–Iman post hoc"
    Private Const DscfTitle As String = "Dwass–Steel–Critchlow–Fligner (DSCF) post hoc"
    Private Shared ReadOnly ExampleB As Double()() = {
        New Double() {1, 1, 2, 2, 3}, New Double() {2, 3, 3, 4},
        New Double() {4, 5, 6, 6, 7, 9}, New Double() {7, 8, 8, 9, 10}}

    <TestMethod>
    Public Sub DedicatedOptionsAndFullCaptionsAtSimulatedDpi()
        NormalityNativeAdapterTests.OnSta(
            Sub()
                For Each scale In {1.0F, 1.25F, 1.5F}
                    Using form As New UibyID(OmnibusTitle, HelpTopic.KruskalWallisTest)
                        form.Show()
                        CollectionAssert.AreEqual({"Input", "Options"}, form.TabControl1.TabPages.Cast(Of TabPage)().Select(Function(page) page.Text).ToArray())
                        Assert.AreSame(form.TabPage1, form.TabControl1.SelectedTab)
                        Assert.IsNull(form.TabPage_Options.Parent)
                        Assert.IsNull(form.TabPage_OptionsNormality.Parent)
                        form.Scale(New SizeF(scale, scale))
                        form.PerformLayout()
                        Dim dpi = CInt(96 * scale)
                        NormalityNativeAdapterTests.CheckFooter(form)
                        CapturePage(form, $"kw-input-{dpi}")
                        form.TabControl1.SelectedTab = form.TabPage_OptionsKruskalWallis
                        NormalityNativeAdapterTests.CheckBounds(form.TabPage_OptionsKruskalWallis)
                        NormalityNativeAdapterTests.CheckBounds(form.grpHomogeneity_KruskalWallis)
                        NormalityNativeAdapterTests.CheckFooter(form)
                        Dim children = form.TabPage_OptionsKruskalWallis.Controls.Cast(Of Control)().OrderBy(Function(control) control.TabIndex).ToArray()
                        CollectionAssert.AreEqual(Enumerable.Range(0, 10).ToArray(), children.Select(Function(control) control.TabIndex).ToArray())
                        Assert.AreEqual("Post hoc method", form.cmbKruskalWallisMethod.AccessibleName)
                        Assert.AreEqual("P-value adjustment", form.cmbKruskalWallisAdjustment.AccessibleName)
                        MeasureComboItems(form.cmbKruskalWallisMethod, dpi)
                        MeasureComboItems(form.cmbKruskalWallisAdjustment, dpi)
                        Assert.AreEqual("Dunn", CStr(form.cmbKruskalWallisMethod.SelectedItem))
                        Assert.AreEqual("Bonferroni", CStr(form.cmbKruskalWallisAdjustment.SelectedItem))
                        Assert.IsTrue(form.ckDescriptiveStatistics_KruskalWallis.Checked AndAlso form.ckBoxPlot_KruskalWallis.Checked)
                        Assert.IsTrue(form.ckFlignerKilleen_KruskalWallis.Checked AndAlso form.ckSquaredRanks_KruskalWallis.Checked)
                        Assert.IsTrue(form.ckLevene_KruskalWallis.Checked AndAlso form.ckBartlett_KruskalWallis.Checked)
                        CapturePage(form, $"kw-options-dunn-{dpi}")

                        SelectPostHoc(form, KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Holm)
                        SelectPostHoc(form, KruskalWallisPostHocMethod.ConoverIman)
                        Assert.AreEqual("Holm", CStr(form.cmbKruskalWallisAdjustment.SelectedItem))
                        form.cmbKruskalWallisAdjustment.SelectedIndex = CInt(KruskalWallisAdjustment.Bonferroni)
                        SelectPostHoc(form, KruskalWallisPostHocMethod.Dscf)
                        Assert.IsFalse(form.cmbKruskalWallisAdjustment.Enabled)
                        Assert.AreEqual("Single-step (built in)", form.lblKruskalWallisAdjustmentNote.Text)
                        Assert.IsFalse(form.CaptureGroupedAnalysisOptions(0.05R).KruskalWallisPostHoc.Adjustment.HasValue)
                        CapturePage(form, $"kw-options-dscf-{dpi}")

                        SelectPostHoc(form, KruskalWallisPostHocMethod.None)
                        Assert.IsFalse(form.cmbKruskalWallisAdjustment.Enabled)
                        Assert.AreEqual("", form.lblKruskalWallisAdjustmentNote.Text)
                        SelectPostHoc(form, KruskalWallisPostHocMethod.Dunn)
                        Assert.AreEqual("Holm", CStr(form.cmbKruskalWallisAdjustment.SelectedItem))
                        SelectPostHoc(form, KruskalWallisPostHocMethod.ConoverIman)
                        Assert.AreEqual("Bonferroni", CStr(form.cmbKruskalWallisAdjustment.SelectedItem))
                        form.btKruskalWallisReset.PerformClick()
                        Assert.AreEqual("Dunn", CStr(form.cmbKruskalWallisMethod.SelectedItem))
                        Assert.AreEqual("Bonferroni", CStr(form.cmbKruskalWallisAdjustment.SelectedItem))
                        SelectPostHoc(form, KruskalWallisPostHocMethod.ConoverIman)
                        Assert.AreEqual("Holm", CStr(form.cmbKruskalWallisAdjustment.SelectedItem))
                        Console.WriteLine($"KW layout simulated={dpi}dpi actual={form.DeviceDpi} page={form.TabPage_OptionsKruskalWallis.Bounds} compute={form.btCompute.Bounds}")
                        For Each control In children.Concat(form.grpHomogeneity_KruskalWallis.Controls.Cast(Of Control)())
                            Console.WriteLine($"{control.Name} {control.Bounds}, tab={control.TabIndex}")
                        Next
                    End Using
                Next
            End Sub)
    End Sub

    <DataTestMethod>
    <DataRow("none", False, 1)>
    <DataRow("dunn-bonferroni", False, 0)>
    <DataRow("dunn-holm", True, 0)>
    <DataRow("conover-holm", True, 2)>
    <DataRow("conover-bonferroni", False, 0)>
    <DataRow("dscf", False, 0)>
    Public Sub RibbonComputePublishesSelectedMethodInRealNativeWriter(mode As String, byId As Boolean, destination As Integer)
        WithRecordedRibbon(byId, ExampleB,
            Sub(form, workbook)
                Dim method = KruskalWallisPostHocMethod.None
                Dim adjustment As KruskalWallisAdjustment? = Nothing
                Dim title As String = Nothing
                Dim expected As Double() = Nothing
                Select Case mode
                    Case "dunn-holm"
                        method = KruskalWallisPostHocMethod.Dunn
                        adjustment = KruskalWallisAdjustment.Holm
                        title = DunnTitle
                        expected = {0.4959807814223609R, 0.03892309947740556R, 0.0015489031025210523R,
                                    0.3065574829401786R, 0.03892309947740556R, 0.4959807814223609R}
                    Case "dunn-bonferroni"
                        method = KruskalWallisPostHocMethod.Dunn
                        adjustment = KruskalWallisAdjustment.Bonferroni
                        title = DunnTitle
                        expected = {1.0R, 0.046707719372886675R, 0.0015489031025210523R, 0.6131149658803572R, 0.05346481564561014R, 1.0R}
                    Case "conover-holm"
                        method = KruskalWallisPostHocMethod.ConoverIman
                        adjustment = KruskalWallisAdjustment.Holm
                        title = ConoverTitle
                        expected = {0.0721752535748995R, 6.658117644114016E-5R, 1.5510479858544923E-6R,
                                    0.004792026685029679R, 6.658117644114016E-5R, 0.032805412218375817R}
                    Case "conover-bonferroni"
                        method = KruskalWallisPostHocMethod.ConoverIman
                        adjustment = KruskalWallisAdjustment.Bonferroni
                        title = ConoverTitle
                        expected = {0.43305152144939696R, 7.98974117293682E-5R, 1.5510479858544923E-6R,
                                    0.009584053370059359R, 9.750555885527855E-5R, 0.09841623665512744R}
                    Case "dscf"
                        method = KruskalWallisPostHocMethod.Dscf
                        title = DscfTitle
                        expected = {0.28157990043375913R, 0.029719138712272948R, 0.041838273140683085R,
                                    0.06395248254157228R, 0.06464706741163553R, 0.17805448232708862R}
                End Select

                SelectPostHoc(form, method, adjustment)
                Dim withSupplements = mode = "dunn-bonferroni"
                SetSupplements(form, withSupplements)
                form.optWorksheet.Checked = destination = 1
                form.optWorkbook.Checked = destination = 2
                form.optOutputRange.Checked = destination = 0
                ComputeAndWait(form)
                Assert.IsNotNull(form.LastSharedWriteOutcome)
                Assert.AreEqual(OutputWriteState.Completed, form.LastSharedWriteOutcome.State, form.LastSharedWriteOutcome.Message)
                Dim target = If(destination = 0, workbook, workbook.Created.Single())
                Dim anchor = If(destination = 0, 2, 1)
                Dim firstColumn = If(destination = 0, 10, 1)
                Assert.IsTrue(CellText(target, anchor, firstColumn).StartsWith("Kruskal", StringComparison.Ordinal))
                Assert.AreEqual("P-value (uncorrected)", CellText(target, anchor + 4, firstColumn))
                Assert.AreEqual("P-value (tie-corrected)", CellText(target, anchor + 6, firstColumn))
                Assert.AreEqual(withSupplements, target.Values.Values.Any(Function(value) LiteralText(value) = "Descriptive Statistics"))
                Assert.AreEqual(If(withSupplements, 1, 0), target.Charts.Count)
                If withSupplements Then
                    Dim lastTableRow = target.Values.Keys.Where(Function(cell) cell.Column >= firstColumn AndAlso cell.Column < 40).Max(Function(cell) cell.Row)
                    Assert.IsTrue(target.Charts(0).Geometry(1) >= (lastTableRow - 1) * 15.0R)
                End If
                If method = KruskalWallisPostHocMethod.None Then
                    Assert.IsFalse(target.Values.Values.Any(Function(value) LiteralText(value).Contains("post hoc")))
                Else
                    Dim header = GroupHeader(target, firstColumn)
                    Assert.IsTrue(target.Values.Any(Function(cell) cell.Key.Row < header AndAlso cell.Key.Column = firstColumn AndAlso
                        LiteralText(cell.Value).StartsWith(title, StringComparison.Ordinal) AndAlso
                        LiteralText(cell.Value).Contains("Alpha 0.05 | 6 pairs")))
                    If method = KruskalWallisPostHocMethod.Dscf Then
                        StringAssert.Contains(CellText(target, header, firstColumn + 4), "Pair-local")
                        Assert.AreEqual("Zpair", CellText(target, header, firstColumn + 5))
                        Assert.AreEqual(-3.15R, NumericCell(target, header + 1, firstColumn + 4), 1.0E-11R)
                        Assert.AreEqual(-1.7828007119076372R, NumericCell(target, header + 1, firstColumn + 5), 1.0E-11R)
                        Assert.AreEqual(2.52126094578819R, NumericCell(target, header + 1, firstColumn + 6), 1.0E-11R)
                    Else
                        StringAssert.Contains(CellText(target, header, firstColumn + 4), "Pooled")
                        Assert.AreEqual(-3.275R, NumericCell(target, header + 1, firstColumn + 4), 1.0E-11R)
                        Dim signed = If(method = KruskalWallisPostHocMethod.Dunn, -0.8296003012970715R, -1.9251569627367144R)
                        Assert.AreEqual(signed, NumericCell(target, header + 1, firstColumn + 6), 1.0E-11R)
                    End If
                    Dim pColumn = FindFamilyPColumn(target, header, firstColumn)
                    Dim pairs = {"A|B", "A|C", "A|D", "B|C", "B|D", "C|D"}
                    Dim sizes = New Integer() {5, 4, 5, 6, 5, 5, 4, 6, 4, 5, 6, 5}
                    Dim maxError = 0.0R
                    For i = 0 To pairs.Length - 1
                        Dim row = header + 1 + i
                        Assert.AreEqual(pairs(i), CellText(target, row, firstColumn) & "|" & CellText(target, row, firstColumn + 1))
                        Assert.AreEqual(sizes(2 * i), CInt(target.Values((row, firstColumn + 2))))
                        Assert.AreEqual(sizes(2 * i + 1), CInt(target.Values((row, firstColumn + 3))))
                        Dim p = NumericCell(target, row, pColumn)
                        Assert.IsTrue(p > 0.0R AndAlso p <= 1.0R)
                        maxError = Math.Max(maxError, Math.Abs(expected(i) - p))
                        Assert.AreEqual(expected(i), p, If(method = KruskalWallisPostHocMethod.Dscf, 1.0E-8R, 1.0E-10R), pairs(i))
                        Assert.AreEqual(If(expected(i) <= 0.05R, "Significant", "Not significant"), CellText(target, row, pColumn + 1))
                        Dim rowValues As New List(Of Object) From {CellText(target, row, firstColumn), CellText(target, row, firstColumn + 1)}
                        For column = firstColumn + 2 To pColumn
                            Dim value = target.Values((row, column))
                            Assert.IsTrue(TypeOf value Is Integer OrElse TypeOf value Is Double, "Expected a typed numeric worksheet cell.")
                            rowValues.Add(value)
                        Next
                        rowValues.Add(CellText(target, row, pColumn + 1))
                        Dim line = rowValues.Select(Function(value) Convert.ToString(value, CultureInfo.InvariantCulture))
                        Console.WriteLine($"KW worksheet|{mode}|{String.Join("|", line)}")
                        Console.WriteLine($"KW native pair|{mode}|{pairs(i)}|{p.ToString("R", CultureInfo.InvariantCulture)}|{CellText(target, row, pColumn + 1)}")
                    Next
                    Console.WriteLine($"KW native recorded mode={mode} byID={byId} destination={destination} maxAbsError={maxError:R}")
                End If
                Assert.AreEqual("outside", workbook.Values((350, 50)))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub GlobalAlphaClosesGateAndInvalidatesRetainedAnalysis()
        Dim example = {New Double() {1, 2, 2}, New Double() {2, 3, 4}, New Double() {4, 4, 5}}
        WithRecordedRibbon(False, example,
            Sub(form, workbook)
                SetSupplements(form, False)
                SelectPostHoc(form, KruskalWallisPostHocMethod.ConoverIman)
                workbook.Values((1, 1)) = "=A"
                ComputeAndWait(form)
                Dim header = GroupHeader(workbook, 10)
                Dim pColumn = FindFamilyPColumn(workbook, header, 10)
                Assert.AreEqual("'=A", workbook.Values((header + 1, 10)), "The native writer must escape a formula-like group label.")
                Assert.AreEqual(0.013977644832R, NumericCell(workbook, header + 2, pColumn), 1.0E-10R)
                Dim reads = workbook.SourceReads.Count

                CoreServices.AnalysisDefaults.DefaultAlpha = 0.01R
                form.RefEditOutput.Address = "'Trials'' data'!J40"
                ComputeAndWait(form)
                Assert.IsTrue(workbook.SourceReads.Count > reads, "Changing global alpha must reacquire and recalculate.")
                Assert.IsTrue(form.lblKruskalWallisAlpha.Text.Contains(0.01R.ToString(CultureInfo.CurrentCulture)))
                Dim closed = workbook.Values.Where(Function(cell) cell.Key.Row >= 40 AndAlso cell.Key.Column >= 10 AndAlso cell.Key.Column < 40).ToArray()
                Assert.IsTrue(closed.Any(Function(cell) LiteralText(cell.Value).StartsWith(ConoverTitle, StringComparison.Ordinal)))
                Assert.IsTrue(closed.Any(Function(cell) LiteralText(cell.Value).IndexOf("omnibus", StringComparison.OrdinalIgnoreCase) >= 0),
                              "The worksheet must explain why Conover–Iman was withheld when supplements are disabled.")
                Assert.IsFalse(closed.Any(Function(cell) cell.Key.Column = pColumn AndAlso TypeOf cell.Value Is Double))
            End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(KruskalWallisPostHocMethod.ConoverIman, ConoverTitle)>
    <DataRow(KruskalWallisPostHocMethod.Dscf, DscfTitle)>
    Public Sub TwoGroupAlternativesPublishEligibilityReasonAndOmnibus(method As KruskalWallisPostHocMethod, title As String)
        Dim example = {New Double() {1, 2, 2}, New Double() {4, 4, 5}}
        WithRecordedRibbon(False, example,
            Sub(form, workbook)
                SetSupplements(form, False)
                SelectPostHoc(form, method)
                ComputeAndWait(form)
                Assert.AreEqual(OutputWriteState.Completed, form.LastSharedWriteOutcome.State)
                Assert.AreEqual(OmnibusTitle, CellText(workbook, 2, 10))
                Assert.IsTrue(workbook.Values.Values.Any(Function(value) LiteralText(value).StartsWith(title, StringComparison.Ordinal)))
                Assert.IsTrue(workbook.Values.Values.Any(Function(value) LiteralText(value).Contains("At least three admitted groups")))
                Assert.IsFalse(workbook.Values.Values.Any(Function(value) LiteralText(value) = "Group A"))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub CancelAndDeclinedDestinationRetainOnlyCompletedWork()
        WithRecordedRibbon(False, ExampleB,
            Sub(form, workbook)
                SetSupplements(form, False)
                SelectPostHoc(form, KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Holm)
                form.btCompute.PerformClick()
                Assert.IsTrue(form.executionCancel.Enabled)
                form.executionCancel.PerformClick()
                WaitForCompute(form)
                Assert.AreEqual(0, workbook.Mutations)

                workbook.Values((2, 10)) = "occupied"
                Dim confirmations = 0
                form.KruskalWallisOverwriteConfirmation =
                    Function()
                        confirmations += 1
                        Return False
                    End Function
                ComputeAndWait(form)
                Assert.AreEqual(1, confirmations)
                Assert.AreEqual(OutputWriteState.CancelledByUser, form.LastSharedWriteOutcome.State)
                Assert.AreEqual(0, workbook.Mutations)
                Assert.AreEqual("occupied", workbook.Values((2, 10)))
                Dim reads = workbook.SourceReads.Count
                form.RefEditOutput.Address = "'Trials'' data'!J35"
                ComputeAndWait(form)
                Assert.AreEqual(reads, workbook.SourceReads.Count, "The retained report should publish from a new anchor without reading the data.")
                Assert.AreEqual(OutputWriteState.Completed, form.LastSharedWriteOutcome.State)
                Dim header = GroupHeader(workbook, 10)
                Dim pColumn = FindFamilyPColumn(workbook, header, 10)
                Dim p = NumericCell(workbook, header + 2, pColumn)
                Assert.AreEqual(0.038923099477R, p, 1.0E-10R)

                Dim prepared = KruskalWallisApplicationService.Run(New GroupedNumericData({"A", "B", "C", "D"}, ExampleB),
                    New KruskalWallisAnalysisOptions With {.PostHoc = New KruskalWallisPostHocOptions(KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Holm)})
                Dim primary = prepared.PrimaryTables(0)
                Dim postHoc = prepared.PrimaryTables(1)
                Dim settings = AppGlobals.GetCurrentSettings()
                settings.WorksheetOutputCells = CLng(primary.RowCount) * primary.ColumnCount +
                                                CLng(postHoc.TitleRows + postHoc.HeaderTopRows + 2) * postHoc.ColumnCount
                Dim preview As String = Nothing
                form.WorksheetPublicationPreview =
                    Function(message)
                        preview = message
                        Return True
                    End Function
                form.RefEditOutput.Address = "'Trials'' data'!J90"
                ComputeAndWait(form)
                StringAssert.Contains(preview, "Output will be truncated")
                Assert.AreEqual(reads, workbook.SourceReads.Count)
                Dim cutHeader = GroupHeader(workbook, 10, 90)
                Assert.AreEqual(p, NumericCell(workbook, cutHeader + 2, pColumn))
                Assert.IsFalse(workbook.Values.ContainsKey((cutHeader + 3, 10)))

                settings.WorksheetOutputCells = Nothing
                SelectPostHoc(form, KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Bonferroni)
                form.RefEditOutput.Address = "'Trials'' data'!J125"
                ComputeAndWait(form)
                Assert.IsTrue(workbook.SourceReads.Count > reads, "Changing active adjustment must invalidate the retained result.")
                Dim newHeader = GroupHeader(workbook, 10, 125)
                Assert.AreEqual(0.053464815648R, NumericCell(workbook, newHeader + 5, pColumn), 1.0E-10R)

                reads = workbook.SourceReads.Count
                workbook.Values((2, 1)) = 12.0R
                SimulateSheetChange(form)
                form.RefEditOutput.Address = "'Trials'' data'!J160"
                ComputeAndWait(form)
                Assert.IsTrue(workbook.SourceReads.Count > reads, "Changing a selected value must invalidate the retained result.")
                Dim editedHeader = GroupHeader(workbook, 10, 160)
                Assert.AreNotEqual(NumericCell(workbook, newHeader + 2, pColumn), NumericCell(workbook, editedHeader + 2, pColumn))

                reads = workbook.SourceReads.Count
                SelectPostHoc(form, KruskalWallisPostHocMethod.None)
                form.RefEditOutput.Address = "'Trials'' data'!J195"
                ComputeAndWait(form)
                Assert.IsTrue(workbook.SourceReads.Count > reads, "Changing the method must invalidate the retained result.")
                Assert.IsFalse(workbook.Values.Keys.Any(Function(cell) cell.Row >= 195 AndAlso LiteralText(workbook.Values(cell)) = "Group A"))
            End Sub)
    End Sub

    Private Shared Sub WithRecordedRibbon(byId As Boolean, groups As Double()(),
                                          inspect As Action(Of UibyID, AncovaWindowsTests.AncovaWorkbookProbe))
        NormalityNativeAdapterTests.OnSta(
            Sub()
                Dim previous = AppGlobals.app
                Dim settings = AppGlobals.GetCurrentSettings()
                Dim previousInput = settings.WorksheetInputCells
                Dim previousOutput = settings.WorksheetOutputCells
                Dim previousAlpha = CoreServices.AnalysisDefaults.DefaultAlpha
                Dim previousWorkbookEvents = Excel2007RefEdit.ManagedWorkbookEvents
                Dim previousSelectionEvents = Excel2007RefEdit.ManagedSelectionEvents
                Dim workbook As New AncovaWindowsTests.AncovaWorkbookProbe()
                Try
                    AppGlobals.app = workbook.Application
                    Excel2007RefEdit.ManagedWorkbookEvents = Function(owner, handler) Sub() Return
                    Excel2007RefEdit.ManagedSelectionEvents = Function(owner, handler) Sub() Return
                    settings.WorksheetInputCells = Nothing
                    settings.WorksheetOutputCells = Nothing
                    CoreServices.AnalysisDefaults.DefaultAlpha = 0.05R
                    workbook.Values.Clear()
                    workbook.Values((350, 50)) = "outside"
                    Dim names = {"A", "B", "C", "D"}
                    If byId Then
                        workbook.Values((1, 1)) = "Group"
                        workbook.Values((1, 2)) = "Observation"
                        Dim row = 2
                        For i = 0 To groups.Length - 1
                            For Each observation In groups(i)
                                workbook.Values((row, 1)) = names(i)
                                workbook.Values((row, 2)) = observation
                                row += 1
                            Next
                        Next
                    Else
                        For i = 0 To groups.Length - 1
                            workbook.Values((1, i + 1)) = names(i)
                            For j = 0 To groups(i).Length - 1
                                workbook.Values((j + 2, i + 1)) = groups(i)(j)
                            Next
                        Next
                    End If
                    Dim ribbon As New Ribbon()
                    ribbon.OnbtmKruskalWallisPressed(Nothing)
                    Using form = Application.OpenForms.OfType(Of UibyID)().Single()
                        form.optByID.Checked = byId
                        form.optByColumn.Checked = Not byId
                        If byId Then
                            Dim last = groups.Sum(Function(group) group.Length) + 1
                            form.RefEdit1.Address = $"'Trials'' data'!A1:A{last}"
                            form.RefEdit2.Address = $"'Trials'' data'!B1:B{last}"
                        Else
                            Dim last = 1 + groups.Max(Function(group) group.Length)
                            Dim lastColumn = ChrW(64 + groups.Length)
                            form.RefEdit2.Address = $"'Trials'' data'!A1:{lastColumn}{last}"
                        End If
                        form.optOutputRange.Checked = True
                        form.RefEditOutput.Address = "'Trials'' data'!J2"
                        form.WorksheetPublicationNotice = Sub(message) Console.WriteLine("KW worksheet notice " & message)
                        SynchronizationContext.SetSynchronizationContext(Nothing)
                        inspect(form, workbook)
                        CollectionAssert.AreEqual({Thread.CurrentThread.ManagedThreadId}, workbook.AccessThreads.ToArray())
                    End Using
                Finally
                    Excel2007RefEdit.ManagedWorkbookEvents = previousWorkbookEvents
                    Excel2007RefEdit.ManagedSelectionEvents = previousSelectionEvents
                    settings.WorksheetInputCells = previousInput
                    settings.WorksheetOutputCells = previousOutput
                    CoreServices.AnalysisDefaults.DefaultAlpha = previousAlpha
                    AppGlobals.app = previous
                End Try
            End Sub)
    End Sub

    Private Shared Sub SetSupplements(form As UibyID, selected As Boolean)
        form.ckDescriptiveStatistics_KruskalWallis.Checked = selected
        form.ckBoxPlot_KruskalWallis.Checked = selected
        form.ckFlignerKilleen_KruskalWallis.Checked = selected
        form.ckSquaredRanks_KruskalWallis.Checked = selected
        form.ckLevene_KruskalWallis.Checked = selected
        form.ckBartlett_KruskalWallis.Checked = selected
    End Sub

    Private Shared Sub SelectPostHoc(form As UibyID, method As KruskalWallisPostHocMethod,
                                      Optional adjustment As KruskalWallisAdjustment? = Nothing)
        form.cmbKruskalWallisMethod.SelectedIndex = CInt(method)
        If adjustment.HasValue Then form.cmbKruskalWallisAdjustment.SelectedIndex = CInt(adjustment.Value)
    End Sub

    Private Shared Sub ComputeAndWait(form As UibyID)
        form.btCompute.PerformClick()
        WaitForCompute(form)
    End Sub

    Private Shared Sub SimulateSheetChange(form As UibyID)
        'The managed workbook probe has no Excel COM events. Deliver the same notice as the native event handler.
        Const fields As BindingFlags = BindingFlags.Instance Or BindingFlags.NonPublic
        Dim session = GetType(UibyID).GetField("fittedWorksheetReport", fields).GetValue(form)
        Dim source = DirectCast(GetType(WorksheetReportSession).GetField("source", fields).GetValue(session), OptionalChartInputGuard)
        source.NoticeDataChange(Nothing, Nothing)
    End Sub

    Private Shared Sub WaitForCompute(form As UibyID)
        Dim timer = Stopwatch.StartNew()
        While Not form.btCompute.Enabled AndAlso timer.Elapsed < TimeSpan.FromSeconds(10)
            Application.DoEvents()
            Thread.Sleep(5)
        End While
        Assert.IsTrue(form.btCompute.Enabled, "The form did not finish its worksheet operation.")
    End Sub

    Private Shared Function LiteralText(value As Object) As String
        Return If(TryCast(value, String), "").TrimStart("'"c)
    End Function

    Private Shared Function CellText(workbook As AncovaWindowsTests.AncovaWorkbookProbe, row As Integer, column As Integer) As String
        Return LiteralText(workbook.Values((row, column)))
    End Function

    Private Shared Function NumericCell(workbook As AncovaWindowsTests.AncovaWorkbookProbe, row As Integer, column As Integer) As Double
        Dim value = workbook.Values((row, column))
        Assert.IsInstanceOfType(value, GetType(Double), $"Expected a numeric cell at ({row}, {column}).")
        Return CDbl(value)
    End Function

    Private Shared Function GroupHeader(workbook As AncovaWindowsTests.AncovaWorkbookProbe, column As Integer,
                                        Optional minimumRow As Integer = 1) As Integer
        Return workbook.Values.Single(Function(cell) cell.Key.Row >= minimumRow AndAlso cell.Key.Column = column AndAlso LiteralText(cell.Value) = "Group A").Key.Row
    End Function

    Private Shared Function FindFamilyPColumn(workbook As AncovaWindowsTests.AncovaWorkbookProbe, header As Integer, firstColumn As Integer) As Integer
        Return workbook.Values.Single(
            Function(cell)
                If cell.Key.Row <> header OrElse cell.Key.Column <= firstColumn Then Return False
                Dim label = LiteralText(cell.Value)
                Return label.IndexOf("adjusted p", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                       label.IndexOf("simultaneous p", StringComparison.OrdinalIgnoreCase) >= 0
            End Function).Key.Column
    End Function

    Private Shared Sub MeasureComboItems(control As ComboBox, simulatedDpi As Integer)
        For Each item As String In control.Items
            Dim width = TextRenderer.MeasureText(item, control.Font).Width + SystemInformation.VerticalScrollBarWidth
            Assert.IsTrue(width <= control.Width, $"'{item}' at simulated {simulatedDpi} dpi requires {width} px in {control.Width} px.")
        Next
    End Sub

    Private Shared Sub CapturePage(form As UibyID, name As String)
        Dim directory = Environment.GetEnvironmentVariable("BESH_KW_WINDOWS_EVIDENCE")
        If String.IsNullOrEmpty(directory) Then Return
        Application.DoEvents()
        Using capture As New Bitmap(form.Width, form.Height)
            form.DrawToBitmap(capture, New Rectangle(0, 0, capture.Width, capture.Height))
            capture.Save(Path.Combine(directory, name & ".png"), Imaging.ImageFormat.Png)
        End Using
    End Sub
End Class
