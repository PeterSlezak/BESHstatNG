Option Strict On

Imports System
Imports System.Drawing
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ManovaWindowsTests
    <DataTestMethod>
    <DataRow(False, "one", 0.00084961975536068548)>
    <DataRow(True, "one", 0.00084961975536068548)>
    <DataRow(True, "two", 0.0044980835537285395)>
    <DataRow(False, "unbalanced", 0.05984948685583184)>
    <DataRow(True, "repeated", 0.00084961975536068548)>
    <DataRow(True, "repeated-offset", 0.00084961975536068548)>
    <DataRow(False, "exact", -1.0)>
    Public Sub RibbonManovaPublishesLinkedWorksheetFromOwnerSta(withAmbientContext As Boolean, example As String, p As Double)
        RunOnSta(example, Sub(form, workbook, size) Scenario(form, workbook, withAmbientContext, example, p, size))
    End Sub

    Private Shared Sub RunOnSta(example As String, exercise As Action(Of UiManova, AncovaWindowsTests.AncovaWorkbookProbe,
                                (Rows As Integer, Columns As Integer)))
        Dim failure As Exception = Nothing
        Dim runner As New Thread(
            Sub()
                Dim previous = AppGlobals.app
                Dim settings = AppGlobals.GetCurrentSettings()
                Dim inputMaximum = settings.WorksheetInputCells
                Dim outputMaximum = settings.WorksheetOutputCells
                Dim previousChecks = Control.CheckForIllegalCrossThreadCalls
                Dim previousWorkbookEvents = Excel2007RefEdit.ManagedWorkbookEvents
                Dim previousSelectionEvents = Excel2007RefEdit.ManagedSelectionEvents
                Try
                    Control.CheckForIllegalCrossThreadCalls = True
                    Using loopContext As New ApplicationContext(), dispatcher As New Control()
                        Dim handle = dispatcher.Handle
                        dispatcher.BeginInvoke(New Action(
                            Sub()
                                Try
                                    Dim workbook As New AncovaWindowsTests.AncovaWorkbookProbe()
                                    Dim size = LoadExample(workbook, example)
                                    settings.WorksheetInputCells = Nothing
                                    settings.WorksheetOutputCells = Nothing
                                    AppGlobals.app = workbook.Application
                                    Excel2007RefEdit.ManagedWorkbookEvents = Function(owner, handler) Sub() Return
                                    Excel2007RefEdit.ManagedSelectionEvents = Function(owner, handler) Sub() Return
                                    Dim ribbon As New Ribbon()
                                    ribbon.OnbtmManovaPressed(Nothing)
                                    Using form = Application.OpenForms.OfType(Of UiManova)().Single()
                                        exercise(form, workbook, size)
                                    End Using
                                Catch ex As Exception
                                    failure = ex
                                Finally
                                    loopContext.ExitThread()
                                End Try
                            End Sub))
                        Application.Run(loopContext)
                    End Using
                Catch ex As Exception
                    failure = ex
                Finally
                    AppGlobals.app = previous
                    Excel2007RefEdit.ManagedWorkbookEvents = previousWorkbookEvents
                    Excel2007RefEdit.ManagedSelectionEvents = previousSelectionEvents
                    settings.WorksheetInputCells = inputMaximum
                    settings.WorksheetOutputCells = outputMaximum
                    Control.CheckForIllegalCrossThreadCalls = previousChecks
                End Try
            End Sub)
        runner.IsBackground = True
        runner.SetApartmentState(ApartmentState.STA)
        runner.Start()
        Assert.IsTrue(runner.Join(TimeSpan.FromSeconds(45)), "The MANOVA STA callback did not complete.")
        If failure IsNot Nothing Then Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub

    <DataTestMethod>
    <DataRow("repeated-constant")>
    <DataRow("repeated-middle")>
    <DataRow("repeated-middle-shift")>
    <DataRow("repeated-crossed")>
    Public Sub RibbonRepeatedOccasionControls(example As String)
        RibbonManovaPublishesLinkedWorksheetFromOwnerSta(True, example, -2.0)
    End Sub

    <TestMethod>
    Public Sub RibbonFourChartBudgetFailureAndSourceRetry()
        RibbonManovaPublishesLinkedWorksheetFromOwnerSta(True, "two", -3.0)
    End Sub

    <TestMethod>
    Public Sub RibbonDisjointHeadersOffKeepsThePhysicalPrefix()
        RibbonManovaPublishesLinkedWorksheetFromOwnerSta(True, "one", -4.0)
    End Sub

    <TestMethod>
    Public Sub RibbonDefaultConfirmationExpiresAfterConcurrentWorksheetChanges()
        RibbonManovaPublishesLinkedWorksheetFromOwnerSta(True, "one", -5.0)
    End Sub

    <TestMethod>
    Public Sub RibbonManovaEditorDesignSequencePublishesAndResets()
        RibbonManovaPublishesLinkedWorksheetFromOwnerSta(True, "repeated-crossed", -6.0)
    End Sub

    <TestMethod>
    Public Sub IntervalChartsKeepTheirLinkedZeroReferenceAboveTheBottomTicks()
        RunOnSta("one", Sub(form, workbook, size)
                            workbook.SourceReadLastColumn = size.Columns
                            workbook.SourceReadLastRow = size.Rows
                            form.inputRange.Address = $"'Trials'' data'!A1:D{size.Rows}"
                            form.btnReadColumns.PerformClick()
                            form.cboA.SelectedIndex = 1
                            form.lstAvailable.SetSelected(2, True)
                            form.lstAvailable.SetSelected(3, True)
                            form.btnAdd.PerformClick()
                            form.chkIntervals.Checked = True
                            form.cboDestination.SelectedIndex = 0
                            form.outputRange.Address = "'Trials'' data'!G1"
                            Click(form.btnCompute, True)
                            Assert.AreEqual(2, workbook.Charts.Count, form.txtSummary.Text)
                            For i = 0 To 1
                                Dim plot = workbook.Charts(i)
                                plot.AssertBottomAxis()
                                Dim reference = plot.Links.Count \ 2 - 1
                                CollectionAssert.AreEqual({0.5R, 3.5R}, workbook.LinkedValues(i, reference, False))
                                CollectionAssert.AreEqual({0.0R, 0.0R}, workbook.LinkedValues(i, reference, True))
                            Next
                        End Sub)
    End Sub

    <TestMethod>
    Public Sub ComputeShowsAndLogsValidationBeforeWritingAndAcceptsMultipleResponses()
        RunOnSta("one", AddressOf CheckCompute)
    End Sub

    Private Shared Sub CheckCompute(form As UiManova, workbook As AncovaWindowsTests.AncovaWorkbookProbe,
                                   size As (Rows As Integer, Columns As Integer))
        workbook.SourceReadLastColumn = size.Columns
        workbook.SourceReadLastRow = size.Rows
        Assert.AreSame(form.btnCompute, form.AcceptButton)
        Assert.AreEqual(0, form.Controls.Find("btnValidate", True).Length)
        Assert.AreEqual(SelectionMode.MultiExtended, form.lstAvailable.SelectionMode)
        form.inputRange.Address = $"'Trials'' data'!A1:D{size.Rows}"
        form.btnReadColumns.PerformClick()
        form.cboA.SelectedIndex = 1
        form.btnAdd.PerformClick()
        Assert.AreEqual(0, form.lstResponses.Items.Count)
        form.lstAvailable.SetSelected(3, True)
        form.lstAvailable.SetSelected(1, True)
        form.btnAdd.PerformClick()
        Assert.AreSame(form.lstAvailable.Items(1), form.lstResponses.Items(0))
        Assert.AreSame(form.lstAvailable.Items(3), form.lstResponses.Items(1))

        Dim logger As New DiagnosticRecordingLogger()
        Dim previous = Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger
        Try
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger = logger
            form.tabs.SelectedTab = form.tabOutput
            Click(form.btnCompute, True)
            Assert.AreSame(form.tabInput, form.tabs.SelectedTab)
            StringAssert.Contains(form.txtSummary.Text, "Choose distinct columns")
            Assert.IsTrue(logger.Lines.Any(Function(line) line.Contains("manova.roles")))
            Assert.AreEqual(0, workbook.Created.Count)
            Assert.AreEqual(0, workbook.Mutations)

            form.lstResponses.SelectedIndex = 0
            form.btnRemove.PerformClick()
            form.lstAvailable.SetSelected(2, True)
            form.lstAvailable.SetSelected(3, True)
            form.btnAdd.PerformClick()
            Assert.AreEqual(2, form.lstResponses.Items.Count)
            Assert.AreSame(form.lstAvailable.Items(3), form.lstResponses.Items(0))
            Assert.AreSame(form.lstAvailable.Items(2), form.lstResponses.Items(1))
            form.btnUp.PerformClick()
            Assert.AreSame(form.lstAvailable.Items(2), form.lstResponses.Items(0))
            form.txtAlpha.Text = "bad-alpha"
            Click(form.btnCompute, True)
            StringAssert.Contains(form.txtSummary.Text, "finite alpha")
            Assert.IsTrue(logger.Lines.Any(Function(line) line.Contains("manova.alpha")))
            Assert.IsFalse(logger.Lines.Any(Function(line) line.Contains("bad-alpha")))
            Assert.AreEqual(0, workbook.Created.Count)
            Assert.AreEqual(0, workbook.Mutations)

            form.txtAlpha.Text = 0.05.ToString("R", CultureInfo.CurrentCulture)
            Dim original = workbook.Values((3, 3))
            workbook.Values((3, 3)) = "private-cell-value"
            Click(form.btnCompute, True)
            StringAssert.Contains(form.txtSummary.Text, "row 3")
            StringAssert.Contains(form.txtSummary.Text, "column C")
            Assert.IsTrue(logger.Lines.Any(Function(line) line.Contains("manova.value") AndAlso line.Contains("column C")))
            Assert.IsFalse(logger.Lines.Any(Function(line) line.Contains("private-cell-value")))
            Assert.AreEqual(0, workbook.Created.Count)
            Assert.AreEqual(0, workbook.Mutations)
            workbook.Values((3, 3)) = original
            Dim starts = 0
            form.BeforeFitEvaluation = Sub() Interlocked.Increment(starts)
            Click(form.btnCompute, True)
            Assert.AreEqual(1, workbook.Created.Count, form.txtSummary.Text)
            Assert.AreEqual("Compute", form.btnCompute.Text)
            form.lstAvailable.SetSelected(2, True)
            form.lstAvailable.SetSelected(3, True)
            form.btnAdd.PerformClick()
            Assert.AreEqual(2, form.lstResponses.Items.Count)
            form.txtContrasts.Text = "invalid-template"
            Click(form.btnCompute, True)
            Assert.AreEqual(1, workbook.Created.Count, form.txtSummary.Text)
            Assert.IsTrue(logger.Lines.Any(Function(line) line.Contains("manova.planned")))
            Assert.IsFalse(logger.Lines.Any(Function(line) line.Contains("invalid-template")))
            form.txtContrasts.Clear()
            Click(form.btnCompute, True)
            Assert.AreEqual(2, workbook.Created.Count, form.txtSummary.Text)
            Assert.AreEqual(1, starts, "Duplicate selections and report edits must retain the fit.")
            StringAssert.Contains(form.txtSummary.Text, "Admitted rows")
        Finally
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger = previous
        End Try
    End Sub

    Private Shared Sub Scenario(form As UiManova, workbook As AncovaWindowsTests.AncovaWorkbookProbe,
                                context As Boolean, example As String, p As Double, size As (Rows As Integer, Columns As Integer))
        If p = -6.0 Then
            StatisticalOutputSession.ManagedOutputConfirmation = Function(kind) True
            Try
                CheckEditorTransitions(form, workbook, size.Rows)
            Finally
                StatisticalOutputSession.ManagedOutputConfirmation = Nothing
            End Try
            Return
        End If
        If p = -5.0 Then
            CheckDefaultConfirmation(form, workbook, size.Rows)
            Return
        End If
        workbook.SourceReadLastColumn = size.Columns
        workbook.SourceReadLastRow = size.Rows
        Dim input = form.inputRange
        Dim crossed = example = "two" OrElse example = "unbalanced" OrElse example = "repeated-crossed", repeated = example.StartsWith("repeated", StringComparison.Ordinal)
        If p = -4.0 Then
            CheckDisjointPrefix(form, workbook, size.Rows)
            Return
        End If
        Dim last = Excel.Common.SpreadsheetRangeAddress.ColumnLetters(size.Columns)
        input.Address = If(example = "two", $"'Trials'' data'!A:{last}", $"'Trials'' data'!A1:{last}{size.Rows}")
        form.btnReadColumns.PerformClick()
        Assert.AreEqual(size.Columns, form.lstAvailable.Items.Count, form.txtSummary.Text)
        form.cboDesign.SelectedIndex = If(crossed, 1, 0)
        form.chkRepeated.Checked = repeated
        form.cboA.SelectedIndex = 1
        If crossed Then form.cboB.SelectedIndex = 2
        form.cboLabel.SelectedIndex = 1
        For Each role In Enumerable.Range(If(crossed, 3, 2), If(repeated, 3, 2))
            form.lstAvailable.SetSelected(role, True)
        Next
        form.btnAdd.PerformClick()
        Assert.AreEqual(If(repeated, 3, 2), form.lstResponses.Items.Count)
        Dim started = 0, freshnessChecks = 0
        form.AfterSourceVerification = Sub() freshnessChecks += 1
        form.BeforeFitEvaluation = Sub() Interlocked.Increment(started)
        If example = "one" AndAlso context Then CaptureControls(form)
        If crossed AndAlso Not repeated Then
            Dim data = File.ReadAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Manova", "contrasts.csv"))
            form.txtContrasts.Text = String.Join(Environment.NewLine, data.Select(Function(line)
                Dim fields = line.Split(","c)
                Return String.Join(Convert.ToChar(9).ToString(), {fields(0)}.Concat(fields.Skip(1).Reverse()))
            End Function))
        End If
        form.chkMeans.Checked = True
        If p = -2.0 Then
            form.chkRows.Checked = True
            form.chkCovariance.Checked = crossed
        End If
        If example = "two" Then
            form.chkCanonical.Checked = True
            form.chkHe.Checked = True
            form.cboPlotEffect.SelectedItem = "A:B"
        End If
        form.cboDestination.SelectedIndex = 0
        form.outputRange.Address = "'Trials'' data'!G1"
        Dim unexpected = 0
        form.ExtractConsent = Function(message)
                                  unexpected += 1
                                  Return False
                              End Function
        If example = "one" AndAlso Not context Then
            Dim settings = AppGlobals.GetCurrentSettings()
            settings.WorksheetInputCells = 43
            Dim requested = 0
            form.InputConsent = Function(message)
                                    requested += 1
                                    Return False
                                End Function
            Click(form.btnCompute, context)
            Assert.AreEqual(1, requested)
            Assert.AreEqual(0, started)
            Assert.AreEqual(0, workbook.Mutations)
            ' Compute the admitted prefix, then decline the limited output before any writes.
            settings.WorksheetOutputCells = 1
            Dim runs = 0
            form.BeforeFitEvaluation = Sub() Interlocked.Increment(runs)
            For Each budget In {39, 40, 43}
                settings.WorksheetInputCells = budget
                Dim preview As String = Nothing
                form.InputConsent = Function(message)
                                        preview = message
                                        Return True
                                    End Function
                Click(form.btnCompute, context)
                StringAssert.Contains(form.txtSummary.Text, "Admitted rows" & Convert.ToChar(9) & If(budget = 39, "8", "9"))
                Assert.IsNotNull(preview)
                Assert.AreEqual(runs, unexpected, form.txtSummary.Text)
                Assert.AreEqual(0, workbook.Mutations)
                Assert.AreEqual(0, workbook.Created.Count)
                Dim evidence = Environment.GetEnvironmentVariable("BESHSTAT_MANOVA_EVIDENCE")
                If Not String.IsNullOrEmpty(evidence) Then
                    File.WriteAllText(Path.Combine(evidence, $"windows-prefix-{budget}.txt"), preview & Environment.NewLine & form.txtSummary.Text)
                End If
                ' Start the next input budget with a fresh request.
                form.cboA.SelectedIndex = -1
                form.cboA.SelectedIndex = 1
            Next
            Assert.AreEqual(3, runs)
            unexpected = 0
            settings.WorksheetOutputCells = Nothing
            settings.WorksheetInputCells = Nothing
            form.InputConsent = Nothing
            Using entered As New ManualResetEventSlim(), resumeFit As New ManualResetEventSlim()
                form.BeforeFitEvaluation = Sub()
                                            entered.Set()
                                            resumeFit.Wait(TimeSpan.FromSeconds(10))
                                        End Sub
                form.btnCompute.PerformClick()
                Assert.IsTrue(entered.Wait(TimeSpan.FromSeconds(5)))
                form.btnCancel.PerformClick()
                resumeFit.Set()
                WaitUntil(Function() form.btnCompute.Enabled, TimeSpan.FromSeconds(12))
                Assert.AreEqual(0, workbook.Mutations, form.txtSummary.Text)
                form.BeforeFitEvaluation = Sub() Interlocked.Increment(started)
            End Using
        End If
        Dim firstWrite As WriteResult = Nothing
        form.AfterPublish = Sub(result) firstWrite = result
        Click(form.btnCompute, context)
        Assert.AreEqual("Compute", form.btnCompute.Text)
        StringAssert.Contains(form.txtSummary.Text, "Admitted rows" & Convert.ToChar(9) & (size.Rows - 1).ToString(CultureInfo.InvariantCulture))
        Assert.AreEqual(0, unexpected, form.txtSummary.Text)
        Assert.IsTrue(workbook.Mutations > 0, form.txtSummary.Text)
        If p = -2.0 Then
            Assert.IsNotNull(firstWrite)
            RecordCells(workbook, example, firstWrite.Intent)
            Assert.AreEqual(1, workbook.Charts.Count)
            workbook.Charts(0).AssertBottomAxis()
            Dim links = workbook.Charts(0).Links
            Assert.IsTrue(links.All(Function(link) link.EndRow - link.StartRow + 1 = 3 OrElse link.EndRow - link.StartRow + 1 = 2))
            Assert.AreEqual(If(crossed,12,4),links.AsEnumerable().Count(Function(link) link.EndRow - link.StartRow + 1 = 3))
            Assert.AreEqual(1, started)
            Dim count = If(crossed, 21, 9)
            Dim table = "Occasion differences"
            For i = 2 To 1 + count
                Assert.AreEqual(CDbl(count), workbook.ReportedNumber(table, 13, i))
            Next
            Dim grand = workbook.ReportedNumber(table, 3, 3)
            Select Case example
                Case "repeated-constant"
                    Assert.AreEqual(-2.0, grand, 1.0E-12)
                    Dim title = workbook.Values.Single(Function(item) CStr(item.Value) = "'Occasion differences").Key
                    For Each offset In {3, 6, 9}
                        For Each column In {3, 4, 6, 7, 8, 9, 11}
                            Dim cell As Object = Nothing
                            workbook.Values.TryGetValue((title.Row + offset, title.Column + column), cell)
                            Assert.IsTrue(cell Is Nothing OrElse CStr(cell) = "")
                        Next
                    Next
                Case "repeated-middle", "repeated-middle-shift"
                    Assert.AreEqual(-0.75, grand, 1.0E-12)
                    Assert.AreEqual(Math.Sqrt(1.0 / 32), workbook.ReportedNumber(table, 4, 3), 1.0E-12)
                    Assert.AreEqual(18.0, workbook.ReportedNumber(table, 5, 3), 1.0E-11)
                Case "repeated-crossed"
                    Assert.AreEqual(-8.0 / 3, grand, 1.0E-12)
                    Assert.AreEqual(51.2, workbook.ReportedNumber(table, 5, 3), 1.0E-11)
                    Assert.AreEqual(7.682926829268292, workbook.ReportedNumber("Primary omnibus tests", 6, 7), 1.0E-10)
            End Select
            Return
        End If
        If example = "exact" Then
            Dim title = workbook.Values.Single(Function(item) CStr(item.Value) = "'Primary omnibus tests").Key
            Dim testRow = title.Row + 2
            Dim value As Object = Nothing
            Assert.IsFalse(workbook.Values.TryGetValue((testRow, title.Column + 8), value) AndAlso TypeOf value Is Double)
            Assert.AreEqual(0.0, workbook.ReportedNumber("Response-wise ANOVAs", 6, 3))
            Assert.AreEqual(1.0, workbook.ReportedNumber("Response-wise ANOVAs", 7, 3))
        Else
            Assert.AreEqual(If(p = -3.0, 0.0044980835537285395, p),
                            workbook.ReportedNumber("Primary omnibus tests", 9, If(repeated, 3, 2)), 1.0E-10)
            If repeated Then Assert.AreEqual(0.0503449175497426, workbook.ReportedNumber("Primary omnibus tests", 9, 2), 1.0E-10)
        End If
        Assert.AreEqual(If(repeated, 1, If(example = "two", 4, 2)), workbook.Charts.Count, form.txtSummary.Text)
        Assert.IsTrue(workbook.Charts.All(Function(chart) chart.Links.Count >= 2))
        For Each chart In workbook.Charts
            chart.AssertBottomAxis()
        Next
        Assert.AreEqual(If(repeated, 13.0, 0.0) + If(example = "repeated-offset", 57000000000000.0, 0.0),
                        workbook.LinkedValues(0, 0, True)(0), If(example = "repeated-offset", 0.01, 1.0E-10))
        If example = "two" Then
            Assert.AreEqual(4, workbook.Charts(3).Links.Count)
            Dim contours = workbook.Charts(3)
            Assert.AreEqual(InteropExcel.XlAxisCrosses.xlAxisCrossesMinimum, contours.Horizontal.Crossing)
            Assert.AreEqual(InteropExcel.XlTickLabelPosition.xlTickLabelPositionLow, contours.Vertical.Labels)
            Assert.AreEqual(InteropExcel.XlTickMark.xlTickMarkOutside, contours.Vertical.MajorTicks)
            Assert.AreEqual(CType(0, InteropExcel.XlAxisCrosses), workbook.Charts(2).Horizontal.Crossing)
            Assert.AreEqual(65, workbook.LinkedValues(3, 0, False).Length)
            Assert.AreEqual(65, workbook.LinkedValues(3, 0, True).Length)
            Assert.AreEqual(2, workbook.LinkedValues(3, 1, False).Length)
            Assert.AreEqual(2, workbook.LinkedValues(3, 1, True).Length)
            Assert.AreEqual(Math.Sqrt(12.0 / 18), workbook.LinkedValues(3, 0, False)(0), 1.0E-10)
            Assert.AreEqual(Math.Sqrt(28.0 / 2), workbook.LinkedValues(3, 1, False)(1), 1.0E-10)
        End If
        Assert.IsNotNull(firstWrite)
        If p = -3.0 Then
            RecordCells(workbook, "two-retry", firstWrite.Intent)
            CheckChartRetries(form, workbook, firstWrite.Intent, started, Function() started, Function() freshnessChecks)
            Return
        End If
        RecordCells(workbook, example, firstWrite.Intent)
        If example = "two" Then CollectionAssert.Contains(workbook.SourceReads, "A1:E25")
        Dim evaluated = started
        form.cboDestination.SelectedIndex = 1
        form.cboPrimary.SelectedIndex = 1
        If crossed Then
            Dim lines = form.txtContrasts.Lines
            Dim fields = lines(1).Split(Convert.ToChar(9))
            For i = 1 To fields.Length - 1
                fields(i) = (-Double.Parse(fields(i), CultureInfo.InvariantCulture)).ToString("R", CultureInfo.InvariantCulture)
            Next
            lines(1) = String.Join(Convert.ToChar(9).ToString(), fields)
            form.txtContrasts.Lines = lines
        End If
        Click(form.btnCompute, context)
        Assert.AreEqual(evaluated, started, "Report reprojection re-read the analysis.")
        Dim nextSheet = workbook.Created.Last()
        If crossed Then
            Dim delta = If(example = "two", 1.0, 1.257142857142857)
            Dim table = "Response estimates · planned"
            Assert.AreEqual(delta, workbook.ReportedNumber(table, 5), 1.0E-10)
            Assert.AreEqual(-delta, nextSheet.ReportedNumber(table, 5), 1.0E-10)
            Assert.AreEqual(-workbook.ReportedNumber(table, 12), nextSheet.ReportedNumber(table, 11), 1.0E-10)
            Assert.AreEqual(-workbook.ReportedNumber(table, 14), nextSheet.ReportedNumber(table, 13), 1.0E-10)
            Assert.AreEqual(workbook.ReportedNumber(table, 10), nextSheet.ReportedNumber(table, 10), 1.0E-10)
        End If
        If example = "one" OrElse repeated Then Assert.AreEqual(9.3630568127350662E-05,
            nextSheet.ReportedNumber("Primary omnibus tests", 9, If(repeated, 3, 2)), 1.0E-10)
        form.cboDestination.SelectedIndex = 2
        Click(form.btnCompute, context)
        Assert.AreEqual(2, workbook.Created.Count, form.txtSummary.Text)
        Assert.AreEqual(evaluated, started)
        If example = "one" AndAlso context Then
            Dim notice As String = Nothing
            Dim settings = AppGlobals.GetCurrentSettings()
            settings.WorksheetOutputCells = 40
            form.ExtractConsent = Function(message)
                                      notice = message
                                      Return True
                                  End Function
            Click(form.btnCompute, context)
            Assert.IsNotNull(notice, form.txtSummary.Text)
            StringAssert.Contains(notice, "Output will be truncated")
            Assert.AreEqual(0, workbook.Created.Last().Charts.Count)
            Assert.AreEqual(evaluated, started)
            settings.WorksheetOutputCells = Nothing
            Click(form.btnCompute, context)
            Assert.AreEqual(2, workbook.Created.Last().Charts.Count, form.txtSummary.Text)
            Assert.AreEqual(evaluated, started)
        End If
        Assert.AreEqual("outside", workbook.Values((350, 50)))
        CollectionAssert.AreEqual(New Integer() {Thread.CurrentThread.ManagedThreadId}, workbook.AccessThreads.ToArray())
    End Sub

    Private Shared Sub CheckEditorTransitions(form As UiManova, workbook As AncovaWindowsTests.AncovaWorkbookProbe, lastRow As Integer)
        Const lead As String = "'Trials'' data'!"
        Dim load As Action =
            Sub()
                form.inputRange.Address = lead & $"A1:F{lastRow}"
                form.btnReadColumns.PerformClick()
                Assert.AreEqual(6, form.lstAvailable.Items.Count)
                form.cboA.SelectedIndex = 1
                form.cboLabel.SelectedIndex = 1
                For Each column In {3, 4, 5}
                    form.lstAvailable.SelectedIndex = column
                    form.btnAdd.PerformClick()
                Next
            End Sub
        load()
        Dim fits = 0
        form.BeforeFitEvaluation = Sub() Interlocked.Increment(fits)
        form.cboDesign.SelectedIndex = 1
        form.cboB.SelectedIndex = 2
        form.cboDestination.SelectedIndex = 1
        form.chkMeans.Checked = True
        form.chkCells.Checked = True
        form.chkMarginal.Checked = True
        form.chkDiagnosticCharts.Checked = True
        form.numDiagnosticY.Value = 3D
        form.cboPlotEffect.SelectedItem = "A:B"
        form.numPlotY.Value = 3D
        form.txtContrasts.Text = String.Join(Environment.NewLine, File.ReadAllLines(
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Manova", "contrasts.csv")).
            Select(Function(line) line.Replace(","c, Convert.ToChar(9))))
        Dim publish As Func(Of Integer, String, AncovaWindowsTests.AncovaWorkbookProbe) =
            Function(expected, formula)
                Dim prior = workbook.Created.Count
                Assert.AreEqual(expected - 1, fits, form.txtSummary.Text)
                Click(form.btnCompute, True)
                StringAssert.Contains(form.txtSummary.Text, formula)
                Assert.AreEqual("Compute", form.btnCompute.Text)
                Assert.AreEqual(expected, fits, form.txtSummary.Text)
                Assert.AreEqual(prior + 1, workbook.Created.Count, form.txtSummary.Text)
                Dim target = workbook.Created.Last()
                For Each chart In target.Charts
                    chart.AssertBottomAxis()
                Next
                Assert.IsTrue(target.Values.Values.Any(Function(value) CStr(value) = "'" & formula), form.txtSummary.Text)
                Return target
            End Function
        Dim crossed = publish(1, "Y ~ A + B + A×B")
        Assert.IsTrue(crossed.Values.Values.Any(Function(value) CStr(value) = "'A×B"))
        form.cboDesign.SelectedIndex = 0
        Assert.IsFalse(form.cboB.Enabled)
        Assert.IsFalse(form.chkMarginal.Checked)
        Assert.AreEqual("", form.txtContrasts.Text)
        Assert.AreEqual("A", form.cboPlotEffect.Text)
        Dim one = publish(2, "Y ~ A")
        Assert.IsTrue(one.Charts.Count > 3, "Expected diagnostics alongside the profiles.")
        Assert.IsFalse(one.Values.Values.Any(Function(value) CStr(value) = "'A×B"))
        form.cboDesign.SelectedIndex = 2
        form.cboB.SelectedIndex = 2
        Assert.IsFalse(form.chkTukey.Enabled)
        Assert.IsFalse(form.chkCells.Checked)
        Dim additive = publish(3, "Y ~ A + B")
        Assert.IsFalse(additive.Values.Values.Any(Function(value) CStr(value) = "'A×B"))
        form.cboDesign.SelectedIndex = 1
        form.chkRepeated.Checked = True
        form.chkDiagnosticCharts.Checked = False
        form.chkRows.Checked = True
        Assert.AreEqual(2D, form.numPlotY.Value)
        Assert.AreEqual(3D, form.numDiagnosticY.Value)
        Assert.AreEqual("Occasion", form.cboPlotEffect.Text)
        Dim repeated = publish(4, "Y ~ A + B + A×B")
        For i = 2 To 22
            Assert.AreEqual(21.0, repeated.ReportedNumber("Occasion differences", 13, i))
        Next
        Assert.AreEqual(1, repeated.Charts.Count)
        Assert.AreEqual(12, repeated.Charts(0).Links.Where(Function(link) link.EndRow - link.StartRow + 1 = 3).Count())
        For i = 1 To 24
            Assert.IsTrue(repeated.Values.Values.Any(Function(value) CStr(value) = "'S" & i.ToString(CultureInfo.InvariantCulture)))
        Next
        form.btnReset.PerformClick()
        Assert.AreEqual(0, form.cboDesign.SelectedIndex)
        Assert.AreEqual(2, form.cboSS.SelectedIndex)
        Assert.AreEqual(0, form.cboPrimary.SelectedIndex)
        Assert.AreEqual(0, form.cboAdjustment.SelectedIndex)
        Assert.AreEqual("0.05", form.txtAlpha.Text)
        Assert.IsFalse(form.chkRepeated.Checked)
        Assert.AreEqual(0, form.lstResponses.Items.Count)
        load()
        Dim reset = publish(5, "Y ~ A")
        Assert.AreEqual(0, reset.Charts.Count)
    End Sub

    Private Shared Sub CheckDefaultConfirmation(form As UiManova, workbook As AncovaWindowsTests.AncovaWorkbookProbe, lastRow As Integer)
        Const lead As String = "'Trials'' data'!"
        form.inputRange.Address = lead & $"A1:D{lastRow}"
        form.btnReadColumns.PerformClick()
        form.cboA.SelectedIndex = 1
        form.cboLabel.SelectedIndex = 1
        For Each role In {2, 3}
            form.lstAvailable.SelectedIndex = role
            form.btnAdd.PerformClick()
        Next
        form.chkMeans.Checked = True
        form.cboDestination.SelectedIndex = 0
        form.outputRange.Address = lead & "G1"
        Dim starts = 0
        form.BeforeFitEvaluation = Sub() Interlocked.Increment(starts)
        Dim hooks As New List(Of String)
        Assert.IsNull(form.ExtractConsent)
        Assert.IsNull(form.OverwriteConsent)
        Dim settings = AppGlobals.GetCurrentSettings()
        StatisticalOutputSession.ManagedOutputConfirmation =
            Function(kind)
                hooks.Add(kind)
                Return False
            End Function
        Try
            Click(form.btnCompute, True)
            Assert.AreEqual(0, hooks.Count, form.txtSummary.Text)
            Assert.AreEqual(1, starts)
            Assert.AreEqual(2, workbook.Charts.Count)
            Dim chartAdds = workbook.ChartAdds, writes = workbook.Mutations
            Dim unrelated = workbook.AddUnrelatedDrawing()
            workbook.Values((500, 7)) = "occupied"
            workbook.Values((500, 48)) = "outside"
            form.outputRange.Address = lead & "G500"
            StatisticalOutputSession.ManagedOutputConfirmation =
                Function(kind)
                    hooks.Add(kind)
                    unrelated.Geometry = {workbook.Charts(0).Geometry(0), workbook.Charts(0).Geometry(1) + 499 * 15,
                        60.0F, 40.0F}
                    Return True
                End Function
            Click(form.btnCompute, True)
            Assert.AreEqual(writes, workbook.Mutations, form.txtSummary.Text)
            Assert.AreEqual(chartAdds, workbook.ChartAdds)
            Assert.AreEqual(3, workbook.Charts.Count)
            unrelated.Geometry = {2400.0F, 60.0F, 60.0F, 40.0F}
            StatisticalOutputSession.ManagedOutputConfirmation =
                Function(kind)
                    hooks.Add(kind)
                    workbook.Values((500, 7)) = "edited"
                    Return True
                End Function
            Click(form.btnCompute, True)
            Assert.AreEqual(writes, workbook.Mutations, form.txtSummary.Text)
            Assert.AreEqual("edited", workbook.Values((500, 7)))
            Assert.AreEqual("outside", workbook.Values((500, 48)))
            StatisticalOutputSession.ManagedOutputConfirmation =
                Function(kind)
                    hooks.Add(kind)
                    Return False
                End Function
            Click(form.btnCompute, True)
            Assert.AreEqual(writes, workbook.Mutations, form.txtSummary.Text)
            StatisticalOutputSession.ManagedOutputConfirmation =
                Function(kind)
                    hooks.Add(kind)
                    Return True
                End Function
            Click(form.btnCompute, True)
            Assert.IsTrue(workbook.Mutations > writes, form.txtSummary.Text)
            Assert.AreEqual(chartAdds + 2, workbook.ChartAdds)
            Assert.AreEqual(1, starts)
            Assert.AreEqual("outside", workbook.Values((500, 48)))

            form.cboDestination.SelectedIndex = 1
            settings.WorksheetOutputCells = 40
            writes = workbook.Mutations
            StatisticalOutputSession.ManagedOutputConfirmation =
                Function(kind)
                    hooks.Add(kind)
                    workbook.Values((2, 3)) = 55.0
                    Return True
                End Function
            Click(form.btnCompute, True)
            CollectionAssert.AreEqual({"overwrite", "overwrite", "overwrite", "overwrite", "extract"}, hooks.ToArray())
            Dim evidence = Environment.GetEnvironmentVariable("BESHSTAT_MANOVA_EVIDENCE")
            If Not String.IsNullOrEmpty(evidence) Then
                File.WriteAllText(Path.Combine(evidence, "default-confirmation.txt"),
                    $"Prompts: {String.Join(", ", hooks)}; fits: {starts}; writes before/after source change: {writes}/{workbook.Mutations}; created: {workbook.Created.Count}" &
                    Environment.NewLine & form.txtSummary.Text)
            End If
            Assert.AreEqual(writes, workbook.Mutations, form.txtSummary.Text)
            Assert.AreEqual(0, workbook.Created.Count, form.txtSummary.Text)
            Assert.AreEqual("Compute", form.btnCompute.Text)
            Assert.IsTrue(form.btnCompute.Enabled)
            Assert.AreEqual(1, starts)
        Finally
            StatisticalOutputSession.ManagedOutputConfirmation = Nothing
            settings.WorksheetOutputCells = Nothing
        End Try
    End Sub

    Private Shared Sub CheckDisjointPrefix(form As UiManova, workbook As AncovaWindowsTests.AncovaWorkbookProbe, lastRow As Integer)
        For row = 2 To lastRow
            workbook.Values((row, 7)) = workbook.Values((row, 4))
        Next
        workbook.Values.Remove((4, 7))
        workbook.SourceReadLastColumn = 7
        Const lead As String = "'Trials'' data'!"
        form.chkHeadings.Checked = False
        form.inputRange.Address = lead & $"A2:A{lastRow},B2:B{lastRow},C2:C{lastRow},G3:G{lastRow}"
        form.btnReadColumns.PerformClick()
        StringAssert.Contains(form.txtSummary.Text, "separate columns with the same worksheet rows")
        form.inputRange.Address = lead & $"A2:A{lastRow},B2:B{lastRow},C2:C{lastRow},C2:C{lastRow},G2:G{lastRow}"
        form.btnReadColumns.PerformClick()
        Assert.AreEqual(4, form.lstAvailable.Items.Count, form.txtSummary.Text)
        form.cboA.SelectedIndex = 1
        form.cboLabel.SelectedIndex = 1
        For Each role In {2, 3}
            form.lstAvailable.SelectedIndex = role
            form.btnAdd.PerformClick()
        Next
        form.chkRows.Checked = True
        form.cboDestination.SelectedIndex = 0
        form.outputRange.Address = lead & "I1"
        AppGlobals.GetCurrentSettings().WorksheetInputCells = 33
        Dim fits = 0, preview As String = Nothing
        form.BeforeFitEvaluation = Sub() Interlocked.Increment(fits)
        form.InputConsent = Function(message)
                                preview = message
                                Return False
                            End Function
        Click(form.btnCompute, True)
        Assert.AreEqual(0, fits)
        Assert.AreEqual(0, workbook.Mutations)
        Assert.AreEqual(0, workbook.ChartAdds)
        Assert.IsNotNull(preview)
        form.InputConsent = Function(message)
                                preview = message
                                Return True
                            End Function
        Dim fitWrite As WriteResult = Nothing
        form.AfterPublish = Sub(result) fitWrite = result
        Dim logger As New DiagnosticRecordingLogger()
        Dim previous = Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger
        Try
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger = logger
            Click(form.btnCompute, True)
        Finally
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger = previous
        End Try
        StringAssert.Contains(form.txtSummary.Text, "Admitted rows" & Convert.ToChar(9) & "7")
        StringAssert.Contains(form.txtSummary.Text, "incomplete rows excluded")
        Assert.IsTrue(logger.Lines.Any(Function(line) line.Contains("manova.omitted")))
        Assert.AreEqual(1, fits)
        Assert.IsNotNull(fitWrite, form.txtSummary.Text)
        Dim rows = fitWrite.Intent.Regions.Single(Function(region) region.ArtifactId = "table-manova-source-rows").Bounds
        Dim physical = Enumerable.Range(rows.StartRow + 2, rows.EndRow - rows.StartRow - 1).
            Select(Function(row) CInt(workbook.Values((row, rows.StartColumn)))).Distinct().ToArray()
        CollectionAssert.AreEqual({2, 3, 5, 6, 7, 8, 9}, physical)
        RecordCells(workbook, "disjoint-prefix", fitWrite.Intent)
        Dim evidence = Environment.GetEnvironmentVariable("BESHSTAT_MANOVA_EVIDENCE")
        If Not String.IsNullOrEmpty(evidence) Then File.WriteAllText(Path.Combine(evidence, "windows-disjoint-prefix.txt"), preview)
    End Sub

    Private Shared Sub CheckChartRetries(form As UiManova, workbook As AncovaWindowsTests.AncovaWorkbookProbe,
                                         complete As WriteIntent, fits As Integer, evaluated As Func(Of Integer),
                                         verified As Func(Of Integer))
        Dim settings = AppGlobals.GetCurrentSettings()
        Dim volume As Func(Of OutputRectangle, Long) = Function(area) CLng(area.EndRow - area.StartRow + 1) *
                                                                                (area.EndColumn - area.StartColumn + 1)
        Dim helper = complete.Regions.Single(Function(region) region.ArtifactId = "manova-hypothesis-error-coordinates")
        Dim limit = complete.Regions.Where(Function(region) region.Bounds IsNot Nothing AndAlso region.ArtifactId <> helper.ArtifactId).
            Sum(Function(region) volume(region.Bounds)) + volume(helper.Bounds) \ 2
        Dim writes = workbook.Mutations, fresh = verified(), charts = workbook.ChartAdds
        Dim notice As String = Nothing
        form.cboDestination.SelectedIndex = 1
        settings.WorksheetOutputCells = limit
        form.ExtractConsent = Function(message)
                                  notice = message
                                  Return False
                              End Function
        Click(form.btnCompute, True)
        StringAssert.Contains(notice, "Output will be truncated")
        Assert.AreEqual(0, workbook.Created.Count)
        Assert.AreEqual(writes, workbook.Mutations)
        Assert.AreEqual(charts, workbook.ChartAdds)
        Assert.AreEqual(fits, evaluated())
        Assert.IsTrue(verified() > fresh)
        form.ExtractConsent = Function(message) True
        Dim bounded As WriteResult = Nothing
        form.AfterPublish = Sub(result) bounded = result
        Click(form.btnCompute, True)
        Assert.AreEqual(1, workbook.Created.Count)
        Assert.AreEqual(3, workbook.Created(0).Charts.Count)
        Assert.AreEqual(fits, evaluated())
        StringAssert.Contains(form.txtSummary.Text, "all linked chart cells")
        Dim actual = bounded.Intent.Regions.Single(Function(region) region.ArtifactId = helper.ArtifactId)
        Assert.IsTrue(volume(actual.Bounds) < volume(helper.Bounds))

        settings.WorksheetOutputCells = Nothing
        form.cboDestination.SelectedIndex = 2
        workbook.FailBindingOnChart = workbook.ChartAdds + 2
        Click(form.btnCompute, True)
        Assert.AreEqual(2, workbook.Created.Count)
        Dim failed = workbook.Created(1)
        Assert.AreEqual(0, failed.Charts.Count)
        StringAssert.Contains(form.txtSummary.Text, "Written worksheet cells remain")
        Assert.AreEqual(4, workbook.Charts.Count, "Existing drawings were changed.")
        Assert.AreEqual(fits, evaluated())
        Click(form.btnCompute, True)
        Dim retry = workbook.Created.Last()
        Assert.AreEqual(3, workbook.Created.Count)
        Assert.AreEqual(4, retry.Charts.Count)
        Assert.AreEqual(65, retry.LinkedValues(3, 0, False).Length)
        Assert.AreEqual(65, retry.LinkedValues(3, 0, True).Length)
        Assert.AreEqual(2, retry.LinkedValues(3, 1, False).Length)
        Assert.AreEqual(2, retry.LinkedValues(3, 1, True).Length)
        Assert.AreEqual(fits, evaluated())
        Assert.AreEqual("outside", workbook.Values((350, 50)))

        workbook.Values((2, 4)) = CDbl(workbook.Values((2, 4))) + 4
        writes = workbook.Mutations
        Click(form.btnCompute, True)
        StringAssert.Contains(form.txtSummary.Text, "selected source cells changed")
        Assert.AreEqual(3, workbook.Created.Count)
        Assert.AreEqual(writes, workbook.Mutations)
        Assert.AreEqual(fits, evaluated())
        Click(form.btnCompute, True)
        Assert.AreEqual(4, workbook.Created.Count)
        Assert.AreEqual(fits + 1, evaluated())
        Assert.AreEqual(4, workbook.Created.Last().Charts.Count)
    End Sub

    Private Shared Sub Click(button As Button, ambient As Boolean)
        Dim previous = SynchronizationContext.Current
        Try
            If Not ambient Then SynchronizationContext.SetSynchronizationContext(Nothing)
            button.PerformClick()
            WaitUntil(Function() button.Enabled, TimeSpan.FromSeconds(12))
        Finally
            SynchronizationContext.SetSynchronizationContext(previous)
        End Try
    End Sub

    Private Shared Sub WaitUntil(ready As Func(Of Boolean), timeout As TimeSpan)
        Dim clock = Diagnostics.Stopwatch.StartNew()
        While Not ready() AndAlso clock.Elapsed < timeout
            Application.DoEvents()
            Thread.Sleep(10)
        End While
        Assert.IsTrue(ready(), "The modeless operation did not return to the STA.")
    End Sub

    Private Shared Function LoadExample(workbook As AncovaWindowsTests.AncovaWorkbookProbe, example As String) As (Integer, Integer)
        Dim lines = If(example = "exact",
            {"ID,A,Y1,Y2", "S1,A1,0,-1", "S2,A1,0,1", "S3,A1,0,-1", "S4,A1,0,1",
             "S5,A2,1,-1", "S6,A2,1,1", "S7,A2,1,-1", "S8,A2,1,1"},
            File.ReadAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Manova",
                If(example = "repeated-offset", "repeated", If(example = "repeated-middle-shift", "repeated-middle", example)) & ".csv")))
        For i = 0 To lines.Length - 1
            Dim items = lines(i).Split(","c)
            For j = 0 To items.Length - 1
                Dim numeric As Double
                Dim isNumber = Double.TryParse(items(j), NumberStyles.Float, CultureInfo.InvariantCulture, numeric)
                If isNumber AndAlso j >= 2 AndAlso example = "repeated-offset" Then numeric += 57000000000000.0
                If isNumber AndAlso j = 3 AndAlso example = "repeated-middle-shift" Then numeric += 2.0 ^ 54
                workbook.Values((i + 1, j + 1)) = If(isNumber, CObj(numeric), items(j))
            Next
        Next
        Return (lines.Length, lines(0).Split(","c).Length)
    End Function

    Private Shared Sub RecordCells(workbook As AncovaWindowsTests.AncovaWorkbookProbe, example As String, intent As WriteIntent)
        Dim evidence = Environment.GetEnvironmentVariable("BESHSTAT_MANOVA_EVIDENCE")
        If String.IsNullOrEmpty(evidence) Then Return
        Directory.CreateDirectory(evidence)
        Dim lines = workbook.Values.Where(Function(item) item.Key.Column >= 7 AndAlso item.Value IsNot Nothing).
            OrderBy(Function(item) item.Key.Row).ThenBy(Function(item) item.Key.Column).
            Select(Function(item)
                       Dim numeric = TypeOf item.Value Is Double OrElse TypeOf item.Value Is Integer
                       Dim raw = Convert.ToString(item.Value, CultureInfo.InvariantCulture)
                       Return String.Join(Convert.ToChar(9).ToString(),
                           item.Key.Row.ToString(CultureInfo.InvariantCulture), item.Key.Column.ToString(CultureInfo.InvariantCulture),
                           If(numeric, "number", "value"), Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(raw)))
                   End Function)
        File.WriteAllLines(Path.Combine(evidence, $"windows-{example}-cells.tsv"), lines)
        Dim tab = Convert.ToChar(9).ToString()
        File.WriteAllLines(Path.Combine(evidence, $"windows-{example}-regions.tsv"), intent.Regions.Select(
            Function(region) String.Join(tab, region.ArtifactId, region.Bounds?.StartRow, region.Bounds?.EndRow,
                region.Bounds?.StartColumn, region.Bounds?.EndColumn)))
        Const suffix As String = "-coordinates"
        Dim helperRegions = intent.Regions.Where(Function(region) region.ArtifactId.EndsWith(suffix, StringComparison.Ordinal)).ToArray()
        Dim chartNames = workbook.Charts.Select(Function(chart)
            Dim region = helperRegions.Single(Function(item) chart.Links.All(Function(link)
                Return item.Bounds.Contains(New OutputRectangle(link.StartRow, link.StartColumn, link.EndRow, link.EndColumn))
            End Function))
            Return region.ArtifactId.Substring(0, region.ArtifactId.Length - suffix.Length)
        End Function).ToArray()
        Assert.AreEqual(workbook.Charts.Count, chartNames.Distinct(StringComparer.Ordinal).Count())
        File.WriteAllLines(Path.Combine(evidence, $"windows-{example}-links.tsv"),
            workbook.Charts.SelectMany(Function(chart, i) chart.Links.Select(Function(link, j)
                Dim values = workbook.LinkedValues(i, j \ 2, j Mod 2 = 1)
                Dim label = CStr(workbook.Values((link.StartRow - 1, link.StartColumn)))
                Return String.Join(tab, chartNames(i), j \ 2, If(j Mod 2 = 0, "x", "y"), link.Address, label,
                    String.Join(",", values.Select(Function(value) value.ToString("R", CultureInfo.InvariantCulture))))
            End Function)))
        File.WriteAllText(Path.Combine(evidence, $"windows-{example}-locale.txt"),
            CultureInfo.CurrentCulture.Name & "/" & CultureInfo.CurrentUICulture.Name)
    End Sub

    Private Shared Sub CaptureControls(form As UiManova)
        Dim evidence = Environment.GetEnvironmentVariable("BESHSTAT_MANOVA_EVIDENCE")
        If String.IsNullOrEmpty(evidence) Then Return
        Directory.CreateDirectory(evidence)
        For i = 0 To form.tabs.TabCount - 1
            form.tabs.SelectedIndex = i
            Application.DoEvents()
            Using bitmap As New Bitmap(form.Width, form.Height)
                form.DrawToBitmap(bitmap, New Rectangle(0, 0, bitmap.Width, bitmap.Height))
                bitmap.Save(Path.Combine(evidence, $"windows-control-{i}.png"))
            End Using
        Next
        form.tabs.SelectedIndex = 0
    End Sub
End Class
