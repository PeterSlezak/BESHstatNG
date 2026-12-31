Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.Remoting.Messaging
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass>
Public Class AncovaWindowsTests
    <TestMethod>
    Public Sub AncovaCompiledRibbonUsesBoundedHeadingAndValidatesAndPublishesOnSta()
        RunAncovaSta()
    End Sub

    <TestMethod>
    Public Sub AncovaModelessValidateAndComputeResumeOnOwnerWithoutHostContext()
        RunAncovaSta(AddressOf CheckModelessClicks)
    End Sub

    <TestMethod>
    Public Sub AncovaModelessDirectComputeCanRetryCancelInvalidateAndClose()
        RunAncovaSta(AddressOf CheckModelessLifecycle)
    End Sub

    Private Shared Sub RunAncovaSta(Optional modelessScenario As Action(Of UiAncova, AncovaWorkbookProbe) = Nothing)
        Dim failure As Exception = Nothing
        Dim runner As New Thread(
            Sub()
                Dim previous = AppGlobals.app
                Dim settings = AppGlobals.GetCurrentSettings()
                Dim inputMaximum = settings.WorksheetInputCells
                Dim outputMaximum = settings.WorksheetOutputCells
                Dim previousCrossThreadChecks = Control.CheckForIllegalCrossThreadCalls
                Dim previousWorkbookEvents = Excel2007RefEdit.ManagedWorkbookEvents
                Dim previousSelectionEvents = Excel2007RefEdit.ManagedSelectionEvents
                Dim previousContext = SynchronizationContext.Current
                Try
                    Control.CheckForIllegalCrossThreadCalls = True
                    Trace("T: STA")
                    Using loopContext As New ApplicationContext(), dispatcher As New Control()
                        Dim handle = dispatcher.Handle
                        dispatcher.BeginInvoke(New Action(
                            Sub()
                                Try
                                    Trace("T: dispatch")
                                    Dim workbook As New AncovaWorkbookProbe()
                                    AppGlobals.app = workbook.Application
                                    Excel2007RefEdit.ManagedWorkbookEvents = Function(owner, handler) Sub() Return
                                    Excel2007RefEdit.ManagedSelectionEvents = Function(owner, handler) Sub() Return
                                    settings.WorksheetInputCells = 2
                                    settings.WorksheetOutputCells = Nothing
                                    Dim ribbon As New Ribbon()
                                    Trace("T: ribbon")
                                    ribbon.OnbtmAncovaPressed(Nothing)
                                    Trace("T: shown")
                                    Using form = Application.OpenForms.OfType(Of UiAncova)().Single()
                                        If modelessScenario IsNot Nothing Then
                                            settings.WorksheetInputCells = Nothing
                                            modelessScenario(form, workbook)
                                            Return
                                        End If
                                        Dim input = FindControl(Of Excel2007RefEdit)(form, "inputRange")
                                        input.Address = "'Trials'' data'!A1:C11"
                                        FindControl(Of Button)(form, "btnReadColumns").PerformClick()
                                        Dim response = FindControl(Of ComboBox)(form, "cboY")
                                        Dim summary = FindControl(Of TextBox)(form, "txtSummary")
                                        Assert.AreEqual(3, response.Items.Count, summary.Text)
                                        Assert.AreEqual("C", response.Items(2))
                                        CollectionAssert.AreEqual(New String() {"A1:B1"}, workbook.SourceReads.ToArray())
                                        settings.WorksheetInputCells = Nothing
                                        FindControl(Of Button)(form, "btnReadColumns").PerformClick()
                                        Assert.AreEqual("C — Y", response.Items(2))
                                        response.SelectedIndex = 2
                                        FindControl(Of ComboBox)(form, "cboA").SelectedIndex = 0
                                        FindControl(Of DataGridView)(form, "gridCovariates").Rows(1).Cells(0).Value = True
                                        CaptureTabs(form)
                                        Dim validate = FindControl(Of Button)(form, "btnValidate")
                                        validate.PerformClick()
                                        PumpUntil(Function() validate.Enabled)
                                        StringAssert.Contains(summary.Text, "Retained observations  10")
                                        Assert.AreEqual(0, workbook.Mutations)

                                        FindControl(Of CheckBox)(form, "chkMeansChart").Checked = True
                                        FindControl(Of CheckBox)(form, "chkFitChart").Checked = True
                                        FindControl(Of CheckBox)(form, "chkResidualChart").Checked = True
                                        Assert.AreEqual("B — X", FindControl(Of ComboBox)(form, "cboPlotCovariate").SelectedItem)
                                        FindControl(Of ComboBox)(form, "cboDestination").SelectedIndex = 0
                                        FindControl(Of Excel2007RefEdit)(form, "outputRange").Address = "'Trials'' data'!E1"
                                        Dim compute = FindControl(Of Button)(form, "btnCompute")
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        Assert.IsTrue(workbook.Mutations > 0, summary.Text)
                                        Assert.AreEqual(28.0, workbook.ReportedNumber("Model fit", 4), 1.0E-10, summary.Text)
                                        Assert.AreEqual(3, workbook.Charts.Count, summary.Text)
                                        CollectionAssert.AreEqual(New Integer() {7, 4, 2},
                                            workbook.Charts.Select(Function(chart) chart.Links.Count \ 2).ToArray())
                                        For Each chart In workbook.Charts
                                            chart.AssertBottomAxis()
                                            Assert.IsTrue(chart.Links.All(Function(link) link.EndColumn = link.StartColumn))
                                            Assert.IsTrue(chart.Links.All(Function(link) link.StartColumn >= 5))
                                            Trace("Chart geometry " & String.Join(", ", chart.Geometry) &
                                                ". Linked ranges " & String.Join(", ", chart.Links.Select(Function(link) link.Address)))
                                        Next
                                        Assert.AreEqual("outside", workbook.Values((350, 50)))
                                        Dim analyticalReads = workbook.SourceReads.Count
                                        FindControl(Of Excel2007RefEdit)(form, "outputRange").Address = "'Trials'' data'!E500"
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        Assert.AreEqual(analyticalReads, workbook.SourceReads.Count, "An output-only retry read the input data.")
                                        Assert.AreEqual(6, workbook.Charts.Count, summary.Text)
                                        Trace($"Range writes: {workbook.Mutations}; analytical reads: {analyticalReads}; linked charts after retry: {workbook.Charts.Count}")

                                        Dim ownedBefore = workbook.Charts.ToArray()
                                        workbook.FailCreation = True
                                        workbook.FailBinding = True
                                        FindControl(Of Excel2007RefEdit)(form, "outputRange").Address = "'Trials'' data'!E1100"
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        Assert.AreEqual(7, workbook.Charts.Count, summary.Text)
                                        Assert.AreEqual(1, workbook.DeletedCharts)
                                        Assert.IsTrue(ownedBefore.All(Function(chart) workbook.Charts.Contains(chart)))
                                        Assert.IsTrue(workbook.Values.Keys.Any(Function(cell) cell.Row >= 1100))
                                        Assert.AreEqual(analyticalReads, workbook.SourceReads.Count)
                                        StringAssert.Contains(summary.Text, "could not be created at its planned location")
                                        Trace("Injected creation and binding failures kept the numerical report and removed only the failed linked shape.")

                                        Dim collisionPrompts = 0
                                        form.OverwriteConsent = Function()
                                                                    collisionPrompts += 1
                                                                    Return False
                                                                End Function
                                        workbook.Values((800, 5)) = "inside"
                                        FindControl(Of Excel2007RefEdit)(form, "outputRange").Address = "'Trials'' data'!E800"
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        Assert.AreEqual(1, collisionPrompts)
                                        Assert.AreEqual("inside", workbook.Values((800, 5)))
                                        Assert.AreEqual(7, workbook.Charts.Count)

                                        Dim inputNotice = "", extractNotice = ""
                                        Dim acceptInput = False
                                        form.InputConsent = Function(message)
                                                                inputNotice = message
                                                                Return acceptInput
                                                            End Function
                                        form.ExtractConsent = Function(message)
                                                                  extractNotice = message
                                                                  Return False
                                                              End Function
                                        FindControl(Of ComboBox)(form, "cboDestination").SelectedIndex = 1
                                        settings.WorksheetInputCells = 31
                                        settings.WorksheetOutputCells = 20
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        StringAssert.Contains(inputNotice, "Read 31 of 33 cells", summary.Text)
                                        Assert.AreEqual(0, workbook.Created.Count)
                                        Assert.AreEqual("", extractNotice)
                                        Assert.AreEqual("&Compute", compute.Text)
                                        Dim cancel = FindControl(Of Button)(form, "btnCancel")
                                        Dim writesBeforeCancellation = workbook.Mutations
                                        form.InputConsent = Function(message)
                                                                cancel.PerformClick()
                                                                Return True
                                                            End Function
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        Assert.AreEqual(writesBeforeCancellation, workbook.Mutations)
                                        Assert.AreEqual(0, workbook.Created.Count)
                                        form.InputConsent = Function(message)
                                                                inputNotice = message
                                                                Return acceptInput
                                                            End Function
                                        acceptInput = True
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        StringAssert.Contains(extractNotice, "Read 31 of 33 cells")
                                        StringAssert.Contains(extractNotice, "Output will be truncated")
                                        Assert.AreEqual(0, workbook.Created.Count)
                                        Dim reducedReads = workbook.SourceReads.Count
                                        settings.WorksheetOutputCells = Nothing
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        Assert.AreEqual(1, workbook.Created.Count)
                                        Assert.AreEqual(reducedReads, workbook.SourceReads.Count)
                                        Trace(inputNotice)
                                        Trace(extractNotice)
                                        form.ExtractConsent = Nothing
                                        settings.WorksheetInputCells = Nothing

                                        FindControl(Of CheckBox)(form, "chkSlopes").Checked = True
                                        FindControl(Of CheckBox)(form, "chkJN").Checked = True
                                        FindControl(Of DataGridView)(form, "gridCovariates").Rows(1).Cells(2).Value = "100000000"
                                        FindControl(Of ComboBox)(form, "cboDestination").SelectedIndex = 1
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        Dim newSheet = workbook.Created.Last()
                                        Assert.AreEqual(3, newSheet.Charts.Count, summary.Text)
                                        Assert.AreEqual(8.0, newSheet.ReportedNumber("Model fit", 4), 1.0E-10, summary.Text)
                                        Dim lower = newSheet.ReportedNumber("Johnson–Neyman boundaries", 1)
                                        Dim upper = newSheet.ReportedNumber("Johnson–Neyman boundaries", 1, 3)
                                        Assert.AreEqual(-1.15267728374327, lower, 1.0E-10, summary.Text)
                                        Assert.AreEqual(1.15267728374327, upper, 1.0E-10, summary.Text)

                                        workbook.LoadCrossed()
                                        input.Address = "'Trials'' data'!A:D"
                                        FindControl(Of Button)(form, "btnReadColumns").PerformClick()
                                        Assert.AreEqual(4, response.Items.Count, summary.Text)
                                        FindControl(Of ComboBox)(form, "cboDesign").SelectedIndex = 1
                                        FindControl(Of CheckBox)(form, "chkSlopes").Checked = False
                                        response.SelectedIndex = 3
                                        FindControl(Of ComboBox)(form, "cboA").SelectedIndex = 0
                                        FindControl(Of ComboBox)(form, "cboB").SelectedIndex = 1
                                        FindControl(Of DataGridView)(form, "gridCovariates").Rows(2).Cells(0).Value = True
                                        Assert.AreEqual("C — X", FindControl(Of ComboBox)(form, "cboPlotCovariate").SelectedItem)
                                        FindControl(Of ComboBox)(form, "cboDestination").SelectedIndex = 2
                                        compute.PerformClick()
                                        PumpUntil(Function() compute.Enabled)
                                        Dim newBook = workbook.Created.Last()
                                        Assert.AreEqual(3, workbook.Created.Count, summary.Text)
                                        Assert.IsTrue(workbook.SourceReads.Contains("A1:D25"))
                                        Dim crossedSse = newBook.ReportedNumber("Model fit", 4)
                                        Dim treatmentF = newBook.ReportedNumber("ANCOVA TypeIII", 5, 3)
                                        Assert.AreEqual(194883.0 / 6052, crossedSse, 1.0E-10, summary.Text)
                                        Assert.AreEqual(19.69887630735852, treatmentF, 1.0E-10, summary.Text)
                                        CollectionAssert.AreEqual(New Integer() {20, 12, 2},
                                            newBook.Charts.Select(Function(chart) chart.Links.Count \ 2).ToArray())
                                        CollectionAssert.AreEqual(New Double() {0.85, 1.85, 2.85}, newBook.LinkedValues(0, 0, False))
                                        Assert.AreEqual(12.680656532275831, newBook.LinkedValues(0, 0, True)(0), 1.0E-10)
                                        CollectionAssert.AreEqual(New Double() {0.85, 0.85}, newBook.LinkedValues(0, 2, False))
                                        CollectionAssert.AreEqual(New Double() {1, 3, 5, 7}, newBook.LinkedValues(1, 0, False))
                                        CollectionAssert.AreEqual(New Double() {9, 12, 12, 16}, newBook.LinkedValues(1, 0, True))
                                        CollectionAssert.AreEqual(New Double() {0, 0}, newBook.LinkedValues(2, 1, True))
                                        Trace($"New sheet: SSE 8, J–N {lower:R}, {upper:R}, {newSheet.Charts.Count} charts. " &
                                            $"New workbook: crossed SSE {crossedSse:R}, Treatment F {treatmentF:R}, {newBook.Charts.Count} charts. Whole-column read: A1:D25.")
                                        Assert.AreEqual(1, workbook.AccessThreads.Count)
                                        Assert.AreEqual(Thread.CurrentThread.ManagedThreadId, workbook.AccessThreads.Single())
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
                    Control.CheckForIllegalCrossThreadCalls = previousCrossThreadChecks
                    SynchronizationContext.SetSynchronizationContext(previousContext)
                End Try
            End Sub)
        runner.IsBackground = True
        runner.SetApartmentState(ApartmentState.STA)
        runner.Start()
        Assert.IsTrue(runner.Join(TimeSpan.FromSeconds(45)), "ANCOVA STA callback did not complete.")
        If failure IsNot Nothing Then Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub

    Private Shared Sub SelectShiftedOneWay(form As UiAncova, workbook As AncovaWorkbookProbe)
        ' Reproduce the owner's shifted input and chart choices on a fresh ribbon form.
        workbook.LoadCrossed(firstColumn:=2)
        FindControl(Of Excel2007RefEdit)(form, "inputRange").Address = "'Trials'' data'!B1:E25"
        FindControl(Of Button)(form, "btnReadColumns").PerformClick()
        FindControl(Of ComboBox)(form, "cboY").SelectedIndex = 3
        FindControl(Of ComboBox)(form, "cboA").SelectedIndex = 0
        FindControl(Of DataGridView)(form, "gridCovariates").Rows(2).Cells(0).Value = True
        For Each name In {"chkMarginal", "chkCoefficients", "chkResiduals", "chkMeansChart", "chkFitChart", "chkResidualChart"}
            FindControl(Of CheckBox)(form, name).Checked = True
        Next
        Assert.AreEqual("D — X", FindControl(Of ComboBox)(form, "cboPlotCovariate").SelectedItem)
        FindControl(Of ComboBox)(form, "cboDestination").SelectedIndex = 1
        Assert.AreEqual("One-way", FindControl(Of ComboBox)(form, "cboDesign").SelectedItem)
        Assert.AreEqual("Type III", FindControl(Of ComboBox)(form, "cboSS").SelectedItem)
        Assert.AreEqual("Holm", FindControl(Of ComboBox)(form, "cboAdjustment").SelectedItem)
        Assert.IsFalse(FindControl(Of CheckBox)(form, "chkSlopes").Checked)
        Assert.AreEqual(0.05, Double.Parse(FindControl(Of TextBox)(form, "txtAlpha").Text))
        Assert.AreEqual("", FindControl(Of DataGridView)(form, "gridCovariates").Rows(2).Cells(2).Value)
    End Sub

    Private Shared Sub CheckModelessClicks(form As UiAncova, workbook As AncovaWorkbookProbe)
        SelectShiftedOneWay(form, workbook)
        Dim summary = FindControl(Of TextBox)(form, "txtSummary")
        Dim validate = FindControl(Of Button)(form, "btnValidate")
        Dim compute = FindControl(Of Button)(form, "btnCompute")
        For Each host As SynchronizationContext In {DirectCast(Nothing, SynchronizationContext), New SynchronizationContext()}
            ' Clear any retained report before exercising the second host context.
            If host IsNot Nothing Then
                FindControl(Of CheckBox)(form, "chkMarginal").Checked = False
                FindControl(Of CheckBox)(form, "chkMarginal").Checked = True
            End If
            Dim before = workbook.Created.Count
            Dim writesBefore = workbook.Mutations
            ClickAndReleaseEvaluation(form, validate, host)
            StringAssert.Contains(summary.Text, "Retained observations  24")
            Assert.AreEqual(writesBefore, workbook.Mutations)
            Assert.AreEqual(before, workbook.Created.Count)
            ClickAndReleaseEvaluation(form, compute, host)
            Assert.AreEqual(before + 1, workbook.Created.Count, summary.Text)
            AssertShiftedReport(workbook)
        Next
    End Sub

    Private Shared Sub CheckModelessLifecycle(form As UiAncova, workbook As AncovaWorkbookProbe)
        SelectShiftedOneWay(form, workbook)
        Dim host As New SynchronizationContext()
        Dim summary = FindControl(Of TextBox)(form, "txtSummary")
        Dim compute = FindControl(Of Button)(form, "btnCompute")
        Dim validate = FindControl(Of Button)(form, "btnValidate")
        Dim response = FindControl(Of ComboBox)(form, "cboY")
        response.SelectedIndex = 0
        ClickAndReleaseEvaluation(form, compute, host)
        StringAssert.Contains(summary.Text, "Choose distinct worksheet columns")
        Assert.AreEqual(0, workbook.Created.Count)
        Assert.AreEqual(0, workbook.Mutations)

        response.SelectedIndex = 3
        ClickAndReleaseEvaluation(form, compute, host)
        Assert.AreEqual(1, workbook.Created.Count)
        AssertShiftedReport(workbook)

        Dim reads = workbook.SourceReads.Count
        Dim evaluated = False
        form.BeforeEvaluation = Sub() evaluated = True
        Try
            ClickWithHostContext(compute, host)
            PumpUntil(Function() compute.Enabled AndAlso validate.Enabled)
        Finally
            form.BeforeEvaluation = Nothing
        End Try
        Assert.IsFalse(evaluated, "An output-only retry evaluated the model again.")
        Assert.AreEqual(reads, workbook.SourceReads.Count, "An output-only retry read the input data.")
        Assert.AreEqual(2, workbook.Created.Count)
        AssertShiftedReport(workbook)

        Dim marginal = FindControl(Of CheckBox)(form, "chkMarginal")
        Dim cancel = FindControl(Of Button)(form, "btnCancel")
        Dim writes = workbook.Mutations + workbook.Created.Sum(Function(sheet) sheet.Mutations)
        marginal.Checked = False
        ClickAndReleaseEvaluation(form, compute, host, AddressOf cancel.PerformClick)
        Assert.IsFalse(form.IsDisposed)
        Assert.AreEqual(2, workbook.Created.Count)

        ClickAndReleaseEvaluation(form, compute, host, Sub() marginal.Checked = True)
        Assert.AreEqual(2, workbook.Created.Count)
        ClickAndReleaseEvaluation(form, compute, host, AddressOf form.Close)
        Assert.IsTrue(form.IsDisposed)
        Assert.AreEqual(2, workbook.Created.Count)
        Assert.AreEqual(writes, workbook.Mutations + workbook.Created.Sum(Function(sheet) sheet.Mutations))
        CollectionAssert.AreEqual({Thread.CurrentThread.ManagedThreadId}, workbook.AccessThreads.ToArray())
    End Sub

    Private Shared Sub AssertShiftedReport(workbook As AncovaWorkbookProbe)
        Dim result = workbook.Created.Last()
        Assert.AreEqual(20.0, result.ReportedNumber("Model fit", 3))
        Assert.AreEqual(3053994.0 / 63937, result.ReportedNumber("Model fit", 4), 1.0E-10)
        Assert.AreEqual(14.752302878308, result.ReportedNumber("ANCOVA TypeIII", 5, 3), 1.0E-10)
        Assert.AreEqual(103.0 / 24, result.ReportedNumber("Covariate adjustment values", 2), 1.0E-10)
        Assert.AreEqual(20.0, result.ReportedNumber("Coefficients (sum-to-zero coding)", 4))
        Assert.AreEqual(2.0, result.ReportedNumber("Fitted responses and residuals", 1))
        Assert.AreEqual(3, result.Charts.Count)
        CollectionAssert.AreEqual({10, 6, 2}, result.Charts.Select(Function(chart) chart.Links.Count \ 2).ToArray())
        For Each chart In result.Charts
            Assert.IsTrue(chart.Links.All(Function(link) link.EndColumn = link.StartColumn))
        Next
        CollectionAssert.AreEqual({1.0, 3.0, 5.0, 7.0, 2.0, 5.0, 7.0}, result.LinkedValues(1, 0, False))
        CollectionAssert.AreEqual({0.0, 0.0}, result.LinkedValues(2, 1, True))
        CollectionAssert.AreEqual({Thread.CurrentThread.ManagedThreadId}, workbook.AccessThreads.ToArray())
    End Sub

    Private Shared Sub ClickWithHostContext(button As Button, host As SynchronizationContext)
        Dim previous = SynchronizationContext.Current
        Try
            SynchronizationContext.SetSynchronizationContext(host)
            button.PerformClick()
            Assert.AreSame(host, SynchronizationContext.Current, "Restore the caller's context before returning from the click.")
        Finally
            SynchronizationContext.SetSynchronizationContext(previous)
        End Try
    End Sub

    Private Shared Sub ClickAndReleaseEvaluation(form As UiAncova, button As Button, host As SynchronizationContext,
                                                 Optional whilePending As Action = Nothing)
        Dim ownerId = Thread.CurrentThread.ManagedThreadId
        Dim workerId As Integer
        Dim startedOnForms = False
        Dim completionId As Integer = -1
        Dim firstFailure As Integer
        Dim validate = FindControl(Of Button)(form, "btnValidate")
        Dim compute = FindControl(Of Button)(form, "btnCompute")
        Dim requestField = GetType(UiAncova).GetField("request", BindingFlags.Instance Or BindingFlags.NonPublic)
        Dim observe As EventHandler =
            Sub(sender, args)
                If button.Enabled Then
                    completionId = Thread.CurrentThread.ManagedThreadId
                Else
                    startedOnForms = TypeOf SynchronizationContext.Current Is WindowsFormsSynchronizationContext
                End If
            End Sub
        Dim observeFailure As EventHandler(Of Runtime.ExceptionServices.FirstChanceExceptionEventArgs) =
            Sub(sender, args)
                Dim ex = TryCast(args.Exception, InvalidOperationException)
                If ex IsNot Nothing AndAlso ex.Message.StartsWith("Cross-thread operation not valid", StringComparison.Ordinal) AndAlso
                    Interlocked.CompareExchange(firstFailure, 1, 0) = 0 Then
                    ThreadTrace($"First cross-thread failure: owner={ownerId}, worker={workerId}, continuation={Thread.CurrentThread.ManagedThreadId}")
                    ThreadTrace(ex.Message & Environment.NewLine & Environment.StackTrace)
                End If
            End Sub

        Using release As New ManualResetEventSlim()
            form.BeforeEvaluation =
                Sub()
                    Volatile.Write(workerId, Thread.CurrentThread.ManagedThreadId)
                    If Not release.Wait(TimeSpan.FromSeconds(15)) Then Throw New TimeoutException("Test did not release ANCOVA evaluation.")
                End Sub
            AddHandler button.EnabledChanged, observe
            AddHandler AppDomain.CurrentDomain.FirstChanceException, observeFailure
            Try
                Try
                    ClickWithHostContext(button, host)
                    PumpUntil(Function() Volatile.Read(workerId) <> 0)
                    Assert.AreNotEqual(ownerId, workerId)
                    Assert.IsFalse(compute.Enabled OrElse validate.Enabled, "The click must have returned with evaluation still pending.")
                    ThreadTrace($"{button.Name}: host={If(host Is Nothing, "none", "plain")}, owner={ownerId}, worker={workerId}, WinForms entry={startedOnForms}")
                    whilePending?.Invoke()
                Finally
                    release.Set()
                End Try

                PumpUntil(Function() requestField.GetValue(form) Is Nothing)
                Assert.IsTrue(startedOnForms, "The operation must start with a WinForms context.")
                Assert.AreEqual(0, firstFailure)
                If Not form.IsDisposed Then
                    Assert.IsTrue(compute.Enabled AndAlso validate.Enabled)
                    Assert.AreEqual(ownerId, completionId, "The button must be restored on its owner thread.")
                    ThreadTrace($"{button.Name}: continued on owner={completionId}")
                End If
            Finally
                RemoveHandler AppDomain.CurrentDomain.FirstChanceException, observeFailure
                RemoveHandler button.EnabledChanged, observe
                form.BeforeEvaluation = Nothing
            End Try
        End Using
    End Sub

    Private Shared Sub ThreadTrace(message As String)
        Dim log = Environment.GetEnvironmentVariable("BESHSTAT_ANCOVA_THREAD_TRACE")
        If Not String.IsNullOrEmpty(log) Then IO.File.AppendAllText(log, message & Environment.NewLine)
    End Sub

    Private Shared Function FindControl(Of T As Control)(form As Form, name As String) As T
        Return DirectCast(form.Controls.Find(name, True).Single(), T)
    End Function

    Private Shared Sub Trace(message As String)
        Dim log = Environment.GetEnvironmentVariable("BESHSTAT_ANCOVA_TRACE")
        If Not String.IsNullOrEmpty(log) Then IO.File.AppendAllText(log, message & Environment.NewLine)
    End Sub

    Private Shared Sub CaptureTabs(form As UiAncova)
        Dim directory = Environment.GetEnvironmentVariable("BESHSTAT_ANCOVA_CAPTURES")
        If String.IsNullOrEmpty(directory) Then Return
        Dim tabs = FindControl(Of TabControl)(form, "tabs")
        Dim initial = tabs.SelectedTab
        Try
            For Each tab As TabPage In tabs.TabPages
                tabs.SelectedTab = tab
                Application.DoEvents()
                Using image As New Drawing.Bitmap(form.Width, form.Height)
                    form.DrawToBitmap(image, New Drawing.Rectangle(0, 0, image.Width, image.Height))
                    image.Save(IO.Path.Combine(directory, "windows-" & tab.Name & ".png"), Drawing.Imaging.ImageFormat.Png)
                End Using
            Next
            Trace("Form drawing DeviceDpi=" & form.DeviceDpi)
        Finally
            tabs.SelectedTab = initial
        End Try
    End Sub

    Private Shared Sub PumpUntil(ready As Func(Of Boolean))
        Dim timer = Diagnostics.Stopwatch.StartNew()
        While Not ready() AndAlso timer.Elapsed < TimeSpan.FromSeconds(10)
            Application.DoEvents()
            Thread.Sleep(10)
        End While
        Assert.IsTrue(ready(), "The form did not finish its worksheet operation.")
    End Sub

    Friend NotInheritable Class AncovaWorkbookProbe
        Private ReadOnly sheetName As String
        Private ReadOnly bookName As String
        Private ReadOnly primary As AncovaWorkbookProbe
        Private ReadOnly ownerThread As Integer = Thread.CurrentThread.ManagedThreadId
        Private offOwnerAccess As Integer
        Friend ReadOnly Application As InteropExcel.Application
        Friend ReadOnly AccessThreads As New HashSet(Of Integer)
        Friend ReadOnly SourceReads As New List(Of String)
        Friend Property SourceReadLastColumn As Integer = 4
        Friend Property SourceReadLastRow As Integer = 25
        Friend ReadOnly Values As New Dictionary(Of (Row As Integer, Column As Integer), Object)
        Friend ReadOnly Charts As New List(Of RecordedChart)
        Friend ReadOnly Created As New List(Of AncovaWorkbookProbe)
        Friend Property Mutations As Integer
        Friend Property FailCreation As Boolean
        Friend Property FailBinding As Boolean
        Friend Property FailBindingOnChart As Integer
        Friend Property ChartAdds As Integer
        Friend Property DeletedCharts As Integer
        Private ReadOnly book As InteropExcel.Workbook
        Private ReadOnly sheet As InteropExcel.Worksheet
        Private ReadOnly rectangles As New Dictionary(Of Object, SpreadsheetRangeAddress)(New ProxyReferences())
        Private ReadOnly rangeOwners As New Dictionary(Of Object, AncovaWorkbookProbe)(New ProxyReferences())

        Friend Function AddUnrelatedDrawing() As RecordedChart
            Dim drawing As New RecordedChart With {.Geometry = {2400.0F, 60.0F, 60.0F, 40.0F}}
            drawing.Shape = Proxy(GetType(InteropExcel.Shape), Function(kind, message) DrawCall(drawing, message))
            Charts.Add(drawing)
            Return drawing
        End Function

        Friend NotInheritable Class RecordedAxis
            Friend Crossing As InteropExcel.XlAxisCrosses
            Friend Labels As InteropExcel.XlTickLabelPosition
            Friend MajorTicks As InteropExcel.XlTickMark

            Friend Function Record(kind As Type, message As IMethodCallMessage) As Tuple(Of Boolean, Object)
                Select Case message.MethodName
                    Case "set_Crosses"
                        Crossing = CType(CInt(message.Args(0)), InteropExcel.XlAxisCrosses)
                    Case "set_TickLabelPosition"
                        Labels = CType(CInt(message.Args(0)), InteropExcel.XlTickLabelPosition)
                    Case "set_MajorTickMark"
                        MajorTicks = CType(CInt(message.Args(0)), InteropExcel.XlTickMark)
                End Select
                Return Nothing
            End Function
        End Class

        Friend NotInheritable Class RecordedChart
            Friend ReadOnly Horizontal As New RecordedAxis()
            Friend ReadOnly Vertical As New RecordedAxis()

            Friend Sub AssertBottomAxis()
                Assert.AreEqual(InteropExcel.XlAxisCrosses.xlAxisCrossesMinimum, Vertical.Crossing)
                Assert.AreEqual(InteropExcel.XlTickLabelPosition.xlTickLabelPositionLow, Horizontal.Labels)
                Assert.AreEqual(InteropExcel.XlTickMark.xlTickMarkOutside, Horizontal.MajorTicks)
            End Sub

            Friend Shape As Object
            Friend Geometry As Single()
            Friend Series As Integer
            Friend ReadOnly Links As New List(Of SpreadsheetRangeAddress)
            Friend ReadOnly Vectors As New List(Of Array)
        End Class

        Private NotInheritable Class ProxyReferences
            Implements IEqualityComparer(Of Object)

            Private Function Same(left As Object, right As Object) As Boolean Implements IEqualityComparer(Of Object).Equals
                Return Object.ReferenceEquals(left, right)
            End Function

            Private Function Identity(value As Object) As Integer Implements IEqualityComparer(Of Object).GetHashCode
                Return Runtime.CompilerServices.RuntimeHelpers.GetHashCode(value)
            End Function
        End Class

        Friend Sub New(Optional parent As AncovaWorkbookProbe = Nothing, Optional newBook As Boolean = False)
            primary = If(parent, Me)
            sheetName = If(parent Is Nothing, "Trials' data", $"Output {primary.Created.Count + 1}")
            bookName = If(newBook, $"Controlled ANCOVA {primary.Created.Count + 1}.xlsx", "Controlled ANCOVA.xlsx")
            Application = If(parent Is Nothing,
                DirectCast(Proxy(GetType(InteropExcel.Application), AddressOf BookCall), InteropExcel.Application), primary.Application)
            book = If(parent Is Nothing OrElse newBook,
                DirectCast(Proxy(GetType(InteropExcel.Workbook), AddressOf BookCall), InteropExcel.Workbook), primary.book)
            sheet = DirectCast(Proxy(GetType(InteropExcel.Worksheet), AddressOf BookCall), InteropExcel.Worksheet)
            If parent IsNot Nothing Then
                primary.Created.Add(Me)
                Return
            End If
            Values((1, 1)) = "Group"
            Values((1, 2)) = "X"
            Values((1, 3)) = "Y"
            Values((350, 50)) = "outside"
            Dim y = {9, 8, 10, 10, 13, 5, 6, 10, 12, 17}
            For i = 0 To y.Length - 1
                Values((i + 2, 1)) = If(i < 5, "G1", "G2")
                Values((i + 2, 2)) = CDbl(i Mod 5 - 2)
                Values((i + 2, 3)) = CDbl(y(i))
            Next
        End Sub

        Friend Function ReportedNumber(title As String, relativeColumn As Integer, Optional relativeRow As Integer = 2) As Double
            Dim start = Values.Where(Function(cell) TypeOf cell.Value Is String AndAlso CStr(cell.Value).TrimStart("'"c) = title).
                OrderBy(Function(cell) cell.Key.Row).First().Key
            Return CDbl(Values((start.Row + relativeRow, start.Column + relativeColumn - 1)))
        End Function

        Friend Function LinkedValues(chart As Integer, series As Integer, isResponse As Boolean) As Double()
            Dim link = Charts(chart).Links(2 * series + If(isResponse, 1, 0))
            Return Enumerable.Range(link.StartRow, link.EndRow - link.StartRow + 1).
                Select(Function(row) CDbl(Values((row, link.StartColumn)))).ToArray()
        End Function

        Friend Sub LoadCrossed(Optional firstColumn As Integer = 1)
            Dim headings = {"Treatment", "Site", "X", "Y"}
            For i = 0 To headings.Length - 1
                Values((1, firstColumn + i)) = headings(i)
            Next
            Dim cells = {
                (A:="A", B:="L", X:={1, 3, 5, 7}, Y:={9, 12, 12, 16}),
                (A:="A", B:="H", X:={2, 5, 7}, Y:={8, 14, 15}),
                (A:="B", B:="L", X:={1, 2, 4, 6, 8}, Y:={9, 11, 15, 20, 20}),
                (A:="B", B:="H", X:={1, 4, 5, 7}, Y:={14, 15, 20, 21}),
                (A:="C", B:="L", X:={2, 4, 7}, Y:={11, 12, 18}),
                (A:="C", B:="H", X:={1, 3, 4, 6, 8}, Y:={8, 9, 13, 16, 19})}
            Dim row = 2
            For Each group In cells
                For i = 0 To group.X.Length - 1
                    Values((row, firstColumn)) = group.A
                    Values((row, firstColumn + 1)) = group.B
                    Values((row, firstColumn + 2)) = CDbl(group.X(i))
                    Values((row, firstColumn + 3)) = CDbl(group.Y(i))
                    row += 1
                Next
            Next
        End Sub

        Private Function Proxy(kind As Type, dispatch As Func(Of Type, IMethodCallMessage, Tuple(Of Boolean, Object))) As Object
            Dim state As New ChartDistributionAccessibilityTests.QqState With {
                .CallHandler = Function(t, m)
                                   Dim caller = Thread.CurrentThread.ManagedThreadId
                                   If caller <> primary.ownerThread AndAlso Interlocked.CompareExchange(primary.offOwnerAccess, 1, 0) = 0 Then
                                       ThreadTrace($"First off-owner Excel call: {t.Name}.{m.MethodName}, owner={primary.ownerThread}, caller={caller}")
                                   End If
                                   primary.AccessThreads.Add(caller)
                                   If {"get_Value2", "set_Value2", "AddChart", "set_XValues", "set_Values", "Refresh"}.Contains(m.MethodName) Then
                                       Trace(t.Name & "." & m.MethodName)
                                   End If
                                   Return dispatch(t, m)
                               End Function}
            Return New ChartDistributionAccessibilityTests.QqProxy(kind, state).GetTransparentProxy()
        End Function

        Private Function BookCall(kind As Type, callInfo As IMethodCallMessage) As Tuple(Of Boolean, Object)
            Dim method = DirectCast(callInfo.MethodBase, MethodInfo)
            Select Case method.Name
                Case "get_Application" : Return Reply(Application)
                Case "get_Name" : Return Reply(If(kind.Name.Contains("Worksheet"), sheetName, bookName))
                Case "get_CodeName" : Return Reply("Controlled")
                Case "get_EnableEvents" : Return Reply(True)
                Case "get_ActiveWorkbook", "get_Parent" : Return Reply(book)
                Case "get_ActiveSheet" : Return Reply(sheet)
                Case "get_Workbooks", "get_Worksheets", "get_Sheets", "get_Shapes" : Return Reply(Proxy(method.ReturnType, AddressOf BookCall))
                Case "get_Count" : Return Reply(If(kind.Name = "Shapes", Charts.Count, 1 + primary.Created.Count))
                Case "Add"
                    If kind.Name = "Workbooks" Then Return Reply(New AncovaWorkbookProbe(primary, newBook:=True).book)
                    If kind.Name = "Sheets" OrElse kind.Name = "Worksheets" Then Return Reply(New AncovaWorkbookProbe(primary).sheet)
                    Return Nothing
                Case "Item", "get_Item", "_Default", "get__Default"
                    If kind.Name = "Workbooks" Then
                        Dim requested = Convert.ToString(callInfo.Args(0))
                        Return Reply({primary}.Concat(primary.Created).First(Function(item) item.bookName = requested).book)
                    End If
                    If kind.Name = "Shapes" Then Return Reply(Charts(CInt(callInfo.Args(0)) - 1).Shape)
                    If TypeOf callInfo.Args(0) Is String Then
                        Dim requested = CStr(callInfo.Args(0))
                        Return Reply({primary}.Concat(primary.Created).First(Function(item) item.sheetName = requested).sheet)
                    End If
                    Return Reply(sheet)
                Case "AddChart"
                    primary.ChartAdds += 1
                    If FailCreation Then
                        FailCreation = False
                        Throw New Runtime.InteropServices.COMException("Controlled chart creation failure")
                    End If
                    Dim chart As New RecordedChart With {.Geometry = callInfo.Args.Skip(1).Take(4).Select(Function(value) If(value Is Type.Missing OrElse value Is Nothing, 0.0F, CSng(value))).ToArray()}
                    chart.Shape = Proxy(GetType(InteropExcel.Shape), Function(type, message) DrawCall(chart, message))
                    Charts.Add(chart)
                    Return Reply(chart.Shape)
                Case "get_Cells" : Return Reply(Rectangle("A1:XFD1048576"))
                Case "get_Rows" : Return Reply(Rectangle("A1:A1048576"))
                Case "get_Columns" : Return Reply(Rectangle("A1:XFD1"))
                Case "CountA"
                    Dim area = primary.rectangles(callInfo.Args(0))
                    Dim valuesToCount = primary.rangeOwners(callInfo.Args(0)).Values
                    Return Reply(CDbl(valuesToCount.Where(Function(cell) cell.Value IsNot Nothing AndAlso
                        cell.Key.Row >= area.StartRow AndAlso cell.Key.Row <= area.EndRow AndAlso
                        cell.Key.Column >= area.StartColumn AndAlso cell.Key.Column <= area.EndColumn).Count()))
                Case "get_Range", "Range"
                    If TypeOf callInfo.Args(0) Is String Then
                        Dim addressText = CStr(callInfo.Args(0))
                        If Text.RegularExpressions.Regex.IsMatch(addressText, "^[A-Z]+:[A-Z]+$") Then
                            Dim endpoints = addressText.Split(":"c)
                            addressText = endpoints(0) & "1:" & endpoints(1) & "1048576"
                        End If
                        If addressText.Contains(",") Then
                            Dim areas = addressText.Split(","c).Select(Function(area) Rectangle(area)).ToArray()
                            Return Reply(Proxy(GetType(InteropExcel.Range),
                                Function(rangeKind, message)
                                    Select Case message.MethodName
                                        Case "get_Worksheet" : Return Reply(sheet)
                                        Case "get_Areas"
                                            Return Reply(Proxy(GetType(InteropExcel.Areas),
                                                Function(areaKind, areaCall)
                                                    Select Case areaCall.MethodName
                                                        Case "get_Count" : Return Reply(areas.Length)
                                                        Case "GetEnumerator", "_NewEnum", "get__NewEnum"
                                                            Return Reply(areas.GetEnumerator())
                                                        Case Else : Return Nothing
                                                    End Select
                                                End Function))
                                        Case Else : Return Nothing
                                    End Select
                                End Function))
                        End If
                        Return Reply(Rectangle(addressText))
                    End If
                    Dim first = primary.rectangles(callInfo.Args(0)), last = primary.rectangles(callInfo.Args(1))
                    Return Reply(Rectangle(Address(first.StartRow, first.StartColumn) & ":" & Address(last.StartRow, last.StartColumn)))
                Case Else : Return Nothing
            End Select
        End Function

        Private Function DrawCall(chart As RecordedChart, callInfo As IMethodCallMessage) As Tuple(Of Boolean, Object)
            Select Case callInfo.MethodName
                Case "Axes"
                    Dim axis = If(CInt(callInfo.Args(0)) = CInt(InteropExcel.XlAxisType.xlCategory), chart.Horizontal, chart.Vertical)
                    Return Reply(Proxy(GetType(InteropExcel.Axis), AddressOf axis.Record))
                Case "get_Left" : Return Reply(chart.Geometry(0))
                Case "get_Top" : Return Reply(chart.Geometry(1))
                Case "get_Width" : Return Reply(chart.Geometry(2))
                Case "get_Height" : Return Reply(chart.Geometry(3))
                Case "set_Left" : chart.Geometry(0) = CSng(callInfo.Args(0)) : Return Reply(Nothing)
                Case "set_Top" : chart.Geometry(1) = CSng(callInfo.Args(0)) : Return Reply(Nothing)
                Case "get_Chart" : Return Reply(Proxy(GetType(InteropExcel.Chart), Function(type, message) DrawCall(chart, message)))
                Case "get_Parent" : Return Reply(Proxy(GetType(InteropExcel.ChartObject), Function(type, message) DrawCall(chart, message)))
                Case "get_Legend" : Return Reply(Proxy(GetType(InteropExcel.Legend), Function(type, message) DrawCall(chart, message)))
                Case "Points" : Return Reply(Proxy(GetType(InteropExcel.Point), Function(type, message) DrawCall(chart, message)))
                Case "LegendEntries"
                    Return Reply(Proxy(GetType(InteropExcel.LegendEntries), Function(type, message) DrawCall(chart, message)))
                Case "get_Item", "Item"
                    Return Reply(Proxy(GetType(InteropExcel.LegendEntry), Function(type, message) DrawCall(chart, message)))
                Case "get_Count" : Return Reply(chart.Series)
                Case "SeriesCollection"
                    If callInfo.Args.Any(Function(value) TypeOf value Is Integer OrElse TypeOf value Is Long) Then
                        Return Reply(Proxy(GetType(InteropExcel.Series), Function(type, message) DrawCall(chart, message)))
                    End If
                    Return Reply(Proxy(GetType(InteropExcel.SeriesCollection), Function(type, message) DrawCall(chart, message)))
                Case "NewSeries"
                    chart.Series += 1
                    Return Reply(Proxy(GetType(InteropExcel.Series), Function(type, message) DrawCall(chart, message)))
                Case "set_XValues", "set_Values"
                    If FailBinding OrElse primary.FailBindingOnChart = primary.ChartAdds Then
                        primary.FailBindingOnChart = 0
                        FailBinding = False
                        Throw New Runtime.InteropServices.COMException("Controlled series binding failure")
                    End If
                    If TypeOf callInfo.Args(0) Is Array Then
                        chart.Vectors.Add(DirectCast(DirectCast(callInfo.Args(0), Array).Clone(), Array))
                    ElseIf TypeOf callInfo.Args(0) Is Double Then
                        chart.Vectors.Add(New Double() {CDbl(callInfo.Args(0))})
                    Else
                        chart.Links.Add(primary.rectangles(callInfo.Args(0)))
                    End If
                    Return Reply(Nothing)
                Case "Delete"
                    Dim typeName = callInfo.MethodBase.DeclaringType.Name
                    If (typeName.EndsWith("Shape", StringComparison.Ordinal) OrElse typeName.EndsWith("ChartObject", StringComparison.Ordinal)) AndAlso Charts.Remove(chart) Then
                        DeletedCharts += 1
                    End If
                    Return Reply(Nothing)
                Case Else : Return Nothing
            End Select
        End Function

        Private Function Rectangle(addressText As String, Optional columnAxis As Boolean = False) As InteropExcel.Range
            Dim box = SpreadsheetRangeAddress.Parse(addressText)
            Dim ownRange As InteropExcel.Range = Nothing
            ownRange = DirectCast(Proxy(GetType(InteropExcel.Range),
                Function(kind, callInfo)
                    If kind.Name = "Borders" AndAlso (callInfo.MethodName = "get_Item" OrElse callInfo.MethodName = "Item" OrElse
                        callInfo.MethodName = "get__Default" OrElse callInfo.MethodName = "_Default") Then
                        Return Reply(Proxy(GetType(InteropExcel.Border), Function(type, message) Nothing))
                    End If
                    If kind.Name <> "Range" Then Return Nothing
                    Select Case DirectCast(callInfo.MethodBase, MethodInfo).Name
                        Case "get_Worksheet" : Return Reply(sheet)
                        Case "get_Areas"
                            Return Reply(Proxy(GetType(InteropExcel.Areas),
                                Function(type, message)
                                    Select Case message.MethodName
                                        Case "get_Count" : Return Reply(1)
                                        Case "Item", "get_Item", "_Default", "get__Default" : Return Reply(ownRange)
                                        Case Else : Return Nothing
                                    End Select
                                End Function))
                        Case "get_Row" : Return Reply(box.StartRow)
                        Case "get_Column" : Return Reply(box.StartColumn)
                        Case "get_Rows" : Return Reply(Rectangle(Address(box.StartRow, box.StartColumn) & ":" & Address(box.EndRow, box.StartColumn)))
                        Case "get_Columns" : Return Reply(Rectangle(Address(box.StartRow, box.StartColumn) & ":" & Address(box.StartRow, box.EndColumn), True))
                        Case "get_Count" : Return Reply(Math.Max(box.EndColumn - box.StartColumn + 1, box.EndRow - box.StartRow + 1))
                        Case "get_MergeCells" : Return Reply(False)
                        Case "get_Left" : Return Reply(ColumnPoint(box.StartColumn))
                        Case "get_Top" : Return Reply(RowPoint(box.StartRow))
                        Case "get_Width" : Return Reply(ColumnPoint(box.EndColumn + 1) - ColumnPoint(box.StartColumn))
                        Case "get_Height" : Return Reply(RowPoint(box.EndRow + 1) - RowPoint(box.StartRow))
                        Case "get_NumberFormat" : Return Reply("General")
                        Case "get_Value2", "get_Formula" : Return Reply(ReadValues(box, callInfo.MethodName = "get_Value2"))
                        Case "get_Cells" : Return Reply(ownRange)
                        Case "Find"
                            Dim last = Values.Keys.Where(Function(cell) cell.Column >= box.StartColumn AndAlso
                                cell.Column <= box.EndColumn AndAlso cell.Row >= box.StartRow AndAlso cell.Row <= box.EndRow).Max(Function(cell) cell.Row)
                            Return Reply(Rectangle(Address(last, box.StartColumn)))
                        Case "get_Item", "_Default", "get__Default", "Item"
                            Dim first = CInt(callInfo.Args(0))
                            If callInfo.ArgCount < 2 OrElse callInfo.Args(1) Is Nothing OrElse callInfo.Args(1) Is Type.Missing Then
                                Return Reply(Rectangle(Address(box.StartRow + If(columnAxis, 0, first - 1),
                                    box.StartColumn + If(columnAxis, first - 1, 0))))
                            End If
                            Return Reply(Rectangle(Address(box.StartRow + first - 1, box.StartColumn + CInt(callInfo.Args(1)) - 1)))
                        Case "set_Value2"
                            Dim value = callInfo.Args.Last()
                            Dim matrix = TryCast(value, Object(,))
                            If matrix Is Nothing Then
                                Values((box.StartRow, box.StartColumn)) = value
                            Else
                                For row = 0 To matrix.GetLength(0) - 1
                                    For column = 0 To matrix.GetLength(1) - 1
                                        Values((box.StartRow + row, box.StartColumn + column)) = matrix(row + matrix.GetLowerBound(0), column + matrix.GetLowerBound(1))
                                    Next
                                Next
                            End If
                            Mutations += 1
                            Return Reply(Nothing)
                        Case Else : Return Nothing
                    End Select
                End Function), InteropExcel.Range)
            primary.rectangles.Add(ownRange, box)
            primary.rangeOwners.Add(ownRange, Me)
            Return ownRange
        End Function

        Private Function ReadValues(box As SpreadsheetRangeAddress, valueRead As Boolean) As Object
            If valueRead AndAlso Me Is primary AndAlso box.EndColumn <= SourceReadLastColumn AndAlso box.EndRow <= SourceReadLastRow Then SourceReads.Add(box.Address)
            Dim dims = {box.EndRow - box.StartRow + 1, box.EndColumn - box.StartColumn + 1}
            Dim valuesInRange = Array.CreateInstance(GetType(Object), dims, {1, 1})
            For row = 1 To dims(0)
                For column = 1 To dims(1)
                    Dim value As Object = Nothing
                    Values.TryGetValue((box.StartRow + row - 1, box.StartColumn + column - 1), value)
                    valuesInRange.SetValue(value, row, column)
                Next
            Next
            Return If(valuesInRange.Length = 1, valuesInRange.GetValue(1, 1), valuesInRange)
        End Function

        Private Shared Function ColumnPoint(index As Integer) As Double
            Return 60.0 * (index - 1) + If(index > 8, 24.0, 0.0)
        End Function

        Private Shared Function RowPoint(index As Integer) As Double
            Return 15.0 * (index - 1) + If(index > 100, 6.0, 0.0)
        End Function

        Private Shared Function Address(row As Integer, column As Integer) As String
            Return SpreadsheetRangeAddress.ColumnLetters(column) & row.ToString(Globalization.CultureInfo.InvariantCulture)
        End Function

        Private Shared Function Reply(value As Object) As Tuple(Of Boolean, Object)
            Return Tuple.Create(True, value)
        End Function
    End Class

    <TestMethod>
    Public Sub AncovaDialogKeepsFixedControlsAndKeyboardDefaults()
        Dim failure As Exception = Nothing
        Dim thread As New Thread(Sub()
                                     Try
                                         Using dialog As New UiAncova()
                                             Dim tabs = DirectCast(dialog.Controls.Find("tabs", True).Single(), TabControl)
                                             Assert.AreEqual(4, tabs.TabPages.Count)
                                             Dim design = DirectCast(dialog.Controls.Find("cboDesign", True).Single(), ComboBox)
                                             Dim factor = DirectCast(dialog.Controls.Find("cboB", True).Single(), ComboBox)
                                             Assert.AreEqual(0, design.SelectedIndex)
                                             Assert.IsFalse(factor.Enabled)
                                             design.SelectedIndex = 1
                                             Assert.IsTrue(factor.Enabled)
                                             Assert.AreSame(tabs.TabPages(0), factor.Parent)
                                             Assert.AreEqual("btnCompute", DirectCast(dialog.AcceptButton, Control).Name)
                                             Assert.AreEqual("btnCancel", DirectCast(dialog.CancelButton, Control).Name)
                                             For Each tab As TabPage In tabs.TabPages
                                                 Dim controls = tab.Controls.Cast(Of Control)().ToArray()
                                                 For i = 0 To controls.Length - 1
                                                     For j = i + 1 To controls.Length - 1
                                                         Assert.IsFalse(controls(i).Bounds.IntersectsWith(controls(j).Bounds),
                                                            controls(i).Name & " and " & controls(j).Name)
                                                     Next
                                                 Next
                                             Next
                                         End Using
                                     Catch ex As Exception
                                         failure = ex
                                     End Try
                                 End Sub)
        thread.SetApartmentState(ApartmentState.STA)
        thread.Start()
        Assert.IsTrue(thread.Join(TimeSpan.FromSeconds(15)))
        If failure IsNot Nothing Then Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub

    <TestMethod>
    Public Sub AncovaChartRequiresEveryLinkedCellInTheRetainedWindowsOutput()
        Dim source As New SpreadsheetRangeData With {.RowCount = 11, .ColumnCount = 3}
        source.Rows.Add({"Group", "X", "Y"}.Select(AddressOf SpreadsheetCellValue.TextCell).ToList())
        Dim response = {9, 8, 10, 10, 13, 5, 6, 10, 12, 17}
        For i = 0 To response.Length - 1
            source.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell(If(i < 5, "G1", "G2")),
                SpreadsheetCellValue.NumberCell(i Mod 5 - 2), SpreadsheetCellValue.NumberCell(response(i))})
        Next
        Dim output = AncovaApplicationService.Run(source, New AncovaOptions(2, 0, {1}, heterogeneous:=True,
            output:=AncovaOutput.MeansChart Or AncovaOutput.FitChart)).Output
        Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
        Dim report = AncovaChartExcel.Prepare(output, drawings)
        Assert.AreEqual(2, drawings.Count)
        Dim helper = report.Artifacts.OfType(Of OutputTableArtifact)().Single(Function(table) table.Id = "ancova-response-coordinates")
        Dim geometry = helper.Model.Values
        Assert.AreEqual(-2.0, geometry(1, 2))
        Assert.AreEqual(8.0, geometry(1, 3))
        Assert.AreEqual(2.0, geometry(2, 2))
        Assert.AreEqual(12.0, geometry(2, 3))
        Dim destination As New SpreadsheetOutputTarget With {.StartRow = 10, .StartColumn = 7}
        Dim full = WorksheetOutputPrefix.Create(report, destination, Nothing)
        Assert.IsNotNull(drawings(1).ResolveDependencies(full.Layout))
        Dim extract = WorksheetOutputPrefix.Create(report, destination, full.Requested - 1)
        Assert.ThrowsException(Of ArgumentException)(Sub() drawings(1).ResolveDependencies(extract.Layout))
    End Sub
End Class
