Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Core.AppInfrastructure
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Drawing
Imports System.Threading
Imports System.Windows.Forms
Imports System.Windows.Forms.VisualStyles
Imports BESHStatNG.Core
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class NormalityNativeAdapterTests
    <TestMethod>
    Public Sub FormKeepsNormalityOutputOnTheNoKsRoute()
        Dim form = File.ReadAllText(TestRepositoryFiles.RequiredFile("BESHstatNG/src/UI/UibyID.vb"))
        Dim normality = FormMethod(form, "RunNormality")
        StringAssert.Contains(normality, "RunNormalityKolmogorovSmirnovNormality(data) : Return")
        StringAssert.Contains(normality, "New AssumptionReportOptions(AssumptionReportKind.Normality,")
        StringAssert.Contains(normality, "descriptive:=Me.ckDescriptiveStatistics_Normality.Checked, boxSummary:=Me.ckBoxPlot_Normality.Checked")
        StringAssert.Contains(normality, "WriteTableReport(prepared.Tables, box:=prepared.Box, overwriteConsent:=NormalityOverwriteConfirmation)")
        Assert.IsFalse(normality.Contains("GetResultWriter"))
        Assert.IsFalse(normality.Contains("AreaCheck"))

        Dim outliers = FormMethod(form, "RunOutliers")
        StringAssert.Contains(outliers, "WindowsAssumptionReportAdapter.Prepare")
        StringAssert.Contains(outliers, "WriteTableReport")
        StringAssert.Contains(outliers, "box:=box")
        Assert.IsFalse(outliers.Contains("GetResultWriter"))
        Assert.IsFalse(outliers.Contains("AreaCheck"))

        Dim ksForm = File.ReadAllText(TestRepositoryFiles.RequiredFile("BESHstatNG/src/UI/UibyID.KolmogorovSmirnovNormality.vb"))
        Dim ks = FormMethod(ksForm, "RunNormalityKolmogorovSmirnovNormality")
        StringAssert.Contains(ks, "KolmogorovSmirnovChartPreparation.Prepare(prepared.Computation.KolmogorovSmirnov)")
        StringAssert.Contains(ks, "prepared.Tables.Add(charts.StatusTable.ToLegacyTable())")
        StringAssert.Contains(ks, "PublishWorksheetTables(prepared.Tables, drawings, NormalityOverwriteConfirmation)")
        Assert.IsFalse(ks.Contains("GetResultWriter"))
        Assert.IsFalse(ks.Contains("AreaCheck"))
    End Sub

    <TestMethod>
    Public Sub DedicatedOptionsLayoutAndOtherMethodsOnTheCommandConstructor()
        OnSta(
            Sub()
                For Each scale In {1.0F, 1.25F, 1.5F}
                    Using form As New UibyID("Normality", HelpTopic.NormalityTests)
                        form.Show()
                        CollectionAssert.AreEqual({"Input", "Options"}, form.TabControl1.TabPages.Cast(Of TabPage)().Select(Function(page) page.Text).ToArray())
                        Assert.AreSame(form.TabPage1, form.TabControl1.SelectedTab)
                        Assert.IsNull(form.TabPage_Options.Parent)
                        Assert.IsFalse(form.TabPage_Options.Controls.Contains(form.grpKolmogorovSmirnov))
                        form.Scale(New SizeF(scale, scale))
                        form.PerformLayout()
                        Dim dpi = CInt(96 * scale)
                        CheckFooter(form)
                        CapturePage(form, $"input-{dpi}")
                        form.TabControl1.SelectedTab = form.TabPage_OptionsNormality
                        Assert.IsTrue(form.grpKolmogorovSmirnov.Visible)
                        Assert.AreSame(form.TabPage_OptionsNormality, form.grpKolmogorovSmirnov.Parent)
                        Assert.IsTrue(form.ckDescriptiveStatistics_Normality.Checked AndAlso form.ckBoxPlot_Normality.Checked)
                        Assert.IsFalse(form.ckKolmogorovSmirnov.Checked)
                        Assert.AreEqual(0, form.cmbKsNullMode.SelectedIndex)
                        Assert.AreEqual(1, form.cmbKsReplicates.SelectedIndex)
                        Assert.AreEqual("0", form.txtKsMean.Text)
                        Assert.AreEqual("1", form.txtKsStandardDeviation.Text)
                        Assert.IsFalse(form.cmbKsNullMode.Enabled OrElse form.cmbKsReplicates.Enabled OrElse form.txtKsMean.Enabled OrElse form.txtKsStandardDeviation.Enabled)
                        CheckFooter(form)
                        CapturePage(form, $"options-off-{dpi}")
                        form.ckKolmogorovSmirnov.Checked = True
                        CheckFooter(form)
                        CapturePage(form, $"options-fitted-{dpi}")
                        Assert.IsTrue(form.cmbKsNullMode.Enabled AndAlso form.cmbKsReplicates.Enabled)
                        Assert.IsFalse(form.txtKsMean.Enabled OrElse form.txtKsStandardDeviation.Enabled)
                        form.txtKsStandardDeviation.Text = "invalid"
                        Assert.AreEqual(9999, form.ReadKsOptions().Replicates)
                        form.cmbKsNullMode.SelectedIndex = 1
                        Assert.IsTrue(form.txtKsMean.Enabled AndAlso form.txtKsStandardDeviation.Enabled)
                        Assert.IsFalse(form.cmbKsReplicates.Enabled)
                        form.txtKsStandardDeviation.Text = "1"
                        Assert.AreEqual(1.0R, form.ReadKsOptions().StandardDeviation)
                        CheckFooter(form)
                        CapturePage(form, $"options-fixed-{dpi}")
                        form.ckKolmogorovSmirnov.Checked = False
                        form.txtKsStandardDeviation.Text = "invalid"
                        Assert.IsNull(form.ReadKsOptions())
                        form.txtKsStandardDeviation.Text = "1"
                        form.cmbKsNullMode.SelectedIndex = 0

                        CheckBounds(form.TabPage_OptionsNormality)
                        CheckBounds(form.grpKolmogorovSmirnov)
                        Assert.IsTrue(form.TabControl1.Bottom < form.btCompute.Top)
                        CollectionAssert.AreEqual({0, 1, 2}, {form.ckDescriptiveStatistics_Normality.TabIndex, form.ckBoxPlot_Normality.TabIndex, form.grpKolmogorovSmirnov.TabIndex})
                        CollectionAssert.AreEqual({0, 1, 2, 3, 4}, {form.ckKolmogorovSmirnov.TabIndex, form.cmbKsNullMode.TabIndex,
                            form.txtKsMean.TabIndex, form.txtKsStandardDeviation.TabIndex, form.cmbKsReplicates.TabIndex})
                        For Each label In form.grpKolmogorovSmirnov.Controls.OfType(Of Label)()
                            Dim width = TextRenderer.MeasureText(label.Text, label.Font, New Size(1000, 1000),
                                                                 TextFormatFlags.NoPadding Or TextFormatFlags.SingleLine).Width
                            Assert.IsTrue(width <= label.Width, $"{label.Name} at simulated {96 * scale} dpi requires {width} px in {label.Width} px.")
                        Next
                        For Each item As String In form.cmbKsNullMode.Items
                            Assert.IsTrue(TextRenderer.MeasureText(item, form.cmbKsNullMode.Font).Width + SystemInformation.VerticalScrollBarWidth < form.cmbKsNullMode.Width)
                        Next
                        Console.WriteLine($"NORMALITY_LAYOUT simulated={96 * scale}dpi actual={form.DeviceDpi} page={form.TabPage_OptionsNormality.Bounds} footer={form.btCompute.Bounds}")
                        For Each control In form.TabPage_OptionsNormality.Controls.Cast(Of Control)().Concat(form.grpKolmogorovSmirnov.Controls.Cast(Of Control)())
                            Console.WriteLine($"{control.Name} {control.Bounds}, tab={control.TabIndex}")
                        Next
                    End Using
                Next
                For Each topic In {HelpTopic.OneWayANOVA, HelpTopic.MannWhitneyTest, HelpTopic.ROCCurve, HelpTopic.HomogeneityOfVariance}
                    Using form As New UibyID(topic.ToString(), topic)
                        Assert.IsNull(form.TabPage_OptionsNormality.Parent)
                        Assert.IsNull(form.TabPage_OptionsKruskalWallis.Parent)
                        Assert.AreSame(form.TabPage1, form.TabControl1.SelectedTab)
                        Assert.AreEqual(2, form.TabControl1.TabPages.Count)
                        Assert.AreSame(form.TabPage_Options, form.TabControl1.TabPages(1))
                        Assert.AreSame(form.TabPage_Options, form.ckDescriptiveStatistics.Parent)
                        form.Show()
                        CheckFooter(form)
                        form.TabControl1.SelectedTab = form.TabPage_Options
                        CheckFooter(form)
                        Assert.IsTrue(form.ckDescriptiveStatistics.Checked AndAlso form.ckDescriptiveStatistics.Visible)
                        Assert.AreEqual(topic <> HelpTopic.ROCCurve, form.ckBoxPlot.Visible)
                        Assert.IsTrue(form.ckBoxPlot.Checked)
                    End Using
                Next
            End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(False, False)> <DataRow(False, True)> <DataRow(True, False)> <DataRow(True, True)>
    Public Sub DedicatedSelectionsControlPreparedTablesAndBoxInBothRoutes(descriptive As Boolean, box As Boolean)
        OnSta(
            Sub()
                Using form As New UibyID("Normality", HelpTopic.NormalityTests)
                    form.ckDescriptiveStatistics_Normality.Checked = descriptive
                    form.ckBoxPlot_Normality.Checked = box
                    form.ckDescriptiveStatistics.Checked = Not descriptive
                    form.ckBoxPlot.Checked = Not box
                    Dim primary As ResultTableOutputModel = Nothing
                    For Each ks In {False, True}
                        form.ckKolmogorovSmirnov.Checked = ks
                        form.cmbKsNullMode.SelectedIndex = 1
                        Dim sample = Enumerable.Range(1, 10).Select(Function(i) CDbl(i)).ToArray()
                        Dim data As New MultiGroupsUnpairedData With {.X = {sample}, .varNames = {"A"}}
                        SynchronizationContext.SetSynchronizationContext(Nothing)
                        Dim prepared = form.PrepareNormalityKolmogorovSmirnovNormality(data)
                        Assert.AreEqual(1 + If(ks, 1, 0) + If(descriptive, 1, 0) + If(box, 1, 0), prepared.Tables.Count)
                        Assert.AreEqual(box, prepared.Box IsNot Nothing)
                        Dim model = prepared.Tables(0).ToOutputModel()
                        Assert.AreEqual(16, model.RowCount)
                        Assert.AreEqual(0.9865768494104318R, CDbl(model.Values(11, 1)), 1.0E-12R)
                        Assert.AreEqual(0.9756084917711185R, CDbl(model.Values(15, 1)), 1.0E-10R)
                        If primary Is Nothing Then
                            primary = model
                        Else
                            CollectionAssert.AreEqual(primary.Values.Cast(Of Object)().ToArray(), model.Values.Cast(Of Object)().ToArray())
                        End If
                        CheckReportFirstOutput(prepared, approved:=True)
                    Next
                End Using
            End Sub)
    End Sub

    <DataTestMethod>
    <DataRow(False, False, False, False)> <DataRow(False, True, True, True)>
    <DataRow(True, False, False, True)> <DataRow(True, True, True, False)>
    <DataRow(True, False, True, False)> <DataRow(False, False, True, True)>
    <DataRow(True, True, False, False)> <DataRow(False, True, False, True)>
    Public Sub RibbonComputeWritesFiveTestsInRecordedWorkbook(byId As Boolean, ks As Boolean, descriptive As Boolean, box As Boolean)
        OnSta(
            Sub()
                Dim previous = AppGlobals.app
                Dim previousErrors = CoreServices.Errors
                Dim errors As New ReportErrors
                Dim settings = AppGlobals.GetCurrentSettings()
                Dim previousInput = settings.WorksheetInputCells
                Dim previousOutput = settings.WorksheetOutputCells
                Dim previousWorkbookEvents = Excel2007RefEdit.ManagedWorkbookEvents
                Dim previousSelectionEvents = Excel2007RefEdit.ManagedSelectionEvents
                Dim workbook As New AncovaWindowsTests.AncovaWorkbookProbe()
                Try
                    AppGlobals.app = workbook.Application
                    CoreServices.Errors = errors
                    AddHandler AppDomain.CurrentDomain.FirstChanceException, AddressOf errors.ObserveDrawingFailure
                    Excel2007RefEdit.ManagedWorkbookEvents = Function(owner, handler) Sub() Return
                    Excel2007RefEdit.ManagedSelectionEvents = Function(owner, handler) Sub() Return
                    settings.WorksheetInputCells = Nothing
                    settings.WorksheetOutputCells = 37
                    workbook.Values.Clear()
                    workbook.Values((350, 50)) = "outside"
                    workbook.Values((1, 1)) = If(byId, "Group", "Regular")
                    workbook.Values((1, 2)) = If(byId, "Observation", "Right tail")
                    For i = 1 To 10
                        If byId Then
                            workbook.Values((i + 1, 1)) = "Regular"
                            workbook.Values((i + 11, 1)) = "Right tail"
                            workbook.Values((i + 1, 2)) = CDbl(i)
                            workbook.Values((i + 11, 2)) = If(i = 10, 30.0R, CDbl(i))
                        Else
                            workbook.Values((i + 1, 1)) = CDbl(i)
                            workbook.Values((i + 1, 2)) = If(i = 10, 30.0R, CDbl(i))
                        End If
                    Next
                    Dim ribbon As New Ribbon()
                    ribbon.OnbtmNormalityTestsPressed(Nothing)
                    Using form = Application.OpenForms.OfType(Of UibyID)().Single()
                        form.optByID.Checked = byId
                        form.optByColumn.Checked = Not byId
                        If byId Then form.RefEdit1.Address = "'Trials'' data'!A1:A21"
                        form.RefEdit2.Address = If(byId, "'Trials'' data'!B1:B21", "'Trials'' data'!A1:B11")
                        form.optOutputRange.Checked = True
                        form.RefEditOutput.Address = "'Trials'' data'!J2"
                        form.ckKolmogorovSmirnov.Checked = ks
                        form.cmbKsNullMode.SelectedIndex = If(byId, 0, 1)
                        If byId Then form.cmbKsReplicates.SelectedIndex = 0
                        If ks Then
                            form.OptionalChartOperationsFactory =
                                Function()
                                    Dim capture = GetType(UibyID).GetMethod("CreateNativeOptionalChartOperations", BindingFlags.NonPublic Or BindingFlags.Instance)
                                    Dim operations = DirectCast(capture.Invoke(form, Nothing), OptionalChartCaptureOperations)
                                    operations.AttachInputEvents = Sub(guard) Return
                                    Return operations
                                End Function
                        End If
                        form.ckDescriptiveStatistics_Normality.Checked = descriptive
                        form.ckBoxPlot_Normality.Checked = box
                        form.ckDescriptiveStatistics.Checked = Not descriptive
                        form.ckBoxPlot.Checked = Not box
                        Dim preview As String = Nothing
                        Dim notices As New List(Of String)
                        form.WorksheetPublicationNotice = AddressOf notices.Add
                        form.WorksheetPublicationPreview =
                            Function(message)
                                preview = message
                                Return False
                            End Function
                        SynchronizationContext.SetSynchronizationContext(Nothing)
                        Assert.IsNull(SynchronizationContext.Current)
                        form.btCompute.PerformClick()
                        Assert.IsNull(errors.ShownError, errors.ShownError?.ToString())
                        StringAssert.Contains(preview, "Output will be truncated")
                        Assert.AreEqual(0, workbook.Mutations)
                        Assert.AreEqual(0, workbook.Charts.Count)

                        Dim outputRow = 2
                        Dim reads = workbook.SourceReads.Count
                        form.WorksheetPublicationPreview = Function(message) True
                        If Not ks AndAlso Not descriptive AndAlso Not box Then
                            form.btCompute.PerformClick()
                            Assert.AreEqual(0.9865768494104318R, CDbl(workbook.Values((outputRow + 11, 11))), 1.0E-12R)
                            Assert.IsFalse(workbook.Values.ContainsKey((14, 11)), "The output cap cuts through the Shapiro–Francia block.")
                            outputRow = 32
                            form.RefEditOutput.Address = "'Trials'' data'!J32"
                        End If
                        settings.WorksheetOutputCells = Nothing
                        errors.InspectPublication = True
                        form.btCompute.PerformClick()
                        errors.InspectPublication = False
                        Assert.IsNull(errors.ShownError, errors.ShownError?.ToString())
                        Assert.IsTrue(workbook.Mutations > 0, String.Join(Environment.NewLine, notices))
                        Assert.AreEqual(reads, workbook.SourceReads.Count, "Changing the output allowance or destination should reuse the report.")
                        Assert.AreEqual("Normality Tests", CStr(workbook.Values((outputRow, 10))).TrimStart("'"c))
                        Assert.AreEqual("Regular", CStr(workbook.Values((outputRow, 11))).TrimStart("'"c))
                        Assert.AreEqual("Right tail", CStr(workbook.Values((outputRow, 12))).TrimStart("'"c))
                        Assert.AreEqual(0.9865768494104318R, CDbl(workbook.Values((outputRow + 11, 11))), 1.0E-12R)
                        Assert.AreEqual(0.0009240118010129455R, CDbl(workbook.Values((outputRow + 12, 12))), 1.0E-10R)
                        Assert.AreEqual(0.01820044015852066R, CDbl(workbook.Values((outputRow + 14, 11))), 1.0E-12R)
                        Assert.AreEqual(0.001656683994558712R, CDbl(workbook.Values((outputRow + 15, 12))), 1.0E-10R)
                        Assert.AreEqual(descriptive, HasTitle(workbook.Values.Values, "Descriptive Statistics"))
                        Assert.AreEqual(box, HasTitle(workbook.Values.Values, "Groups"))
                        Assert.AreEqual(ks, HasTitle(workbook.Values.Values, "KS group"))
                        Assert.AreEqual(If(ks, 2, 0) + If(box, 1, 0), workbook.Charts.Count,
                                        String.Join(Environment.NewLine, notices.Concat(errors.DrawingFailures)))
                        For Each chart In workbook.Charts
                            Assert.IsTrue(chart.Geometry(0) >= 60.0R * 12 + 24.0R OrElse chart.Geometry(1) >= 15.0R * (outputRow + 15),
                                          "Each chart starts to the right of, or below, the primary table.")
                            Assert.IsTrue(chart.Vectors.Count > 0)
                            Console.WriteLine("NORMALITY_CHART " & String.Join(",", chart.Geometry))
                        Next
                        If byId AndAlso ks AndAlso Not descriptive AndAlso Not box Then
                            Dim originalCharts = workbook.Charts.ToArray()
                            workbook.FailBinding = True
                            form.RefEditOutput.Address = "'Trials'' data'!J220"
                            form.btCompute.PerformClick()
                            Assert.AreEqual(1, workbook.DeletedCharts)
                            Assert.AreEqual(3, workbook.Charts.Count)
                            Assert.IsTrue(originalCharts.All(Function(chart) workbook.Charts.Contains(chart)))
                            Assert.IsTrue(HasTitle(workbook.Values.Values, "Normality Tests"))
                        End If
                        Assert.AreEqual("outside", workbook.Values((350, 50)))
                        CollectionAssert.AreEqual({Thread.CurrentThread.ManagedThreadId}, workbook.AccessThreads.ToArray())
                        Console.WriteLine($"NORMALITY_PUBLICATION byID={byId} ks={ks} mutations={workbook.Mutations} charts={workbook.Charts.Count}")
                    End Using
                Finally
                    Excel2007RefEdit.ManagedWorkbookEvents = previousWorkbookEvents
                    Excel2007RefEdit.ManagedSelectionEvents = previousSelectionEvents
                    settings.WorksheetInputCells = previousInput
                    settings.WorksheetOutputCells = previousOutput
                    AppGlobals.app = previous
                    CoreServices.Errors = previousErrors
                    RemoveHandler AppDomain.CurrentDomain.FirstChanceException, AddressOf errors.ObserveDrawingFailure
                End Try
            End Sub)
    End Sub

    Private NotInheritable Class ReportErrors
        Implements IErrorReporter

        Friend Property ShownError As Exception
        Friend ReadOnly DrawingFailures As New List(Of String)
        Friend Property InspectPublication As Boolean
        Private ReadOnly ownerThread As Integer = Thread.CurrentThread.ManagedThreadId

        Friend Sub ObserveDrawingFailure(sender As Object, args As System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs)
            If Thread.CurrentThread.ManagedThreadId <> ownerThread Then Return
            Dim stack = args.Exception.StackTrace
            If InspectPublication AndAlso stack IsNot Nothing AndAlso DrawingFailures.Count < 20 Then
                DrawingFailures.Add(args.Exception.GetType().Name & ": " & args.Exception.Message & Environment.NewLine & String.Join(Environment.NewLine, stack.Split({Environment.NewLine}, StringSplitOptions.RemoveEmptyEntries).Take(12)))
            End If
        End Sub

        Public Sub LogAndThrow(err As Exception, Optional bThrow As Boolean = True, Optional bShowMsg As Boolean = False,
                               Optional context As String = Nothing) Implements IErrorReporter.LogAndThrow
            If bShowMsg Then ShownError = err
            If bThrow Then System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(err).Throw()
        End Sub
    End Class


    Private Shared Function HasTitle(values As IEnumerable(Of Object), title As String) As Boolean
        Return values.Any(Function(value) TypeOf value Is String AndAlso CStr(value).TrimStart("'"c) = title)
    End Function


    Friend Shared Sub CheckFooter(form As UibyID)
        Dim controls As Control() = {form.progressBarExactCalc, form.btnHelp, form.btCompute}
        For i = 0 To controls.Length - 1
            Dim control = controls(i)
            Assert.IsTrue(form.ClientRectangle.Contains(control.Bounds), control.Name)
            Assert.IsTrue(form.TabControl1.Bottom <= control.Top, control.Name)
            For j = 0 To i - 1
                Assert.IsFalse(control.Bounds.IntersectsWith(controls(j).Bounds), control.Name & " intersects " & controls(j).Name)
            Next
        Next

        For Each panel In form.Controls.OfType(Of TableLayoutPanel)().Where(Function(control) control.Visible)
            Assert.IsTrue(form.ClientRectangle.Contains(panel.Bounds))
            Assert.IsTrue(controls.All(Function(control) control.Bottom <= panel.Top))
            CheckBounds(panel)
        Next

        Assert.AreEqual("Compute", form.btCompute.Text)
        Assert.IsTrue(form.btCompute.TabStop AndAlso form.btnHelp.TabStop)
        Assert.AreEqual(1, form.btCompute.TabIndex)
        Assert.AreEqual(2, form.btnHelp.TabIndex)
        For Each button In {form.btCompute, form.btnHelp}
            Using graphics = button.CreateGraphics()
                Dim content = button.ClientRectangle
                If VisualStyleRenderer.IsSupported AndAlso Application.RenderWithVisualStyles Then
                    Dim renderer As New VisualStyleRenderer(VisualStyleElement.Button.PushButton.Normal)
                    content = renderer.GetBackgroundContentRectangle(graphics, content)
                Else
                    content.Inflate(-SystemInformation.Border3DSize.Width, -SystemInformation.Border3DSize.Height)
                End If
                'Reserve the button's internal padding in addition to the theme border.
                content.Inflate(-5, -1)
                Dim caption = TextRenderer.MeasureText(graphics, button.Text, button.Font, New Size(1000, 1000),
                                                       TextFormatFlags.NoPadding Or TextFormatFlags.SingleLine)
                Assert.IsTrue(caption.Width + 4 <= content.Width AndAlso caption.Height <= content.Height,
                              $"{button.Name} needs {caption} plus horizontal clearance and has {content.Size} within {button.Bounds}.")
                Console.WriteLine($"CAPTION {button.Name} {button.Text}: needs {caption}, usable {content.Size}, bounds {button.Bounds}")
            End Using
        Next
    End Sub

    Private Shared Sub CapturePage(form As UibyID, name As String)
        Dim evidence = Environment.GetEnvironmentVariable("BESH_NORMALITY_EVIDENCE")
        If String.IsNullOrEmpty(evidence) Then Return
        Application.DoEvents()
        Using capture As New Bitmap(form.Width, form.Height)
            form.DrawToBitmap(capture, New Rectangle(0, 0, capture.Width, capture.Height))
            capture.Save(Path.Combine(evidence, name & ".png"), Imaging.ImageFormat.Png)
        End Using
    End Sub


    Friend Shared Sub CheckBounds(parent As Control)
        Dim siblings = parent.Controls.Cast(Of Control)().ToArray()
        For i = 0 To siblings.Length - 1
            Dim control = siblings(i)
            Assert.IsTrue(parent.ClientRectangle.Contains(control.Bounds), control.Name)
            For j = 0 To i - 1
                Assert.IsFalse(control.Bounds.IntersectsWith(siblings(j).Bounds), control.Name & " intersects " & siblings(j).Name)
            Next
        Next
    End Sub

    Friend Shared Sub OnSta(run As Action)
        Dim failure As Exception = Nothing
        Dim worker As New Thread(
            Sub()
                Try
                    SynchronizationContext.SetSynchronizationContext(Nothing)
                    run()
                Catch ex As Exception
                    failure = ex
                End Try
            End Sub) With {.IsBackground = True}
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(TimeSpan.FromSeconds(30)), "The STA test did not complete.")
        If failure IsNot Nothing Then System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw()
    End Sub


    Private Shared Function FormMethod(source As String, name As String) As String
        Dim pattern = "^    Private Sub " & Regex.Escape(name) & "\([^\n]*\n[\s\S]*?^    End Sub$"
        Dim matches = Regex.Matches(source.Replace(vbCrLf, vbLf), pattern, RegexOptions.Multiline)
        Assert.AreEqual(1, matches.Count, name)
        Return matches(0).Value
    End Function

    <TestMethod>
    Public Sub DefaultNativeReportKeepsRetainedOriginAndTableBeforeBox()
        Dim values = {3.0R, 1.0R, 2.0R, 2.0R}
        Dim data As New MultiGroupsUnpairedData With {.X = {values}, .varNames = {"A"}}
        Dim source As New UnivariateObservationSource(0, 0, 2, 1, 12, 4, "book", "sheet", "Data", "D11:D16")
        Dim captured As New AssumptionReportInput(data.X, data.varNames, {source})
        WindowsUnivariateInputAdapter.AttachOriginalSelection(data, captured)
        Dim nativeReport = WindowsAssumptionReportAdapter.Prepare(data,
            New AssumptionReportOptions(AssumptionReportKind.Normality, descriptive:=True, boxSummary:=True))
        Assert.AreSame(captured, nativeReport.Input)
        Assert.AreEqual(12, nativeReport.Input.Sources(0).WorksheetRow)
        Assert.AreEqual(3.0R, nativeReport.Input.Groups(0)(0))
        Assert.AreEqual(3, nativeReport.Tables.Count)
        Assert.IsNotNull(nativeReport.Box)
        CheckReportFirstOutput(nativeReport, approved:=True)
        Dim comparison = NormalityApplicationService.Run(New GroupedNumericData(captured.Names, captured.Groups))
        Dim nativeModel = nativeReport.Tables(0).ToOutputModel()
        Dim portable = comparison.Tables(0).Model
        For r = 0 To nativeModel.RowCount - 1
            Assert.AreEqual(nativeModel.Values(r, 1), portable.Values(r, 1))
        Next
    End Sub

    <DataTestMethod>
    <DataRow(False, False, True)> <DataRow(True, False, True)> <DataRow(False, True, True)>
    <DataRow(True, True, False)>
    Public Sub ReportFirstOutputUsesPreparedTablesAndHonorsConsent(descriptive As Boolean, box As Boolean, approved As Boolean)
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {3.0R, 1.0R, 2.0R, 2.0R}}, .varNames = {"A"}}
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(
            AssumptionReportKind.Normality, descriptive:=descriptive, boxSummary:=box))
        Assert.AreEqual(1 + If(descriptive, 1, 0) + If(box, 1, 0), prepared.Tables.Count)
        CheckReportFirstOutput(prepared, approved)
    End Sub

    <DataTestMethod>
    <DataRow(True)> <DataRow(False)>
    Public Sub ReportFirstPreflightOrWriteFailureNeverAttemptsBox(preflight As Boolean)
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {3.0R, 1.0R, 2.0R, 2.0R}}, .varNames = {"A"}}
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(
            AssumptionReportKind.Normality, descriptive:=True, boxSummary:=True))
        Dim writer As New NormalityRecordingWriter With {.FailWrite = Not preflight}
        Dim fault = Assert.ThrowsException(Of InvalidOperationException)(
            Sub() WindowsNormalityOutput.Execute(prepared,
                Function()
                    writer.Trace.Add("acquire|explicit|workbook-test|worksheet-test|J2")
                    Return writer
                End Function,
                Function(actual, rows, columns)
                    writer.Trace.Add("preflight")
                    If preflight Then Throw New InvalidOperationException("destination preflight failed")
                    writer.Trace.Add("consent|True")
                    Return True
                End Function,
                Sub(actual) Assert.Fail("Box cannot precede a successful report write.")))
        Assert.AreEqual(If(preflight, "destination preflight failed", "controlled native table failure"), fault.Message)
        Assert.AreEqual(0, writer.Blocks.Count)
        Console.WriteLine("NORMALITY_NATIVE_ORDER=" & String.Join(";", writer.Trace) & ";failure|" & fault.Message)
    End Sub

    Private Shared Sub CheckReportFirstOutput(prepared As WindowsPreparedAssumptionReport, approved As Boolean)
        Dim writer As New NormalityRecordingWriter()
        WindowsNormalityOutput.Execute(prepared,
            Function()
                writer.Trace.Add("acquire|explicit|workbook-test|worksheet-test|J2")
                Return writer
            End Function,
            Function(actual, rows, columns)
                Assert.AreSame(writer, actual)
                Assert.AreEqual(2, actual.RowID)
                Assert.AreEqual(10, actual.ColID)
                Assert.IsTrue(rows > 0 AndAlso columns > 0)
                writer.Trace.Add($"consent|{approved}|{rows}|{columns}")
                Return approved
            End Function,
            Sub(actual)
                Assert.AreSame(writer, actual)
                Assert.AreEqual(prepared.Tables.Count, writer.Blocks.Count)
                writer.Trace.Add($"box|J{actual.RowID}")
            End Sub)
        Assert.AreEqual(If(approved, prepared.Tables.Count, 0), writer.Blocks.Count)
        Assert.AreEqual(If(approved AndAlso prepared.Box IsNot Nothing, 1, 0), writer.Trace.Where(Function(e) e.StartsWith("box|", StringComparison.Ordinal)).Count())
        For i = 0 To writer.Blocks.Count - 1
            Dim block = writer.Blocks(i)
            Dim expected = prepared.Tables(i).ToOutputModel()
            Assert.AreEqual(expected.RowCount, block.Model.RowCount)
            Assert.AreEqual(expected.ColumnCount, block.Model.ColumnCount)
            Assert.AreEqual(10, block.StartColumn)
            For r = 0 To expected.RowCount - 1
                For c = 0 To expected.ColumnCount - 1
                    Assert.AreEqual(expected.Values(r, c), block.Model.Values(r, c))
                Next
            Next
        Next
        Console.WriteLine("NORMALITY_NATIVE_ORDER=" & String.Join(";", writer.Trace))
    End Sub

    Private NotInheritable Class NormalityRecordingWriter
        Inherits ExcelDnaResultWriter
        Friend ReadOnly Trace As New List(Of String)
        Friend ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Friend FailWrite As Boolean
        Friend Sub New()
            MyBase.New(2, 10)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
            Assert.IsNull(AppGlobals.app)
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                    numberFormat As String, alpha As Double?, autoFit As Boolean,
                                                    Optional bounds As OutputRectangle = Nothing)
            Trace.Add($"table|{block.Model.Values(0, 0)}|{block.StartRow}|{block.StartColumn}|{block.EndRow}")
            If FailWrite Then Throw New InvalidOperationException("controlled native table failure")
            Blocks.Add(block)
        End Sub
    End Class

    <TestMethod>
    Public Sub NormalityRejectsContradictorySignedZeroCapture()
        Dim negativeZero = BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim data As New MultiGroupsUnpairedData With {.X = {New Double() {negativeZero, 1, 2, 3}}, .varNames = {"A"}}
        WindowsUnivariateInputAdapter.AttachOriginalSelection(data, New AssumptionReportInput(data.X, data.varNames))
        data.X(0)(0) = 0.0R
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsAssumptionReportAdapter.Prepare(data, New AssumptionReportOptions(AssumptionReportKind.Normality)))
    End Sub
End Class
