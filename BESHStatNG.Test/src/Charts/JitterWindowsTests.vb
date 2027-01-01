Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Runtime.Remoting.Messaging
Imports System.Reflection
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.ChartPreparation
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports InteropExcel = Microsoft.Office.Interop.Excel

<TestClass, DoNotParallelize>
Public Class JitterWindowsTests
    Private Shared ReadOnly Culture As CultureInfo = CultureInfo.GetCultureInfo("en-US")

    <DataTestMethod>
    <DataRow(True, False)>
    <DataRow(False, False)>
    <DataRow(True, True)>
    <DataRow(False, True)>
    Public Sub NativeScatterBindsEveryObservationAndKeepsKeyedFallback(linkedLabels As Boolean, horizontal As Boolean)
        Dim report = CleanReport(horizontal)
        Dim mock As New WorkbookCommands(linkedLabels)
        Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
        Dim output = Prepare(report, False, drawings)
        Publish(output, drawings, mock, 5, 7, UiJitterPlot.PublicationDisclosure(report, Nothing))
        Assert.AreEqual(0, mock.Modals.Count)
        Assert.AreEqual("Jitter Plot published. Observations: 4. Groups: 2. Labels: " & If(linkedLabels, "linked", "keyed") & ".",
                        mock.ChartLogs.Single())
        Assert.AreEqual(InteropExcel.XlChartType.xlXYScatter, mock.AddedType)
        Assert.AreEqual(2 + If(linkedLabels, 1, 0), mock.Series.Count)
        Assert.AreEqual(Not linkedLabels, mock.Legend)
        Assert.AreEqual(0, mock.DeletedShapes)
        Assert.AreEqual("=""1 | Group A""", mock.Series(0).Name)
        Assert.AreEqual("=""2 | =Group B""", mock.Series(1).Name)
        Assert.IsTrue(mock.Series.Take(2).All(Function(series) series.Style = InteropExcel.XlMarkerStyle.xlMarkerStyleCircle AndAlso
            series.Kind = InteropExcel.XlChartType.xlXYScatter AndAlso series.Line = InteropExcel.XlLineStyle.xlLineStyleNone AndAlso
            Not series.Smooth AndAlso series.Size = 7 AndAlso series.Edge = JitterChartPreparation.MarkerEdge))
        Assert.AreNotEqual(mock.Series(0).Fill, mock.Series(1).Fill)
        CollectionAssert.AreEqual(New String() {"K11:K13", "K14:K14"}, mock.Series.Take(2).Select(Function(s) s.X.Address).ToArray())
        CollectionAssert.AreEqual(New String() {"L11:L13", "L14:L14"}, mock.Series.Take(2).Select(Function(s) s.Y.Address).ToArray())
        Dim groupCoordinate As Func(Of RecordedSeries, SpreadsheetRangeAddress) = Function(s) If(horizontal, s.Y, s.X)
        Dim measurement As Func(Of RecordedSeries, SpreadsheetRangeAddress) = Function(s) If(horizontal, s.X, s.Y)
        CollectionAssert.AreEqual(New Double() {0.7R, 1.3R, 1.0R}, mock.Values(groupCoordinate(mock.Series(0))))
        CollectionAssert.AreEqual(New Double() {10, 10, 20}, mock.Values(measurement(mock.Series(0))))
        CollectionAssert.AreEqual(New Double() {2}, mock.Values(groupCoordinate(mock.Series(1))))
        CollectionAssert.AreEqual(New Double() {-2}, mock.Values(measurement(mock.Series(1))))
        Dim editableCell = Tuple.Create(14, If(horizontal, 11, 12))
        mock.Written(editableCell) = -1.0R
        CollectionAssert.AreEqual(New Double() {-1}, mock.Values(measurement(mock.Series(1))))
        CollectionAssert.AreEqual(New Double() {10, 10, 20}, mock.Values(measurement(mock.Series(0))))
        mock.Written(editableCell) = -2.0R
        CollectionAssert.AreEqual(New Double() {-2}, mock.Values(measurement(mock.Series(1))))

        Dim axis = mock.Axes(If(horizontal, InteropExcel.XlAxisType.xlValue, InteropExcel.XlAxisType.xlCategory))
        Dim measurementAxis = mock.Axes(If(horizontal, InteropExcel.XlAxisType.xlCategory, InteropExcel.XlAxisType.xlValue))
        Assert.IsTrue(CBool(measurementAxis("HasMajorGridlines")))
        Assert.IsFalse(CBool(axis("HasMajorGridlines")))
        Assert.AreEqual(If(linkedLabels, 0.5R, 0.0R), CDbl(axis("MinimumScale")))
        Assert.AreEqual(If(linkedLabels, 2.5R, 3.0R), CDbl(axis("MaximumScale")))
        If linkedLabels Then
            Assert.AreEqual(InteropExcel.XlMarkerStyle.xlMarkerStyleNone, mock.Series(2).Style)
            Assert.AreEqual("G6:G7", groupCoordinate(mock.Series(2)).Address)
            Assert.AreEqual("G18:G19", measurement(mock.Series(2)).Address)
            CollectionAssert.AreEqual(New String() {"='O''Brien'!$H$6", "='O''Brien'!$H$7"}, mock.Labels.ToArray())
            Assert.IsTrue(mock.LabelPositions.All(Function(pos) pos =
                If(horizontal, InteropExcel.XlDataLabelPosition.xlLabelPositionLeft, InteropExcel.XlDataLabelPosition.xlLabelPositionBelow)))
        Else
            Assert.AreEqual(1.0R, CDbl(axis("MajorUnit")))
            Assert.AreEqual("[<1]"""";[>2]"""";0", mock.AxisFormat)
            Assert.AreEqual(1, mock.Events.Where(Function(entry) entry = "delete-annotation").Count())
        End If
    End Sub

    <DataTestMethod>
    <DataRow(True)>
    <DataRow(False)>
    Public Sub PlannedPublicationCreatesScatterBeforeTables(linkedLabels As Boolean)
        Dim report = CleanReport(False)
        Dim mock As New WorkbookCommands(linkedLabels)
        ' An older caption must not serve as the label link's verification.
        mock.Written(Tuple.Create(6, 8)) = "Previous report"
        Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
        Dim output = Prepare(report, False, drawings)
        Publish(output, drawings, mock, 5, 7, UiJitterPlot.PublicationDisclosure(report, Nothing))

        Dim events = mock.Events
        Assert.AreEqual(1, events.Where(Function(entry) entry = "create").Count())
        Assert.IsTrue(events.IndexOf("authorize") < events.IndexOf("create"))
        Assert.IsTrue(events.IndexOf("writer-inspect") < events.IndexOf("create"))
        Assert.IsTrue(events.IndexOf("create") < events.IndexOf("seed-x"))
        Assert.IsTrue(events.LastIndexOf("seed-y") < events.IndexOf("write"))
        Assert.IsTrue(events.LastIndexOf("write") < events.IndexOf("owned-inspect"))
        Assert.IsTrue(events.IndexOf("owned-inspect") < events.IndexOf("place"))
        Assert.IsTrue(events.IndexOf("place") < events.IndexOf("bind-x"))
        Assert.IsTrue(events.LastIndexOf("bind-y") < events.IndexOf("verify-label"))
        Assert.IsTrue(events.LastIndexOf("verify-label") < events.LastIndexOf("markers"))
        Assert.IsTrue(events.LastIndexOf("markers") < events.IndexOf("refresh"))
        Assert.AreEqual(1, events.Where(Function(entry) entry = "refresh").Count())
        Assert.IsFalse(events.Contains("selection"))
        Assert.AreNotEqual(mock.EarlyFootprint.EndColumn, mock.FinalFootprint.EndColumn)
        Assert.AreEqual(720.0F, mock.FinalWidth)
        Assert.AreEqual(440.0F, mock.FinalHeight)
        Assert.AreEqual(CSng((mock.FinalFootprint.StartRow - 1) * mock.RowHeight), mock.FinalTop)
        Assert.AreEqual(CSng((mock.FinalFootprint.StartColumn - 1) * mock.ColumnWidth), mock.FinalLeft)
        Assert.AreEqual(0, mock.Modals.Count)
        Assert.IsFalse(events.Contains("disclosure"))

        Dim replay As New WorkbookCommands(linkedLabels)
        Publish(output, drawings, replay, 25, 3, UiJitterPlot.PublicationDisclosure(report, Nothing))
        CollectionAssert.AreEqual({"G31:G33", "G34:G34"}, replay.Series.Take(2).Select(Function(s) s.X.Address).ToArray())
        CollectionAssert.AreEqual({"H31:H33", "H34:H34"}, replay.Series.Take(2).Select(Function(s) s.Y.Address).ToArray())
        If linkedLabels Then
            CollectionAssert.AreEqual({"='O''Brien'!$D$26", "='O''Brien'!$D$27"}, replay.Labels.ToArray())
        End If
        Assert.AreEqual(0, replay.Modals.Count)
        Assert.IsFalse(replay.Events.Contains("disclosure"))
    End Sub

    <DataTestMethod>
    <DataRow("tables")>
    <DataRow("exclusions")>
    <DataRow("overwrite")>
    <DataRow("blocked")>
    <DataRow("truncated")>
    <DataRow("anchors-omitted")>
    <DataRow("preview-refused")>
    <DataRow("stale")>
    <DataRow("cancel-after-create")>
    <DataRow("logger-fault")>
    <DataRow("write-fault")>
    <DataRow("chart-fault")>
    <DataRow("place-fault")>
    <DataRow("final-footprint")>
    Public Sub PlannedPublicationSurfacesOnlyDecisionsAndCleansUpItsShape(scenario As String)
        Dim report = If(scenario = "exclusions",
            JitterChartPreparation.Prepare(Snapshot(), Nothing, SpreadsheetHeaderMode.Auto,
                JitterPlotLayout.CenteredStacks, 0.3R, False, False, Culture), CleanReport(False))
        Dim mock As New WorkbookCommands(True, scenario)
        Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
        Dim output = Prepare(report, scenario = "tables", drawings)
        Dim limit As Long? = Nothing
        If scenario = "truncated" OrElse scenario = "preview-refused" Then limit = 38
        If scenario = "anchors-omitted" Then limit = 39
        Publish(output, drawings, mock, 5, 7, UiJitterPlot.PublicationDisclosure(report, Nothing), limit)

        Dim failedDrawing = {"chart-fault", "place-fault", "final-footprint"}.Contains(scenario)
        Dim finishedChart = {"exclusions", "anchors-omitted", "logger-fault"}.Contains(scenario)
        Dim discardedChart = failedDrawing OrElse scenario = "write-fault" OrElse scenario = "cancel-after-create"
        Assert.AreEqual(If(finishedChart OrElse discardedChart, 1, 0), mock.Events.Where(Function(entry) entry = "create").Count())
        Assert.AreEqual(If(discardedChart, 1, 0), mock.DeletedShapes)
        Assert.AreEqual(If({"blocked", "truncated", "anchors-omitted", "preview-refused"}.Contains(scenario), 1, 0), mock.Previews.Count)
        Assert.AreEqual(If({"tables", "preview-refused", "logger-fault"}.Contains(scenario), 0, 1), mock.Modals.Count)
        Assert.AreEqual(If(finishedChart, 1, 0), mock.Events.Where(Function(entry) entry = "refresh").Count())
        Assert.AreEqual(If(finishedChart AndAlso scenario <> "logger-fault", 1, 0), mock.ChartLogs.Count)
        Select Case scenario
            Case "tables"
                Assert.AreEqual(39, mock.Written.Count)
                Assert.IsFalse(mock.Events.Contains("disclosure"))
            Case "exclusions"
                StringAssert.Contains(mock.Modals.Single(), "Excluded observations or pairs: 2.")
                Assert.IsTrue(mock.Events.Contains("disclosure"))
            Case "overwrite", "stale", "preview-refused", "cancel-after-create"
                Assert.AreEqual(0, mock.Written.Count)
                If scenario = "stale" Then Assert.IsTrue(mock.Events.Contains("stale"))
                If scenario = "overwrite" Then
                    Assert.AreEqual("Output overwrite cancelled. No writes performed.", mock.Modals.Single())
                    Dim retry As New WorkbookCommands(False)
                    Publish(output, drawings, retry, 25, 3, UiJitterPlot.PublicationDisclosure(report, Nothing))
                    Assert.AreEqual("G31:G33", retry.Series(0).X.Address)
                    Assert.AreEqual(0, retry.Modals.Count)
                    Assert.IsFalse(retry.Events.Contains("disclosure"))
                End If
            Case "blocked"
                StringAssert.Contains(mock.Previews.Single(), "Test scatter omitted.")
                StringAssert.Contains(mock.Modals.Single(), "Existing drawing.")
                Assert.AreEqual(42, mock.Written.Count)
            Case "truncated"
                StringAssert.Contains(mock.Previews.Single(), "38 of 42")
                StringAssert.Contains(mock.Modals.Single(), "All linked Jitter Plot cells")
                Assert.AreEqual(38, mock.Written.Count)
            Case "anchors-omitted"
                Assert.IsTrue(mock.Legend)
                Assert.AreEqual(2, mock.Series.Count)
                StringAssert.Contains(mock.Previews.Single(), "39 of 42")
                Assert.AreEqual(39, mock.Written.Count)
            Case "logger-fault"
                Assert.AreEqual(42, mock.Written.Count)
                Assert.AreEqual(1, mock.LogAttempts)
                Assert.IsFalse(mock.Events.Contains("disclosure"))
            Case "write-fault"
                Assert.AreEqual(9, mock.Written.Count)
                Assert.IsFalse(mock.Events.Contains("place"))
            Case Else
                StringAssert.Contains(mock.Modals.Single(), "Test scatter could not be created")
                Assert.AreEqual(42, mock.Written.Count)
        End Select
    End Sub

    Private Shared Function Prepare(report As JitterWorksheetReport, tablesOnly As Boolean,
                                    ByRef drawings As IReadOnlyList(Of NativeWorksheetDrawing)) As OutputDocument
        Return JitterPlotExcel.Prepare(report, "Test scatter", 0, 7, True, 720, 440, tablesOnly, Culture, drawings)
    End Function

    Private Shared Sub Publish(output As OutputDocument, drawings As IReadOnlyList(Of NativeWorksheetDrawing),
                               mock As WorkbookCommands, row As Integer, column As Integer,
                               Optional notice As String = Nothing, Optional limit As Long? = Nothing)
        Using WindowsWorksheetIo.BeginCommand()
            Dim writer As New RecordingWriter(mock)
            Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet,
                .StartRow = row, .StartColumn = column, .WorksheetName = "O'Brien"}
            Dim destination As New CompetingRiskDestination With {
                .Target = target, .Inspect = Function(area) New OutputTargetFacts(resolvedWorksheetName:="O'Brien"),
                .DescribeIdentities = Function() Tuple.Create("test-book", "test-sheet"),
                .InspectRetained = Function(intent) New WriteInspection(intent, OutputOccupancy.Occupied, "same",
                    {intent.Regions(0).ArtifactId}, hasValues:=True),
                .WriterHost = New ExcelDnaSharedOutputHost With {
                    .Revalidate = Sub() mock.Events.Add("revalidate"),
                    .Confirm = Function(observed)
                                   mock.Events.Add("authorize")
                                   If mock.Scenario = "stale" Then mock.Stale = True
                                   Return mock.Scenario <> "overwrite"
                               End Function},
                .InspectChartAreas = Sub(areas)
                                         mock.Events.Add("inspect")
                                         If mock.Scenario = "blocked" Then Throw New ArgumentException("Existing drawing.")
                                     End Sub,
                .ResolveAnchoredFootprint = Function(firstRow, firstColumn, size)
                                                Return WindowsCompetingRiskWorkflow.MeasureAnchoredDrawing(writer.ws, firstRow, firstColumn, size)
                                            End Function,
                .InspectWriterChartAreas = Sub(actual, areas)
                                               mock.Events.Add("writer-inspect")
                                               mock.EarlyFootprint = areas.Single()
                                           End Sub,
                .InspectOwnedChartArea = Sub(actual, area, owned)
                                             Assert.AreSame(mock.NativeShape, owned.NativeShape)
                                             mock.Events.Add("owned-inspect")
                                             mock.FinalFootprint = area
                                             If mock.Scenario = "final-footprint" Then Throw New ArgumentException("Existing drawing.")
                                         End Sub,
                .MarkExtract = Function(actual, bounds, warning)
                                   mock.Events.Add("disclosure")
                                   Return True
                               End Function}
            Dim guard As New OptionalChartInputGuard(New WindowsDocumentLifecycle(), Function()
                If mock.Stale Then mock.Events.Add("stale")
                If mock.Scenario = "cancel-after-create" AndAlso mock.NativeShape IsNot Nothing Then Throw New OperationCanceledException()
                Return Not mock.Stale
            End Function)
            Using session As New StatisticalOutputSession(guard, Function() writer)
                Dim originalLogger = CoreServices.Logger
                Dim logger As New DiagnosticRecordingLogger With {.ThrowOnWrite = mock.Scenario = "logger-fault"}
                Try
                    CoreServices.Logger = logger
                    Dim warning = WindowsCompetingRiskWorkflow.Write(output, session, Function() destination,
                        outputCells:=limit, inputWarning:=notice, drawings:=drawings, blankRowsBetweenTables:=2,
                        confirmProjection:=Function(preview)
                                               mock.Events.Add("preview")
                                               mock.Previews.Add(preview)
                                               Return mock.Scenario <> "preview-refused"
                                           End Function)
                    StatisticalOutputSession.ReportWorksheetNotice(Nothing, warning, AddressOf mock.Modals.Add)
                Finally
                    CoreServices.Logger = originalLogger
                    mock.LogAttempts = logger.Attempts
                    mock.ChartLogs.AddRange(logger.Lines.Where(Function(line) line.StartsWith("Jitter Plot published.", StringComparison.Ordinal)))
                End Try
            End Using
        End Using
        Console.WriteLine(String.Join(" > ", mock.Events))
        Console.WriteLine($"Projection: {mock.Previews.Count}. Result notices: {mock.Modals.Count}.")
    End Sub

    Private NotInheritable Class RecordingWriter
        Inherits ExcelDnaResultWriter

        Private ReadOnly mock As WorkbookCommands
        Private writeCount As Integer

        Friend Sub New(mock As WorkbookCommands)
            Me.mock = mock
            ws = mock.Proxy(Of InteropExcel.Worksheet)(AddressOf mock.SheetCall)
        End Sub

        Friend Overrides Sub EnsureOutputWorksheet()
            Assert.IsTrue(WriteLiteralText)
        End Sub

        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent,
                                                      format As String, alpha As Double?, autoFit As Boolean,
                                                      Optional plannedBounds As OutputRectangle = Nothing)
            mock.Events.Add("write")
            writeCount += 1
            If mock.Scenario = "write-fault" AndAlso writeCount = 2 Then Throw New InvalidOperationException("Synthetic write fault.")
            For row = 0 To block.Model.RowCount - 1
                For column = 0 To block.Model.ColumnCount - 1
                    mock.Written(Tuple.Create(block.StartRow + row, block.StartColumn + column)) = block.Model.Values(row, column)
                Next
            Next
            mock.RowHeight = 15
            mock.ColumnWidth = 48
        End Sub
    End Class

    <TestMethod>
    Public Sub TypedSnapshotRetainsPhysicalRowsAndRefusesStaleAcquisition()
        Dim stale = False
        Dim reference = SpreadsheetRangeReference.FromAddress("B5:C8", "Input", "Control.xlsx")
        Dim raw As Object(,) = {{"One", "Two"}, {0.0R, 10.0R}, {Nothing, 20.0R}, {-4.0R, Nothing}}
        Dim source = WindowsPlotInputPlan.Prepare({reference}, {0}, Function(index) 8, Function(index, admitted) raw,
            ensureCurrent:=Sub()
                               If stale Then Throw New InvalidOperationException("Stale worksheet.")
                           End Sub)
        Dim snapshot = UiJitterPlot.Snapshot(source, 0)
        Dim report = JitterChartPreparation.Prepare(snapshot, Nothing, SpreadsheetHeaderMode.Auto,
                    JitterPlotLayout.Jitter, 0.25R, False, False, Culture)
        Assert.AreEqual(4, report.PointCount)
        CollectionAssert.AreEqual(New Integer() {6, 8, 6, 7}, report.Groups.SelectMany(Function(g) g.Points).
            Select(Function(pt) pt.SourceRow).ToArray())
        Assert.AreEqual(0.0R, report.Groups(0).Points(0).Value)
        Assert.AreEqual(2, report.Excluded)
        stale = True
        Assert.ThrowsException(Of InvalidOperationException)(Sub() source.EnsureCurrent())
    End Sub

    <TestMethod>
    Public Sub OutputPlanningChargesEveryLinkedCellAndAllowsTablesOnly()
        Dim result = JitterChartPreparation.Prepare(Snapshot(), Nothing, SpreadsheetHeaderMode.Auto,
                    JitterPlotLayout.CenteredStacks, 0.3R, False, False, Culture)
        Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
        Dim report = JitterPlotExcel.Prepare(result, "Output test", 0, 5, True, 720, 440, False, Culture, drawings)
        Dim target As New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.NewWorksheet,
            .WorksheetName = "Result", .StartRow = 5, .StartColumn = 7}
        Dim pointsAndGroups = (result.PointCount + 1) * 6 + (result.Groups.Count + 1) * 3
        Dim exact = WorksheetOutputPrefix.Create(report, target, pointsAndGroups)
        Assert.AreEqual(CLng(pointsAndGroups), exact.Retained)
        Assert.IsNotNull(drawings.Single().ResolvePreparedDependencies(exact.Layout))
        Dim oneShort = WorksheetOutputPrefix.Create(report, target, pointsAndGroups - 1)
        Assert.ThrowsException(Of ArgumentException)(Sub() drawings.Single().ResolvePreparedDependencies(oneShort.Layout))
        Dim full = WorksheetOutputPrefix.Create(report, target, pointsAndGroups + result.Groups.Count + 1)
        Assert.AreEqual(3, full.Layout.Placements.Count)
        Assert.IsNotNull(drawings.Single().ResolvePreparedDependencies(full.Layout))
        Dim tables = JitterPlotExcel.Prepare(result, "Tables", 0, 5, True, 720, 440, True, Culture, drawings)
        Assert.AreEqual(2, tables.Artifacts.Count)
        Assert.AreEqual(0, drawings.Count)
    End Sub


    <DataTestMethod>
    <DataRow("en-US", "Data", "Options", "Input", "Output", "Group by Column", "Group by ID", "Selected range")>
    <DataRow("sk-SK", "Údaje", "Možnosti", "Vstup", "Výstup", "Zoskupiť podľa stĺpca", "Zoskupiť podľa ID", "Vybraný rozsah")>
    Public Sub FormHasGroupedInputsIndependentDestinationsAndLocalisedTabs(
            language As String, data As String, options As String, input As String, output As String,
            byColumn As String, byId As String, selectedRange As String)
        RunOnSta(language,
            Sub()
                Using form As New UiJitterPlot(CInt(HelpTopic.JitterPlot))
                    Assert.AreEqual(CInt(HelpTopic.JitterPlot), CInt(form.Tag))
                    Assert.AreEqual(2, form.ReportTabs.TabPages.Count)
                    Assert.AreSame(form.DataTab, form.ReportTabs.TabPages(0))
                    Assert.AreSame(form.OptionsTab, form.ReportTabs.TabPages(1))
                    Assert.AreEqual(data, form.DataTab.Text)
                    Assert.AreEqual(options, form.OptionsTab.Text)
                    Assert.AreEqual(input, form.InputBox.Text)
                    Assert.AreEqual(output, form.DestinationBox.Text)
                    Assert.AreEqual(byColumn, form.GroupByColumn.Text)
                    Assert.AreEqual(byId, form.GroupById.Text)
                    Assert.AreEqual(selectedRange, form.ExistingSheet.Text)
                    Assert.AreSame(form.DataTab, form.InputBox.Parent)
                    Assert.AreSame(form.DataTab, form.DestinationBox.Parent)
                    Assert.IsTrue(form.InputBox.Bottom < form.DestinationBox.Top)
                    Assert.AreSame(form.InputBox, form.GroupByColumn.Parent)
                    Assert.AreSame(form.InputBox, form.GroupById.Parent)
                    Assert.AreSame(form.InputBox, form.GroupIds.Parent)
                    Assert.AreSame(form.InputBox, form.GroupIdsLabel.Parent)
                    Assert.AreSame(form.InputBox, form.Measurements.Parent)
                    Assert.AreSame(form.InputBox, form.MeasurementsLabel.Parent)
                    Assert.AreSame(form.InputBox, form.Headings.Parent)
                    Assert.IsTrue(form.GroupIds.Bottom <= form.Measurements.Top)
                    Assert.IsTrue(form.GroupIds.TabIndex < form.Measurements.TabIndex)
                    Assert.AreSame(form.OutputRange, form.DestinationBox.Controls.OfType(Of Excel2007RefEdit)().Single())
                    For Each control In New Control() {form.LayoutChoice, form.Orientation, form.Spread, form.MarkerSize, form.Palette,
                                                       form.ChartTitle, form.ChartWidth, form.ChartHeight, form.Grid, form.Counts,
                                                       form.TablesOnly, form.Hint}
                        Assert.AreSame(form.OptionsTab, control.Parent)
                    Next
                    For Each button In {form.ComputeButton, form.ResetButton, form.HelpButtonControl}
                        Assert.AreSame(form, button.Parent)
                        Assert.IsTrue(button.Top > form.ReportTabs.Bottom)
                    Next
                    Assert.AreSame(form.ComputeButton, form.AcceptButton)
                    For Each radio In {form.GroupByColumn, form.GroupById, form.ExistingSheet, form.NewSheet, form.NewBook}
                        Assert.IsTrue(TextRenderer.MeasureText(radio.Text, radio.Font).Width + 18 <= radio.Width, radio.Text)
                    Next

                    AssertDefaults(form)
                    form.GroupIds.Address = "ignored invalid range"
                    CollectionAssert.AreEqual({form.Measurements}, form.InputControls())
                    form.GroupById.Checked = True
                    Assert.IsFalse(form.GroupByColumn.Checked)
                    Assert.IsTrue(form.GroupIds.Enabled)
                    Assert.IsTrue(form.GroupIdsLabel.Enabled)
                    Assert.IsTrue(form.Measurements.Enabled)
                    CollectionAssert.AreEqual({form.Measurements, form.GroupIds}, form.InputControls())
                    Assert.AreEqual(1, form.Destination())
                    form.NewBook.Checked = True
                    Assert.AreEqual(2, form.Destination())
                    Assert.IsFalse(form.OutputRange.Enabled)
                    form.ExistingSheet.Checked = True
                    Assert.AreEqual(0, form.Destination())
                    Assert.IsTrue(form.OutputRange.Enabled)
                    Assert.IsTrue(form.GroupById.Checked)

                    Dim resize = GetType(Excel2007RefEdit).GetMethod("_Resize", BindingFlags.Instance Or BindingFlags.NonPublic)
                    Dim expanded = form.ClientSize
                    resize.Invoke(form.GroupIds, Nothing)
                    Assert.AreSame(form, form.GroupIds.Parent)
                    resize.Invoke(form.GroupIds, Nothing)
                    Assert.AreSame(form.InputBox, form.GroupIds.Parent)
                    Assert.AreEqual(expanded, form.ClientSize)
                    form.Measurements.Address = "Input!B5:B8"
                    form.GroupIds.Address = "Input!A5:A8"
                    form.OutputRange.Address = "Output!G5"
                    form.ReportTabs.SelectedTab = form.OptionsTab
                    form.ChartTitle.Text = "Retained title"
                    form.LayoutChoice.SelectedIndex = 1
                    form.Orientation.SelectedIndex = 1
                    form.Spread.Text = 0.4R.ToString(CultureInfo.CurrentCulture)
                    form.Palette.SelectedIndex = 1
                    form.ChartWidth.Value = 900D
                    form.ChartHeight.Value = 600D
                    form.MarkerSize.Value = 8D
                    form.Grid.Checked = False
                    form.Counts.Checked = True
                    form.TablesOnly.Checked = True
                    form.Headings.SelectedIndex = 2
                    form.ReportTabs.SelectedTab = form.DataTab
                    form.ReportTabs.SelectedTab = form.OptionsTab
                    Assert.AreEqual("Retained title", form.ChartTitle.Text)
                    Assert.AreEqual(1, form.Orientation.SelectedIndex)
                    Assert.IsTrue(form.TablesOnly.Checked)

                    Dim session = FormSession(form)
                    Retain(form, session)
                    Assert.IsTrue(session.CanReplay())
                    GetType(Button).GetMethod("OnClick", BindingFlags.Instance Or BindingFlags.NonPublic).
                        Invoke(form.ResetButton, {Global.System.EventArgs.Empty})
                    Assert.IsFalse(session.HasReport)
                    For Each edit In {form.Measurements, form.GroupIds, form.OutputRange}
                        Assert.AreEqual(String.Empty, edit.Address)
                    Next
                    AssertDefaults(form)
                End Using
            End Sub)
    End Sub

    <TestMethod>
    Public Sub RetainedFormReportIgnoresTabAndDestinationButRejectsChangedAnalysis()
        RunOnSta("en-US",
            Sub()
                Using form As New UiJitterPlot(CInt(HelpTopic.JitterPlot))
                    form.Measurements.Address = "Input!B5:B8"
                    Dim session = FormSession(form)
                    Retain(form, session)
                    Assert.IsTrue(session.CanReplay())
                    form.ReportTabs.SelectedTab = form.OptionsTab
                    form.NewBook.Checked = True
                    form.ExistingSheet.Checked = True
                    form.OutputRange.Address = "Output!M15"
                    form.GroupIds.Address = "ignored invalid range"
                    Assert.IsTrue(session.CanReplay())
                    form.GroupById.Checked = True
                    Assert.IsFalse(session.CanReplay())
                    Assert.IsFalse(session.HasReport)

                    form.GroupIds.Address = "Input!A5:A8"
                    Retain(form, session)
                    form.GroupIds.Address = "Input!D5:D8"
                    Assert.IsFalse(session.CanReplay())

                    Retain(form, session)
                    form.LayoutChoice.SelectedIndex = 1
                    Assert.IsFalse(session.CanReplay())
                    Retain(form, session)
                    form.MarkerSize.Value = 9D
                    Assert.IsFalse(session.CanReplay())
                    Retain(form, session)
                    form.TablesOnly.Checked = True
                    Assert.IsFalse(session.CanReplay())
                End Using
            End Sub)
    End Sub

    Private Shared Sub AssertDefaults(form As UiJitterPlot)
        Assert.AreSame(form.DataTab, form.ReportTabs.SelectedTab)
        Assert.IsTrue(form.GroupByColumn.Checked)
        Assert.IsFalse(form.GroupById.Checked)
        Assert.IsFalse(form.GroupIds.Enabled)
        Assert.IsFalse(form.GroupIdsLabel.Enabled)
        Assert.IsTrue(form.Measurements.Enabled)
        Assert.IsTrue(form.NewSheet.Checked)
        Assert.AreEqual(1, form.Destination())
        Assert.IsFalse(form.OutputRange.Enabled)
        Assert.AreEqual(0, form.Headings.SelectedIndex)
        Assert.AreEqual(0, form.Orientation.SelectedIndex)
        Assert.AreEqual(0, form.LayoutChoice.SelectedIndex)
        Assert.AreEqual(0, form.Palette.SelectedIndex)
        Assert.AreEqual(JitterPlotCore.DefaultSpread.ToString(CultureInfo.CurrentCulture), form.Spread.Text)
        Assert.AreEqual(CDec(JitterChartPreparation.DefaultMarkerSize), form.MarkerSize.Value)
        Assert.AreEqual(CDec(JitterChartPreparation.DefaultWidth), form.ChartWidth.Value)
        Assert.AreEqual(CDec(JitterChartPreparation.DefaultHeight), form.ChartHeight.Value)
        Assert.AreEqual(String.Empty, form.ChartTitle.Text)
        Assert.IsTrue(form.Grid.Checked)
        Assert.IsFalse(form.Counts.Checked)
        Assert.IsFalse(form.TablesOnly.Checked)
    End Sub

    Private Shared Function FormSession(form As UiJitterPlot) As WorksheetReportSession
        Return DirectCast(GetType(UiJitterPlot).GetField("session", BindingFlags.Instance Or BindingFlags.NonPublic).
            GetValue(form), WorksheetReportSession)
    End Function

    Private Shared Sub Retain(form As UiJitterPlot, session As WorksheetReportSession)
        session.Begin(form, form.InputControls(), {form.ExistingSheet, form.NewSheet, form.NewBook},
            watch:=Function(inputs, current) New OptionalChartInputGuard(New WindowsDocumentLifecycle(), current))
        Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
        Dim report = CleanReport(False)
        session.Complete(Prepare(report, form.TablesOnly.Checked, drawings),
                         UiJitterPlot.PublicationDisclosure(report, Nothing), chartRequirements:=drawings)
    End Sub

    Private Shared Sub RunOnSta(language As String, run As System.Action)
        Dim failure As Runtime.ExceptionServices.ExceptionDispatchInfo = Nothing
        Dim worker As New Thread(
            Sub()
                Try
                    Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(language)
                    Thread.CurrentThread.CurrentUICulture = CultureInfo.GetCultureInfo(language)
                    run()
                Catch ex As Exception
                    failure = Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(ex)
                End Try
            End Sub)
        worker.IsBackground = True
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(TimeSpan.FromSeconds(15)), "STA form test timed out.")
        failure?.Throw()
    End Sub

    Private Shared Function CleanReport(horizontal As Boolean) As JitterWorksheetReport
        Dim measures As Object(,) = {{10.0R}, {10.0R}, {20.0R}, {-2.0R}}
        Dim identifiers As Object(,) = {{"Group A"}, {"Group A"}, {"Group A"}, {"=Group B"}}
        Dim capturedMeasures = WindowsSpreadsheetTransport.Capture(measures,
            SpreadsheetRangeReference.FromAddress("B5:B8", "Input", "Control.xlsx")).Data
        Dim capturedIds = WindowsSpreadsheetTransport.Capture(identifiers,
            SpreadsheetRangeReference.FromAddress("A5:A8", "Input", "Control.xlsx")).Data
        Return JitterChartPreparation.Prepare(capturedMeasures, capturedIds, SpreadsheetHeaderMode.None,
            JitterPlotLayout.CenteredStacks, 0.3R, horizontal, False, Culture)
    End Function

    Private Shared Function Snapshot() As SpreadsheetRangeData
        Return New SpreadsheetRangeData With {.StartRow = 1, .StartColumn = 1, .RowCount = 4, .ColumnCount = 2,
            .WorksheetName = "Input", .Rows = New List(Of List(Of SpreadsheetCellValue)) From {
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("Group A"), SpreadsheetCellValue.TextCell("=Group B")},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(10), SpreadsheetCellValue.NumberCell(-2)},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(10), SpreadsheetCellValue.BlankCell()},
                New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(20), SpreadsheetCellValue.BlankCell()}
            }}
    End Function

    Private NotInheritable Class RecordedSeries
        Friend Name As String
        Friend X As SpreadsheetRangeAddress
        Friend Y As SpreadsheetRangeAddress
        Friend Kind As InteropExcel.XlChartType
        Friend Style As InteropExcel.XlMarkerStyle
        Friend Line As InteropExcel.XlLineStyle
        Friend Smooth As Boolean
        Friend Size As Integer
        Friend Edge As Integer
        Friend Fill As Integer
    End Class

    Private NotInheritable Class WorkbookCommands
        Friend ReadOnly Events As New List(Of String)
        Friend ReadOnly Written As New Dictionary(Of Tuple(Of Integer, Integer), Object)
        Friend ReadOnly Modals As New List(Of String)
        Friend ReadOnly Previews As New List(Of String)
        Friend ReadOnly ChartLogs As New List(Of String)
        Friend LogAttempts As Integer
        Friend ReadOnly Scenario As String
        Friend EarlyFootprint As OutputRectangle
        Friend FinalFootprint As OutputRectangle
        Friend NativeShape As InteropExcel.Shape
        Friend FinalTop As Single
        Friend FinalLeft As Single
        Friend FinalWidth As Single
        Friend FinalHeight As Single
        Friend RowHeight As Double = 12
        Friend ColumnWidth As Double = 42
        Friend Stale As Boolean
        Friend ReadOnly Series As New List(Of RecordedSeries)
        Friend ReadOnly Labels As New List(Of String)
        Friend ReadOnly LabelPositions As New List(Of InteropExcel.XlDataLabelPosition)
        Friend ReadOnly Axes As New Dictionary(Of InteropExcel.XlAxisType, Dictionary(Of String, Object))
        Friend AddedType As InteropExcel.XlChartType
        Friend AxisFormat As String
        Friend Legend As Boolean
        Friend DeletedShapes As Integer
        Private ReadOnly acceptLabels As Boolean
        Friend Sub New(acceptLabels As Boolean, Optional scenario As String = "")
            Me.acceptLabels = acceptLabels
            Me.Scenario = scenario
        End Sub

        Friend Function Values(range As SpreadsheetRangeAddress) As Double()
            Return Enumerable.Range(range.StartRow, range.RowCount).
                Select(Function(row) CDbl(Written(Tuple.Create(row, range.StartColumn)))).ToArray()
        End Function

        Friend Function Proxy(Of T As Class)(handler As Func(Of Type, IMethodCallMessage, Tuple(Of Boolean, Object))) As T
            Dim state As New ChartDistributionAccessibilityTests.QqState With {.CallHandler = handler}
            Return DirectCast(New ChartDistributionAccessibilityTests.QqProxy(GetType(T), state).GetTransparentProxy(), T)
        End Function

        Private Shared Function Reply(Optional value As Object = Nothing) As Tuple(Of Boolean, Object)
            Return Tuple.Create(True, value)
        End Function

        Private Function Range(address As String) As InteropExcel.Range
            Return Proxy(Of InteropExcel.Range)(
                Function(kind, callInfo)
                    Dim bounds = SpreadsheetRangeAddress.Parse(address)
                    Select Case callInfo.MethodName
                        Case "get_Address" : Return Reply(address)
                        Case "get_Left" : Return Reply((bounds.StartColumn - 1) * ColumnWidth)
                        Case "get_Top" : Return Reply((bounds.StartRow - 1) * RowHeight)
                        Case "get_Width" : Return Reply(bounds.ColumnCount * ColumnWidth)
                        Case "get_Height" : Return Reply(bounds.RowCount * RowHeight)
                        Case "get_Count" : Return Reply(bounds.RowCount * bounds.ColumnCount)
                        Case Else : Return Nothing
                    End Select
                End Function)
        End Function

        Friend Function SheetCall(kind As Type, callInfo As IMethodCallMessage) As Tuple(Of Boolean, Object)
            Select Case callInfo.MethodName
                Case "get_Name" : Return Reply("O'Brien")
                Case "get_Cells"
                    Return Reply(Proxy(Of InteropExcel.Range)(
                        Function(ignored, cellCall)
                            Dim address = SpreadsheetRangeAddress.Parse(
                                SpreadsheetRangeAddress.ColumnLetters(CInt(cellCall.Args(1))) & CInt(cellCall.Args(0)))
                            Return Reply(Range(address.Address))
                        End Function))
                Case "get_Rows" : Return Reply(Range("A1:A1000"))
                Case "get_Columns" : Return Reply(Range("A1:BL1"))
                Case "get_Range", "Range"
                    If TypeOf callInfo.Args(0) Is InteropExcel.Range Then
                        Return Reply(Range(DirectCast(callInfo.Args(0), InteropExcel.Range).Address.Split(":"c)(0) & ":" &
                                           DirectCast(callInfo.Args(1), InteropExcel.Range).Address.Split(":"c)(0)))
                    End If
                    Return Reply(Range(CStr(callInfo.Args(0))))
                Case "get_Shapes" : Return Reply(Proxy(Of InteropExcel.Shapes)(AddressOf ChartCall))
                Case Else : Return Nothing
            End Select
        End Function

        Private Function ChartCall(kind As Type, callInfo As IMethodCallMessage) As Tuple(Of Boolean, Object)
            Select Case callInfo.MethodName
                Case "AddChart"
                    Events.Add("create")
                    AddedType = CType(callInfo.Args(0), InteropExcel.XlChartType)
                    Series.Add(New RecordedSeries With {.Name = "Inferred from selection"})
                    NativeShape = Proxy(Of InteropExcel.Shape)(AddressOf ChartCall)
                    Return Reply(NativeShape)
                Case "Refresh" : Events.Add("refresh") : Return Reply()
                Case "Select", "Activate"
                    Events.Add("selection")
                    Throw New AssertFailedException("Chart placement uses no selection.")
                Case "set_Left"
                    Events.Add("place")
                    If Scenario = "place-fault" Then Throw New COMException("Synthetic placement failure.")
                    FinalLeft = CSng(callInfo.Args(0))
                    Return Reply()
                Case "set_Top" : FinalTop = CSng(callInfo.Args(0)) : Return Reply()
                Case "set_Width" : FinalWidth = CSng(callInfo.Args(0)) : Return Reply()
                Case "set_Height" : FinalHeight = CSng(callInfo.Args(0)) : Return Reply()
                Case "get_Chart"
                    If Scenario = "chart-fault" Then Throw New COMException("Synthetic chart initialization failure.")
                    Return Reply(Proxy(Of InteropExcel.Chart)(AddressOf ChartCall))
                Case "Delete"
                    DeletedShapes += 1
                    Events.Add("delete-shape")
                    Return Reply()
                Case "set_HasLegend"
                    Legend = CBool(callInfo.Args(0))
                    Return Reply()
                Case "SeriesCollection"
                    Return Reply(Proxy(Of InteropExcel.SeriesCollection)(AddressOf ChartCall))
                Case "get_Count" : Return Reply(Series.Count)
                Case "Item"
                    Dim item = Series(CInt(callInfo.Args(0)) - 1)
                    Return Reply(Proxy(Of InteropExcel.Series)(Function(native, args) SeriesCall(item, args)))
                Case "NewSeries"
                    Dim item As New RecordedSeries
                    If Series.Count = 2 Then
                        For Each observation In Series
                            observation.Style = InteropExcel.XlMarkerStyle.xlMarkerStyleNone
                        Next
                    End If
                    Series.Add(item)
                    Return Reply(Proxy(Of InteropExcel.Series)(Function(native, args) SeriesCall(item, args)))
                Case "Axes"
                    Dim axis = CType(callInfo.Args(0), InteropExcel.XlAxisType)
                    Dim properties As New Dictionary(Of String, Object)
                    Axes.Add(axis, properties)
                    Return Reply(Proxy(Of InteropExcel.Axis)(
                        Function(native, args)
                            Dim member = args.MethodName
                            If member = "get_TickLabels" Then Return Reply(Proxy(Of InteropExcel.TickLabels)(AddressOf ChartCall))
                            If member.StartsWith("set_", StringComparison.Ordinal) Then properties(member.Substring(4)) = args.Args(0)
                            Return Nothing
                        End Function))
                Case "set_NumberFormat"
                    AxisFormat = CStr(callInfo.Args(0))
                    Return Reply()
                Case Else : Return Nothing
            End Select
        End Function

        Private Function SeriesCall(series As RecordedSeries, args As IMethodCallMessage) As Tuple(Of Boolean, Object)
            Select Case args.MethodName
                Case "set_Name" : series.Name = CStr(args.Args(0))
                Case "set_XValues", "set_Values"
                    Dim isX = args.MethodName = "set_XValues"
                    Dim member = If(isX, "x", "y")
                    If TypeOf args.Args(0) Is Double() Then
                        Events.Add("seed-" & member)
                        Assert.IsTrue(DirectCast(args.Args(0), Double()).Length > 0)
                    Else
                        Dim address = SpreadsheetRangeAddress.Parse(DirectCast(args.Args(0), InteropExcel.Range).Address)
                        Events.Add("bind-" & member)
                        For row = address.StartRow To address.EndRow
                            Assert.IsTrue(Written.ContainsKey(Tuple.Create(row, address.StartColumn)))
                        Next
                        If isX Then
                            series.X = address
                        Else
                            series.Y = address
                        End If
                    End If
                Case "set_ChartType" : series.Kind = CType(args.Args(0), InteropExcel.XlChartType)
                Case "set_Smooth" : series.Smooth = CBool(args.Args(0))
                Case "set_MarkerStyle"
                    series.Style = CType(args.Args(0), InteropExcel.XlMarkerStyle)
                    If series.Style = InteropExcel.XlMarkerStyle.xlMarkerStyleCircle Then Events.Add("markers")
                Case "set_MarkerForegroundColor" : series.Edge = CInt(args.Args(0))
                Case "set_MarkerBackgroundColor" : series.Fill = CInt(args.Args(0))
                Case "set_MarkerSize" : series.Size = CInt(args.Args(0))
                Case "Delete"
                    Events.Add(If(series.Name = "Inferred from selection", "delete-inferred", "delete-annotation"))
                    Me.Series.Remove(series)
                Case "get_Border"
                    Return Reply(Proxy(Of InteropExcel.Border)(
                        Function(native, borderCall)
                            series.Line = CType(borderCall.Args(0), InteropExcel.XlLineStyle)
                            Return Reply()
                        End Function))
                Case "Points"
                    Dim formula As String = Nothing
                    Return Reply(Proxy(Of InteropExcel.Point)(
                        Function(native, pointCall)
                            If pointCall.MethodName <> "get_DataLabel" Then Return Nothing
                            Return Reply(Proxy(Of InteropExcel.DataLabel)(
                                Function(labelType, labelCall)
                                    Select Case labelCall.MethodName
                                        Case "set_Formula"
                                            formula = CStr(labelCall.Args(0))
                                            Labels.Add(formula)
                                            Return Reply()
                                        Case "set_Position"
                                            LabelPositions.Add(CType(labelCall.Args(0), InteropExcel.XlDataLabelPosition))
                                            Return Reply()
                                        Case "get_Text"
                                            Events.Add("verify-label")
                                            Dim cell = SpreadsheetRangeAddress.Parse(formula.Substring(formula.LastIndexOf("!"c) + 1))
                                            Dim caption = CStr(Written(Tuple.Create(cell.StartRow, cell.StartColumn)))
                                            Return Reply(If(acceptLabels, caption, "Excel returned an unlinked caption"))
                                        Case Else : Return Nothing
                                    End Select
                                End Function))
                        End Function))
                Case Else : Return Nothing
            End Select
            Return Reply()
        End Function
    End Class
End Class
