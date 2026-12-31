Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

Public Class UiManova
    Private ReadOnly reportSession As New WorksheetReportSession
    Private request As CancellationTokenSource
    Private inputRevision As Long
    Private projectionRevision As Long
    Private loading As Boolean = True
    Private columnsFor As String
    Private retained As ManovaResult
    Private retainedRanges As InteropExcel.Range()
    Private retainedInput As SpreadsheetRangeData
    Private ReadOnly ownedDrawings As New List(Of Action)
    Private drawingFailed As Boolean
    Private inputDisclosure As String
    Private reportSummary As String
    Private projectedRevision As Long = -1
    Friend Property InputConsent As Func(Of String, Boolean)
    Friend Property ExtractConsent As Func(Of String, Boolean)
    Friend Property OverwriteConsent As Func(Of Boolean)
    Friend Property BeforeFitEvaluation As Action
    Friend Property AfterSourceVerification As Action
    Friend Property AfterPublish As Action(Of WriteResult)

    Public Sub New()
        InitializeComponent()
        Tag = HelpTopic.Manova
        Me.WireHelp(btnHelp)
        inputRange.ExcelConnector = AppGlobals.app
        outputRange.ExcelConnector = AppGlobals.app
        cboDesign.Items.AddRange({"One-way", "Two-way crossed (A × B)", "Two-way additive (A + B)"})
        cboSS.Items.AddRange({"Type I", "Type II", "Type III"})
        cboPrimary.Items.AddRange({"Pillai", "Wilks", "Hotelling–Lawley", "Roy"})
        cboAdjustment.Items.AddRange({"Holm", "Bonferroni", "Unadjusted"})
        cboDestination.Items.AddRange({"Output range", "New worksheet", "New workbook"})
        RestoreDefaults()
        Me.AcceptButton = btnCompute
        Me.CancelButton = btnCancel
    End Sub

    Private Sub RestoreDefaults()
        loading = True
        Try
            ClearColumns()
            chkHeadings.Checked = True
            chkSkip.Checked = True
            cboDesign.SelectedIndex = 0
            cboSS.SelectedIndex = 2
            cboPrimary.SelectedIndex = 0
            cboAdjustment.SelectedIndex = 0
            cboDestination.SelectedIndex = 1
            chkRepeated.Checked = False
            chkResponse.Checked = True
            chkPairs.Checked = True
            For Each check In {chkMarginal, chkCells, chkTukey, chkDiagnostics, chkDiagnosticCharts, chkCovariance, chkRows, chkMeans, chkIntervals, chkObserved, chkSwap}
                check.Checked = False
            Next
            chkCanonical.Checked = False
            chkHe.Checked = False
            numPlotX.Value = 1D
            numPlotY.Value = 2D
            numDiagnosticX.Value = 1D
            numDiagnosticY.Value = 2D
            txtAlpha.Text = 0.05.ToString("R", CultureInfo.CurrentCulture)
            txtContrasts.Clear()
        Finally
            loading = False
        End Try
        SetAvailability()
        InvalidateFit()
    End Sub

    Private Sub ResetClick(sender As Object, e As Global.System.EventArgs) Handles btnReset.Click
        RestoreDefaults()
        tabs.SelectedTab = tabInput
    End Sub

    Private Sub ClearColumns()
        columnsFor = Nothing
        For Each role In {cboA, cboB, cboLabel}
            role.Items.Clear()
        Next
        lstAvailable.Items.Clear()
        lstResponses.Items.Clear()
    End Sub

    Private Sub LoadColumns(sender As Object, e As Global.System.EventArgs) Handles btnReadColumns.Click
        If request IsNot Nothing Then Return
        Try
            Dim range = inputRange.ResolveInputRange()
            Dim areas = SelectedAreas(range)
            loading = True
            Try
                ClearColumns()
                cboLabel.Items.Add("(Worksheet row)")
                Using WindowsWorksheetIo.BeginCommand()
                    Dim index = 0
                    For Each area In areas
                        Dim shape = ExcelDnaSharedApplicationAdapter.ToRangeReference(area)
                        Dim headings = If(chkHeadings.Checked, ExcelDnaSharedApplicationAdapter.ReadHeadingPrefix(area), Nothing)
                        For i = 0 To shape.ColumnCount - 1
                            Dim letter = SpreadsheetRangeAddress.ColumnLetters(shape.StartColumn + i)
                            Dim label = ""
                            If headings IsNot Nothing AndAlso i < headings.Count Then
                                Dim cell = headings(i)
                                If cell.Kind = SpreadsheetCellKind.Text Then label = cell.TextValue
                                If cell.Kind = SpreadsheetCellKind.Number Then label = cell.NumberValue.ToString("R", CultureInfo.CurrentCulture)
                            End If
                            Dim column As New ColumnChoice(index, If(String.IsNullOrWhiteSpace(label), letter, $"{letter} — {label}"))
                            For Each role In {cboA, cboB, cboLabel}
                                role.Items.Add(column)
                            Next
                            lstAvailable.Items.Add(column)
                            index += 1
                        Next
                    Next
                End Using
                cboLabel.SelectedIndex = 0
                columnsFor = inputRange.InputAddress()
            Finally
                loading = False
            End Try
            InvalidateFit()
            txtSummary.Text = $"{lstAvailable.Items.Count} worksheet columns. Choose factors. Select responses with Ctrl or Shift, then click Add."
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is Runtime.InteropServices.COMException
            ShowFailure("load-columns", ex)
        End Try
    End Sub

    Private Shared Function SelectedAreas(range As InteropExcel.Range) As InteropExcel.Range()
        If range.Areas.Count = 1 Then Return {range}
        Dim areas = range.Areas.Cast(Of InteropExcel.Range)().OrderBy(Function(area) area.Column).ToArray()
        If areas.Any(Function(area) area.Columns.Count <> 1 OrElse area.Row <> areas(0).Row OrElse area.Rows.Count <> areas(0).Rows.Count) Then
            Throw New ArgumentException("Select one rectangle or separate columns with the same worksheet rows.")
        End If
        Return areas.GroupBy(Function(area) area.Column).Select(Function(group) group.First()).ToArray()
    End Function

    Private Sub AddResponse(sender As Object, e As Global.System.EventArgs) Handles btnAdd.Click
        ' MultiExtended enumerates in worksheet order. Keep any manually ordered responses first.
        Dim additions = lstAvailable.SelectedItems.Cast(Of ColumnChoice)().
            Where(Function(item) Not lstResponses.Items.Contains(item)).ToArray()
        If additions.Length = 0 Then Return
        For Each choice In additions
            lstResponses.Items.Add(choice)
        Next
        lstAvailable.ClearSelected()
        lstResponses.SelectedItem = additions.Last()
        InvalidateFit()
    End Sub

    Private Sub RemoveResponse(sender As Object, e As Global.System.EventArgs) Handles btnRemove.Click
        If lstResponses.SelectedIndex < 0 Then Return
        lstResponses.Items.RemoveAt(lstResponses.SelectedIndex)
        InvalidateFit()
    End Sub

    Private Sub MoveResponse(sender As Object, e As Global.System.EventArgs) Handles btnUp.Click, btnDown.Click
        Dim index = lstResponses.SelectedIndex
        Dim nextIndex = index + If(sender Is btnUp, -1, 1)
        If index < 0 OrElse nextIndex < 0 OrElse nextIndex >= lstResponses.Items.Count Then Return
        Dim item = lstResponses.Items(index)
        lstResponses.Items.RemoveAt(index)
        lstResponses.Items.Insert(nextIndex, item)
        lstResponses.SelectedIndex = nextIndex
        InvalidateFit()
    End Sub

    Private Sub HeadersChanged(sender As Object, e As Global.System.EventArgs) Handles chkHeadings.CheckedChanged
        If loading Then Return
        loading = True
        Try
            ClearColumns()
        Finally
            loading = False
        End Try
        InvalidateFit()
    End Sub

    Private Sub ModelChanged(sender As Object, e As Global.System.EventArgs) Handles cboA.SelectedIndexChanged, cboB.SelectedIndexChanged,
        cboLabel.SelectedIndexChanged, chkSkip.CheckedChanged, cboDesign.SelectedIndexChanged, chkRepeated.CheckedChanged
        If loading Then Return
        loading = True
        Try
            If sender Is cboA OrElse sender Is cboB OrElse sender Is cboDesign OrElse sender Is chkRepeated Then
                If sender IsNot cboDesign OrElse cboDesign.SelectedIndex = CInt(ManovaDesign.OneWay) OrElse Not cboB.Enabled Then
                    txtContrasts.Clear()
                End If
            End If
            SetAvailability()
            If sender Is cboDesign OrElse sender Is chkRepeated Then
                For Each optionControl In {chkMarginal, chkCells, chkObserved, chkTukey, chkSwap, chkIntervals}
                    If Not optionControl.Enabled Then optionControl.Checked = False
                Next
                Dim width = lstResponses.Items.Count - If(chkRepeated.Checked, 1, 0)
                If numPlotX.Value > width OrElse numPlotY.Value > width OrElse numPlotX.Value = numPlotY.Value Then
                    numPlotX.Value = 1D
                    numPlotY.Value = 2D
                End If
            End If
        Finally
            loading = False
        End Try
        InvalidateFit()
    End Sub

    Private Sub ProjectionChanged(sender As Object, e As Global.System.EventArgs) Handles cboSS.SelectedIndexChanged, cboPrimary.SelectedIndexChanged,
        cboAdjustment.SelectedIndexChanged, txtAlpha.TextChanged, txtContrasts.TextChanged, chkResponse.CheckedChanged,
        chkPairs.CheckedChanged, chkMarginal.CheckedChanged, chkCells.CheckedChanged, chkTukey.CheckedChanged,
        chkDiagnostics.CheckedChanged, chkCovariance.CheckedChanged, chkRows.CheckedChanged, chkMeans.CheckedChanged,
        chkIntervals.CheckedChanged, chkObserved.CheckedChanged, chkSwap.CheckedChanged, chkCanonical.CheckedChanged,
        chkHe.CheckedChanged, cboPlotEffect.SelectedIndexChanged, numPlotX.ValueChanged, numPlotY.ValueChanged,
        chkDiagnosticCharts.CheckedChanged, numDiagnosticX.ValueChanged, numDiagnosticY.ValueChanged
        If loading Then Return
        projectionRevision += 1
        request?.Cancel()
    End Sub

    Private Sub DestinationChanged(sender As Object, e As Global.System.EventArgs) Handles cboDestination.SelectedIndexChanged
        outputRange.Enabled = cboDestination.SelectedIndex = 0
    End Sub

    Private Sub SetAvailability()
        Dim two = cboDesign.SelectedIndex > 0
        cboB.Enabled = two
        chkMarginal.Enabled = two AndAlso Not chkRepeated.Checked
        chkCells.Enabled = cboDesign.SelectedIndex = CInt(ManovaDesign.Crossed) AndAlso Not chkRepeated.Checked
        chkTukey.Enabled = cboDesign.SelectedIndex <> CInt(ManovaDesign.Additive) AndAlso Not chkRepeated.Checked
        chkTukey.Text = If(chkTukey.Enabled, "Tukey–Kramer per-response all-pair tests",
                           "Tukey–Kramer requires an ordinary one-way or complete crossed model")
        txtContrasts.Enabled = Not chkRepeated.Checked
        chkObserved.Enabled = two
        chkIntervals.Enabled = Not chkRepeated.Checked
        chkSwap.Enabled = two AndAlso Not chkRepeated.Checked
        lblResponses.Text = If(chkRepeated.Checked, "Occasions in measurement order", "Responses in selected order")
        Dim previous = cboPlotEffect.SelectedItem, original = loading
        loading = True
        Try
            cboPlotEffect.Items.Clear()
            If chkRepeated.Checked Then
                cboPlotEffect.Items.AddRange(If(two,
                    If(cboDesign.SelectedIndex = 1, {"Occasion", "Occasion:A", "Occasion:B", "Occasion:A:B"}, {"Occasion", "Occasion:A", "Occasion:B"}),
                    {"Occasion", "Occasion:A"}))
            Else
                cboPlotEffect.Items.AddRange(If(two, If(cboDesign.SelectedIndex = 1, {"A", "B", "A:B"}, {"A", "B"}), {"A"}))
            End If
            If previous IsNot Nothing AndAlso cboPlotEffect.Items.Contains(previous) Then
                cboPlotEffect.SelectedItem = previous
            Else
                cboPlotEffect.SelectedIndex = 0
            End If
        Finally
            loading = original
        End Try
    End Sub

    Private Sub InvalidateFit()
        inputRevision += 1
        request?.Cancel()
        retained = Nothing
        retainedRanges = Nothing
        retainedInput = Nothing
        reportSession.Dispose()
        reportSummary = Nothing
        txtSummary.Clear()
    End Sub

    Private Shared Function ColumnIndex(control As ComboBox) As Integer
        Dim column = TryCast(control.SelectedItem, ColumnChoice)
        Return If(column Is Nothing, -1, column.Index)
    End Function

    Private Function Snapshot(alpha As Double) As ManovaOptions
        Dim flags = ManovaOutput.None
        Dim choices = {chkResponse, chkPairs, chkMarginal, chkCells, chkCovariance, chkRows, chkDiagnostics, chkMeans,
                       chkIntervals, chkObserved, chkSwap, chkTukey, chkCanonical, chkHe, chkDiagnosticCharts}
        For i = 0 To choices.Length - 1
            If choices(i).Enabled AndAlso choices(i).Checked Then flags = flags Or CType(1 << i, ManovaOutput)
        Next
        Return New ManovaOptions(ColumnIndex(cboA), lstResponses.Items.Cast(Of ColumnChoice)().Select(Function(column) column.Index),
            ColumnIndex(cboB), CType(cboDesign.SelectedIndex, ManovaDesign), chkRepeated.Checked, chkHeadings.Checked,
            chkSkip.Checked, ColumnIndex(cboLabel), CType(cboSS.SelectedIndex, ManovaSumsOfSquares), alpha,
            CType(cboPrimary.SelectedIndex, ManovaCriterion), CType(cboAdjustment.SelectedIndex, ManovaAdjustment),
            flags, If(txtContrasts.Enabled, txtContrasts.Text, ""), CultureInfo.CurrentCulture.Name,
            cboPlotEffect.Text, CInt(numPlotX.Value) - 1, CInt(numPlotY.Value) - 1,
            CInt(numDiagnosticX.Value) - 1, CInt(numDiagnosticY.Value) - 1)
    End Function

    Private Sub ComputeClick(sender As Object, e As Global.System.EventArgs) Handles btnCompute.Click
        WindowsCompetingRiskWorkflow.StartOnFormThread(Me, AddressOf RunManova)
    End Sub

    Private Async Sub RunManova()
        If request IsNot Nothing Then Return
        request = New CancellationTokenSource()
        Dim token = request.Token
        btnCompute.Enabled = False
        Dim stage = "columns"
        Try
            If columnsFor Is Nothing OrElse columnsFor <> inputRange.InputAddress() Then
                ShowInputError("manova.columns", "Load the worksheet columns and choose the roles.")
                Return
            End If
            stage = "options"
            Dim alpha = AncovaOptions.ParseNumber(txtAlpha.Text, CultureInfo.CurrentCulture.Name)
            If Not alpha.HasValue OrElse alpha.Value <= 0 OrElse alpha.Value >= 1 Then
                ShowInputError("manova.alpha", "Enter a finite alpha greater than 0 and less than 1.")
                Return
            End If
            Dim options = Snapshot(alpha.Value)
            Dim currentInput = inputRevision, currentProjection = projectionRevision
            If retained IsNot Nothing AndAlso reportSession.CanReplay() Then
                stage = "source-check"
                VerifyRetainedInput(token)
                If projectedRevision <> currentProjection Then
                    stage = "projection"
                    Dim previous = retained
                    Dim projection = Await Task.Run(Function() ManovaApplicationService.Project(previous, options, token), token)
                    token.ThrowIfCancellationRequested()
                    Complete(projection, options, currentProjection)
                End If
            Else
                stage = "input"
                Dim acquired As SpreadsheetRangeData
                Dim disclosure As String
                Dim ranges As InteropExcel.Range() = Nothing
                Using WindowsWorksheetIo.BeginCommand(InputConsent)
                    reportSession.Begin({inputRange}, Function() Not IsDisposed AndAlso inputRevision = currentInput)
                    acquired = ReadInput(token, ranges)
                    disclosure = WindowsWorksheetIo.InputDisclosure()
                End Using
                ' Evaluate validates roles, rows and contrasts before fitting the same snapshot.
                stage = "analysis"
                Dim before = BeforeFitEvaluation
                Dim result = Await Task.Run(Function()
                                                before?.Invoke()
                                                Return ManovaApplicationService.Evaluate(acquired, options, False, token)
                                            End Function, token)
                token.ThrowIfCancellationRequested()
                reportSession.EnsureCurrent()
                If result.Validation.HasErrors Then
                    ShowValidation(result.Validation)
                    Return
                End If
                retained = result
                retainedRanges = ranges
                retainedInput = acquired
                inputDisclosure = disclosure
                Complete(result.Output, options, currentProjection)
            End If
            stage = "output"
            txtSummary.Text = reportSummary
            Publish()
        Catch ex As OperationCanceledException
            If Not IsDisposed Then txtSummary.Text = "Operation cancelled."
        Catch ex As SpreadsheetInputValidationException
            ShowValidation(ex.Report)
        Catch ex As Exception
            ShowFailure(stage, ex)
        Finally
            request.Dispose()
            request = Nothing
            If Not IsDisposed Then btnCompute.Enabled = True
        End Try
    End Sub

    Private Shared Sub LogIssue(detail As String)
        ' Issue text may include worksheet values or headings. Log only codes and coordinates.
        Try
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger.Warn("MANOVA " & detail)
        Catch ex As Exception
            ' A logging failure must not hide validation feedback or interrupt publication.
            System.Diagnostics.Debug.WriteLine("MANOVA diagnostic logger unavailable.")
        End Try
    End Sub

    Private Sub ShowInputError(code As String, message As String)
        Dim issue As New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, "input")
        ShowValidation(New SpreadsheetValidationReport({issue}))
    End Sub

    Private Shared Function IssueLocation(issue As SpreadsheetValidationIssue) As String
        Dim location = If(issue.WorksheetRow > 0, $" (row {issue.WorksheetRow})", "")
        If issue.WorksheetColumn > 0 Then location &= $" (column {SpreadsheetRangeAddress.ColumnLetters(issue.WorksheetColumn)})"
        Return location
    End Function

    Private Sub ShowValidation(report As SpreadsheetValidationReport)
        ' Keep all messages on screen but avoid a synchronous file flush for every bad cell.
        For Each group In report.Issues.GroupBy(Function(item) item.Code)
            Dim issue = group.First()
            Dim location = If(issue.Code = "manova.planned",
                              $" (contrast row {issue.SelectedRow}, column {issue.SelectedColumn})", IssueLocation(issue))
            LogIssue($"{issue.Severity} {issue.Code}{location} count={group.Count()}")
        Next
        If IsDisposed Then Return
        txtSummary.Text = String.Join(Environment.NewLine, report.Issues.Select(Function(item) item.Message & IssueLocation(item)))
        tabs.SelectedTab = tabInput
    End Sub

    Private Sub ShowFailure(stage As String, failure As Exception)
        Dim fault = UserFaultMapper.FromException(failure)
        LogIssue($"{stage} {fault.Code} {failure.GetType().Name}")
        If IsDisposed Then Return
        Dim known = TypeOf failure Is ArgumentException OrElse TypeOf failure Is InvalidOperationException OrElse
                    TypeOf failure Is Runtime.InteropServices.COMException
        txtSummary.Text = If(known, failure.Message, fault.Summary & " " & fault.Action)
        tabs.SelectedTab = tabInput
    End Sub

    Private Function ReadInput(token As CancellationToken, ByRef ranges As InteropExcel.Range()) As SpreadsheetRangeData
        ranges = SelectedAreas(inputRange.ResolveInputRange())
        Dim sheet = DirectCast(ranges(0).Worksheet, InteropExcel.Worksheet)
        If ranges(0).Row = 1 AndAlso ranges(0).Rows.Count = sheet.Rows.Count Then
            Dim bottom = Math.Max(1, ranges.Max(Function(area) ExcelDnaDataImporter.LastOccupiedRow(area)))
            ranges = ranges.Select(Function(area) sheet.Range(ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(
                1, area.Column, bottom, area.Columns.Count))).ToArray()
        End If
        If ranges.Length = 1 Then Return ExcelDnaSharedApplicationAdapter.ToRangeData(ranges(0), InputSizeLimits.NativeWorksheet, token)
        Dim capture = WindowsCompetingRiskWorkflow.Capture(ranges, 0, token, runInput:=WindowsWorksheetIo.Capture().Input)
        WindowsWorksheetIo.ConfirmInput(capture.InputWarning)
        Return Align(capture.Data.Ranges)
    End Function

    Private Sub VerifyRetainedInput(token As CancellationToken)
        Dim current As SpreadsheetRangeData
        Dim ranges As InteropExcel.Range() = Nothing
        ' This read verifies the already accepted prefix. A changed snapshot cannot
        ' authorize another fit or a write, and the normal acquisition asks for consent again.
        Using WindowsWorksheetIo.BeginCommand(Function(message) True)
            current = ReadInput(token, ranges)
        End Using
        If Not WindowsCompetingRiskWorkflow.SameArea(retainedInput, current) Then
            InvalidateFit()
            Throw New InvalidOperationException("The selected source cells changed. Recompute the MANOVA before writing results.")
        End If
        AfterSourceVerification?.Invoke()
    End Sub

    Private Shared Function Align(ranges As IReadOnlyList(Of SpreadsheetRangeData)) As SpreadsheetRangeData
        Dim first = ranges.Min(Function(range) range.StartRow)
        Dim last = ranges.Max(Function(range) range.StartRow + range.RowCount - 1)
        Dim left = ranges.Min(Function(range) range.StartColumn)
        Dim source = ranges(0)
        ' The packed columns keep their physical identities. Their source is an area
        ' list rather than the bounding rectangle, which may contain unselected columns.
        Dim result As New SpreadsheetRangeData With {
            .Address = String.Join(", ", ranges.Select(Function(area) area.QualifiedAddress)),
            .AddressDialect = SpreadsheetAddressDialect.HostNative,
            .WorkbookName = source.WorkbookName, .WorkbookId = source.WorkbookId, .WorksheetName = source.WorksheetName,
            .WorksheetId = source.WorksheetId, .DateSystem = source.DateSystem, .DateSerialOrigin = source.DateSerialOrigin,
            .StartRow = first, .StartColumn = left, .RowCount = last - first + 1,
            .ColumnCount = ranges.Count, .LinearModelPhysicalColumns = ranges.Select(Function(range) range.StartColumn).ToArray()}
        For row = first To last
            Dim physicalRow = row
            result.Rows.Add(ranges.Select(Function(area)
                                              Dim index = physicalRow - area.StartRow
                                              Return If(index >= 0 AndAlso index < area.RowCount, area.Rows(index)(0), SpreadsheetCellValue.BlankCell())
                                          End Function).ToList())
        Next
        Return result
    End Function

    Private Sub Complete(output As OutputDocument, options As ManovaOptions, version As Long)
        Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
        Dim document = AncovaChartExcel.Prepare(output, drawings, AddressOf ownedDrawings.Add, Sub() drawingFailed = True)
        reportSession.Complete(document, inputDisclosure, options.Alpha, drawings)
        projectedRevision = version
        reportSummary = If(String.IsNullOrEmpty(inputDisclosure), "", inputDisclosure & Environment.NewLine) & Summarize(output)
        Dim notes = output.Artifacts.OfType(Of OutputDiagnosticArtifact)().ToArray()
        If notes.Length > 0 Then tabs.SelectedTab = tabInput
        For Each note In notes
            LogIssue($"{note.Severity} {note.Code}")
        Next
    End Sub

    Private Sub Publish()
        ownedDrawings.Clear()
        drawingFailed = False
        Dim finished = False
        Dim confirmExtract = ExtractConsent
        Dim confirmOverwrite = If(OverwriteConsent, AddressOf StatisticalOutputSession.ConfirmOverwriteOutput)
        Try
            reportSession.Publish(Me, outputRange, Function() cboDestination.SelectedIndex,
                verify:=Sub() request.Token.ThrowIfCancellationRequested(), newWorksheetBook:=inputRange.ExcelWorkBook,
                sourceRanges:=retainedRanges,
                previewConsent:=Function(message As String) ConfirmPublication(
                    Function() If(confirmExtract Is Nothing, StatisticalOutputSession.ConfirmWorksheetOutput(Me, message), confirmExtract(message))),
                overwriteConsent:=Function() ConfirmPublication(confirmOverwrite),
                observeWrite:=AfterPublish,
                reportNotice:=Sub(message)
                                  LogIssue("output worksheet-notice")
                                  txtSummary.AppendText(Environment.NewLine & message)
                                  tabs.SelectedTab = tabInput
                              End Sub)
            finished = True
        Finally
            If drawingFailed OrElse Not finished OrElse request.IsCancellationRequested Then
                RollbackDrawings()
            End If
            ownedDrawings.Clear()
        End Try
    End Sub

    Private Function ConfirmPublication(confirm As Func(Of Boolean)) As Boolean
        If Not confirm() Then Return False
        VerifyRetainedInput(request.Token)
        Return True
    End Function

    Private Sub RollbackDrawings()
        If ownedDrawings.Count = 0 Then Return
        Dim cleanupFailed = False
        For i = ownedDrawings.Count - 1 To 0 Step -1
            Try
                ownedDrawings(i).Invoke()
            Catch ex As Exception
                cleanupFailed = True
                StatisticalPlotExcel.ReportCleanupFailure(ex, Nothing)
            End Try
        Next
        If Not IsDisposed Then
            txtSummary.AppendText(Environment.NewLine & If(cleanupFailed,
                "Chart cleanup could not be confirmed. Written worksheet cells may remain.",
                "Drawings created by this attempt were removed. Written worksheet cells remain."))
        End If
    End Sub

    Private Shared Function Summarize(output As OutputDocument) As String
        Dim lines = output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Select(Function(note) note.Message).ToList()
        For Each item In output.Artifacts
            Dim table = TryCast(item, OutputTableArtifact)
            If table Is Nothing OrElse Not {"table-manova-primary", "table-manova-model", "table-manova-counts", "table-manova-contrast-template"}.Contains(table.Id) Then Continue For
            For i = 0 To table.RowCount - 1
                Dim row = i
                lines.Add(String.Join(Convert.ToChar(9).ToString(), Enumerable.Range(0, table.ColumnCount).
                    Select(Function(col) Convert.ToString(table.Model.Values(row, col), CultureInfo.CurrentCulture))))
            Next
        Next
        Return String.Join(Environment.NewLine, lines)
    End Function

    Private Sub CloseOrCancel(sender As Object, e As Global.System.EventArgs) Handles btnCancel.Click
        If request Is Nothing Then
            Close()
        Else
            request.Cancel()
        End If
    End Sub

    Private Sub Retire(sender As Object, e As Global.System.EventArgs) Handles Me.Disposed
        request?.Cancel()
        reportSession.Dispose()
    End Sub

    Private NotInheritable Class ColumnChoice
        Friend Sub New(index As Integer, label As String)
            Me.Index = index
            Me.Label = label
        End Sub
        Friend ReadOnly Index As Integer
        Private ReadOnly Label As String
        Public Overrides Function ToString() As String
            Return Label
        End Function
    End Class
End Class
