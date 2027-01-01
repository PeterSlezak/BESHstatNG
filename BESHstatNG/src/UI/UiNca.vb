Option Explicit On
Option Strict On

Imports System
Imports System.ComponentModel
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.Nca
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.Nca
Imports InteropExcel = Microsoft.Office.Interop.Excel

Partial Friend Class UiNca
    Private Const PreviewPageRows As Integer = 100
    Private ReadOnly captions As New ComponentResourceManager(GetType(UiNca))
    Private ReadOnly roleControls As NumericUpDown()
    Private active As CancellationTokenSource
    Private source As WindowsNcaSource
    Private validation As NcaValidation
    Private retained As OutputDocument
    Private artifacts As OutputArtifact() = Array.Empty(Of OutputArtifact)()
    Private pageStart As Integer
    Private updating As Boolean

    Public Sub New(topic As Integer)
        InitializeComponent()
        Tag = topic
        ObservationRange.ExcelConnector = AppGlobals.app
        OutputRange.ExcelConnector = AppGlobals.app
        roleControls = {TimeColumn, ConcentrationColumn, SubjectColumn, PeriodColumn, TreatmentColumn, AnalyteColumn,
            SequenceColumn, EventColumn, DoseColumn, DoseTimeColumn, DurationColumn, RateColumn, TerminalColumn}
        Route.Items.AddRange({Caption("Extravascular"), Caption("Bolus"), Caption("Infusion")})
        Integration.Items.AddRange({Caption("Linear"), Caption("LogLinear"), Caption("LinearUpLogDown")})
        Origin.Items.AddRange({Caption("DefaultOrigin"), Caption("Supplied"), Caption("BackExtrapolated"), Caption("FirstSample")})
        TimeUnit.Items.AddRange({"h", "min", "s", "d"})
        ConcentrationUnit.Items.AddRange({"mg/L", "µg/mL", "ng/mL", "g/L", "µg/L"})
        DoseUnit.Items.AddRange({"mg", "g", "µg"})

        For Each optionBox In {Route, Integration, Origin, TimeUnit, ConcentrationUnit, DoseUnit}
            AddHandler optionBox.SelectedIndexChanged, AddressOf InputChanged
        Next
        For Each check In {HasHeader, Keyed, ManualTerminal}
            AddHandler check.CheckedChanged, AddressOf InputChanged
        Next
        For Each field In {Dose, DoseTime, InfusionDuration, InfusionRate, SuppliedC0, Lloq, Cutoff, PartialStart, PartialEnd}
            AddHandler field.TextChanged, AddressOf InputChanged
        Next
        For Each role In roleControls
            AddHandler role.ValueChanged, AddressOf InputChanged
        Next
        AddHandler ObservationRange.Changed, AddressOf InputChanged
        AddHandler ExistingSheet.CheckedChanged, Sub(sender, args) OutputRange.Enabled = ExistingSheet.Checked
        AddHandler Artifact.SelectedIndexChanged, Sub(sender, args)
                                                      pageStart = 0
                                                      RenderPage()
                                                  End Sub
        AddHandler PreviousPage.Click, Sub(sender, args) MovePage(-PreviewPageRows)
        AddHandler NextPage.Click, Sub(sender, args) MovePage(PreviewPageRows)
        AddHandler PreviewGrid.CellValueNeeded, AddressOf ReadPreviewCell
        AddHandler ValidateButton.Click, AddressOf ValidateInputs
        AddHandler RunButton.Click, AddressOf RunAnalysis
        AddHandler PublishButton.Click, AddressOf Publish
        AddHandler CancelOperationButton.Click, Sub(sender, args) active?.Cancel()
        AddHandler ResetButton.Click, Sub(sender, args) Reset()
        AddHandler Disposed, Sub(sender, args) active?.Cancel()
        Me.WireHelp(HelpButtonControl)
        Reset()
    End Sub

    Private Function Caption(key As String) As String
        Return captions.GetString(key)
    End Function

    Private ReadOnly Property Slovak As Boolean
        Get
            Return String.Equals(CultureInfo.CurrentUICulture.TwoLetterISOLanguageName, "sk", StringComparison.OrdinalIgnoreCase)
        End Get
    End Property

    Private Sub Reset()
        updating = True
        Try
            ObservationRange.Address = String.Empty
            OutputRange.Address = String.Empty
            HasHeader.Checked = False
            Keyed.Checked = False
            ManualTerminal.Checked = False
            For index = 0 To roleControls.Length - 1
                roleControls(index).Value = If(index < 2, index + 1, 0)
            Next
            For Each field In {Dose, DoseTime, InfusionDuration, InfusionRate, SuppliedC0, Lloq, Cutoff, PartialStart, PartialEnd}
                field.Clear()
            Next
            Route.SelectedIndex = 0
            Integration.SelectedIndex = 2
            Origin.SelectedIndex = 0
            TimeUnit.SelectedIndex = 0
            ConcentrationUnit.SelectedIndex = 0
            DoseUnit.SelectedIndex = 0
            NewSheet.Checked = True
            OutputRange.Enabled = False
            WorkflowTabs.SelectedTab = InputPage
        Finally
            updating = False
        End Try
        InvalidateValidation()
        UpdateOptionAvailability()
    End Sub

    Private Sub InputChanged(sender As Object, args As Global.System.EventArgs)
        If updating Then Return
        InvalidateValidation()
        UpdateOptionAvailability()
    End Sub

    Private Sub InvalidateValidation()
        active?.Cancel()
        source = Nothing
        validation = Nothing
        retained = Nothing
        ShowDocument(Nothing)
        StatusLabel.Text = Caption("NeedsValidation")
        UpdateButtons()
    End Sub

    Private Sub UpdateOptionAvailability()
        For Each role In {SubjectColumn, PeriodColumn, TreatmentColumn, AnalyteColumn, SequenceColumn}
            role.Enabled = Keyed.Checked
        Next
        Origin.Enabled = Route.SelectedIndex = CInt(NcaRoute.Bolus)
        SuppliedC0.Enabled = Origin.Enabled AndAlso Origin.SelectedIndex = CInt(NcaOrigin.Supplied)
        InfusionDuration.Enabled = Route.SelectedIndex = CInt(NcaRoute.Infusion)
        InfusionRate.Enabled = InfusionDuration.Enabled
        DurationColumn.Enabled = InfusionDuration.Enabled
        RateColumn.Enabled = InfusionDuration.Enabled
        TerminalColumn.Enabled = ManualTerminal.Checked
    End Sub

    Private Shared Function Position(role As NumericUpDown) As Integer
        Return If(role.Enabled, Decimal.ToInt32(role.Value), 0)
    End Function

    Private Function Quantity(field As TextBox, label As Label) As Double?
        If Not field.Enabled OrElse String.IsNullOrWhiteSpace(field.Text) Then Return Nothing
        Dim amount As Double
        If Not Double.TryParse(field.Text, NumberStyles.Float, CultureInfo.CurrentCulture, amount) OrElse
            Double.IsNaN(amount) OrElse Double.IsInfinity(amount) Then
            Throw New ArgumentException(String.Format(CultureInfo.CurrentCulture, Caption("InvalidQuantity"), label.Text))
        End If
        Return amount
    End Function

    Private Function Options() As NcaWorksheetOptions
        Return New NcaWorksheetOptions With {
            .Route = CType(Route.SelectedIndex, NcaRoute), .Integration = CType(Integration.SelectedIndex, NcaIntegration),
            .Origin = If(Origin.Enabled, CType(Origin.SelectedIndex, NcaOrigin), NcaOrigin.Default),
            .TimeUnit = DirectCast(TimeUnit.SelectedItem, String),
            .ConcentrationUnit = DirectCast(ConcentrationUnit.SelectedItem, String).Replace("µ"c, "u"c),
            .DoseUnit = DirectCast(DoseUnit.SelectedItem, String).Replace("µ"c, "u"c),
            .Dose = Quantity(Dose, DoseLabel), .DoseTime = Quantity(DoseTime, DoseTimeLabel),
            .InfusionDuration = Quantity(InfusionDuration, InfusionDurationLabel), .InfusionRate = Quantity(InfusionRate, InfusionRateLabel),
            .SuppliedC0 = Quantity(SuppliedC0, SuppliedC0Label), .Lloq = Quantity(Lloq, LloqLabel),
            .Cutoff = Quantity(Cutoff, CutoffLabel), .PartialStart = Quantity(PartialStart, PartialStartLabel),
            .PartialEnd = Quantity(PartialEnd, PartialEndLabel), .Keyed = Keyed.Checked, .ManualTerminal = ManualTerminal.Checked
        }
    End Function

    Private Async Sub ValidateInputs(sender As Object, args As Global.System.EventArgs)
        If active IsNot Nothing Then Return
        InvalidateValidation()
        Try
            Dim settings = Options()
            Dim roles = roleControls.Select(AddressOf Position).ToArray()
            If (settings.Keyed AndAlso roles(2) = 0) OrElse (settings.ManualTerminal AndAlso roles(12) = 0) Then
                Throw New ArgumentException(Caption("RequiredRole"))
            End If
            Dim hasHeadings = HasHeader.Checked
            Dim translate = Slovak
            Dim token = StartOperation("Reading")
            Dim acquired As WindowsNcaSource
            Using WindowsWorksheetIo.BeginCommand()
                Dim selectedRange = ObservationRange.ResolveInputRange()
                Dim check = WindowsInputRanges.CaptureInputContext({ObservationRange})
                acquired = WindowsNcaSource.Acquire(selectedRange, roles, hasHeadings, check, token)
            End Using
            WorkStage("Validating")
            Dim response = Await Task.Run(Function()
                                               Dim validated = NcaWorksheet.Validate(acquired.Input, settings, token)
                                               Return Tuple.Create(validated, NcaWorksheet.ValidationReport(validated, translate))
                                           End Function, token)
            token.ThrowIfCancellationRequested()
            If IsDisposed Then Return
            If acquired.Input.Complete Then acquired.EnsureUnchanged(token)
            source = acquired
            validation = response.Item1
            ShowDocument(response.Item2)
            Dim statusKey = If(validation.Status = "incomplete-capture", "IncompleteCapture",
                               If(validation.CanRun, "ValidationReady", "ValidationStopped"))
            StatusLabel.Text = Caption(statusKey)
            WorkflowTabs.SelectedTab = ReviewPage
        Catch ex As OperationCanceledException
            If Not IsDisposed Then StatusLabel.Text = Caption("Cancelled")
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is COMException
            If Not IsDisposed Then StatusLabel.Text = FaultText(ex)
        Finally
            FinishOperation()
        End Try
    End Sub

    Private Async Sub RunAnalysis(sender As Object, args As Global.System.EventArgs)
        If active IsNot Nothing OrElse validation Is Nothing OrElse Not validation.CanRun Then Return
        Dim captured = source
        Dim verified = validation
        Dim translate = Slovak
        Try
            Dim token = StartOperation("Reading")
            captured.EnsureUnchanged(token)
            WorkStage("Calculating")
            Dim progress As IProgress(Of Tuple(Of Integer, Integer)) = New Progress(Of Tuple(Of Integer, Integer))(
                Sub(counts)
                    If IsDisposed OrElse active Is Nothing OrElse token.IsCancellationRequested Then Return
                    ProgressBarControl.Style = ProgressBarStyle.Blocks
                    ProgressBarControl.Maximum = Math.Max(1, counts.Item2)
                    ProgressBarControl.Value = counts.Item1
                    StatusLabel.Text = String.Format(CultureInfo.CurrentCulture, Caption("ProfilesCompleted"), counts.Item1, counts.Item2)
                End Sub)
            Dim report = Await Task.Run(Function()
                                            Dim result = NcaWorksheet.Run(verified, token,
                                                Sub(completed, total) progress.Report(Tuple.Create(completed, total)))
                                            Return NcaWorksheet.AnalysisReport(result, translate)
                                        End Function, token)
            token.ThrowIfCancellationRequested()
            If IsDisposed Then Return
            captured.EnsureUnchanged(token)
            retained = report
            ShowDocument(retained)
            StatusLabel.Text = Caption("ReportReady")
            WorkflowTabs.SelectedTab = ReviewPage
        Catch ex As OperationCanceledException
            If Not IsDisposed Then StatusLabel.Text = Caption("Cancelled")
        Catch ex As DocumentLifecycleException
            If Not IsDisposed Then
                InvalidateValidation()
                StatusLabel.Text = FaultText(ex)
            End If
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is COMException
            If Not IsDisposed Then StatusLabel.Text = FaultText(ex)
        Finally
            FinishOperation()
        End Try
    End Sub

    Private Sub Publish(sender As Object, args As Global.System.EventArgs)
        If active IsNot Nothing OrElse retained Is Nothing Then Return
        Dim captured = source
        Try
            Dim token = StartOperation("Publishing", permitCancel:=False)
            Dim outcome As WriteResult = Nothing
            Dim disclosure As String = Nothing
            Using WindowsWorksheetIo.BeginCommand()
                captured.Publish(retained,
                    Sub(report, guard)
                        Dim book = DirectCast(DirectCast(captured.Range.Worksheet, InteropExcel.Worksheet).Parent, InteropExcel.Workbook)
                        StatisticalOutputSession.PublishWorksheetReport(Me, report, {ObservationRange}, OutputRange,
                            Function() If(NewBook.Checked, 2, If(NewSheet.Checked, 1, 0)), guard,
                            overwriteConsent:=Function() Confirm(Caption("ConfirmOverwrite")),
                            previewConsent:=Function(message) Confirm(Caption("ConfirmTruncated") & Environment.NewLine & message),
                            newWorksheetBook:=book, sourceRanges:={captured.Range},
                            observeWrite:=Sub(result) outcome = result, reportNotice:=Sub(message) disclosure = message)
                    End Sub, token)
            End Using
            If outcome IsNot Nothing AndAlso outcome.State = OutputWriteState.Completed Then
                StatusLabel.Text = Caption(If(String.IsNullOrWhiteSpace(disclosure), "Published", "PublishedExtract"))
            ElseIf outcome IsNot Nothing AndAlso outcome.State = OutputWriteState.CancelledByUser Then
                StatusLabel.Text = Caption("OutputDenied")
            Else
                StatusLabel.Text = Caption("OutputStopped")
            End If
            If Not String.IsNullOrWhiteSpace(disclosure) Then MessageBox.Show(Me, disclosure, Text, MessageBoxButtons.OK, MessageBoxIcon.Information)
        Catch ex As OperationCanceledException
            StatusLabel.Text = Caption("Cancelled")
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is COMException
            StatusLabel.Text = FaultText(ex)
        Finally
            FinishOperation()
        End Try
    End Sub

    Private Function Confirm(message As String) As Boolean
        Return MessageBox.Show(Me, message, Text, MessageBoxButtons.OKCancel, MessageBoxIcon.Warning) = DialogResult.OK
    End Function

    Private Function FaultText(fault As Exception) As String
        If TypeOf fault Is DocumentLifecycleException Then Return Caption("SourceChanged")
        Dim inputFault = TryCast(fault, SpreadsheetInputValidationException)
        If inputFault IsNot Nothing AndAlso inputFault.Report.Issues.Count > 0 Then
            Select Case inputFault.Report.Issues(0).Code
                Case "input.estimated-bytes" : Return Caption("ByteLimit")
                Case "input.time-budget" : Return Caption("TimeLimit")
            End Select
        End If
        Select Case fault.Message
            Case "nca.windows.roles" : Return Caption("BadRoles")
            Case "nca.windows.bytes" : Return Caption("ByteLimit")
            Case Else : Return fault.Message
        End Select
    End Function

    Private Function StartOperation(stage As String, Optional permitCancel As Boolean = True) As CancellationToken
        active = New CancellationTokenSource()
        InputPage.Enabled = False
        OptionsPage.Enabled = False
        UpdateButtons()
        CancelOperationButton.Enabled = permitCancel
        DestinationBox.Enabled = False
        WorkStage(stage)
        Return active.Token
    End Function

    Private Sub WorkStage(stage As String)
        StatusLabel.Text = Caption(stage)
        ProgressBarControl.Style = ProgressBarStyle.Marquee
        StatusLabel.Update()
    End Sub

    Private Sub FinishOperation()
        active?.Dispose()
        active = Nothing
        If IsDisposed Then Return
        InputPage.Enabled = True
        OptionsPage.Enabled = True
        DestinationBox.Enabled = True
        ProgressBarControl.Style = ProgressBarStyle.Blocks
        ProgressBarControl.Value = 0
        UpdateButtons()
    End Sub

    Private Sub UpdateButtons()
        ValidateButton.Enabled = active Is Nothing
        RunButton.Enabled = active Is Nothing AndAlso validation IsNot Nothing AndAlso validation.CanRun
        PublishButton.Enabled = active Is Nothing AndAlso retained IsNot Nothing
        ResetButton.Enabled = active Is Nothing
        CancelOperationButton.Enabled = active IsNot Nothing
    End Sub

    Private Sub ShowDocument(document As OutputDocument)
        artifacts = If(document Is Nothing, Array.Empty(Of OutputArtifact)(), document.Artifacts.ToArray())
        Artifact.Items.Clear()
        For Each entry In artifacts
            Dim captionText = entry.Caption
            Dim diagnostic = TryCast(entry, OutputDiagnosticArtifact)
            If diagnostic IsNot Nothing Then captionText = diagnostic.Code
            Artifact.Items.Add(If(String.IsNullOrWhiteSpace(captionText), entry.Id, captionText))
        Next
        If artifacts.Length > 0 Then
            Dim groupingFault = Array.FindIndex(artifacts, Function(entry)
                Dim issue = TryCast(entry, OutputDiagnosticArtifact)
                Return issue IsNot Nothing AndAlso issue.Code = "ambiguous-profile-key"
            End Function)
            Artifact.SelectedIndex = Math.Max(0, groupingFault)
        End If
        RenderPage()
    End Sub

    Private Function SelectedArtifact() As OutputArtifact
        Dim index = Artifact.SelectedIndex
        Return If(index >= 0 AndAlso index < artifacts.Length, artifacts(index), Nothing)
    End Function

    Private Sub RenderPage()
        Dim item = SelectedArtifact()
        Dim table = TryCast(item, OutputTableArtifact)
        Dim diagnostic = TryCast(item, OutputDiagnosticArtifact)
        PreviewGrid.Rows.Clear()
        PreviewGrid.Columns.Clear()
        PreviousPage.Enabled = table IsNot Nothing AndAlso pageStart > 0
        NextPage.Enabled = table IsNot Nothing AndAlso pageStart + PreviewPageRows < table.RowCount
        If table Is Nothing Then
            PageStatus.Text = If(diagnostic Is Nothing, String.Empty, diagnostic.Message)
            Return
        End If
        For column = 0 To table.ColumnCount - 1
            Dim name = SpreadsheetRangeAddress.ColumnLetters(column + 1)
            Dim title = If(table.HeaderTopRows > 0, TryCast(table.ValueAt(table.TitleRows, column), String), Nothing)
            PreviewGrid.Columns.Add(New DataGridViewTextBoxColumn With {.Name = name, .HeaderText = If(title, name),
                .SortMode = DataGridViewColumnSortMode.NotSortable, .Width = 115})
        Next
        Dim displayed = Math.Min(PreviewPageRows, table.RowCount - pageStart)
        If table.ColumnCount <> 0 Then PreviewGrid.RowCount = displayed
        PageStatus.Text = String.Format(CultureInfo.CurrentCulture, Caption("PageCount"), pageStart + 1,
                                       pageStart + displayed, table.RowCount)
    End Sub

    Private Sub ReadPreviewCell(sender As Object, args As DataGridViewCellValueEventArgs)
        Dim table = TryCast(SelectedArtifact(), OutputTableArtifact)
        Dim row = pageStart + args.RowIndex
        If table Is Nothing OrElse args.RowIndex < 0 OrElse args.ColumnIndex < 0 OrElse
            row >= table.RowCount OrElse args.ColumnIndex >= table.ColumnCount Then Return
        args.Value = table.ValueAt(row, args.ColumnIndex)
    End Sub

    Private Sub MovePage(offset As Integer)
        pageStart += offset
        RenderPage()
    End Sub
End Class
