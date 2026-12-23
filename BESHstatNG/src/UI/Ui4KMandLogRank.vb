Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.survival, BESHStatNG.survival
Imports Microsoft.Office.Interop.Excel
Imports System.Threading
Imports System.Threading.Tasks

Public Class Ui4KMandLogRank
    Private ReadOnly fittedReport As New WorksheetReportSession()

    Private Sub RetireWorksheetReport(sender As Object, args As Global.System.EventArgs) Handles Me.Disposed
        fittedReport.Dispose()
    End Sub

    Private ReadOnly isAalenJohansen As Boolean
    Private ajCancellation As CancellationTokenSource
    Private ajCloseAfterCancel As Boolean
    Friend ReadOnly AalenJohansenStatusBinding As New CompetingRiskStatusBinding
    Friend Property CompetingRiskWorksheets As CompetingRiskWorksheetBridge

    Sub New(analysis As String, tagn As Integer)
        isAalenJohansen = tagn = HelpTopic.AalenJohansen
        ' This call is required by the designer.
        InitializeComponent()

        Me.RefEdit1_SurvivalTime.ExcelConnector = AppGlobals.app
        Me.RefEdit2_Censor.ExcelConnector = AppGlobals.app
        Me.RefEdit3_GroupID.ExcelConnector = AppGlobals.app
        Me.RefEdit4_StrataID.ExcelConnector = AppGlobals.app
        Me.RefEditOutput.ExcelConnector = AppGlobals.app
        Me.Text = analysis
        Me.Tag = tagn
        Me.spinBtnAlpha.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlpha.Minimum, Me.spinBtnAlpha.Maximum)

        With Me.cbXunits.Items
            .Add("days")
            .Add("weeks")
            .Add("months")
            .Add("years")
        End With
        Me.cbXunits.SelectedIndex = 0

        Me.TabPageAalenJohansen.Enabled = isAalenJohansen
        If isAalenJohansen Then
            Me.AjIdRange.ExcelConnector = AppGlobals.app
            Me.RefEditOutput.ExcelConnector = AppGlobals.app
            WindowsCompetingRiskWorkflow.SetCodeTypes(AjStatusType)
            Me.lblCensor.Text = "Event status"
            Me.lblGroup.Text = "Group ID (Optional)"
            Me.lblStrata.Visible = False
            Me.RefEdit4_StrataID.Visible = False
            Me.TabPage_OptionsLogRank.Parent = Nothing
            Me.TabPage_OptionsKM.Parent = Nothing

        ElseIf Me.Tag = HelpTopic.KaplanMeierPlot Then
            Me.lblGroup.Text = "Group ID (Optional)"
            Me.lblStrata.Visible = False
            Me.RefEdit4_StrataID.Visible = False
            Me.TabPageAalenJohansen.Parent = Nothing

        ElseIf Me.Tag = HelpTopic.LogrankTest Then
            Me.lblGroup.Text = "Group ID"
            Me.TabPageAalenJohansen.Parent = Nothing

        End If
        Me.RefEdit1_SurvivalTime.txtAddress.Select()
        Me.WireHelp(Me.btnHelp)
    End Sub

    Private Sub btCompute_Click(sender As Object, e As System.EventArgs) Handles btCompute.Click
        Using WindowsWorksheetIo.BeginCommand()
            ExecuteWorksheetAnalysis(sender, e)
        End Using
    End Sub

    Private Sub ExecuteWorksheetAnalysis(sender As Object, e As System.EventArgs)
        If isAalenJohansen Then
            If ajCancellation Is Nothing Then
                WindowsCompetingRiskWorkflow.StartOnFormThread(Me, AddressOf RunAalenJohansen)
            Else
                ajCancellation.Cancel()
            End If
            Return
        End If
        Try
            Dim errText As String = String.Empty, data As DataObj
            Dim checkpoint As System.Action = Nothing, hasGroup As Boolean, hasStrata As Boolean

            'Validate Inputs
            If Me.checkInputs() Then Exit Sub

            If fittedReport.CanReplay() Then
                ReplaySurvivalReport()
                Return
            End If
            Dim selected = ReportInputs(Not String.IsNullOrWhiteSpace(Me.RefEdit3_GroupID.Address),
                Me.Tag = HelpTopic.LogrankTest AndAlso Not String.IsNullOrWhiteSpace(Me.RefEdit4_StrataID.Address))
            fittedReport.Begin(Me, selected, {Me.optWorkbook, Me.optWorksheet, Me.optOutputRange},
                {Me.RefEdit1_SurvivalTime, Me.RefEdit2_Censor, Me.RefEdit3_GroupID, Me.RefEdit4_StrataID})
            'Get Data
            data = Me.getData(errText, checkpoint, hasGroup, hasStrata)
            If errText <> String.Empty Then
                MsgBox(errText, vbExclamation)
                Exit Sub
            End If

            If data Is Nothing OrElse data.bZeroValid OrElse data.FinalData Is Nothing Then
                MsgBox("No valid observations", vbExclamation)
                Exit Sub
            End If
            If Me.Tag = HelpTopic.KaplanMeierPlot Then
                Me.RunKM(data, hasGroup, hasStrata, checkpoint)
            ElseIf Me.Tag = HelpTopic.LogrankTest Then
                Me.RunLogrank(data, hasGroup, hasStrata, checkpoint)
            End If
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True)
        End Try
    End Sub

    Private Sub LimitSurvivalPages(sender As Object, e As Global.System.Windows.Forms.TabControlCancelEventArgs) Handles TabMultipage.Selecting
        If e.TabPage Is TabPageAalenJohansen Then
            e.Cancel = Not isAalenJohansen
        ElseIf isAalenJohansen AndAlso e.TabPage IsNot TabPage1 Then
            e.Cancel = True
        End If
    End Sub

    Private Sub KeepSurvivalPageInMode(sender As Object, e As Global.System.EventArgs) Handles TabMultipage.SelectedIndexChanged
        Dim selected = TabMultipage.SelectedTab
        If (selected Is Nothing AndAlso TabMultipage.TabPages.Contains(TabPage1)) OrElse
            (selected Is TabPageAalenJohansen AndAlso Not isAalenJohansen) OrElse
            (isAalenJohansen AndAlso (selected Is TabPage_OptionsLogRank OrElse selected Is TabPage_OptionsKM)) Then
            TabMultipage.SelectedTab = TabPage1
        End If
    End Sub

    Private Sub DiscoverAalenJohansen(sender As Object, e As Global.System.EventArgs) Handles AjDiscover.Click
        Try
            Dim selected As New List(Of Excel2007RefEdit) From {RefEdit2_Censor}
            Dim statusIndex = 0
            If WindowsWorksheetIo.Capture().Input.Maximum.HasValue AndAlso
               Not String.IsNullOrWhiteSpace(RefEdit1_SurvivalTime.Address) Then
                selected.Insert(0, RefEdit1_SurvivalTime)
                statusIndex = 1
                If Not String.IsNullOrWhiteSpace(AjIdRange.Address) Then selected.Add(AjIdRange)
                If Not String.IsNullOrWhiteSpace(RefEdit3_GroupID.Address) Then selected.Add(RefEdit3_GroupID)
            End If
            Dim captured = ReadAalenJohansenRanges(selected, statusIndex, CancellationToken.None)
            Dim source = captured.Data.Ranges(statusIndex)
            If source.ColumnCount <> 1 Then Throw New ArgumentException("Select one event status column.")
            WindowsCompetingRiskWorkflow.Discover(AjStatusMap, AjStatusType, source, 0, AjHeaders.Checked, AalenJohansenStatusBinding,
                captured.SheetIdentity, wholeColumn:=captured.WholeStatusColumn)
            AjMessage.Text = (captured.InputWarning & " Confirm one censor code and the cause columns to show.").Trim()
        Catch ex As Exception
            AalenJohansenStatusBinding.Clear(AjStatusMap)
            AjMessage.Text = ex.Message
        End Try
    End Sub

    Private Function ReadAalenJohansenRanges(pickers As IReadOnlyList(Of Excel2007RefEdit), statusArea As Integer,
                                            token As CancellationToken) As CompetingRiskCapture
        If CompetingRiskWorksheets IsNot Nothing Then Return CompetingRiskWorksheets.ReadRanges(pickers, statusArea, token)
        Dim input = WindowsWorksheetIo.Capture().Input
        Dim replay = input.BeginAcquisition()
        Dim operation = PrepareSurvivalImport(pickers, token, input)
        ' Keep the original COM selections for identity and overlap checks. The values
        ' come from exactly the same physical import used by KM and log-rank.
        Dim ranges = pickers.Select(Function(picker) picker.ResolveInputRange()).ToArray()
        Dim original = ranges.Select(Function(area) ExcelDnaSharedApplicationAdapter.ToRangeReference(area)).ToArray()
        Dim status = ranges(statusArea)
        Dim data = SurvivalSourceAreas(operation)
        Return New CompetingRiskCapture With {
            .Data = data, .Sheet = ranges(0).Worksheet, .NativeRanges = ranges, .InputWarning = operation.InputWarning,
            .SheetIdentity = ExcelDnaOutputTargetAdapter.TargetIdentity(status.Worksheet),
            .WholeStatusColumn = status.Row = 1 AndAlso status.Rows.Count = status.Worksheet.Rows.Count,
            .Verify = Sub()
                          operation.Verify()
                          For index As Integer = 0 To ranges.Length - 1
                              ExcelDnaSharedApplicationAdapter.VerifyReference(original(index),
                                  ExcelDnaSharedApplicationAdapter.ToRangeReference(ranges(index)))
                          Next
                          ' Re-plan as well as re-read so rows appended during the fit invalidate the result.
                          Dim current = SurvivalSourceAreas(PrepareSurvivalImport(pickers, token, replay.BeginAcquisition()))
                          operation.Verify()
                          If Not WindowsCompetingRiskWorkflow.SameTraining(data, current) Then
                              Throw New ArgumentException("The selected source cells changed. Run again.")
                          End If
                      End Sub
        }
    End Function

    Friend Shared Function SurvivalSourceAreas(operation As WindowsImportOperation) As SpreadsheetRangeSetData
        ' ImportInto also calls Acquire. Use the original typed areas from that
        ' import before legacy numeric coercion or complete-case filtering.
        Dim table = operation.Acquire(0)
        Dim evidence = ExcelDnaDataImporter.GetPhysicalImportEvidence(table)
        If evidence Is Nothing Then Throw New ArgumentException("The survival input could not be verified.")
        Dim areas = evidence.Data.Areas.ToList()
        operation.Verify()
        Return New SpreadsheetRangeSetData With {.Ranges = areas}
    End Function

    Private Sub AalenJohansenStatusSettingsChanged(sender As Object, e As Global.System.EventArgs) _
        Handles AjStatusType.SelectedIndexChanged
        If Not isAalenJohansen OrElse AalenJohansenStatusBinding.SettingEncoding Then Return
        AalenJohansenStatusBinding.Clear(AjStatusMap)
        AjMessage.Text = "Rediscover event status and confirm the roles."
    End Sub

    Private Async Sub RunAalenJohansen()
        ajCancellation = New CancellationTokenSource()
        ajCloseAfterCancel = False
        Dim token = ajCancellation.Token
        btCompute.Text = "Cancel"
        Try
            Dim pickers As New List(Of Excel2007RefEdit) From {RefEdit1_SurvivalTime, RefEdit2_Censor}
            Dim id = -1, group = -1
            If Not String.IsNullOrWhiteSpace(AjIdRange.Address) Then
                id = pickers.Count
                pickers.Add(AjIdRange)
            End If
            If Not String.IsNullOrWhiteSpace(RefEdit3_GroupID.Address) Then
                group = pickers.Count
                pickers.Add(RefEdit3_GroupID)
            End If
            If CompetingRiskWorksheets Is Nothing Then
                AjStatusMap.EndEdit()
                If fittedReport.CanReplay() Then
                    AjMessage.Text = fittedReport.PublishCompetingRisk()
                    Return
                End If
                fittedReport.Begin(Me, pickers.ToArray(), {Me.optWorkbook, Me.optWorksheet, Me.optOutputRange},
                    {RefEdit1_SurvivalTime, RefEdit2_Censor, AjIdRange, RefEdit3_GroupID})
            End If
            Dim captured = ReadAalenJohansenRanges(pickers, 1, token)
            Dim inputs = pickers.Select(Function(picker) picker.Address).ToArray()
            Dim source = captured.Data
            If source.Ranges.Any(Function(area) area.ColumnCount <> 1) Then
                Throw New ArgumentException("Select one aligned worksheet column for each input role.")
            End If
            Dim kind = If(optWorkbook.Checked, 2, If(optWorksheet.Checked, 1, 0))
            Dim address = If(kind = 0, If(CompetingRiskWorksheets Is Nothing, RefEditOutput.OutputAddress(), RefEditOutput.Address), Nothing)
            Dim outputBook = If(kind = 0 AndAlso CompetingRiskWorksheets Is Nothing, RefEditOutput.ExcelWorkBook, Nothing)
            Dim selection = RefEditOutput.Address
            Dim gray = AjGrayTest.Checked, plot = AjObservedPlot.Checked
            Dim current As Func(Of Boolean) =
                Function() Not IsDisposed AndAlso Not token.IsCancellationRequested AndAlso
                    inputs.SequenceEqual(pickers.Select(Function(picker) picker.Address), StringComparer.Ordinal) AndAlso
                    AjGrayTest.Checked = gray AndAlso AjObservedPlot.Checked = plot AndAlso
                    kind = If(optWorkbook.Checked, 2, If(optWorksheet.Checked, 1, 0)) AndAlso
                    (kind <> 0 OrElse (RefEditOutput.Address = selection AndAlso
                     (CompetingRiskWorksheets IsNot Nothing OrElse Object.ReferenceEquals(outputBook, RefEditOutput.ExcelWorkBook))))
            Using session = If(CompetingRiskWorksheets Is Nothing,
                WindowsCompetingRiskWorkflow.OpenOutput(captured, Nothing, kind, address, outputBook, current),
                CompetingRiskWorksheets.OpenOutput(captured, Nothing, kind, address, current))
                Dim selected As SpreadsheetCellValue() = Nothing
                AalenJohansenStatusBinding.RequireSource(AjStatusMap, source.Ranges(1), AjHeaders.Checked, captured.SheetIdentity,
                    captured.WholeStatusColumn, AjStatusType.SelectedIndex = 0)
                Dim map = WindowsCompetingRiskWorkflow.ReadMap(AjStatusMap, AjStatusType.SelectedIndex = 0, False, selected)
                Dim options = WindowsCompetingRiskWorkflow.FirstEvent(map, 0, 1, id, group, AjHeaders.Checked, AjSkipMissing.Checked, AjTimeUnit.Text)
                WindowsWorksheetIo.ConfirmInput(captured.InputWarning)
                TabMultipage.Enabled = False
                AjMessage.Text = (captured.InputWarning & " Computing Aalen–Johansen results…").Trim()
                Dim result = Await Task.Run(Function() WindowsCompetingRiskWorkflow.ProjectAalenJohansen(source, options, selected, gray, plot, token), token)
                token.ThrowIfCancellationRequested()
                Dim plots = If(result.Plot Is Nothing, Nothing, {result.Plot})
                If CompetingRiskWorksheets Is Nothing Then
                    fittedReport.CompleteCompetingRisk(captured, Nothing, result.Output, plots, captured.InputWarning,
                        AddressOf ReportDestination, Me.RefEditOutput)
                End If
                AjMessage.Text = session.Publish(result.Output, plots, inputWarning:=captured.InputWarning)
            End Using
        Catch ex As OperationCanceledException
            AjMessage.Text = "Cancelled. No pending result was written."
        Catch ex As SpreadsheetInputValidationException
            AjMessage.Text = WindowsCompetingRiskWorkflow.ValidationMessage(ex.Report)
        Catch ex As Exception
            AjMessage.Text = ex.Message
        Finally
            ajCancellation.Dispose()
            ajCancellation = Nothing
            If Not IsDisposed Then
                TabMultipage.Enabled = True
                btCompute.Text = "Compute"
                If ajCloseAfterCancel Then Me.Close()
            End If
        End Try
        If Not IsDisposed AndAlso TabMultipage.SelectedTab IsNot TabPageAalenJohansen Then
            TabMultipage.SelectedTab = TabPageAalenJohansen
        End If
    End Sub

    Private Sub CancelAalenJohansenOnClose(sender As Object, e As Global.System.Windows.Forms.FormClosingEventArgs) Handles Me.FormClosing
        If ajCancellation IsNot Nothing Then
            ajCloseAfterCancel = True
            ajCancellation.Cancel()
            e.Cancel = True
        End If
    End Sub

    Private Sub RunLogrank(data As DataObj, hasGroup As Boolean, hasStrata As Boolean, checkpoint As System.Action)
        'We run the same analyses as in KM dialog but when starting with Logrank we allow for Stratified input
        'On the other hand when calling with KM we allow to not specify group ID. However, in either case
        'same set of analysis are applicable.
        Me.RunKM(data, hasGroup, hasStrata, checkpoint)
    End Sub

    Private Sub RunKM(data As DataObj, hasGroup As Boolean, hasStrata As Boolean, checkpoint As System.Action)
        Dim strErr As String = String.Empty, weight As SurvivalWeight = CType(-1, SurvivalWeight)
        Dim grpData() As String, strataData() As String
        Dim d = data.FinalData
        Dim n As Integer = UBound(d, 1) + 1
        Dim colId As Integer = 0
        Dim alphaValue As Double = Me.spinBtnAlpha.Value '0.05

        'Create data for GROUP ID if missing
        If Not hasGroup Then 'We have only One group
            ReDim grpData(n - 1)
            For i = 0 To n - 1
                grpData(i) = "0"
            Next
        Else
            grpData = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d, 0))
            colId += 1
        End If
        Dim NoGroups As Integer = grpData.Distinct().Count()

        'Create data for STRATA ID
        If Not hasStrata Then 'We have only One group
            ReDim strataData(n - 1)
            For i = 0 To n - 1
                strataData(i) = "0"
            Next
        Else
            strataData = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d, colId))
            colId += 1
        End If

        Dim SurvD = Global.BESHStatNG.Core.survival.CreatSurvivalData(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2dblArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d, colId)),
                                      Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2intArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d, colId + 1)),
                                      grpData, strataData, strErr)

        If strErr <> String.Empty Then
            MsgBox(strErr, vbExclamation)
            Exit Sub
        End If

        'compute Logrank test and KM related outputs

        If Me.optLogRank.Checked Then
            weight = SurvivalWeight.Logrank
        ElseIf Me.optTaroneWare.Checked Then
            weight = SurvivalWeight.TaroneWare
        ElseIf Me.optGehanBreslow.Checked Then
            weight = SurvivalWeight.GehanBreslow
        ElseIf Me.optPeto.Checked Then
            weight = SurvivalWeight.Peto
        ElseIf Me.optModPeto.Checked Then
            weight = SurvivalWeight.ModifiedPeto
        End If

        Dim intent = WindowsSurvivalWorkflowAdapter.Capture(data, colId, grpData, strataData,
            hasGroup, hasStrata,
            If(Me.Tag = HelpTopic.LogrankTest, SurvivalAnalysisMode.LogRank, SurvivalAnalysisMode.KaplanMeier),
            New SurvivalOptions With {.Alpha = alphaValue, .Weight = weight, .DetailedTable = Me.ckCIoutput.Checked,
                .EqualityOfMedians = Me.ckBCtest.Checked, .FixedTimeComparison = Me.ckCSCatFTP.Checked,
                .OutputTarget = If(Me.optWorkbook.Checked, SurvivalOutputTarget.NewWorkbook,
                    If(Me.optWorksheet.Checked, SurvivalOutputTarget.NewWorksheet, SurvivalOutputTarget.SelectedRange))})
        checkpoint()
        WindowsSurvivalWorkflowAdapter.BindSourceRows(SurvD, intent.Input.Time.RowIds)
        Dim LRKM = intent.ExecuteAcquiredRecords(SurvD)
        Dim report = SurvivalReportPolicy.Compose(intent, LRKM.wrapResults())
        Dim strTitle = If(Me.ckDisplayTitle.Checked, Me.tbTitleText.Text, String.Empty)
        Dim plot = SurvivalReportPolicy.Plot(LRKM, alphaValue, New SurvivalOptions With {.Alpha = alphaValue,
            .PlotConfidenceIntervals = Me.ckPlotCI.Checked, .ShowLegend = Me.ckShowLegend.Checked,
            .DisplayTitle = Me.ckDisplayTitle.Checked, .Title = strTitle, .XUnits = Me.cbXunits.Text})
        Dim drawing = NativeWorksheetDrawing.AtAnchor("Kaplan–Meier curve", 520, 325,
            Sub(sheet, anchor, notice)
                Dim owned = graphics.KaplanMeierPlotExcel.CreateKaplanMeierPlot(plot.ToCoreData(), sheet,
                    plot.Options.PlotConfidenceIntervals, plot.Options.ShowLegend, strTitle, plot.Options.XUnits)
                Try
                    owned.Left = CSng(anchor.Left)
                    owned.Top = CSng(anchor.Top)
                    If Not String.IsNullOrWhiteSpace(notice) Then owned.AlternativeText &= " " & notice
                Catch failure As Exception
                    Try : owned.Delete() : Catch cleanup As Exception : failure.Data("OwnedChartCleanupFailure") = cleanup : End Try
                    Throw
                End Try
            End Sub)
        Dim disclosure = WindowsWorksheetIo.InputDisclosure()
        If fittedReport.HasSource Then
            fittedReport.Complete(StatisticalOutputSession.DescribeTables(report.LegacyTables()), disclosure, chartRequirements:={drawing})
            ReplaySurvivalReport(checkpoint)
        Else
            StatisticalOutputSession.PublishTables(Me, report.LegacyTables(), ReportInputs(hasGroup, hasStrata), Me.RefEditOutput,
                AddressOf ReportDestination, checkpoint, disclosure, drawings:={drawing}, newWorksheetBook:=Me.RefEdit1_SurvivalTime.ExcelWorkBook)
        End If
    End Sub

    Private Function ReportInputs(hasGroup As Boolean, hasStrata As Boolean) As Excel2007RefEdit()
        Dim sources As New List(Of Excel2007RefEdit) From {Me.RefEdit1_SurvivalTime, Me.RefEdit2_Censor}
        If hasGroup Then sources.Add(Me.RefEdit3_GroupID)
        If hasStrata Then sources.Add(Me.RefEdit4_StrataID)
        Return sources.ToArray()
    End Function

    Private Function ReportDestination() As Integer
        Return If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0))
    End Function

    Private Sub ReplaySurvivalReport(Optional verify As System.Action = Nothing)
        fittedReport.Publish(Me, Me.RefEditOutput, AddressOf ReportDestination, verify,
            newWorksheetBook:=Me.RefEdit1_SurvivalTime.ExcelWorkBook)
    End Sub

    Private Function getData(ByRef strErr As String, ByRef checkpoint As System.Action,
                             ByRef hasGroup As Boolean, ByRef hasStrata As Boolean) As DataObj
        hasGroup = Not String.IsNullOrWhiteSpace(Me.RefEdit3_GroupID.Address)
        hasStrata = Me.Tag = HelpTopic.LogrankTest AndAlso Not String.IsNullOrWhiteSpace(Me.RefEdit4_StrataID.Address)
        Dim selected As New List(Of Excel2007RefEdit)
        If hasGroup Then selected.Add(Me.RefEdit3_GroupID)
        If hasStrata Then selected.Add(Me.RefEdit4_StrataID)
        Dim characterColumns = selected.Count
        selected.Add(Me.RefEdit1_SurvivalTime)
        selected.Add(Me.RefEdit2_Censor)
        Dim operation = PrepareSurvivalImport(selected, CancellationToken.None)
        Dim result As New DataObj()
        operation.ImportInto(0, result, characterColumns)
        operation.ConfirmInput()
        checkpoint = AddressOf operation.Verify
        Return result
    End Function

    ' One acquisition path for KM, log-rank, AJ status discovery and AJ compute.
    ' The caller supplies the order required by its downstream analysis.
    Private Function PrepareSurvivalImport(selected As IReadOnlyList(Of Excel2007RefEdit),
                                           token As CancellationToken, Optional input As WorksheetCellAllowance = Nothing) As WindowsImportOperation
        token.ThrowIfCancellationRequested()
        Dim book = If(isAalenJohansen, selected(0), Me.RefEdit1_SurvivalTime).ExcelWorkBook
        If book Is Nothing Then Throw New ArgumentException("Select an available input workbook.")
        Dim addresses = selected.Select(Function(control) control.InputAddress()).ToArray()
        Dim capturedContext = WindowsInputRanges.CaptureInputContext(selected)
        Dim selectedGroupText = Me.RefEdit3_GroupID.Address
        Dim selectedStratumText = If(Me.Tag = HelpTopic.LogrankTest, Me.RefEdit4_StrataID.Address, String.Empty)
        Dim reference = OrderedSurvivalReference(addresses, book.Name)
        Dim checkpoint As System.Action
        checkpoint = Sub()
                         token.ThrowIfCancellationRequested()
                         If Me.IsDisposed Then Throw New OperationCanceledException("Input acquisition cancelled.")
                         capturedContext()
                         If Me.RefEdit3_GroupID.Address <> selectedGroupText OrElse
                             (Me.Tag = HelpTopic.LogrankTest AndAlso Me.RefEdit4_StrataID.Address <> selectedStratumText) Then
                             Throw New ArgumentException("The selected survival roles changed; refresh the selection and retry.")
                         End If
                         For index = 0 To selected.Count - 1
                             If Not Object.ReferenceEquals(selected(index).ExcelWorkBook, book) OrElse
                                 Not String.Equals(selected(index).InputAddress(), addresses(index), StringComparison.Ordinal) Then
                                 Throw New ArgumentException("The selected survival input changed; refresh the selection and retry.")
                             End If
                         Next
                     End Sub
        checkpoint()
        Return ExcelDnaDataImporter.PrepareImports({reference}, {True}, book, checkpoint:=checkpoint, cancellation:=token, runInput:=input)
    End Function

    'Shared by this form's validation and real acquisition; it does not read Excel values.
    Friend Shared Function BuildSurvivalInputReference(time As String, status As String,
                                                       group As String, stratum As String,
                                                       workbookName As String,
                                                       ByRef characterColumns As Integer) As String
        Dim labels = (New String() {group, stratum}).Where(Function(label) Not String.IsNullOrWhiteSpace(label)).ToArray()
        characterColumns = labels.Length
        Return OrderedSurvivalReference(labels.Concat({time, status}), workbookName)
    End Function

    Friend Shared Function OrderedSurvivalReference(addresses As IEnumerable(Of String), workbookName As String) As String
        Dim selected As New List(Of SpreadsheetRangeAddress)()
        Dim sheetName As String = Nothing
        For Each address In addresses
            AddSurvivalColumn(selected, address, workbookName, sheetName)
        Next
        Return String.Join(",", selected.Select(Function(column) WindowsInputRanges.Qualified(column)))
    End Function

    Private Shared Sub AddSurvivalColumn(selected As List(Of SpreadsheetRangeAddress), address As String,
                                         workbookName As String, ByRef sheetName As String)
        Dim columns = WindowsInputRanges.Columns(address)
        If columns.Length <> 1 Then Throw New ArgumentException("Each survival input must select exactly one column.")
        Dim column = columns(0)
        If column.WorkbookName <> String.Empty AndAlso Not String.Equals(column.WorkbookName, workbookName, StringComparison.OrdinalIgnoreCase) Then
            Throw New ArgumentException("Survival inputs must belong to the selected workbook.")
        End If
        If sheetName IsNot Nothing AndAlso Not String.Equals(sheetName, column.WorksheetName, StringComparison.OrdinalIgnoreCase) Then
            Throw New ArgumentException("Survival inputs must belong to the same worksheet.")
        End If
        sheetName = column.WorksheetName
        selected.Add(column)
    End Sub

    Private Function checkInputs() As Boolean
        Try
            Dim book = Me.RefEdit1_SurvivalTime.ExcelWorkBook
            If book Is Nothing Then Throw New ArgumentException("Select an available input workbook.")
            Dim characterColumns As Integer
            Dim group = If(String.IsNullOrWhiteSpace(Me.RefEdit3_GroupID.Address), String.Empty, Me.RefEdit3_GroupID.InputAddress())
            If Me.Tag = HelpTopic.LogrankTest AndAlso group = String.Empty Then Throw New ArgumentException("Select a group column for the logrank test.")
            Dim stratum = If(Me.Tag = HelpTopic.LogrankTest AndAlso Not String.IsNullOrWhiteSpace(Me.RefEdit4_StrataID.Address),
                             Me.RefEdit4_StrataID.InputAddress(), String.Empty)
            BuildSurvivalInputReference(Me.RefEdit1_SurvivalTime.InputAddress(), Me.RefEdit2_Censor.InputAddress(),
                                        group, stratum, book.Name, characterColumns)
            If Me.optOutputRange.Checked Then Me.RefEditOutput.OutputAddress()
            Return False
        Catch ex As ArgumentException
            MsgBox(ex.Message, vbExclamation, AppGlobals.gsAPP_TITLE)
            Return True
        End Try
    End Function

    Private Sub optOutputRange_Click(sender As Object, e As System.EventArgs) Handles optOutputRange.Click
        Me.RefEditOutput.Enabled = True
        Me.RefEditOutput.txtAddress.Select()
    End Sub

    Private Sub optWorksheet_Click(sender As Object, e As System.EventArgs) Handles optWorksheet.Click
        Me.RefEditOutput.Enabled = False
    End Sub

    Private Sub optWorkbook_Click(sender As Object, e As System.EventArgs) Handles optWorkbook.Click
        Me.RefEditOutput.Enabled = False
    End Sub
End Class
