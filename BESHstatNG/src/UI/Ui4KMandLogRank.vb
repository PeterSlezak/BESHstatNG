Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.survival, BESHStatNG.survival
Imports Microsoft.Office.Interop.Excel
Imports System.Threading
Imports System.Threading.Tasks

Public Class Ui4KMandLogRank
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
        If (selected Is TabPageAalenJohansen AndAlso Not isAalenJohansen) OrElse
            (isAalenJohansen AndAlso (selected Is TabPage_OptionsLogRank OrElse selected Is TabPage_OptionsKM)) Then
            TabMultipage.SelectedTab = TabPage1
        End If
    End Sub

    Private Sub DiscoverAalenJohansen(sender As Object, e As Global.System.EventArgs) Handles AjDiscover.Click
        Try
            Dim captured = ReadAalenJohansenRanges({RefEdit2_Censor}, 0, CancellationToken.None)
            Dim source = captured.Data.Ranges(0)
            If source.ColumnCount <> 1 Then Throw New ArgumentException("Select one event status column.")
            WindowsCompetingRiskWorkflow.Discover(AjStatusMap, AjStatusType, source, 0, AjHeaders.Checked, AalenJohansenStatusBinding,
                captured.SheetIdentity, wholeColumn:=captured.WholeStatusColumn)
            AjMessage.Text = "Confirm one censor code and the cause columns to show."
        Catch ex As Exception
            AalenJohansenStatusBinding.Clear(AjStatusMap)
            AjMessage.Text = ex.Message
        End Try
    End Sub

    Private Function ReadAalenJohansenRanges(pickers As IReadOnlyList(Of Excel2007RefEdit), statusArea As Integer,
                                            token As CancellationToken) As CompetingRiskCapture
        If CompetingRiskWorksheets IsNot Nothing Then Return CompetingRiskWorksheets.ReadRanges(pickers, statusArea, token)
        Dim operation = PrepareSurvivalImport(pickers, token)
        ' Keep the original COM selections for identity and overlap checks. The values
        ' come from exactly the same physical import used by KM and log-rank.
        Dim ranges = pickers.Select(Function(picker) picker.ResolveInputRange()).ToArray()
        Dim original = ranges.Select(Function(area) ExcelDnaSharedApplicationAdapter.ToRangeReference(area)).ToArray()
        Dim status = ranges(statusArea)
        Dim data = SurvivalSourceAreas(operation)
        Return New CompetingRiskCapture With {
            .Data = data, .Sheet = ranges(0).Worksheet, .NativeRanges = ranges,
            .SheetIdentity = ExcelDnaOutputTargetAdapter.TargetIdentity(status.Worksheet),
            .WholeStatusColumn = status.Row = 1 AndAlso status.Rows.Count = status.Worksheet.Rows.Count,
            .Verify = Sub()
                          operation.Verify()
                          For index As Integer = 0 To ranges.Length - 1
                              ExcelDnaSharedApplicationAdapter.VerifyReference(original(index),
                                  ExcelDnaSharedApplicationAdapter.ToRangeReference(ranges(index)))
                          Next
                          ' Re-plan as well as re-read so rows appended during the fit invalidate the result.
                          Dim current = SurvivalSourceAreas(PrepareSurvivalImport(pickers, token))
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
            Dim current As Func(Of Boolean) =
                Function() Not IsDisposed AndAlso Not token.IsCancellationRequested AndAlso
                    inputs.SequenceEqual(pickers.Select(Function(picker) picker.Address), StringComparer.Ordinal) AndAlso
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
                TabMultipage.Enabled = False
                AjMessage.Text = "Computing point estimates…"
                Dim output = Await Task.Run(Function() WindowsCompetingRiskWorkflow.AalenJohansen(source, options, selected, token), token)
                token.ThrowIfCancellationRequested()
                AjMessage.Text = session.Publish(output)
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
        Dim WriteRes = New ExcelDnaResultWriter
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
        Dim outputKind = If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0))
        Dim outputSelection = If(outputKind = 0, Me.RefEditOutput.Address, Nothing)
        Dim outputAddress = If(outputKind = 0, Me.RefEditOutput.OutputAddress(), Nothing)
        Dim outputContext = If(outputKind = 0, DirectCast(Me.RefEditOutput.ExcelWorkBook, Object), Nothing)
        Dim sourceSheet = DirectCast(Me.RefEdit1_SurvivalTime.ResolveInputRange().Worksheet, Worksheet)
        Using session = StatisticalOutputSession.Capture(sourceSheet, outputKind, outputAddress, outputContext,
            Function()
                If Me.IsDisposed Then Return False
                checkpoint()
                Return outputKind = If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0)) AndAlso
                    (outputKind <> 0 OrElse (Me.RefEditOutput.Address = outputSelection AndAlso
                        Object.ReferenceEquals(outputContext, Me.RefEditOutput.ExcelWorkBook)))
            End Function)
            WindowsSurvivalWorkflowAdapter.BindSourceRows(SurvD, intent.Input.Time.RowIds)
            Dim LRKM = intent.ExecuteAcquiredRecords(SurvD)
            Dim report = SurvivalReportPolicy.Compose(intent, LRKM.wrapResults())
            Dim res = report.LegacyTables()
            Dim rr = New ProcessListofResultTables(res)
            Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
            Dim totcols As Integer = rr.TotCols
            Dim strTitle = If(Me.ckDisplayTitle.Checked, Me.tbTitleText.Text, String.Empty)
            Dim plot = SurvivalReportPolicy.Plot(LRKM, alphaValue, New SurvivalOptions With {.Alpha = alphaValue,
                .PlotConfidenceIntervals = Me.ckPlotCI.Checked, .ShowLegend = Me.ckShowLegend.Checked,
                .DisplayTitle = Me.ckDisplayTitle.Checked, .Title = strTitle, .XUnits = Me.cbXunits.Text})
            session.EnsureCurrent()
            session.FreezeInput()
            WriteRes = session.AcquireWriter()
            Dim outputRow = WriteRes.RowID, outputColumn = WriteRes.ColID
            Dim originalWidth As Double, originalHeight As Double
            Dim create As Func(Of Shape) = Function()
                                               Dim owned = graphics.KaplanMeierPlotExcel.CreateKaplanMeierPlot(plot.ToCoreData(), WriteRes.ws,
                    plot.Options.PlotConfidenceIntervals, plot.Options.ShowLegend, strTitle, plot.Options.XUnits)
                                               Try
                                                   originalWidth = owned.Width : originalHeight = owned.Height
                                                   Return owned
                                               Catch failure As Exception
                                                   Try : owned.Delete() : Catch cleanup As Exception : failure.Data("OwnedChartCleanupFailure") = cleanup : End Try
                                                   Throw
                                               End Try
                                           End Function
            Dim approved As Func(Of Boolean) = Function() Not AreaCheck(outputRow, outputColumn, totrows, totcols, WriteRes.ws) OrElse
                MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbYes
            Dim move As Action(Of Shape, Double) = Sub(owned, top)
                                                       If owned.Width <> originalWidth Then owned.Width = originalWidth
                                                       If owned.Height <> originalHeight Then owned.Height = originalHeight
                                                       owned.Left = CSng(WriteRes.ws.Cells(outputRow, outputColumn).Left)
                                                       owned.Top = CSng(top)
                                                   End Sub
            'Reuse the existing chart-first ownership policy. No collection lookup or redraw.
            MannWhitneyChartOutput.Execute(approved, create, Sub() rr.writeToSheet(WriteRes, True), Nothing,
                Function() CDbl(WriteRes.ws.Cells(WriteRes.RowID + 1, outputColumn).Top), move, Sub(owned) owned.Delete(),
                Function() session.Guard.Checkpoint(),
                Sub(failure) MsgBox("The Kaplan-Meier chart could not be completed. Numerical tables were written." & Environment.NewLine & failure.Message,
                                   vbExclamation, AppGlobals.gsAPP_TITLE))
        End Using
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
        checkpoint = AddressOf operation.Verify
        Return result
    End Function

    ' One acquisition path for KM, log-rank, AJ status discovery and AJ compute.
    ' The caller supplies the order required by its downstream analysis.
    Private Function PrepareSurvivalImport(selected As IReadOnlyList(Of Excel2007RefEdit),
                                           token As CancellationToken) As WindowsImportOperation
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
        Return ExcelDnaDataImporter.PrepareImports({reference}, {True}, book, checkpoint:=checkpoint, cancellation:=token)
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

    Private Function GetResultWriter() As ExcelDnaResultWriter
        Dim WriteRes = New ExcelDnaResultWriter, rRange As Range
        If Me.optWorkbook.Checked Then
            WriteRes.wb = AppGlobals.app.Workbooks.Add()
            WriteRes.ws = WriteRes.wb.ActiveSheet
        ElseIf Me.optWorksheet.Checked Then
            WriteRes.wb = Me.RefEdit1_SurvivalTime.ExcelWorkBook
            If WriteRes.wb Is Nothing Then Throw New ArgumentException("The selected input workbook is unavailable.")
            WriteRes.ws = WriteRes.wb.Worksheets.Add()
        Else
            Dim address = Me.RefEditOutput.OutputAddress()
            WriteRes.wb = Me.RefEditOutput.ExcelWorkBook
            If WriteRes.wb Is Nothing Then Throw New ArgumentException("The selected output workbook is unavailable.")
            WriteRes.ws = WorksheetFromRefAdress(address, WriteRes.wb)
            rRange = WriteRes.ws.Range(address)
            WriteRes.setRowPointer(rRange.Row)
            WriteRes.setColumnPointer(rRange.Column)
        End If
        Return WriteRes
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
