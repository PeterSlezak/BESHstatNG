Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.survival, BESHStatNG.survival
Imports Microsoft.Office.Interop.Excel

Public Class Ui4KMandLogRank

    Sub New(analysis As String, tagn As Integer)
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

        If Me.Tag = HelpTopic.KaplanMeierPlot Then
            Me.lblGroup.Text = "Group ID (Optional)"
            Me.lblStrata.Visible = False
            Me.RefEdit4_StrataID.Visible = False
        ElseIf Me.Tag = HelpTopic.LogrankTest Then
            Me.lblGroup.Text = "Group ID"
        End If
        Me.RefEdit1_SurvivalTime.txtAddress.Select()
        Me.WireHelp(Me.btnHelp)
    End Sub

    Private Sub btCompute_Click(sender As Object, e As System.EventArgs) Handles btCompute.Click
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
        Dim selected As New List(Of Excel2007RefEdit) From {Me.RefEdit1_SurvivalTime, Me.RefEdit2_Censor}
        If hasGroup Then selected.Add(Me.RefEdit3_GroupID)
        If hasStrata Then selected.Add(Me.RefEdit4_StrataID)
        Dim book = Me.RefEdit1_SurvivalTime.ExcelWorkBook
        If book Is Nothing Then Throw New ArgumentException("Select an available input workbook.")
        Dim addresses = selected.Select(Function(control) control.InputAddress()).ToArray()
        Dim capturedContext = WindowsInputRanges.CaptureInputContext(selected)
        Dim selectedGroupText = Me.RefEdit3_GroupID.Address
        Dim selectedStratumText = If(Me.Tag = HelpTopic.LogrankTest, Me.RefEdit4_StrataID.Address, String.Empty)
        Dim characterColumns As Integer
        Dim reference = BuildSurvivalInputReference(addresses(0), addresses(1),
            If(hasGroup, Me.RefEdit3_GroupID.InputAddress(), String.Empty),
            If(hasStrata, Me.RefEdit4_StrataID.InputAddress(), String.Empty), book.Name, characterColumns)
        checkpoint = Sub()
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
        Dim operation = ExcelDnaDataImporter.PrepareImports({reference}, {True}, book, checkpoint:=checkpoint)
        Dim result As New DataObj()
        operation.ImportInto(0, result, characterColumns)
        checkpoint = AddressOf operation.Verify
        Return result
    End Function

    'Shared by this form's validation and real acquisition; it does not read Excel values.
    Friend Shared Function BuildSurvivalInputReference(time As String, status As String,
                                                       group As String, stratum As String,
                                                       workbookName As String,
                                                       ByRef characterColumns As Integer) As String
        Dim selected As New List(Of SpreadsheetRangeAddress)()
        Dim sheetName As String = Nothing
        characterColumns = 0
        Dim labels = New String() {group, stratum}
        For Each label In labels
            If Not String.IsNullOrWhiteSpace(label) Then
                AddSurvivalColumn(selected, label, workbookName, sheetName)
                characterColumns += 1
            End If
        Next
        AddSurvivalColumn(selected, time, workbookName, sheetName)
        AddSurvivalColumn(selected, status, workbookName, sheetName)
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
