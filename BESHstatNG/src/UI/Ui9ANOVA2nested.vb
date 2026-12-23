Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.equivalencetests
Imports BESHStatNG.Excel.Common
Imports System.Security.Cryptography
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Public Class Ui9ANOVA2nested
    Private inputContextCheck As System.Action
    Private publicationInput As WindowsImportOperation
    Private publicationSources As Excel2007RefEdit()
    Private ReadOnly fittedReport As New WorksheetReportSession()
    Friend Property InputOperationFactory As Func(Of String(), Boolean(), System.Action, WindowsImportOperation)
    Private ReadOnly blandSourceRows As New System.Runtime.CompilerServices.ConditionalWeakTable(Of MultiGroupsPairedDataObj, Integer())
    Private ReadOnly agreementCaptures As New System.Runtime.CompilerServices.ConditionalWeakTable(Of MultiGroupsPairedDataObj, LegacyAgreementCapture)

    Sub New(analysis As String, tagn As Integer)

        ' This call is required by the designer.
        InitializeComponent()
        Me.Text = analysis
        Me.Tag = tagn

        ' Add any initialization after the InitializeComponent() call.
        Me.RefEdit1_Group.ExcelConnector = AppInfrastructure.AppGlobals.app
        Me.RefEdit2_nested.ExcelConnector = AppInfrastructure.AppGlobals.app
        Me.RefEdit3_Data.ExcelConnector = AppInfrastructure.AppGlobals.app
        Me.RefEditOutput.ExcelConnector = AppInfrastructure.AppGlobals.app
        Me.TabPageOptionsBlandAltman.Parent = Nothing
        Me.TabPageDecisionLimitsBlandAltman.Parent = Nothing

        If Me.Tag = HelpTopic.PassingBablokRegression Then
            Me.lblRefedit1_Group.Text = "Group (optional)"
            Me.lblRefedit2_Nested.Text = "Reference method (X)"
            Me.lblRefedit3_Data.Text = "Test method (Y)"

        ElseIf Me.Tag = HelpTopic.BlandAltman Then
            Me.TabPageOptionsBlandAltman.Parent = Me.TabControl1
            Me.TabPageDecisionLimitsBlandAltman.Parent = Me.TabControl1
            Me.lblRefedit1_Group.Text = "Subject ID (optional)"
            Me.lblRefedit2_Nested.Text = "Reference method (X)"
            Me.lblRefedit3_Data.Text = "Test method (Y)"
            Me.cmbBlandMode.Items.AddRange(New Object() {"Auto", "Simple pairs", "Repeated by subject"})
            Me.cmbBlandScale.Items.AddRange(PairedOptionPolicy.CopyBlandScaleLabels())
            Me.cmbBlandXAxis.Items.AddRange(New Object() {"Mean of methods", "Reference method", "Test method"})
            Me.cmbBlandPlotMode.Items.AddRange(New Object() {"All observations", "Subject means only", "All observations + subject means"})
            Me.cmbBlandPlotMode.SelectedIndex = 2
            Me.cmbBlandXAxis.SelectedIndex = 0
            Me.cmbBlandScale.SelectedIndex = 0
            Me.cmbBlandMode.SelectedIndex = 0
            Me.spinBtnBlandAlpha.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnBlandAlpha.Minimum, Me.spinBtnBlandAlpha.Maximum)
            Me.ApplyBlandDecisionLimitState()

        End If

        Me.RefEdit1_Group.txtAddress.Select()
        Me.WireHelp(Me.btnHelp)
        AddHandler Me.Disposed, Sub(sender, args) fittedReport.Dispose()
    End Sub

    Private Function checkInputs() As Boolean
        Dim bOut As Boolean
        'check input data------------------------------
        If Me.Tag = HelpTopic.TwoWayNestedANOVA Then
            If CheckRefEdit(Me.RefEdit1_Group.InputAddress(), True) Then
                RefEditReset(Me.RefEdit1_Group)
                bOut = True
            End If
        ElseIf (Me.Tag = HelpTopic.PassingBablokRegression OrElse Me.Tag = HelpTopic.BlandAltman) And Me.RefEdit1_Group.Address <> String.Empty Then
            If CheckRefEdit(Me.RefEdit1_Group.InputAddress(), True) Then
                RefEditReset(Me.RefEdit1_Group)
                bOut = True
            End If
        End If

        If CheckRefEdit(Me.RefEdit2_nested.InputAddress(), True) Then
            RefEditReset(Me.RefEdit2_nested)
            bOut = True
        End If

        Dim bOneColumn As Boolean = True
        If Me.Tag = HelpTopic.TwoWayNestedANOVA Then
            bOneColumn = False
        ElseIf Me.Tag = HelpTopic.PassingBablokRegression OrElse Me.Tag = HelpTopic.BlandAltman Then
            bOneColumn = True
        End If

        If CheckRefEdit(Me.RefEdit3_Data.InputAddress(), bOneColumn) Then
            RefEditReset(Me.RefEdit3_Data)
            bOut = True
        End If

        If Me.optOutputRange.Checked Then
            If CheckRefEdit(Me.RefEditOutput.OutputAddress()) Then
                RefEditReset(Me.RefEditOutput)
                bOut = True
            End If
        End If
        Return bOut
    End Function

    Private Function PrepareAlignedInput(controls As Excel2007RefEdit()) As WindowsImportOperation
        inputContextCheck?.Invoke()
        Dim addresses = controls.Select(Function(control) control.InputAddress()).ToArray()
        Dim firstBook = controls(0).ExcelWorkBook
        Dim bookName = If(firstBook Is Nothing, WindowsInputRanges.Areas(addresses(0))(0).WorkbookName, firstBook.Name)
        Dim joined = WindowsInputRanges.JoinAlignedInputs(addresses, bookName)
        For Each control In controls
            If firstBook IsNot Nothing AndAlso Not Object.ReferenceEquals(firstBook, control.ExcelWorkBook) Then Throw New ArgumentException("Aligned inputs must belong to the same selected workbook and worksheet.")
        Next
        Dim guard = WindowsInputRanges.CaptureInputContext(controls)
        Dim checkpoint As System.Action = Sub()
                                              inputContextCheck?.Invoke()
                                              guard()
                                          End Sub
        checkpoint()
        publicationSources = controls
        publicationInput = If(InputOperationFactory IsNot Nothing, InputOperationFactory({joined}, {True}, checkpoint),
            ExcelDnaDataImporter.PrepareImports({joined}, {True}, firstBook, checkpoint:=checkpoint))
        Return publicationInput
    End Function

    Friend Function getData(ByRef strErr As String) As MultiGroupsPairedDataObj
        Dim out = New MultiGroupsPairedDataObj
        Dim byIdData = New DataObj
        Dim operation = PrepareAlignedInput({Me.RefEdit1_Group, Me.RefEdit2_nested, Me.RefEdit3_Data})
        operation.ImportInto(0, byIdData, 1)
        operation.ConfirmInput()

        If byIdData.bZeroValid OrElse byIdData.FinalData Is Nothing OrElse byIdData.nRows = 0 OrElse byIdData.varNames.Length = 0 Then
            strErr = "Zero valid data!"
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("Zero valid data!", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
            Return Nothing
        End If

        Return WindowsPairedInputAdapter.SelectNested(byIdData, strErr)
    End Function

    Friend Function getDataPB(ByRef strErr As String) As MultiGroupsPairedDataObj
        'get data for Passing-Bablok regression

        Dim out = New MultiGroupsPairedDataObj
        Dim byIdData = New DataObj
        Dim ignoreSubject = Me.Tag = HelpTopic.BlandAltman AndAlso
            PairedOptionPolicy.ProjectBland(Me.cmbBlandMode.SelectedIndex, Me.cmbBlandScale.SelectedIndex,
                Me.optBlandBootstrap.Checked, Me.optBlandBootstrapBCa.Checked, Me.optBlandJackknife.Checked).Mode =
            Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.SimplePairs
        Dim hasGroup = Not ignoreSubject AndAlso Not String.IsNullOrWhiteSpace(Me.RefEdit1_Group.Address)
        Dim controls = If(hasGroup, New Excel2007RefEdit() {Me.RefEdit1_Group, Me.RefEdit2_nested, Me.RefEdit3_Data},
                         New Excel2007RefEdit() {Me.RefEdit2_nested, Me.RefEdit3_Data})
        Dim operation = PrepareAlignedInput(controls)
        operation.ImportInto(0, byIdData, If(hasGroup, 1, -1))
        operation.ConfirmInput()

        If byIdData.bZeroValid OrElse byIdData.FinalData Is Nothing OrElse byIdData.nRows = 0 OrElse byIdData.varNames.Length = 0 Then
            strErr = If(Me.Tag = HelpTopic.BlandAltman AndAlso hasGroup,
                "No complete measurement pair has a usable aligned subject ID. Check the ranges or choose Simple.", "Zero valid data!")
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Log("Zero valid data!", Global.BESHStatNG.Core.AppInfrastructure.LogMsgType.Warn)
            Return Nothing
        End If

        out.X = byIdData.FinalData
        out.varNames = byIdData.varNames
        agreementCaptures.Add(out, WindowsPairedInputAdapter.CaptureMixedAgreement(byIdData, out.X, keyed:=hasGroup,
            categorical:=False, header:=False, operation:=operation))

        If Me.Tag = HelpTopic.BlandAltman AndAlso byIdData.RowIds IsNot Nothing Then blandSourceRows.Add(out, CType(byIdData.RowIds.Clone(), Integer()))
        Return out
    End Function

    Private Sub RunBlandAltman(d As MultiGroupsPairedDataObj)
        Dim x() As Double = Nothing, y() As Double = Nothing
        Dim subIds() As Object = Nothing

        If d Is Nothing OrElse d.X Is Nothing Then Exit Sub

        Dim hasSubjectIds As Boolean = (d.X.GetLength(1) = 3)
        If hasSubjectIds Then
            subIds = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 0)
            x = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2dblArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 1))
            y = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2dblArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 2))
        Else
            x = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2dblArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 0))
            y = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2dblArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 1))
        End If

        Dim lowerAllowable As Double = Double.NaN
        Dim upperAllowable As Double = Double.NaN
        Dim decisionErr As String = String.Empty
        Dim runDecisionLimits As Boolean = Me.ckBlandDecisionLimitsEnable.Checked

        If runDecisionLimits Then
            If Not Me.TryGetBlandDecisionLimitInputs(lowerAllowable, upperAllowable, hasSubjectIds, decisionErr) Then
                MsgBox(decisionErr, vbExclamation)
                Exit Sub
            End If
        End If

        Dim projected = Global.BESHStatNG.Excel.Common.PairedOptionPolicy.ProjectBland(Me.cmbBlandMode.SelectedIndex, Me.cmbBlandScale.SelectedIndex,
            Me.optBlandBootstrap.Checked, Me.optBlandBootstrapBCa.Checked, Me.optBlandJackknife.Checked)
        Dim opts As New Global.BESHStatNG.Core.Agreement.BlandAltmanOptions With {
        .Mode = projected.Mode,
        .Scale = projected.Scale,
        .CiMethod = projected.CiMethod,
        .Alpha = CDbl(Me.spinBtnBlandAlpha.Value),
        .UseTDistribution = Me.ckBlandUseTDistribution.Checked,
        .BootstrapReplicates = CInt(Val(Me.tbBlandBootstrapReps.Text)),
        .SubjectIds = subIds,
        .ExcludeSingletonSubjects = Me.ckBlandExcludeSingletonSubjects.Checked,
        .MinSubjects = CInt(Me.spinBtnBlandMinSubjects.Value),
        .MinPairsPerSubject = CInt(Me.spinBtnBlandMinPairs.Value),
        .CheckProportionalBias = Me.ckBlandCheckProportionalBias.Checked,
        .AllowFallbackToSimple = Me.ckBlandAllowFallback.Checked
    }

        Dim selection As New BlandRequestSelection(opts, Me.cmbBlandXAxis.SelectedIndex, Me.cmbBlandPlotMode.SelectedIndex)
        opts = selection.CreateOptions()

        If Not WindowsPairedInputAdapter.Accept(Global.BESHStatNG.Excel.Common.PairedOptionPolicy.ValidateBland(opts, x, y), decisionErr) Then
            MsgBox(decisionErr, vbExclamation)
            Exit Sub
        End If

        Dim referenceName = If(hasSubjectIds, d.varNames(1), d.varNames(0))
        Dim testName = If(hasSubjectIds, d.varNames(2), d.varNames(1))
        Dim physicalRows As Integer() = Nothing
        blandSourceRows.TryGetValue(d, physicalRows)
        Dim axis As New AgreementInputAxis(x.Length, {referenceName, testName}, physicalRows, x, y, subIds)
        Dim preparedInput = BindAgreement(d, x, y, subIds)

        Dim limits = If(runDecisionLimits, New BlandAgreementDecisionLimits(lowerAllowable, upperAllowable), Nothing)
        Dim ba As Global.BESHStatNG.Core.Agreement.BlandAltmanAgreement = Nothing
        Dim captured As AgreementPreparedReport = Nothing
        Dim res As List(Of ResultTable)
        If preparedInput Is Nothing Then
            ba = New Global.BESHStatNG.Core.Agreement.BlandAltmanAgreement(axis.First(), axis.Second(), referenceName, testName, opts)
            Dim fit = ba.Fit()
            res = ba.wrapResults()
            If limits IsNot Nothing Then
                If Not {fit.BiasCI, fit.LowerLoACI, fit.UpperLoACI}.All(
                    Function(interval) Global.BESHStatNG.Core.equivalencetests.EquivalenceNonInferiorityMethods.HasBlandConfidenceInterval(interval)) Then
                    MsgBox("The requested decision-limit assessment needs estimable confidence intervals. Remove the decision limits or select an estimable interval and rerun.", vbExclamation)
                    Exit Sub
                End If
                Dim scaleText As String = If(String.IsNullOrWhiteSpace(Me.cmbBlandScale.Text), "Raw difference", Me.cmbBlandScale.Text)
                limits.AppendTables(res, fit, scaleText)
            End If
        Else
            captured = AgreementExecution.FitNativeBland(preparedInput, selection, limits)
            If limits IsNot Nothing AndAlso captured.Intervals.Any(Function(interval) Not interval.IntervalAvailable) Then
                MsgBox("The requested decision-limit assessment needs estimable confidence intervals. Remove the decision limits or select an estimable interval and rerun.", vbExclamation)
                Exit Sub
            End If
            res = captured.TablesForWriter()
        End If

        Dim presentation As New AgreementReportPlan(AgreementMethod.BlandAltman, res, axis)
        Dim plot = If(presentation.PlotRequested, If(captured Is Nothing, AgreementPlotPayload.FromFitted(ba), captured.Plot), Nothing)
        PublishWorksheetReport(TableDocument(presentation.TablesForWriter()), 1, plot)
    End Sub

    Private Sub RunPassingBablok(d As MultiGroupsPairedDataObj)
        Dim bGrouped As Boolean = False
        Dim preparedInput As PreparedAgreementPairs = Nothing
        Dim x() As Double = Nothing, y() As Double = Nothing, grp() As Object = Nothing
        Dim pb As Global.BESHStatNG.Core.Agreement.PassinbBablok = Nothing

        If d.X.GetLength(1) = 2 Then
            bGrouped = False
        Else
            bGrouped = True
        End If

        If bGrouped Then
            grp = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 0)
            x = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2dblArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 1))
            y = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2dblArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 2))
            preparedInput = BindAgreement(d, x, y, grp)
            pb = New Global.BESHStatNG.Core.Agreement.PassinbBablok(x, y, d.varNames(1), d.varNames(2), grp, d.varNames(0))
            pb.GroupedBlockPassingBablok()
        Else
            x = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2dblArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 0))
            y = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2dblArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(d.X, 1))
            preparedInput = BindAgreement(d, x, y, Nothing)
            pb = New Global.BESHStatNG.Core.Agreement.PassinbBablok(x, y, d.varNames(0), d.varNames(1))
            pb.PassingBablokCI()
        End If

        Dim captured = If(preparedInput Is Nothing, Nothing, AgreementExecution.PassingBablokReport(preparedInput, pb))
        Dim res = If(captured Is Nothing, pb.wrapResults(), captured.TablesForWriter())
        PublishWorksheetReport(TableDocument(res), 1, If(captured Is Nothing, AgreementPlotPayload.FromFitted(pb), captured.Plot))
    End Sub

    Friend Shared Sub WritePassingBablokOutput(tables As List(Of ResultTable), writer As ExcelDnaResultWriter,
                                               approve As Func(Of Integer, Integer, Boolean), drawPlot As System.Action)
        Dim report As New ProcessListofResultTables(tables)
        If Not approve(report.TotRows + tables.Count + tables.Count - 1, report.TotCols) Then Return
        report.writeToSheet(writer, True)
        drawPlot()
    End Sub

    Private Function BindAgreement(data As MultiGroupsPairedDataObj, reference As Double(), test As Double(), keys As Object()) As PreparedAgreementPairs
        Dim capture As LegacyAgreementCapture = Nothing
        If Not agreementCaptures.TryGetValue(data, capture) Then Return Nothing
        Dim roles = If(keys Is Nothing, New AgreementPairRoles(0, 1), New AgreementPairRoles(1, 2, 0))
        Return capture.Bind(data.X, data.varNames, roles, True, reference.Select(Function(value) CObj(value)).ToArray(),
            test.Select(Function(value) CObj(value)).ToArray(), keys)
    End Function

    Private Sub Run2WayNested(d As MultiGroupsPairedDataObj)
        Dim prepared = WindowsAnovaWorkflowAdapter.Nested(d)
        fittedReport.Complete(NestedReport(prepared), publicationInput.InputWarning, blankRowsBetweenTables:=0)
        ReplayPreparedReport()
    End Sub

    Private Sub ReplayPreparedReport()
        fittedReport.Publish(Me, Me.RefEditOutput, Function() If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0)))
    End Sub

    Private Function ReusePreparedReport(inputs As IReadOnlyList(Of Excel2007RefEdit)) As Boolean
        If fittedReport.CanReplay() Then
            ReplayPreparedReport()
            Return True
        End If
        Dim excluded As System.Windows.Forms.Control() = {Me.optWorkbook, Me.optWorksheet, Me.optOutputRange, Me.RefEditOutput}
        Dim optionValues = WorksheetReportSession.ControlOptions(Me, excluded).ToArray()
        fittedReport.Begin(inputs.ToArray(), Function() Not Me.IsDisposed AndAlso
            optionValues.SequenceEqual(WorksheetReportSession.ControlOptions(Me, excluded)))
        inputContextCheck = AddressOf fittedReport.EnsureCurrent
        Return False
    End Function

    Friend Shared Function NestedReport(prepared As AnovaModelReportResult) As OutputDocument
        Dim artifacts As New List(Of OutputArtifact) From {
            New OutputTableArtifact("nested-anova-banner", New ResultTableOutputModel(prepared.Banner, isResultTable:=False))}
        Dim tables = prepared.ToLegacyTables()
        Dim separators = prepared.Separators
        For index = 0 To tables.Count - 1
            If index > 0 AndAlso separators IsNot Nothing Then
                artifacts.Add(New OutputTableArtifact($"nested-anova-separator-{index}",
                    New ResultTableOutputModel(separators(index - 1), isResultTable:=False)))
            End If
            artifacts.Add(New OutputTableArtifact($"nested-anova-table-{index + 1}", tables(index).ToOutputModel()))
        Next
        Return New OutputDocument(artifacts)
    End Function

    Private Shared Function TableDocument(tables As IEnumerable(Of ResultTable)) As OutputDocument
        Return New OutputDocument(tables.Select(Function(table, index)
            Return New OutputTableArtifact($"agreement-table-{index + 1}", table.ToOutputModel())
        End Function))
    End Function

    Private Sub PublishWorksheetReport(document As OutputDocument, gaps As Integer, Optional plot As AgreementPlotPayload = Nothing)
        publicationInput.Verify()
        fittedReport.Complete(document, publicationInput.InputWarning, blankRowsBetweenTables:=gaps, agreement:=plot)
        ReplayPreparedReport()
    End Sub

    Private Sub UpdateBlandAltmanOptionState() Handles cmbBlandMode.SelectedIndexChanged,
                                                   cmbBlandScale.SelectedIndexChanged,
                                                   optBlandAnalytical.CheckedChanged,
                                                   optBlandJackknife.CheckedChanged,
                                                   optBlandBootstrap.CheckedChanged,
                                                   optBlandBootstrapBCa.CheckedChanged,
                                                   ckBlandDecisionLimitsEnable.CheckedChanged
        If Me.cmbBlandMode Is Nothing Then Exit Sub

        Dim repeatedRequested As Boolean = (Me.cmbBlandMode.SelectedIndex <> 1)
        Me.cmbBlandPlotMode.Enabled = repeatedRequested
        Me.ckBlandExcludeSingletonSubjects.Enabled = repeatedRequested
        Me.ckBlandAllowFallback.Enabled = repeatedRequested
        Me.spinBtnBlandMinSubjects.Enabled = repeatedRequested
        Me.spinBtnBlandMinPairs.Enabled = repeatedRequested
        Me.lblBlandMinSubjects.Enabled = repeatedRequested
        Me.lblBlandMinPairs.Enabled = repeatedRequested

        Dim useBootstrap As Boolean = Me.optBlandBootstrap.Checked OrElse Me.optBlandBootstrapBCa.Checked
        Me.tbBlandBootstrapReps.Enabled = useBootstrap
        Me.lblBlandBootstrapReps.Enabled = useBootstrap
        Me.ckBlandUseTDistribution.Enabled = Not useBootstrap

        Me.ApplyBlandDecisionLimitState()
    End Sub

    Private Sub btCompute_Click(sender As Object, e As System.EventArgs) Handles btCompute.Click
        Using WindowsWorksheetIo.BeginCommand()
            ExecuteWorksheetAnalysis(sender, e)
        End Using
    End Sub

    Private Sub ExecuteWorksheetAnalysis(sender As Object, e As System.EventArgs)
        If inputContextCheck IsNot Nothing Then Return
        Try
            Dim errText As String = String.Empty
            Dim Data As MultiGroupsPairedDataObj = Nothing

            'Validate Inputs
            If Me.checkInputs() Then Exit Sub
            Dim activeInputs As New List(Of Excel2007RefEdit) From {Me.RefEdit2_nested, Me.RefEdit3_Data}
            If Me.Tag = HelpTopic.TwoWayNestedANOVA OrElse Not String.IsNullOrWhiteSpace(Me.RefEdit1_Group.Address) Then activeInputs.Add(Me.RefEdit1_Group)
            inputContextCheck = WindowsInputRanges.CaptureInputContext(activeInputs)
            If ReusePreparedReport(activeInputs) Then Return

            'Get Data
            If Me.Tag = HelpTopic.TwoWayNestedANOVA Then
                Data = Me.getData(errText)
            ElseIf Me.Tag = HelpTopic.PassingBablokRegression OrElse Me.Tag = HelpTopic.BlandAltman Then
                Data = Me.getDataPB(errText)
            End If

            If errText <> String.Empty Then
                MsgBox(errText, vbExclamation)
                Exit Sub
            End If

            If Me.Tag = HelpTopic.TwoWayNestedANOVA Then
                Me.Run2WayNested(Data)
            ElseIf Me.Tag = HelpTopic.PassingBablokRegression Then
                Me.RunPassingBablok(Data)
            ElseIf Me.Tag = HelpTopic.BlandAltman Then
                Me.RunBlandAltman(Data)
            End If

        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True)
        Finally
            inputContextCheck = Nothing
            publicationInput = Nothing
            publicationSources = Nothing
            If Not fittedReport.HasReport Then fittedReport.Dispose()
        End Try
    End Sub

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

    Private Function TryGetBlandDecisionLimitInputs(ByRef lowerAllowable As Double, ByRef upperAllowable As Double,
                                                    hasSubjectIds As Boolean, ByRef errText As String) As Boolean
        errText = String.Empty
        lowerAllowable = Double.NaN
        upperAllowable = Double.NaN

        If Not Me.ckBlandDecisionLimitsEnable.Checked Then Return True

        lowerAllowable = ParseUiDouble(Me.tbBlandLowerAllowable.Text, "Lower acceptable limit")
        upperAllowable = ParseUiDouble(Me.tbBlandUpperAllowable.Text, "Upper acceptable limit")

        Return WindowsPairedInputAdapter.Accept(Global.BESHStatNG.Excel.Common.PairedOptionPolicy.ValidateLimits(True, lowerAllowable, upperAllowable), errText)
    End Function

    Private Sub ApplyBlandDecisionLimitState()
        Dim enabled As Boolean = Me.ckBlandDecisionLimitsEnable.Checked

        Me.lblBlandLowerAllowable.Enabled = enabled
        Me.tbBlandLowerAllowable.Enabled = enabled
        Me.lblBlandUpperAllowable.Enabled = enabled
        Me.tbBlandUpperAllowable.Enabled = enabled
        Me.lblBlandDecisionLimitsHelp.Enabled = enabled

        If Not enabled Then
            Me.lblBlandDecisionLimitsHelp.Text = "Enable this to compare the fitted bias and limits of agreement with pre-specified lower and upper acceptable limits."
            Exit Sub
        End If

        Dim scaleText As String = If(Me.cmbBlandScale Is Nothing OrElse Me.cmbBlandScale.SelectedIndex < 0, "the active analysis scale", Me.cmbBlandScale.Text)
        Dim repeatedRequested As Boolean = False
        If Me.cmbBlandMode IsNot Nothing Then repeatedRequested = (Me.cmbBlandMode.SelectedIndex = 2 OrElse Me.cmbBlandMode.SelectedIndex = 0)

        Dim scaleHint As String
        Select Case Me.cmbBlandScale.SelectedIndex
            Case 1, 2, 3
                scaleHint = "Enter the allowable lower and upper limits on the selected percent scale."
            Case 4
                scaleHint = "Enter the allowable lower and upper limits on the selected log-ratio scale."
            Case Else
                scaleHint = "Enter the allowable lower and upper limits on the raw-difference scale."
        End Select

        Dim repeatedHint As String = If(repeatedRequested,
                                    " If the repeated-measures model is used, the assessment is based on the repeated-measures Bland–Altman bias and limits of agreement.",
                                    String.Empty)

        Me.lblBlandDecisionLimitsHelp.Text =
            $"Decision-limit / allowable-bias reporting now follows the current Bland–Altman analysis settings. " &
            $"Limits are interpreted on the current scale ({scaleText})." & Environment.NewLine &
            scaleHint & repeatedHint
    End Sub

End Class
