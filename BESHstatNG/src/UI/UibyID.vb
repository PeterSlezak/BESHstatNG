Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.equivalencetests
Imports BESHStatNG.Core.parametric
Imports System.Runtime.InteropServices.ComTypes
Imports System.Security.Cryptography
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel
Imports BESHStatNG.Excel.Common
Imports System.Windows.Forms

Public Class UibyID
    Private inputContextCheck As System.Action
    Friend Property GroupedColumnOperationFactory As Func(Of String(), WindowsImportOperation)
    Private dunnettInitialized As Boolean
    Private dunnettIsAnova As Boolean
    Private dunnettChoiceVersion As Object
    Friend Delegate Function DunnettAcquisition(ByRef errorText As String) As AssumptionReportInput
    Friend Property DunnettChoiceAcquisition As DunnettAcquisition
    Friend Property DunnettChoiceFault As System.Action(Of Exception)
    Friend Property DunnettInputReferenceCheck As Func(Of String, Boolean, Boolean)

    Private Sub InitializeDunnettPreparation(isAnova As Boolean)
        'Use only the owner's Designer instances. Ignore Designer-time CheckedChanged.
        dunnettIsAnova = isAnova
        ckDunnett.Checked = False
        ckDunnett.Visible = isAnova : ckDunnett.Enabled = isAnova
        cmbDunnettControl.Visible = isAnova : btDunnettChoices.Visible = isAnova
        cmbDunnettControl.DropDownStyle = ComboBoxStyle.DropDownList
        ClearDunnettSelection()
        DunnettChoiceAcquisition = AddressOf AcquireDunnettChoices
        DunnettChoiceFault = AddressOf ReportDunnettChoiceFault
        AddHandler Me.RefEdit1.txtAddress.TextChanged, Sub() ClearDunnettSelection()
        AddHandler Me.RefEdit2.txtAddress.TextChanged, Sub() ClearDunnettSelection()
        dunnettInitialized = True
        UpdateDunnettState()
        ckHsuMcb.Checked = False
        ckHsuMcb.Visible = isAnova : ckHsuMcb.Enabled = isAnova
        cmbHsuMcbBest.Visible = isAnova
        cmbHsuMcbBest.SelectedIndex = 0
        UpdateHsuMcbState()
    End Sub

    Private Sub HsuMcbCheckedChanged(sender As Object, e As System.EventArgs) Handles ckHsuMcb.CheckedChanged
        If dunnettInitialized Then UpdateHsuMcbState()
    End Sub

    Private Sub UpdateHsuMcbState()
        cmbHsuMcbBest.Enabled = dunnettIsAnova AndAlso ckHsuMcb.Checked
    End Sub

    'UI-thread policy only. No inference or acquisition on option changes.
    Friend Function CreateHsuMcbGuiOptions() As HsuMcbOptions
        If Not dunnettIsAnova OrElse Not ckHsuMcb.Checked Then Return Nothing
        If cmbHsuMcbBest.SelectedIndex < 0 OrElse cmbHsuMcbBest.SelectedIndex > 1 Then Throw New ArgumentException("HSU_MCB_DIRECTION: explicitly choose highest or lowest mean as best.")
        Return New HsuMcbOptions(If(cmbHsuMcbBest.SelectedIndex = 0, Global.BESHStatNG.Core.parametric.BestDirection.HighestMean, Global.BESHStatNG.Core.parametric.BestDirection.LowestMean), simultaneousBoundPlot:=True)
    End Function

    Private Sub DunnettCheckedChanged(sender As Object, e As System.EventArgs) Handles ckDunnett.CheckedChanged
        If Not dunnettInitialized Then Return
        ClearDunnettSelection()
        UpdateDunnettState()
    End Sub

    Private Sub DunnettLayoutChanged(sender As Object, e As System.EventArgs) Handles optByID.CheckedChanged, optByColumn.CheckedChanged
        If dunnettInitialized Then ClearDunnettSelection()
    End Sub

    Private Sub UpdateDunnettState()
        cmbDunnettControl.Enabled = dunnettIsAnova AndAlso ckDunnett.Checked
        btDunnettChoices.Enabled = dunnettIsAnova AndAlso ckDunnett.Checked
    End Sub

    Private Sub ClearDunnettSelection()
        If cmbDunnettControl Is Nothing Then Return
        dunnettChoiceVersion = New Object()
        cmbDunnettControl.SelectedIndex = -1
        cmbDunnettControl.Items.Clear()
    End Sub

    Private Sub LoadDunnettChoices(sender As Object, e As System.EventArgs) Handles btDunnettChoices.Click
        If Not dunnettInitialized OrElse Not dunnettIsAnova OrElse Not ckDunnett.Checked OrElse Not btDunnettChoices.Enabled Then Return
        'Invalidate every old identity before validation/acquisition, including faults.
        ClearDunnettSelection()
        Dim version = dunnettChoiceVersion
        Try
            btDunnettChoices.Enabled = False
            Dim errorText As String = ""
            Dim input = DunnettChoiceAcquisition.Invoke(errorText)
            If input Is Nothing OrElse Not String.IsNullOrWhiteSpace(errorText) Then
                Throw New ArgumentException(If(String.IsNullOrWhiteSpace(errorText), "Unable to admit groups. Select valid input ranges containing at least two nonempty finite groups, then retry.", errorText))
            End If
            'Choices validates the entire family before any item is exposed to the UI.
            Dim choices = DunnettControlSelection.Choices(input).ToArray()
            If Not Object.ReferenceEquals(version, dunnettChoiceVersion) OrElse Not ckDunnett.Checked Then Return
            cmbDunnettControl.Items.AddRange(choices)
            cmbDunnettControl.SelectedIndex = -1
        Catch ex As Exception
            ClearDunnettSelection()
            DunnettChoiceFault.Invoke(ex)
        Finally
            UpdateDunnettState()
        End Try
    End Sub

    Private Function AcquireDunnettChoices(ByRef errorText As String) As AssumptionReportInput
        If optByID.Checked = optByColumn.Checked Then Throw New ArgumentException("Select one input layout.")
        'The same reference validation as Run, deliberately excluding output selection.
        If ValidateDunnettInputReferences() Then Throw New ArgumentException("Select valid input ranges, then load control choices again.")
        Dim activeBook = AppGlobals.app.ActiveWorkbook
        Dim sourceBook = If(RefEdit2.ExcelWorkBook, activeBook)
        If ExcelDnaOutputTargetAdapter.TargetIdentity(sourceBook) <> ExcelDnaOutputTargetAdapter.TargetIdentity(activeBook) Then
            Throw New DocumentLifecycleException(DocumentInvalidationReason.ActiveDocumentSwitched)
        End If
        If optByID.Checked Then
            Dim groupBook = If(RefEdit1.ExcelWorkBook, activeBook)
            If ExcelDnaOutputTargetAdapter.TargetIdentity(groupBook) <> ExcelDnaOutputTargetAdapter.TargetIdentity(sourceBook) Then
                Throw New DocumentLifecycleException(DocumentInvalidationReason.DocumentChanged)
            End If
            If WorksheetNameFromRefAdress(RefEdit1.InputAddress(), True) <> WorksheetNameFromRefAdress(RefEdit2.InputAddress(), True) Then
                Throw New ArgumentException("Input reference ranges must be on the same worksheet.")
            End If
        End If
        Dim data = getDataMultipleGroups(errorText)
        If data Is Nothing OrElse Not String.IsNullOrWhiteSpace(errorText) Then Return Nothing
        Return WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
    End Function

    Friend Function ValidateDunnettInputReferences() As Boolean
        Return checkInputs(includeOutput:=False, referenceCheck:=DunnettInputReferenceCheck)
    End Function

    Private Sub ReportDunnettChoiceFault(ex As Exception)
        If TypeOf ex Is ArgumentException Then
            MsgBox(If(String.IsNullOrWhiteSpace(ex.Message), "Unable to load control choices. Check the input ranges and retry.", ex.Message), vbExclamation)
        ElseIf TypeOf ex Is SpreadsheetInputValidationException OrElse TypeOf ex Is DocumentLifecycleException OrElse TypeOf ex Is System.Runtime.InteropServices.COMException Then
            ShowPilotFault(UserFaultMapper.FromException(ex), Nothing)
        Else
            CoreServices.Errors.LogAndThrow(ex, False, True)
        End If
    End Sub

    'Read on the UI thread before the existing immutable capture/worker boundary.
    Friend Function CreateDunnettGuiOptions() As DunnettOptions
        If Not dunnettIsAnova OrElse Not ckDunnett.Checked Then Return Nothing
        Dim control = TryCast(cmbDunnettControl.SelectedItem, DunnettControlSelection)
        If control Is Nothing Then Throw New ArgumentException("DUNNETT_CONTROL: load choices and explicitly select one admitted control; no default is inferred.")
        Return New DunnettOptions(control, simultaneousCiPlot:=True)
    End Function

    Friend Sub ValidateDunnettGuiRequest(options As DunnettOptions, input As AssumptionReportInput, alpha As Double)
        Try
            options.Validate(input, alpha)
        Catch ex As ArgumentException
            ClearDunnettSelection()
            Throw
        End Try
    End Sub
    Private Const BoxPlotLegacyPaletteIndex As Integer = 4
    Private ReadOnly executionDispatcher As New WindowsExecutionDispatcher()
    Private optionalDestination As OptionalChartDestinationSnapshot
    Private optionalChartOperations As OptionalChartCaptureOperations
    Friend Property OptionalChartOperationsFactory As Func(Of OptionalChartCaptureOperations)
    Friend ReadOnly Property CapturedOptionalDestination As OptionalChartDestinationSnapshot
        Get
            Return optionalDestination
        End Get
    End Property
    Private optionalChartRun As OptionalChartInputGuard
    Private executionRun As WindowsExecutionRun
    Private executionPanel As System.Windows.Forms.TableLayoutPanel
    Private executionCancel As System.Windows.Forms.Button
    Private executionLabel As System.Windows.Forms.Label
    Private executionToolTip As System.Windows.Forms.ToolTip
    Private lastPilotFault As UserFault
    Private pilotWorkbook As Workbook
    Private pilotWorksheet As Worksheet
    Private pilotTarget As SpreadsheetOutputTarget
    Private pilotAcquisitionBookId As String

    Private Sub BindPilotLifecycle(run As WindowsExecutionRun)
        Dim app = AppGlobals.app
        Dim owner As Workbook = app.ActiveWorkbook
        run.BindInputAddresses(Me.RefEdit2.InputAddress(), If(Me.optByID.Checked, Me.RefEdit1.InputAddress(), Me.RefEdit1.Address))
        run.Lifecycle = WindowsDocumentLifecycle.Create(app)
        Dim sourceSheet = WorksheetFromRefAdress(run.SourceAddress, If(Me.RefEdit2.ExcelWorkBook, owner))
        Dim sourceBook = DirectCast(sourceSheet.Parent, Workbook)
        pilotAcquisitionBookId = ExcelDnaOutputTargetAdapter.TargetIdentity(sourceBook)
        run.Lifecycle.Watch(Function() WindowsDocumentLifecycle.Observe(app, sourceBook, sourceSheet))
        If Me.optByID.Checked Then
            Dim groupSheet = WorksheetFromRefAdress(run.GroupAddress, If(Me.RefEdit1.ExcelWorkBook, owner))
            Dim groupBook = DirectCast(groupSheet.Parent, Workbook)
            If ExcelDnaOutputTargetAdapter.TargetIdentity(groupBook) <> pilotAcquisitionBookId Then Throw New DocumentLifecycleException(DocumentInvalidationReason.DocumentChanged)
            run.Lifecycle.Watch(Function() WindowsDocumentLifecycle.Observe(app, groupBook, groupSheet))
        End If
        pilotTarget = New SpreadsheetOutputTarget With {.Destination = SpreadsheetOutputDestination.CurrentWorksheet,
            .WorksheetName = Nothing, .StartRow = 1, .StartColumn = 1}
        pilotWorkbook = Nothing : pilotWorksheet = Nothing
        If Me.optWorkbook.Checked Then
            pilotTarget.Destination = SpreadsheetOutputDestination.NewWorkbook
        ElseIf Me.optWorksheet.Checked Then
            pilotTarget.Destination = SpreadsheetOutputDestination.NewWorksheet
            pilotWorkbook = owner
            run.Lifecycle.Watch(Function() WindowsDocumentLifecycle.Observe(app, owner, Nothing), requiresWorksheet:=False)
        Else
            pilotWorksheet = WorksheetFromRefAdress(Me.RefEditOutput.OutputAddress(), If(Me.RefEditOutput.ExcelWorkBook, owner))
            pilotWorkbook = DirectCast(pilotWorksheet.Parent, Workbook)
            Dim region As Range = pilotWorksheet.Range(Me.RefEditOutput.OutputAddress())
            pilotTarget.StartRow = region.Row : pilotTarget.StartColumn = region.Column
            pilotTarget.WorksheetName = pilotWorksheet.Name
            Dim boundBook = pilotWorkbook, boundSheet = pilotWorksheet
            run.Lifecycle.Watch(Function() WindowsDocumentLifecycle.Observe(app, boundBook, boundSheet))
        End If
        run.Lifecycle.EnsureCurrent()
    End Sub

    Private Sub EnsurePilotAcquisition()
        inputContextCheck?.Invoke()
        If executionRun Is Nothing Then Return
        executionRun.Lifecycle.EnsureCurrent()
        ' The existing importer resolves legacy sheet-qualified strings in the active book.
        ' Reject a switch instead of allowing it to read a same-named sheet in another book.
        If ExcelDnaOutputTargetAdapter.TargetIdentity(AppGlobals.app.ActiveWorkbook) <> pilotAcquisitionBookId Then
            Throw New DocumentLifecycleException(DocumentInvalidationReason.ActiveDocumentSwitched)
        End If
    End Sub

    'This constructor initializes the actual Designer and managed input-choice policy
    'without acquiring an Excel connector. The normal constructor uses the same path.
    Friend Sub New(tagn As Integer)
        InitializeComponent()
        Me.Tag = tagn
        InitializeDunnettPreparation(tagn = HelpTopic.OneWayANOVA)
        Me.ckCochranC.Checked = False
        Me.ckCochranC.Enabled = tagn = HelpTopic.OneWayANOVA OrElse tagn = HelpTopic.HomogeneityOfVariance
        Me.ckCochranC.Visible = Me.ckCochranC.Enabled
    End Sub

    Sub New(analysis As String, tagn As Integer)
        Me.New(tagn)

        Me.RefEdit1.ExcelConnector = AppGlobals.app
        Me.RefEdit2.ExcelConnector = AppGlobals.app
        Me.RefEditOutput.ExcelConnector = AppGlobals.app
        Me.Text = analysis
        If tagn = HelpTopic.OneWayANOVA OrElse tagn = HelpTopic.KruskalWallisTest Then
            ' Real WinForms controls (rather than unbordered ToolStrip text items) make
            ' cancellation discoverable in the Excel-DNA modeless form.
            executionCancel = New System.Windows.Forms.Button With {
                .Text = "&Cancel execution", .Enabled = False, .Dock = DockStyle.Fill,
                .UseVisualStyleBackColor = True}
            executionLabel = New System.Windows.Forms.Label With {
                .Text = "Ready", .Dock = DockStyle.Fill, .AutoEllipsis = True,
                .TextAlign = System.Drawing.ContentAlignment.MiddleLeft}
            executionPanel = New System.Windows.Forms.TableLayoutPanel With {
                .Dock = DockStyle.Bottom, .ColumnCount = 2, .RowCount = 1,
                .Height = 36, .Padding = New Padding(6, 4, 6, 4), .TabIndex = 100}
            executionPanel.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 152))
            executionPanel.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100))
            executionPanel.RowStyles.Add(New RowStyle(SizeType.Percent, 100))
            executionPanel.Controls.Add(executionCancel, 0, 0)
            executionPanel.Controls.Add(executionLabel, 1, 0)
            ' Reserve only the operational Cancel/status row without moving designer controls.
            ClientSize = New System.Drawing.Size(ClientSize.Width, ClientSize.Height + 36)
            Controls.Add(executionPanel)
            AddHandler executionCancel.Click, Sub() executionRun?.Execution.RequestCancellation()
            executionToolTip = New ToolTip()
            executionToolTip.SetToolTip(executionCancel,
                "Cancellation is observed at the next checkpoint. Synchronous calculations and writes cannot be interrupted.")
            AddHandler Me.Disposed, Sub() executionToolTip.Dispose()
        End If
        Me.spinBtnAlpha.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlpha.Minimum, Me.spinBtnAlpha.Maximum)
        Me.spinBtnAlphaOutliers.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlphaOutliers.Minimum, Me.spinBtnAlphaOutliers.Maximum)

        'set all "Options" tab to invisible and then later show just that required based on analysis.
        'options for other outputs https://stackoverflow.com/questions/12740073/programmatically-hide-remove-tabpages-in-vb-net
        Me.TabPage_Options.Parent = Nothing
        Me.TabPage_OptionsDescriptive.Parent = Nothing
        Me.TabPage_OptionsHistogram.Parent = Nothing
        Me.TabPage_OptionsNormalPlot.Parent = Nothing
        Me.TabPage_OptionsSymmetry.Parent = Nothing
        Me.TabPage_OptionsOutliers.Parent = Nothing
        Me.TabPage_OptionsUTT.Parent = Nothing
        Me.TabPage_OptionsCategoricalHistogram.Parent = Nothing
        Me.TabPage_OptionsViolin.Parent = Nothing
        Me.TabPage_OptionsBoxPlot.Parent = Nothing
        Me.TabPage_CDFplot.Parent = Nothing
        Me.TabPage_CDFplotAppearance.Parent = Nothing

        If Me.Tag = HelpTopic.KruskalWallisTest Then
            Me.TabPage_Options.Parent = Me.TabControl1
            Me.ckDescriptiveStatistics.Visible = True
            Me.ckBoxPlot.Visible = True
            Me.grpHomogeneityVariances.Visible = True

        ElseIf Me.Tag = HelpTopic.BoxAndWhiskers Then
            Me.TabPage_OptionsBoxPlot.Parent = Me.TabControl1
            Me.cmbBoxPalette.Items.AddRange(New Object() {"Tableau 10", "Okabe-Ito", "ColorBrewer Set1", "Grayscale", "Legacy BESHStat box plot"})
            Me.cmbBoxPalette.SelectedIndex = 0
            Me.UpdateBoxPlotOptionState()

        ElseIf Me.Tag = HelpTopic.OneWayANOVA Then
            Me.TabPage_Options.Parent = Me.TabControl1
            Me.ckDescriptiveStatistics.Visible = True
            Me.ckBoxPlot.Visible = True
            Me.grpHomogeneityVariances.Visible = True
            Me.grpANOVA1MCP.Visible = True
            Me.ckWelch.Visible = True

        ElseIf Me.Tag = HelpTopic.MannWhitneyTest Then
            Me.TabPage_Options.Parent = Me.TabControl1
            Me.ckDescriptiveStatistics.Visible = True
            Me.ckBoxPlot.Visible = True
            Me.ckEstimateOfShift.Visible = True
            Me.spinBtnAlpha.Visible = True
            Me.lblAlpha.Visible = True

        ElseIf Me.Tag = HelpTopic.UnpairedTTest Then
            Me.TabPage_OptionsUTT.Parent = Me.TabControl1
            Me.spinBtnAlpha_UTT.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlpha_UTT.Minimum, Me.spinBtnAlpha_UTT.Maximum)
            Me.UpdateUnpairedTtestOptionVisibility()
            Me.ApplyUnpairedTtestInputLabels()

        ElseIf Me.Tag = HelpTopic.ROCCurve Then
            Me.TabPage_Options.Parent = Me.TabControl1
            Me.ckDescriptiveStatistics.Visible = True
            Me.spinBtnAlpha.Visible = True
            Me.lblAlpha.Visible = True

        ElseIf Me.Tag = HelpTopic.DescriptiveStatistics Then
            Me.TabPage_OptionsDescriptive.Parent = Me.TabControl1
            Me.ckBoxPlot_Descriptive.Visible = True

        ElseIf Me.Tag = HelpTopic.NormalityTests Then
            Me.TabPage_Options.Parent = Me.TabControl1
            Me.ckDescriptiveStatistics.Visible = True
            Me.ckBoxPlot.Visible = True
            Me.grpKolmogorovSmirnov.Visible=True
            UpdateKsControls()

        ElseIf Me.Tag = HelpTopic.Histogram Then
            Me.TabPage_OptionsHistogram.Parent = Me.TabControl1

        ElseIf Me.Tag = HelpTopic.NormalPlot Then
            Me.TabPage_OptionsNormalPlot.Parent = Me.TabControl1

        ElseIf Me.Tag = HelpTopic.HomogeneityOfVariance Then
            Me.TabPage_Options.Parent = Me.TabControl1
            Me.ckDescriptiveStatistics.Visible = True
            Me.ckBoxPlot.Visible = True
            Me.grpHomogeneityVariances.Visible = True

        ElseIf Me.Tag = HelpTopic.Symmetry Then
            Me.TabPage_OptionsSymmetry.Parent = Me.TabControl1

        ElseIf Me.Tag = HelpTopic.UnivariateOutliers Then
            Me.TabPage_OptionsOutliers.Parent = Me.TabControl1

        ElseIf Me.Tag = HelpTopic.CategoricalHistogram Then
            Me.TabPage_OptionsCategoricalHistogram.Parent = Me.TabControl1
            Me.cmbCatHistPalette.Items.AddRange(New Object() {"Tableau 10", "Okabe-Ito", "ColorBrewer Set1", "Grayscale"})
            Me.cmbCatHistPalette.SelectedIndex = 0
            'Categorical histograms support both long/by-ID and wide/by-column layouts.
            Me.optByID.Checked = True
            Me.optByID.Enabled = True
            Me.optByColumn.Enabled = True
            Me.lblRefedit1.Text = "Group ID:"
            Me.lblRefedit2.Text = "Data:"
            Me.UpdateCategoricalHistogramOptionState()

        ElseIf Me.Tag = HelpTopic.ViolinPlot Then
            Me.TabPage_OptionsViolin.Parent = Me.TabControl1
            Me.cmbViolinBandwidth.Items.AddRange(New Object() {"Silverman (automatic)", "Scott", "Manual"})
            Me.cmbViolinBandwidth.SelectedIndex = 0
            Me.cmbViolinPalette.Items.AddRange(New Object() {"Tableau 10", "Okabe-Ito", "ColorBrewer Set1", "Grayscale"})
            Me.cmbViolinPalette.SelectedIndex = 0
            Me.cmdViolinScaling.Items.AddRange(New Object() {"Equal maximum width", "Equal area", "Width proportional to N"})
            Me.cmdViolinScaling.SelectedIndex = 0
            'Violin plots support both long/by-ID and wide/by-column layouts.
            Me.optByID.Enabled = True
            Me.optByColumn.Enabled = True
            Me.lblRefedit1.Text = "Group ID:"
            Me.lblRefedit2.Text = "Data:"

        ElseIf Me.Tag = HelpTopic.CDFplot Then
            Me.TabPage_CDFplot.Parent = Me.TabControl1
            Me.TabPage_CDFplotAppearance.Parent = Me.TabControl1
            Me.cmbCDFPlotType.Items.AddRange(New Object() {"Empirical CDF", "Empirical CDF + fitted distribution", "Fitted distribution only"})
            Me.cmbCDFPlotType.SelectedIndex = 1

            Me.cmbCDFDistribution.Items.AddRange(New Object() {
                "Normal",
                "Lognormal",
                "3-parameter Lognormal",
                "Gamma",
                "3-parameter Gamma",
                "Exponential",
                "2-parameter Exponential",
                "Smallest Extreme Value",
                "Weibull",
                "3-parameter Weibull",
                "Largest Extreme Value",
                "Logistic",
                "Loglogistic",
                "3-parameter Loglogistic"})
            Me.cmbCDFDistribution.SelectedIndex = 0

            Me.cmbCDFYScale.Items.AddRange(New Object() {"Probability", "Percent"})
            Me.cmbCDFYScale.SelectedIndex = 1

            Me.cmbCDFEmpiricalMethod.Items.AddRange(New Object() {"Exact ECDF", "Minitab median rank"})
            Me.cmbCDFEmpiricalMethod.SelectedIndex = 0

            Me.cmbCDFLegendMode.Items.AddRange(New Object() {"Groups only", "All curves"})
            Me.cmbCDFLegendMode.SelectedIndex = 0

            Me.cmbCDFPalette.Items.AddRange(New Object() {"Tableau 10", "Okabe-Ito", "ColorBrewer Set1", "Grayscale"})
            Me.cmbCDFPalette.SelectedIndex = 0

            'CDF/ECDF plots support both long/by-ID and wide/by-column layouts.
            Me.optByID.Checked = True
            Me.optByID.Enabled = True
            Me.optByColumn.Enabled = True
            Me.lblRefedit1.Text = "Group ID:"
            Me.lblRefedit2.Text = "Data:"

            Me.UpdateCDFOptionState()

        End If

        Me.RefEdit1.txtAddress.Select()
        Me.WireHelp(Me.btnHelp)
    End Sub

    Private Function checkInputs(Optional includeOutput As Boolean = True, Optional referenceCheck As Func(Of String, Boolean, Boolean) = Nothing) As Boolean
        Dim bOut As Boolean
        Dim invalidReference = If(referenceCheck, Function(address As String, singleColumn As Boolean) CheckRefEdit(address, singleColumn))
        'check input data------------------------------
        Dim roles = UnivariateSelectionPolicy.InputRoles(
            Me.Tag = HelpTopic.MannWhitneyTest Or Me.Tag = HelpTopic.UnpairedTTest Or Me.Tag = HelpTopic.ROCCurve,
            Me.optByID.Checked)
        Dim input1 = If(roles.FirstInputRequired, Me.RefEdit1.InputAddress(), Me.RefEdit1.Address)
        Dim input2 = Me.RefEdit2.InputAddress()
        If roles.FirstInputRequired Then
            If invalidReference(input1, roles.InputsMustBeSingleColumn) Then
                Me.TabControl1.SelectedIndex = 0
                RefEditReset(Me.RefEdit1)
                bOut = True
            End If

            If invalidReference(input2, roles.InputsMustBeSingleColumn) Then
                Me.TabControl1.SelectedIndex = 0
                RefEditReset(Me.RefEdit2)
                bOut = True
            End If
        Else
            If invalidReference(input2, False) Then
                Me.TabControl1.SelectedIndex = 0
                RefEditReset(Me.RefEdit2)
                bOut = True
            End If
        End If

        If includeOutput AndAlso Me.optOutputRange.Checked Then
            If invalidReference(Me.RefEditOutput.OutputAddress(), False) Then
                Me.TabControl1.SelectedIndex = 0
                RefEditReset(Me.RefEditOutput)
                bOut = True
            End If
        End If
        Return bOut
    End Function



    Friend Function AcquireMannWhitneyInput(ByRef errorText As String) As TwoGroupsData
        'Use the accepted selected-column Find/physical-row importer, including full columns.
        Dim first = Me.RefEdit1.InputAddress(), second = Me.RefEdit2.InputAddress()
        Dim reader = GroupedRangeReader
        If reader Is Nothing Then
            Dim sourceBook = DirectCast(WorksheetFromRefAdress(second, Me.RefEdit2.ExcelWorkBook).Parent, Workbook)
            If Me.optByID.Checked AndAlso Me.RefEdit1.ExcelWorkBook IsNot Nothing AndAlso ExcelDnaOutputTargetAdapter.TargetIdentity(Me.RefEdit1.ExcelWorkBook) <> ExcelDnaOutputTargetAdapter.TargetIdentity(sourceBook) Then Throw New ArgumentException("Group IDs and values must belong to the same selected workbook.")
            reader = New MannWhitneyRangeReader(sourceBook, Sub() EnsurePilotAcquisition())
        End If
        Dim admitted As MultiGroupsUnpairedData
        If Me.optByID.Checked Then
            admitted = WindowsInputRanges.AcquireGrouped(True, first, second, reader.WorkbookName, AddressOf reader.Read, errorText)
        Else
            Dim firstColumns = WindowsInputRanges.Columns(first), secondColumns = WindowsInputRanges.Columns(second)
            If firstColumns.Length <> 1 OrElse secondColumns.Length <> 1 Then Throw New ArgumentException("Mann-Whitney requires one column per sample.")
            Dim firstReader = If(MannWhitneyFirstReader, GroupedRangeReader)
            If firstReader Is Nothing Then firstReader = New MannWhitneyRangeReader(DirectCast(WorksheetFromRefAdress(first, Me.RefEdit1.ExcelWorkBook).Parent, Workbook), Sub() EnsurePilotAcquisition())
            If (firstColumns(0).WorkbookName <> "" AndAlso Not String.Equals(firstColumns(0).WorkbookName, firstReader.WorkbookName, StringComparison.OrdinalIgnoreCase)) OrElse (secondColumns(0).WorkbookName <> "" AndAlso Not String.Equals(secondColumns(0).WorkbookName, reader.WorkbookName, StringComparison.OrdinalIgnoreCase)) Then Throw New ArgumentException("Input workbook qualifier does not match its selected workbook.")
            'Independent wide samples retain their separate worksheet/workbook
            'contexts and row bounds, as in the original two-import route.
            Dim firstBounds = TryCast(firstReader, IColumnBounds), secondBounds = TryCast(reader, IColumnBounds)
            If firstBounds Is Nothing OrElse secondBounds Is Nothing Then Throw New ArgumentException("Independent sample acquisition requires a bounded selected-column reader.")
            Dim budget As New InputAcquisitionBudget()
            Dim firstBound = firstBounds.BoundColumn(first), secondBound = secondBounds.BoundColumn(second)
            Dim firstArea = WindowsInputRanges.Columns(firstBound)(0), secondArea = WindowsInputRanges.Columns(secondBound)(0)
            budget.AddRange(CLng(firstArea.EndRow) - firstArea.StartRow + 1, 1)
            budget.AddRange(CLng(secondArea.EndRow) - secondArea.StartRow + 1, 1)
            budget.Checkpoint()
            admitted = WindowsUnivariateInputAdapter.SelectCapturedColumns({Global.BESHStatNG.Excel.Common.UnivariateSelectionPolicy.CaptureImportedColumn(firstReader.Read(firstBound, -1)), Global.BESHStatNG.Excel.Common.UnivariateSelectionPolicy.CaptureImportedColumn(reader.Read(secondBound, -1))}, errorText)
        End If
        If admitted Is Nothing OrElse admitted.X.Length <> 2 Then
            errorText = "Mann–Whitney requires exactly two admitted nonempty groups."
            Return Nothing
        End If
        Return New TwoGroupsData With {.X1 = admitted.X(0), .X2 = admitted.X(1), .name1 = admitted.varNames(0), .name2 = admitted.varNames(1)}
    End Function

    Friend Function CaptureOptionalChartInput(twoSamples As Boolean) As OptionalChartInputGuard
        If optionalChartRun IsNot Nothing Then Throw New InvalidOperationException("An analysis is already running on this form.")
        ResetOptionalDestination()
        Dim kind = SelectedOptionalDestination(), firstRequired = twoSamples OrElse Me.optByID.Checked
        Dim version = dunnettChoiceVersion, stamp = OptionalChartUiStamp()
        Dim controlsCurrent = CaptureOptionalControlVersions(firstRequired, kind)
        Dim document As WindowsDocumentLifecycle = Nothing, destination As WindowsDocumentLifecycle = Nothing
        Dim guard As OptionalChartInputGuard = Nothing, sources As New List(Of DocumentLifecycleLease)
        Try
            If OptionalChartLifecycle IsNot Nothing AndAlso OptionalChartOperationsFactory Is Nothing Then
                'Retained legacy lifecycle hook; destination tests use the production branch below.
                document = OptionalChartLifecycle.Invoke()
                destination = If(OptionalChartDestination Is Nothing, New WindowsDocumentLifecycle, OptionalChartDestination.Invoke())
            Else
                Dim host = If(OptionalChartOperationsFactory Is Nothing, CreateNativeOptionalChartOperations(), OptionalChartOperationsFactory.Invoke())
                If host Is Nothing Then Throw New InvalidOperationException("Output capture operations are unavailable.")
                optionalChartOperations = host
                document = host.CreateLifecycle(False)
                destination = host.CreateLifecycle(True)
                host.CaptureSources.Invoke(document, sources, firstRequired)
                optionalDestination = OptionalChartDestinationSnapshot.Capture(kind, host.SourceWorkbook, host.ReadOutputAddress, host.ResolveOutput)
                If kind <> 2 Then
                    Dim target = optionalDestination
                    destination.Watch(Function() host.ObserveDestination(target.Workbook, target.Worksheet), requiresWorksheet:=kind = 0)
                End If
            End If
            guard = New OptionalChartInputGuard(document, Function() Not IsDisposed AndAlso Not Disposing AndAlso
                (Not firstRequired OrElse Object.ReferenceEquals(version, dunnettChoiceVersion)) AndAlso
                stamp = OptionalChartUiStamp() AndAlso controlsCurrent(), sources, destination)
            If optionalChartOperations IsNot Nothing Then optionalChartOperations.AttachInputEvents.Invoke(guard)
            guard.EnsureCurrent()
            Return guard
        Catch
            Try
                If guard IsNot Nothing Then
                    guard.Dispose()
                Else
                    Try : document?.Dispose() : Finally : destination?.Dispose() : End Try
                End If
            Finally
                ResetOptionalDestination()
            End Try
            Throw
        End Try
    End Function

    Private Function CaptureOptionalControlVersions(firstRequired As Boolean, kind As Integer) As Func(Of Boolean)
        Dim selected As New List(Of Excel2007RefEdit) From {Me.RefEdit2}
        If firstRequired Then selected.Add(Me.RefEdit1)
        If kind = 0 Then selected.Add(Me.RefEditOutput)
        Dim books = selected.Select(Function(control) control.ExcelWorkBook).ToArray()
        Dim generations = selected.Select(Function(control) control.InputGeneration).ToArray()
        Dim workbookGenerations = selected.Select(Function(control) control.WorkbookGeneration).ToArray()
        Return Function()
            For index = 0 To selected.Count - 1
                Dim control = selected(index)
                If control.IsDisposed OrElse control.InputGeneration <> generations(index) OrElse
                    control.WorkbookGeneration <> workbookGenerations(index) OrElse
                    Not Object.ReferenceEquals(books(index), control.ExcelWorkBook) Then Return False
            Next
            Return True
        End Function
    End Function

    Private Function CreateNativeOptionalChartOperations() As OptionalChartCaptureOperations
        Dim sourceBook As Workbook = Nothing
        Return New OptionalChartCaptureOperations With {
            .CreateLifecycle = Function(outputOnly) WindowsDocumentLifecycle.Create(AppGlobals.app, outputOnly),
            .CaptureSources = Sub(document, sources, firstRequired)
                Dim selectedBook = Me.RefEdit2.ExcelWorkBook
                If selectedBook Is Nothing Then Throw New ArgumentException("The selected data workbook is unavailable; select the data again.")
                Dim sourceSheet = WorksheetFromRefAdress(Me.RefEdit2.InputAddress(), selectedBook)
                sourceBook = DirectCast(sourceSheet.Parent, Workbook)
                If Not Object.ReferenceEquals(sourceBook, selectedBook) Then Throw New ArgumentException("The selected data workbook changed.")
                Dim capturedBook = sourceBook
                sources.Add(document.Watch(Function() WindowsDocumentLifecycle.Observe(AppGlobals.app, capturedBook, sourceSheet)))
                If firstRequired Then
                    Dim firstOwner = Me.RefEdit1.ExcelWorkBook
                    If firstOwner Is Nothing Then Throw New ArgumentException("The selected first input workbook is unavailable; select the input again.")
                    Dim firstSheet = WorksheetFromRefAdress(Me.RefEdit1.InputAddress(), firstOwner)
                    Dim firstBook = DirectCast(firstSheet.Parent, Workbook)
                    If Not Object.ReferenceEquals(firstBook, firstOwner) Then Throw New ArgumentException("The selected first input workbook changed.")
                    sources.Add(document.Watch(Function() WindowsDocumentLifecycle.Observe(AppGlobals.app, firstBook, firstSheet)))
                End If
            End Sub,
            .SourceWorkbook = Function() DirectCast(sourceBook, Object),
            .ReadOutputAddress = Function() Me.RefEditOutput.OutputAddress(),
            .ResolveOutput = Function(address)
                Dim selectedBook = Me.RefEditOutput.ExcelWorkBook
                If selectedBook Is Nothing Then Throw New ArgumentException("The selected output workbook is unavailable; select an output cell again.")
                Dim sheet = WorksheetFromRefAdress(address, selectedBook), book = DirectCast(sheet.Parent, Workbook)
                If Not Object.ReferenceEquals(book, selectedBook) Then Throw New ArgumentException("The selected output workbook changed.")
                Return Tuple.Create(DirectCast(book, Object), DirectCast(sheet, Object))
            End Function,
            .ObserveDestination = Function(book, sheet) WindowsDocumentLifecycle.Observe(AppGlobals.app, DirectCast(book, Workbook), DirectCast(sheet, Worksheet)),
            .AttachInputEvents = AddressOf AttachOptionalInputEvents,
            .NewWorkbookWriter = Function()
                Dim writer As New ExcelDnaResultWriter
                writer.wb = AppGlobals.app.Workbooks.Add()
                writer.ws = DirectCast(writer.wb.Worksheets(1), Worksheet)
                Return writer
            End Function,
            .NewWorksheetWriter = Function(book)
                Dim selectedBook = DirectCast(book, Workbook)
                If selectedBook Is Nothing OrElse Not Object.ReferenceEquals(selectedBook.Application.Workbooks.Item(selectedBook.Name), selectedBook) Then Throw New ArgumentException("The selected destination workbook is no longer available.")
                Dim writer As New ExcelDnaResultWriter With {.wb = selectedBook}
                writer.ws = DirectCast(selectedBook.Worksheets.Add(), Worksheet)
                Return writer
            End Function,
            .RangeWriter = Function(book, sheet, address)
                Dim writer As New ExcelDnaResultWriter With {.wb = DirectCast(book, Workbook), .ws = DirectCast(sheet, Worksheet)}
                Dim range = writer.ws.Range(address)
                writer.setRowPointer(range.Row) : writer.setColumnPointer(range.Column)
                Return writer
            End Function,
            .WriterTarget = Function(writer)
                Dim sheet = writer.ws, book = DirectCast(sheet.Parent, Workbook)
                If ExcelDnaOutputTargetAdapter.TargetIdentity(book) <> ExcelDnaOutputTargetAdapter.TargetIdentity(writer.wb) Then Throw New ArgumentException("The output writer workbook changed.")
                Return Tuple.Create(DirectCast(writer.wb, Object), DirectCast(sheet, Object))
            End Function}
    End Function

    Private Sub AttachOptionalInputEvents(guard As OptionalChartInputGuard)
        Dim events = DirectCast(AppGlobals.app, AppEvents_Event), ownerThread = System.Threading.Thread.CurrentThread.ManagedThreadId
        Dim notify As System.Action(Of Object) = Sub(changed)
            If System.Threading.Thread.CurrentThread.ManagedThreadId <> ownerThread Then
                guard.NoticeDataChange(Nothing, Nothing) : Return
            End If
            Try
                Dim sheet = TryCast(changed, Worksheet)
                If sheet IsNot Nothing Then guard.NoticeDataChange(ExcelDnaOutputTargetAdapter.TargetIdentity(sheet.Parent), ExcelDnaOutputTargetAdapter.TargetIdentity(sheet))
            Catch
                guard.NoticeDataChange(Nothing, Nothing)
            End Try
        End Sub
        Dim changedHandler As AppEvents_SheetChangeEventHandler = Sub(sheet, target) notify(sheet)
        Dim calculatedHandler As AppEvents_SheetCalculateEventHandler = Sub(sheet) notify(sheet)
        Dim detach As System.Action = Sub()
            Try : RemoveHandler events.SheetChange, changedHandler : Catch : End Try
            Try : RemoveHandler events.SheetCalculate, calculatedHandler : Catch : End Try
        End Sub
        guard.AttachDetach(detach)
        Try
            AddHandler events.SheetChange, changedHandler
            AddHandler events.SheetCalculate, calculatedHandler
        Catch
            guard.Dispose() : Throw New DocumentLifecycleException(DocumentInvalidationReason.Unverifiable)
        End Try
    End Sub

    Private Sub ResetOptionalDestination()
        optionalDestination = Nothing : optionalChartOperations = Nothing
    End Sub

    Friend Sub EndOptionalChartRun()
        Try
            optionalChartRun?.Dispose()
        Finally
            optionalChartRun = Nothing
            ResetOptionalDestination()
        End Try
    End Sub
    Private Function OptionalChartUiStamp() As String
        Dim stamp=String.Join("|", {If(Me.Tag = HelpTopic.MannWhitneyTest OrElse Me.optByID.Checked, Me.RefEdit1.Address, ""), Me.RefEdit2.Address, If(SelectedOptionalDestination() = 0, Me.RefEditOutput.Address, ""), CStr(Me.Tag), CStr(Me.optByID.Checked), CStr(Me.optByColumn.Checked), CStr(Me.optWorksheet.Checked), CStr(Me.optWorkbook.Checked), CStr(Me.ckCochranC.Checked), CStr(GetHomogeneityMethods()), If(Me.Tag = HelpTopic.HomogeneityOfVariance, AppGlobals.DefaultAlpha.ToString(Globalization.CultureInfo.InvariantCulture), ""), CStr(Me.ckEstimateOfShift.Checked), CStr(Me.ckDescriptiveStatistics.Checked), CStr(Me.ckBoxPlot.Checked), Me.spinBtnAlpha.Value.ToString(Globalization.CultureInfo.InvariantCulture)})
        If Me.Tag=HelpTopic.NormalityTests AndAlso Me.ckKolmogorovSmirnov.Checked Then stamp &= "|KS|" & String.Join("|",{Me.cmbKsNullMode.SelectedIndex.ToString(),Me.txtKsMean.Text,Me.txtKsStandardDeviation.Text,Me.cmbKsReplicates.SelectedIndex.ToString(),AppGlobals.DefaultAlpha.ToString(Globalization.CultureInfo.InvariantCulture)})
        If Me.Tag=HelpTopic.UnivariateOutliers AndAlso Me.optGrubbs.Checked Then stamp &= "|Grubbs|" & String.Join("|",{CStr(Me.optGrubbs.Checked),CStr(Me.optRosner.Checked),CStr(Me.ckDescriptive_Outliers.Checked),CStr(Me.ckBoxPlot_Outliers.Checked),Me.spinBtnAlphaOutliers.Value.ToString(Globalization.CultureInfo.InvariantCulture)})
        Return stamp
    End Function
    Private Shared Function OptionalChartConsent(guard As OptionalChartInputGuard, confirm As Func(Of Boolean)) As Boolean
        guard?.EnsureCurrent()
        Dim answer = confirm()
        guard?.EnsureCurrent()
        Return answer
    End Function
    Private Shared Sub WriteOptionalChartTables(guard As OptionalChartInputGuard, write As System.Action)
        guard?.EnsureCurrent() : write()
    End Sub

    Friend Property MannWhitneyFirstReader As IGroupedRangeReader
    Friend Property OptionalChartLifecycle As Func(Of WindowsDocumentLifecycle)
    Friend Property OptionalChartDestination As Func(Of WindowsDocumentLifecycle)
    Friend Function SelectedOptionalDestination() As Integer
        Return If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0))
    End Function
    Private Function UsesOptionalChartRun() As Boolean
        Return Me.Tag = HelpTopic.MannWhitneyTest OrElse (Me.Tag = HelpTopic.HomogeneityOfVariance AndAlso Me.ckCochranC.Checked) OrElse
            (Me.Tag = HelpTopic.NormalityTests AndAlso Me.ckKolmogorovSmirnov.Checked) OrElse (Me.Tag = HelpTopic.UnivariateOutliers AndAlso Me.optGrubbs.Checked)
    End Function
    Friend Function BeginOptionalChartRun() As OptionalChartInputGuard
        If optionalChartRun IsNot Nothing Then Throw New InvalidOperationException("An analysis is already running on this form.")
        If Not UsesOptionalChartRun() Then
            ResetOptionalDestination() : Return Nothing
        End If
        optionalChartRun = CaptureOptionalChartInput(Me.Tag = HelpTopic.MannWhitneyTest)
        Return optionalChartRun
    End Function
    Private Sub BindOptionalOutput(guard As OptionalChartInputGuard, writer As ExcelDnaResultWriter)
        If guard Is Nothing Then Return
        If optionalChartOperations Is Nothing Then
            Dim sheet = writer.ws, book = DirectCast(sheet.Parent, Workbook)
            guard.WatchOutput(Function() WindowsDocumentLifecycle.Observe(AppGlobals.app, book, sheet))
            Return
        End If
        Dim target = optionalChartOperations.WriterTarget(writer), captured = optionalDestination
        If target Is Nothing OrElse target.Item1 Is Nothing OrElse target.Item2 Is Nothing OrElse captured Is Nothing Then Throw New ArgumentException("The created output target is unavailable.")
        If captured.Kind <> 2 AndAlso Not Object.ReferenceEquals(captured.Workbook, target.Item1) Then Throw New ArgumentException("The output workbook does not match the captured destination.")
        If captured.Kind = 0 AndAlso Not Object.ReferenceEquals(captured.Worksheet, target.Item2) Then Throw New ArgumentException("The output worksheet does not match the captured destination.")
        Dim host = optionalChartOperations
        guard.WatchOutput(Function() host.ObserveDestination(target.Item1, target.Item2))
    End Sub
    Private Sub OptionalChartFailure(failure As Exception)
        Try
            CoreServices.Logger.Warn("Numeric tables written; comparative/variance chart drawing failed. Code " & UserFaultMapper.FromException(failure).Code)
        Catch
            'A logging failure must not replace the chart-only user notice.
        End Try
        MsgBox("The statistical tables were written successfully, but the chart could not be created. Existing charts were preserved.", vbExclamation, "Chart only failure")
    End Sub
    Friend Property GroupedRangeReader As IGroupedRangeReader

    Friend Function getDataMultipleGroups(ByRef strErr As String) As MultiGroupsUnpairedData
        EnsurePilotAcquisition()
        Dim dataAddress = If(executionRun Is Nothing, Me.RefEdit2.InputAddress(), executionRun.SourceAddress)
        Dim groupAddress = If(executionRun Is Nothing, If(Me.optByID.Checked, Me.RefEdit1.InputAddress(), Me.RefEdit1.Address), executionRun.GroupAddress)
        Dim reader = GroupedRangeReader
        If reader Is Nothing Then reader = New ExcelGroupedRangeReader(DirectCast(WorksheetFromRefAdress(dataAddress, Me.RefEdit2.ExcelWorkBook).Parent, Workbook),
            Sub()
                executionRun?.Checkpoint(ExecutionStage.Acquisition)
                EnsurePilotAcquisition()
            End Sub)
        If Me.Tag=HelpTopic.UnivariateOutliers AndAlso Me.optGrubbs.Checked Then Return WindowsGrubbsInput.Acquire(Me.optByID.Checked,groupAddress,dataAddress,reader.WorkbookName,AddressOf reader.Read,strErr,TryCast(reader,IColumnBounds))
        Return WindowsInputRanges.AcquireGrouped(Me.optByID.Checked, groupAddress, dataAddress, reader.WorkbookName, AddressOf reader.Read, strErr,TryCast(reader,IColumnBounds))
    End Function

    Friend NotInheritable Class GroupedContinuousInputData
        Public Values() As Double
        Public Groups() As Object
        Public ContinuousName As String
        Public GroupName As String
    End Class

    Friend Function getGroupedContinuousData(ByRef strErr As String) As GroupedContinuousInputData
        If Me.Tag = HelpTopic.CategoricalHistogram Then Return AcquireCategoricalHistogramInput(strErr)
        If Me.optByColumn.Checked Then
            Return Me.getGroupedContinuousDataByColumn(strErr)
        End If

        Return Me.getGroupedContinuousDataById(strErr)
    End Function

    ''' <summary>Categorical histogram acquisition retains its selected-workbook transport
    ''' and explicit header policy; violin uses its preflighted form operation below.</summary>
    Private Function AcquireCategoricalHistogramInput(ByRef strErr As String) As GroupedContinuousInputData
        EnsurePilotAcquisition()
        Dim dataAddress = Me.RefEdit2.InputAddress(), groupAddress = If(Me.optByID.Checked, Me.RefEdit1.InputAddress(), "")
        Dim columns = WindowsInputRanges.Columns(dataAddress), groupColumns = If(Me.optByID.Checked, WindowsInputRanges.Columns(groupAddress), New Global.BESHStatNG.Excel.Common.SpreadsheetRangeAddress() {})
        Dim reader = GroupedRangeReader
        If reader Is Nothing Then
            Dim selectedBook = DirectCast(WorksheetFromRefAdress(dataAddress, Me.RefEdit2.ExcelWorkBook).Parent, Workbook)
            If Me.optByID.Checked Then
                Dim groupBook = Me.RefEdit1.ExcelWorkBook
                If groupBook Is Nothing OrElse Not String.Equals(groupBook.FullName, selectedBook.FullName, StringComparison.OrdinalIgnoreCase) Then
                    strErr = "Categorical and continuous variables must be on the same worksheet in the same workbook." : Return Nothing
                End If
            End If
            reader = New MannWhitneyRangeReader(selectedBook, Sub() EnsurePilotAcquisition())
        End If
        For Each column In columns.Concat(groupColumns)
            If (column.WorkbookName <> "" AndAlso Not String.Equals(column.WorkbookName, reader.WorkbookName, StringComparison.OrdinalIgnoreCase)) OrElse
                Not String.Equals(column.WorksheetName, columns(0).WorksheetName, StringComparison.OrdinalIgnoreCase) Then
                strErr = "Categorical and continuous variables must belong to the selected workbook and worksheet." : Return Nothing
            End If
        Next
        If Me.optByID.Checked Then
            If columns.Length <> 1 OrElse groupColumns.Length <> 1 Then
                strErr = "This plot requires one grouping column and one continuous data column." : Return Nothing
            End If
            If columns(0).StartRow <> groupColumns(0).StartRow OrElse columns(0).EndRow <> groupColumns(0).EndRow Then
                strErr = "Categorical and continuous variable ranges must start on the same row and contain the same number of rows." : Return Nothing
            End If
            Dim qualifiedData = WindowsInputRanges.Qualified(columns(0))
            Dim joined = WindowsInputRanges.Qualified(groupColumns(0)) & "," & qualifiedData.Substring(qualifiedData.LastIndexOf("!"c) + 1)
            Dim imported = reader.Read(joined, 0)
            If imported.bZeroValid OrElse imported.FinalData Is Nothing OrElse imported.nRows = 0 Then
                strErr = "No valid paired categorical/continuous observations were found." : Return Nothing
            End If
            Return PrepareGroupedContinuousById(imported)
        End If
        Dim values As New List(Of Double), groups As New List(Of Object), usedNames As New Dictionary(Of String, Integer)(StringComparer.CurrentCultureIgnoreCase)
        Dim bounds = TryCast(reader, IColumnBounds), boundedColumns As New List(Of String), budget As New InputAcquisitionBudget()
        For Each column In columns
            Dim address = WindowsInputRanges.Qualified(column)
            If column.StartRow = 1 AndAlso column.EndRow = Global.BESHStatNG.Excel.Common.SpreadsheetRangeAddress.ExcelMaxRows AndAlso bounds Is Nothing Then Throw New ArgumentException("Whole-column categorical acquisition requires a bounded selected-column reader.")
            If bounds IsNot Nothing Then address = bounds.BoundColumn(address)
            Dim bounded = WindowsInputRanges.Columns(address)(0)
            budget.AddRange(CLng(bounded.EndRow) - bounded.StartRow + 1, 1)
            boundedColumns.Add(address)
        Next
        budget.Checkpoint()
        For columnIndex = 0 To columns.Length - 1
            Dim column = columns(columnIndex)
            budget.Checkpoint()
            Dim imported = reader.Read(boundedColumns(columnIndex), -1)
            budget.Checkpoint()
            If imported.bZeroValid OrElse imported.FinalData Is Nothing OrElse imported.nRows = 0 Then Continue For
            Dim firstValue As Object = Nothing
            If imported.CoreTable IsNot Nothing AndAlso imported.CoreTable.FirstSourceRow = column.StartRow AndAlso imported.CoreTable.RowCount > 0 Then firstValue = imported.CoreTable.ObjectMatrix(0, 0)
            Dim isTextHeader = TypeOf firstValue Is String AndAlso CStr(firstValue).Trim() <> ""
            Dim name = If(isTextHeader, CStr(firstValue).Trim(), Global.BESHStatNG.Excel.Common.SpreadsheetRangeAddress.ColumnLetters(column.StartColumn))
            name = MakeUniqueGroupedColumnName(name, usedNames)
            AppendGroupedColumnObservations(imported, isTextHeader, If(isTextHeader, column.StartRow, 0), name, values, groups)
        Next
        If values.Count = 0 Then
            strErr = "No valid continuous observations were found in the selected columns." : Return Nothing
        End If
        Return New GroupedContinuousInputData With {.Values = values.ToArray(), .Groups = groups.ToArray(), .ContinuousName = "Value", .GroupName = "Group"}
    End Function

    Private Function getGroupedContinuousDataByColumn(ByRef strErr As String) As GroupedContinuousInputData
        Dim selected = WindowsInputRanges.Columns(Me.RefEdit2.InputAddress())
        Dim references = selected.Select(Function(column) WindowsInputRanges.Qualified(column)).ToArray()
        Dim operation = If(GroupedColumnOperationFactory IsNot Nothing, GroupedColumnOperationFactory(references),
            ExcelDnaDataImporter.PrepareImports(references, references.Select(Function(address) True).ToArray(), Me.RefEdit2.ExcelWorkBook,
                checkpoint:=Sub() EnsurePilotAcquisition()))
        Dim values As New List(Of Double), groups As New List(Of Object)
        Dim usedGroupNames As New Dictionary(Of String, Integer)(StringComparer.CurrentCultureIgnoreCase)
        For index = 0 To selected.Length - 1
            Dim columnData As New DataObj
            operation.ImportInto(index, columnData)
            If columnData.bZeroValid OrElse columnData.FinalData Is Nothing OrElse columnData.nRows = 0 Then Continue For
            Dim firstValue = columnData.CoreTable.ObjectMatrix(0, 0)
            Dim firstRowIsTextLabel = TypeOf firstValue Is String AndAlso CStr(firstValue).Trim() <> ""
            Dim groupName = If(firstRowIsTextLabel, CStr(firstValue).Trim(), SpreadsheetRangeAddress.ColumnLetters(selected(index).StartColumn))
            groupName = MakeUniqueGroupedColumnName(groupName, usedGroupNames)
            AppendGroupedColumnObservations(columnData, firstRowIsTextLabel,
                If(firstRowIsTextLabel, selected(index).StartRow, 0), groupName, values, groups)
        Next
        operation.Verify()

        If values.Count = 0 Then
            strErr = "No valid continuous observations were found in the selected columns."
            Return Nothing
        End If

        Return New GroupedContinuousInputData With {
            .Values = values.ToArray(),
            .Groups = groups.ToArray(),
            .ContinuousName = "Value",
            .GroupName = "Group"
        }
    End Function

    'Pure post-import preparation seam: the real wide path and managed tests use
    'the same existing header/missing-value behavior without worksheet activation.
    Private Shared Sub AppendGroupedColumnObservations(columnData As DataObj, firstRowIsTextLabel As Boolean,
                                                        sourceFirstRow As Integer, groupName As String,
                                                        values As List(Of Double), groups As List(Of Object))
        Dim columnValues() As Double = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(columnData.DataDbl, 0)
        Dim firstValueIndex As Integer = 0

        'A numeric-looking text header (for example "0") is accepted by DataObj
        'as numeric data. If that first worksheet row was explicitly text, remove
        'it from the plotted observations while retaining it as the group label.
        If firstRowIsTextLabel AndAlso columnData.RowIds IsNot Nothing AndAlso
           columnData.RowIds.Length > 0 AndAlso columnData.RowIds(0) = sourceFirstRow Then
            firstValueIndex = 1
        End If

        For valueIndex As Integer = firstValueIndex To columnValues.Length - 1
            values.Add(columnValues(valueIndex))
            groups.Add(groupName)
        Next
    End Sub



    Private Shared Function MakeUniqueGroupedColumnName(groupName As String, usedNames As Dictionary(Of String, Integer)) As String
        Dim baseName As String = If(String.IsNullOrWhiteSpace(groupName), "Group", groupName.Trim())
        Dim occurrence As Integer = 0

        If usedNames.TryGetValue(baseName, occurrence) Then
            occurrence += 1
            usedNames(baseName) = occurrence
            Return baseName & " (" & occurrence.ToString() & ")"
        End If

        usedNames.Add(baseName, 1)
        Return baseName
    End Function

    Private Function getGroupedContinuousDataById(ByRef strErr As String) As GroupedContinuousInputData
        Try
            Dim inputCheck = WindowsInputRanges.CaptureInputContext({Me.RefEdit1, Me.RefEdit2})
            Dim checkpoint As System.Action = Sub()
                                                  inputCheck()
                                                  EnsurePilotAcquisition()
                                              End Sub
            checkpoint()
            Dim groupAddress = Me.RefEdit1.InputAddress(), dataAddress = Me.RefEdit2.InputAddress()
            Dim groupAreas = WindowsInputRanges.Areas(groupAddress), dataAreas = WindowsInputRanges.Areas(dataAddress)
            If groupAreas.Length <> 1 OrElse dataAreas.Length <> 1 OrElse groupAreas(0).ColumnCount <> 1 OrElse dataAreas(0).ColumnCount <> 1 Then
                strErr = "Each grouping/continuous input must be one continuous column range."
                Return Nothing
            End If

            Dim selectedBook = Me.RefEdit2.ExcelWorkBook, groupBook = Me.RefEdit1.ExcelWorkBook
            If selectedBook IsNot Nothing Then
                If groupBook Is Nothing OrElse Not Object.ReferenceEquals(groupBook, selectedBook) Then
                    strErr = "Categorical and continuous variables must be on the same worksheet in the same workbook."
                    Return Nothing
                End If
            ElseIf GroupedColumnOperationFactory Is Nothing OrElse groupBook IsNot Nothing Then
                Throw New ArgumentException("The selected input workbook is unavailable; select both input columns again.")
            End If
            Dim bookName = If(selectedBook Is Nothing, dataAreas(0).WorkbookName, selectedBook.Name)
            If String.IsNullOrWhiteSpace(bookName) Then Throw New ArgumentException("The selected input workbook must be explicit.")
            Dim joined = WindowsInputRanges.JoinAlignedInputs({groupAddress, dataAddress}, bookName)
            Dim groupReference = SpreadsheetRangeReference.FromAddress(WindowsInputRanges.Qualified(groupAreas(0), False))
            Dim dataReference = SpreadsheetRangeReference.FromAddress(WindowsInputRanges.Qualified(dataAreas(0), False))
            If selectedBook IsNot Nothing Then
                Dim selectedSheet = WorksheetFromRefAdress(dataAddress, selectedBook)
                Dim worksheetRows = CInt(selectedSheet.Rows.Count)
                groupReference = WindowsInputRanges.PlanningReference(groupReference, worksheetRows)
                dataReference = WindowsInputRanges.PlanningReference(dataReference, worksheetRows)
            End If
            If Not WindowsPlotInputPlan.CanShareRows(groupReference, dataReference) Then
                strErr = "Categorical and continuous variable ranges must start on the same row and contain the same number of rows."
                Return Nothing
            End If

            checkpoint()
            Dim operation = If(GroupedColumnOperationFactory IsNot Nothing, GroupedColumnOperationFactory({joined}),
                ExcelDnaDataImporter.PrepareImports({joined}, {True}, selectedBook, checkpoint:=checkpoint))
            checkpoint()
            Dim imported As New DataObj
            operation.ImportInto(0, imported, 0)
            operation.Verify()
            checkpoint()
            If imported.bZeroValid OrElse imported.FinalData Is Nothing OrElse imported.nRows = 0 Then
                strErr = "No valid paired categorical/continuous observations were found."
                Return Nothing
            End If
            If imported.nCols <> 2 Then
                strErr = "This plot requires one grouping column and one continuous data column."
                Return Nothing
            End If
            Return PrepareGroupedContinuousById(imported)
        Catch ex As Runtime.InteropServices.COMException
            Throw New ArgumentException("The selected grouping or continuous input is no longer available; select both columns again.", ex)
        End Try
    End Function

    'Pure post-import preparation seam; no range acquisition or UI execution.
    Private Shared Function PrepareGroupedContinuousById(imported As DataObj) As GroupedContinuousInputData
        Dim out As New GroupedContinuousInputData With {
            .ContinuousName = imported.varNames(1),
            .GroupName = imported.varNames(0)
        }

        ReDim out.Values(imported.nRows - 1)
        ReDim out.Groups(imported.nRows - 1)

        For i As Integer = 0 To imported.nRows - 1
            out.Groups(i) = imported.FinalData(i, 0)
            out.Values(i) = CDbl(imported.FinalData(i, 1))
        Next

        Return out
    End Function

    Private Sub ExecutionFormClosing(sender As Object, e As FormClosingEventArgs) Handles Me.FormClosing
        EndOptionalChartRun()
        If executionRun Is Nothing Then Return
        e.Cancel = True
        executionRun.Execution.RequestCancellation()
    End Sub

    Private Sub ExecutionFormDisposed(sender As Object, e As System.EventArgs) Handles Me.Disposed
        EndOptionalChartRun()
        executionRun?.Execution.RequestCancellation()
        executionRun?.Lifecycle?.Dispose()
    End Sub

    Private Async Sub btCompute_Click(sender As Object, e As System.EventArgs) Handles btCompute.Click
        Dim diagnostic As WindowsDiagnosticRun = Nothing
        Dim run As WindowsExecutionRun = Nothing
        Dim enabledControls As New Dictionary(Of Control, Boolean)()
        Dim priorSynchronizationContext As System.Threading.SynchronizationContext = Nothing
        Dim installedUiContext As Boolean = False
        If optionalChartRun IsNot Nothing OrElse inputContextCheck IsNot Nothing Then Return
        Try
            If Me.Tag = HelpTopic.OneWayANOVA OrElse Me.Tag = HelpTopic.KruskalWallisTest Then
                ' Excel-DNA shows this form modelessly from a Ribbon callback. It may
                ' not have installed a WinForms synchronization context, in which case
                ' a continuation could leave the UI thread. The entire Excel COM
                ' and WinForms continuation must execute on the owning Excel UI thread.
                priorSynchronizationContext = System.Threading.SynchronizationContext.Current
                If Not TypeOf priorSynchronizationContext Is WindowsFormsSynchronizationContext Then
                    System.Threading.SynchronizationContext.SetSynchronizationContext(
                        New WindowsFormsSynchronizationContext())
                    installedUiContext = True
                End If
                run = executionDispatcher.TryBegin()
                If run Is Nothing Then Return
                executionRun = run
                LastSharedWriteOutcome = Nothing
                lastPilotFault = Nothing
                For Each control As Control In Controls
                    If control Is executionPanel Then Continue For
                    enabledControls.Add(control, control.Enabled)
                    control.Enabled = False
                Next
                executionCancel.Enabled = True
                AddHandler run.Execution.Changed, Sub(snapshot)
                                                      If IsDisposed Then Return
                                                      Dim current = run.Execution.Snapshot
                                                      executionLabel.Text = current.State.ToString() & " | " & current.Stage.ToString() &
                                                          If(current.Percent.HasValue, " | " & current.Percent.ToString() & "%", "")
                                                  End Sub
                run.Execution.Start()
                diagnostic = New WindowsDiagnosticRun(If(Me.Tag = HelpTopic.OneWayANOVA,
                    Global.BESHStatNG.Excel.Common.AnalysisIds.OneWayAnova, Global.BESHStatNG.Excel.Common.AnalysisIds.KruskalWallis),
                    CoreServices.TraceExecutionLoggingEnabled, ExcelDnaHost.Diagnostics)
                executionLabel.AccessibleDescription = "Run " & diagnostic.RunId
                If Me.checkInputs() Then
                    diagnostic.Reject()
                    ShowPilotFault(UserFaultMapper.FromAnalysisFault(New AnalysisFault(AnalysisFaultCodes.InvalidRequest, "Invalid selection")), diagnostic)
                    Exit Sub
                End If
                inputContextCheck = CaptureFormInputContext()
                BindPilotLifecycle(run)
                ' Yield once with the normal message loop; all continuations retain UI ownership.
                Await System.Threading.Tasks.Task.Yield()
                run.Checkpoint(ExecutionStage.Validation, 5)
            End If
            Dim errText As String = String.Empty
            Dim MWdata As TwoGroupsData, data As MultiGroupsUnpairedData

            'Validate Inputs
            If Me.Tag = HelpTopic.UnpairedTTest Then
                If Me.ValidateUnpairedTtestOptionInputs() Then Exit Sub
            Else
                If run Is Nothing AndAlso Me.checkInputs() Then
                    If diagnostic IsNot Nothing Then
                        diagnostic.Reject()
                        ShowPilotFault(UserFaultMapper.FromAnalysisFault(New AnalysisFault(AnalysisFaultCodes.InvalidRequest, "Invalid selection")), diagnostic)
                    End If
                    Exit Sub
                End If
            End If
            If inputContextCheck Is Nothing Then inputContextCheck = CaptureFormInputContext()
            BeginOptionalChartRun()
            optionalChartRun?.EnsureCurrent()
            If diagnostic IsNot Nothing Then diagnostic.EnterStage("acquisition")
            If run IsNot Nothing Then run.Checkpoint(ExecutionStage.Acquisition, 10)

            If Me.Tag = HelpTopic.CategoricalHistogram OrElse Me.Tag = HelpTopic.ViolinPlot Then
                Dim groupedData As GroupedContinuousInputData = Me.getGroupedContinuousData(errText)
                If errText <> String.Empty Then
                    MsgBox(errText, vbExclamation)
                    Exit Sub
                End If

                If Me.Tag = HelpTopic.CategoricalHistogram Then
                    Me.RunCategoricalHistogram(groupedData)
                Else
                    Me.RunViolinPlot(groupedData)
                End If

            ElseIf Me.Tag = HelpTopic.MannWhitneyTest Or Me.Tag = HelpTopic.UnpairedTTest Or Me.Tag = HelpTopic.ROCCurve Then

                'Get Data
                MWdata = If(Me.Tag = HelpTopic.MannWhitneyTest, Me.AcquireGuardedMannWhitney(errText), Me.AcquireMannWhitneyInput(errText))
                optionalChartRun?.EnsureCurrent()
                If errText <> String.Empty Then
                    MsgBox(errText, vbExclamation)
                    Exit Sub
                End If
                data = New MultiGroupsUnpairedData
                data.X = {MWdata.X1, MWdata.X2}
                data.varNames = {MWdata.name1, MWdata.name2}

                If Me.Tag = HelpTopic.MannWhitneyTest Then
                    Me.RunMannWhitney(data)
                ElseIf Me.Tag = HelpTopic.UnpairedTTest Then
                    Me.RunTtest(data)
                ElseIf Me.Tag = HelpTopic.ROCCurve Then
                    Me.RunROC(data)
                End If
            Else
                'Get Data
                data = Me.getDataMultipleGroups(errText)
                optionalChartRun?.EnsureCurrent()
                run?.Lifecycle.EnsureCurrent()
                If run IsNot Nothing Then run.Checkpoint(ExecutionStage.Analysis, 30)
                If errText <> String.Empty Then
                    If diagnostic IsNot Nothing Then
                        diagnostic.Reject()
                        ShowPilotFault(UserFaultMapper.FromAnalysisFault(New AnalysisFault(AnalysisFaultCodes.InvalidRequest, "Invalid grouped input")), diagnostic)
                    Else
                        MsgBox(errText, vbExclamation)
                    End If
                    Exit Sub
                End If
                If diagnostic IsNot Nothing Then diagnostic.EnterStage("analysis")

                'Run analysis
                If Me.Tag = HelpTopic.KruskalWallisTest Then
                    Me.RunKruskallWalis(data, diagnostic)
                ElseIf Me.Tag = HelpTopic.BoxAndWhiskers Then
                    Me.RunBoxAndWhiskers(data)
                ElseIf Me.Tag = HelpTopic.OneWayANOVA Then
                    Await Me.RunOneWayANOVA(data, diagnostic)
                ElseIf Me.Tag = HelpTopic.DescriptiveStatistics Then
                    Me.RunDescStat(data)
                ElseIf Me.Tag = HelpTopic.NormalityTests Then
                    Me.RunNormality(data)
                ElseIf Me.Tag = HelpTopic.Histogram Then
                    Me.RunHistogram(data)
                ElseIf Me.Tag = HelpTopic.NormalPlot Then
                    Me.RunNormalPlot(data)
                ElseIf Me.Tag = HelpTopic.HomogeneityOfVariance Then
                    Me.RunHomogeneityVar(data)
                ElseIf Me.Tag = HelpTopic.Symmetry Then
                    Me.RunSymmetry(data)
                ElseIf Me.Tag = HelpTopic.UnivariateOutliers Then
                    Me.RunOutliers(data)
                ElseIf Me.Tag = HelpTopic.CDFplot Then
                    Me.RunCDFPlot(data)
                End If
            End If
        Catch ex As OperationCanceledException When run IsNot Nothing AndAlso ex.CancellationToken = run.Execution.Token AndAlso run.Execution.Snapshot.IsCancellationRequested
            run.Execution.TryFail(ex)
            If Not IsDisposed Then executionLabel.Text = run.FailureDisplay(ex, LastSharedWriteOutcome, If(diagnostic Is Nothing, Nothing, diagnostic.RunId))
        Catch ex As Exception
            If run IsNot Nothing Then run.Execution.TryFail(ex)
            If diagnostic IsNot Nothing Then
                ' Native exception text can contain workbook paths/values. Retain only
                ' the run/stage and a mapped code in the default pilot diagnostic log.
                Try
                    CoreServices.Logger.Warn("ANOVA/KW execution failed. Run " & diagnostic.RunId &
                        " | stage " & If(run Is Nothing, "unknown", run.Execution.Snapshot.Stage.ToString()) &
                        " | code " & UserFaultMapper.FromException(ex).Code)
                Catch
                    ' A logging failure must never mask the original host exception.
                End Try
                If TypeOf ex Is SpreadsheetInputValidationException Then
                    diagnostic.Reject()
                Else
                    diagnostic.Fail()
                End If
                ShowPilotFault(UserFaultMapper.FromOutcome(run.Execution.Snapshot, LastSharedWriteOutcome, ex), diagnostic)
            Else
                CoreServices.Errors.LogAndThrow(ex, False, True)
            End If
        Finally
            inputContextCheck = Nothing
            EndOptionalChartRun()
            If run IsNot Nothing Then
                If Not run.Execution.Snapshot.IsTerminal Then run.Execution.TryFail(New InvalidOperationException("Invocation did not complete."))
                Dim terminalFault = If(lastPilotFault, UserFaultMapper.FromOutcome(run.Execution.Snapshot, LastSharedWriteOutcome))
                run.Dispose()
                pilotWorkbook = Nothing : pilotWorksheet = Nothing : pilotTarget = Nothing
                pilotAcquisitionBookId = Nothing
                executionRun = Nothing
                If Not IsDisposed Then
                    executionLabel.Text = run.Execution.Snapshot.State.ToString() &
                        If(terminalFault Is Nothing, "", " | " & terminalFault.Code) & " | Run " & If(diagnostic Is Nothing, "", diagnostic.RunId)
                    executionToolTip.SetToolTip(executionLabel, UserFaultMapper.FormatDisplay(terminalFault, If(diagnostic Is Nothing, Nothing, diagnostic.RunId)))
                    executionCancel.Enabled = False
                    For Each pair In enabledControls
                        pair.Key.Enabled = pair.Value
                    Next
                End If
            End If
            If diagnostic IsNot Nothing Then
                diagnostic.Dispose()
                If activeSharedOutputRun IsNot Nothing Then activeSharedOutputRun.Diagnostics = Nothing
                activeSharedOutputRun = Nothing
            End If
            If installedUiContext Then
                System.Threading.SynchronizationContext.SetSynchronizationContext(priorSynchronizationContext)
            End If
        End Try
    End Sub

    Private Sub RunOutliers(data As MultiGroupsUnpairedData)
        If Me.optGrubbs.Checked Then
            RunGrubbs(data) : Return
        End If
        Dim method = If(Me.optGrubbs.Checked, AssumptionOutlierMethod.Grubbs,
            If(Me.optRosner.Checked, AssumptionOutlierMethod.Rosner, AssumptionOutlierMethod.None))
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data,
            New AssumptionReportOptions(AssumptionReportKind.Outliers, outlierMethod:=method,
                alpha:=Me.spinBtnAlphaOutliers.Value, descriptive:=Me.ckDescriptive_Outliers.Checked,
                boxSummary:=Me.ckBoxPlot_Outliers.Checked))
        Dim res = prepared.Tables
        Dim box = prepared.Box

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

        If Me.ckBoxPlot_Outliers.Checked Then
            box.SetWs = WriteRes.ws
            box.AddBoxPlot()
        End If
    End Sub

    Private Sub RunSymmetry(data As MultiGroupsUnpairedData)
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data,
            New AssumptionReportOptions(AssumptionReportKind.Symmetry,
                symmetry:=If(Me.optMGG.Checked, AssumptionSymmetryMethod.MiaoGelGastwirth, AssumptionSymmetryMethod.CabilioMasaro),
                descriptive:=Me.ckDescriptive_Symmetry.Checked))
        Dim res = prepared.Tables
        Dim k = data.X.Length
        Dim plots = New List(Of graphics.SymetryPlot)
        If Me.ckSymmetryPlot.Checked Then
            For i = 0 To k - 1
                plots.Add(New graphics.SymetryPlot(data.X(i)))
            Next
        End If

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

        'dysplay symmetry plot
        If Me.ckSymmetryPlot.Checked Then
            For i = 0 To k - 1
                plots(i).AsymmetryPlotOnWorksheet(WriteRes.ws, data.varNames(i), (i + 1) * 280 - 200, 100)
            Next
        End If
    End Sub

    Private Sub RunHomogeneityVar(data As MultiGroupsUnpairedData)
        Dim inputGuard = optionalChartRun
        inputGuard?.EnsureCurrent()
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data,
            New AssumptionReportOptions(AssumptionReportKind.Homogeneity, cochranC:=CreateCochranGuiOptions(), alpha:=CDec(AppGlobals.DefaultAlpha), homogeneity:=GetHomogeneityMethods(),
                descriptive:=Me.ckDescriptiveStatistics.Checked, boxSummary:=Me.ckBoxPlot.Checked))
        Dim res = prepared.Tables
        Dim box = prepared.Box

        inputGuard?.FreezeInput()
        'Dump outputs
        inputGuard?.EnsureCurrent()
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        BindOptionalOutput(inputGuard, WriteRes)
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        Dim approved As Func(Of Boolean) = Function() OptionalChartConsent(inputGuard, Function() Not AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) OrElse MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbYes)
        Dim reportBottom As Func(Of Double) = Function() CDbl(WriteRes.ws.Cells(WriteRes.RowID + 1, WriteRes.ColID).Top)
        Dim rankPlot = prepared.Computation.CochranC?.Plot
        Dim boxAction As Func(Of Double) = Nothing
        If box IsNot Nothing Then boxAction = Function()
                                                  Dim bottom = If(rankPlot IsNot Nothing AndAlso rankPlot.Available, reportBottom(), 0.0)
                                                  box.SetWs = WriteRes.ws
                                                  If rankPlot IsNot Nothing AndAlso rankPlot.Available Then box.CreatedStatisticalChart = Sub(shape) bottom = Math.Max(bottom, CDbl(shape.Top) + CDbl(shape.Height))
                                                  Try
                                                      box.AddBoxPlot()
                                                  Finally
                                                      box.CreatedStatisticalChart = Nothing
                                                  End Try
                                                  Return bottom
                                              End Function
        Dim draw As System.Action(Of Double) = Nothing
        If rankPlot IsNot Nothing AndAlso rankPlot.Available Then draw = Sub(top)
                                                                             inputGuard?.EnsureCurrent()
                                                                             graphics.CochranVarianceExcel.AddPlot(WriteRes.ws, rankPlot, CDbl(WriteRes.ws.Cells(WriteRes.RowID, WriteRes.ColID).Left), top, Function() If(inputGuard Is Nothing, False, inputGuard.Checkpoint()))
                                                                         End Sub
        ExecuteOptionalChart(inputGuard, approved, Sub() rr.writeToSheet(WriteRes, True), boxAction, draw, reportBottom, AddressOf OptionalChartFailure)
    End Sub

    Private Sub RunNormalPlot(data As MultiGroupsUnpairedData)
        Dim res = New List(Of ResultTable)
        Dim normList = New List(Of graphics.NormalPlot)
        Dim rankMethod As String = String.Empty, lineMethod As String = String.Empty

        If Me.optBlom.Checked Then
            rankMethod = "Blom"
        ElseIf Me.optRankit.Checked Then
            rankMethod = "Rankit"
        ElseIf Me.optVanDerWaerden.Checked Then
            rankMethod = "Van Der Waerden"
        End If

        If Me.optSPSS.Checked Then
            lineMethod = "SPSS"
        ElseIf Me.optOLS.Checked Then
            lineMethod = "OLS"
        ElseIf Me.optR.Checked Then
            lineMethod = "R"
        End If

        'chart selection is validated before any destination creation.
        Dim selection = New graphics.NormalPlotChartSelection(Me.ckNormalPlot.Checked, Me.ckDetrendedNormalPlot.Checked, Me.ckDescriptive_NormalPlot.Checked)
        Dim selectionError = selection.Validate()
        If selectionError <> String.Empty Then
            MsgBox(selectionError, vbExclamation, "Normal Plot")
            Exit Sub
        End If

        If selection.Route = graphics.NormalPlotRoute.DescriptiveOnly Then
            ' ===== descriptive-only really is descriptive-only =====
            ' No normal-score/reference computation and no chart is created or run.
            Dim WriteResD = GetResultWriter() 'pass just table from the main test output
            res.Add(Me.ComputeDescriptiveStats(data))
            Dim rrD = New ProcessListofResultTables(res)
            Dim totrowsD As Integer = rrD.TotRows + res.Count - 1 'one blank row as a separator
            Dim totcolsD As Integer = rrD.TotCols
            Dim cbD = New graphics.NormalPlotChartRun.Callbacks(
                Function(i As Integer, l As Double, t As Double)
                    Throw New InvalidOperationException("No chart is created on the descriptive-only route.")
                End Function,
                Function(i As Integer, l As Double, t As Double)
                    Throw New InvalidOperationException("No chart is created on the descriptive-only route.")
                End Function,
                Sub() rrD.writeToSheet(WriteResD, True),
                Function() As Boolean
                    Return Not AreaCheck(WriteResD.RowID, WriteResD.ColID, totrowsD, totcolsD, WriteResD.ws) OrElse
                           MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbYes
                End Function,
                Function(afterWrite As Boolean) New Double() {0, 0},
                Function(co) New Double() {0, 0},
                Sub(co, l, t, w, h)
                End Sub,
                Sub(co)
                End Sub)
            Dim runD = graphics.NormalPlotChartRun.Execute(selection, data.varNames, Nothing, cbD)
            If runD.Declined Then Exit Sub
            If runD.Notices.Count > 0 Then MsgBox("Normal Plot output notice:" & vbCrLf & String.Join(vbCrLf, runD.Notices), vbExclamation, "Normal Plot")
            Exit Sub
        End If

        For i = 0 To data.X.Length - 1
            Dim np = New graphics.NormalPlot(data.X(i), data.varNames(i))
            np.compute(rankMethod)
            np.computeRefLIne(lineMethod)
            normList.Add(np)
        Next

        If selection.Route = graphics.NormalPlotRoute.OrdinaryOnly Then
            ' ===== existing ordinary-only/default path, unchanged =====
            Dim WriteRes = GetResultWriter() 'pass just table from the main test output

            'descriptive statistics
            If Me.ckDescriptive_NormalPlot.Checked Then
                res.Add(Me.ComputeDescriptiveStats(data))

                'Dump outputs
                Dim rr = New ProcessListofResultTables(res)
                Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
                Dim totcols As Integer = rr.TotCols
                If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
                    If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                        Exit Sub
                    End If
                End If
                If Me.ckDescriptive_NormalPlot.Checked Then rr.writeToSheet(WriteRes, True)
            End If

            Dim unavailable As New List(Of String)
            For i = 0 To normList.Count - 1
                If normList(i).IsConstant Then
                    unavailable.Add(data.varNames(i) & ": " & graphics.NormalPlot.ConstantGeometryDiagnostic)
                Else
                    normList(i).addChart(WriteRes.ws)
                End If
            Next
            If unavailable.Count > 0 Then MsgBox(String.Join(vbCrLf, unavailable), vbExclamation, "Normal Plot")
            Exit Sub
        End If

        ' ===== combined (detrended-enabled) path =====
        ' C2: build each reviewed 68 spec/plan exactly once per variable from the completed
        ' legacy snapshot (no second score/line/residual computation). Legacy computation
        ' exceptions are not swallowed.
        Dim plans = graphics.DetrendedNormalPlotChart.BuildPlansOnce(normList, data.varNames, True)

        Dim WriteRes2 = GetResultWriter() 'pass just table from the main test output
        ' Capture the original destination row/column before anything is written; never
        ' treat a mutable post-write writer pointer as the original origin.
        Dim ws = WriteRes2.ws
        Dim outRow As Integer = WriteRes2.RowID, outCol As Integer = WriteRes2.ColID
        Dim rr2 As ProcessListofResultTables = Nothing
        Dim totrows2 As Integer = 0, totcols2 As Integer = 0
        If Me.ckDescriptive_NormalPlot.Checked Then
            res.Add(Me.ComputeDescriptiveStats(data))
            rr2 = New ProcessListofResultTables(res)
            totrows2 = rr2.TotRows + res.Count - 1 'one blank row as a separator
            totcols2 = rr2.TotCols
        End If
        ' Final placement column: beside the report extent when a table is written, else the
        ' selected origin column. Resolved again after AutoFit for the actual coordinates.
        Dim chartCol2 As Integer = outCol
        If Me.ckDescriptive_NormalPlot.Checked Then chartCol2 += totcols2 + 1

        Dim cb = New graphics.NormalPlotChartRun.Callbacks(
            Function(i As Integer, l As Double, t As Double)
                Return normList(i).addChartAt(ws, l, t)
            End Function,
            Function(i As Integer, l As Double, t As Double)
                Return normList(i).addDetrendedChart(ws, l, t, plans(i))
            End Function,
            Sub() rr2.writeToSheet(WriteRes2, True),
            Function() As Boolean
                Return Not AreaCheck(outRow, outCol, totrows2, totcols2, ws) OrElse
                       MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbYes
            End Function,
            Function(afterWrite As Boolean)
                Dim c As Integer = If(afterWrite, chartCol2, outCol)
                Dim a As Range = DirectCast(ws.Cells(outRow, c), Range)
                Return New Double() {CDbl(a.Left), CDbl(a.Top)}
            End Function,
            Function(co)
                Dim chart = DirectCast(co, ChartObject)
                Return New Double() {CDbl(chart.Width), CDbl(chart.Height)}
            End Function,
            Sub(co, l, t, w, h)
                Dim chart = DirectCast(co, ChartObject)
                ' Restore the creation dimensions if cell formatting/AutoFit changed them.
                If chart.Width <> w Then chart.Width = w
                If chart.Height <> h Then chart.Height = h
                chart.Left = l
                chart.Top = t
            End Sub,
            Sub(co)
                Try
                    DirectCast(co, ChartObject).Delete()
                Catch
                End Try
            End Sub)

        ' The run performs: consent preflight (decline creates/writes nothing) -> create the
        ' requested owned charts at the destination BEFORE any report write (chart-first
        ' lesson) -> write the unchanged descriptive table -> move the same chart objects to
        ' the actual post-write anchor with 24 pt stacking, ordinary then detrended per
        ' variable. Faults delete only this invocation's provisional charts.
        Dim run = graphics.NormalPlotChartRun.Execute(selection, data.varNames, plans, cb)
        If run.Declined Then Exit Sub
        If run.Notices.Count > 0 Then
            MsgBox("Normal Plot output notice:" & vbCrLf & String.Join(vbCrLf, run.Notices), vbExclamation, "Normal Plot")
        End If
    End Sub

    Friend Function HistogramBinRule() As String
        Dim strBiningTyp As String = String.Empty
        If Me.optSturges.Checked Then
            strBiningTyp = "(Sturges)"
        ElseIf Me.optDoane.Checked Then
            strBiningTyp = "(Doane)"
        ElseIf Me.optScott.Checked Then
            strBiningTyp = "(Scott)"
        ElseIf Me.optFreedmanDiaconis.Checked Then
            strBiningTyp = "(Freedman-Diaconis)"
        End If

        Return strBiningTyp
    End Function

    Friend Function PrepareHistogram(values As Double()) As graphics.Histogram
        Dim histogram As New graphics.Histogram(values)
        histogram.compute(Me.ckOverlay.Checked, HistogramBinRule(), Me.ckBoxPlot_Histogram.Checked, Me.ckHistogramPrettyBreaks.Checked)
        Return histogram
    End Function

    Private Sub RunHistogram(data As MultiGroupsUnpairedData)
        Dim HisData = New List(Of Object(,))
        Dim res = New List(Of ResultTable)
        Dim strBiningTyp As String = String.Empty
        Dim histList = New List(Of graphics.Histogram)

        strBiningTyp = HistogramBinRule()
        Dim notices As New List(Of String)

        For i = 0 To data.X.Length - 1
            Try
                Dim hist = PrepareHistogram(data.X(i)), payload = hist.PlotData(Me.ckBoxPlot_Histogram.Checked)
                HisData.Add(payload.Bins)
                histList.Add(hist)
                If payload.Diagnostic <> "" Then notices.Add(data.varNames(i) & ": " & payload.Diagnostic)
                If payload.OverlayDiagnostic <> "" Then notices.Add(data.varNames(i) & ": " & payload.OverlayDiagnostic)
                If payload.BoxDiagnostic <> "" Then notices.Add(data.varNames(i) & ": " & payload.BoxDiagnostic)
            Catch failure As OperationCanceledException
                Throw
            Catch failure As DocumentLifecycleException
                Throw
            Catch failure As Exception
                histList.Add(Nothing)
                notices.Add(data.varNames(i) & ": histogram unavailable (" & failure.GetType().Name & "): " & failure.Message)
            End Try
        Next

        'descriptive statistics
        If Me.ckDescriptive_Histogram.Checked Then res.Add(Me.ComputeDescriptiveStats(data))

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        If Me.ckDescriptive_Histogram.Checked Then
            Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
            Dim totcols As Integer = rr.TotCols
            If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
                If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                    Exit Sub
                End If
            End If
        End If

        For i = 0 To histList.Count - 1
            If histList(i) Is Nothing Then Continue For
            Dim row As Integer = WriteRes.RowID
            Dim col As Integer = WriteRes.ColID

            histList(i).SetWs = WriteRes.ws
            Dim strHistogramTitle As String = $"Histogram {strBiningTyp} - {data.varNames(i)}"
            If Not Me.ckHistogramPrettyBreaks.Checked Then strHistogramTitle &= " [raw bins" & If(histList(i).PlotData().Diagnostic = "", "", If(histList(i).PlotData().RequestedRule <> histList(i).PlotData().EffectiveRule, "; fallback", "; see diagnostic")) & "]"

            'Place the chart to the right of the descriptive table (when requested).
            'For multiple variables, stack charts vertically instead of overlapping them.
            Dim chartCol As Integer = col
            If Me.ckDescriptive_Histogram.Checked Then chartCol += rr.TotCols + 1
            Dim chartRow As Integer = row + 1 + i * If(Me.ckBoxPlot_Histogram.Checked, 24, 21)

            histList(i).addChart(WriteRes.ws, chartRow, chartCol, strHistogramTitle, Me.ckBoxPlot_Histogram.Checked)
        Next i

        If Me.ckDescriptive_Histogram.Checked Then rr.writeToSheet(WriteRes, True)
        If notices.Count > 0 Then MsgBox(String.Join(Environment.NewLine, notices), vbExclamation, "Histogram availability")
    End Sub

    Friend Function CategoricalHistogramSelection() As CategoricalHistogramOptions
        Dim options As New CategoricalHistogramOptions

        If Me.optCatHistStackedBar.Checked Then
            options.PlotType = CategoricalHistogramPlotType.StackedBar
        ElseIf Me.optCatHistDifferentSampleSizes.Checked Then
            options.PlotType = CategoricalHistogramPlotType.DifferentSampleSizes
        ElseIf Me.optCatHistComparativeHorizontal.Checked Then
            options.PlotType = CategoricalHistogramPlotType.Comparative
            options.ComparativeOrientation = CategoricalHistogramComparativeOrientation.Horizontal
        ElseIf Me.optCatHistComparativeVertical.Checked Then
            options.PlotType = CategoricalHistogramPlotType.Comparative
            options.ComparativeOrientation = CategoricalHistogramComparativeOrientation.Vertical
        Else
            options.PlotType = CategoricalHistogramPlotType.BarsWithLegend
        End If

        If Me.optCatHistDoan.Checked Then
            options.BinningRule = CategoricalHistogramBinningRule.Doane
        ElseIf Me.optCatHistScott.Checked Then
            options.BinningRule = CategoricalHistogramBinningRule.Scott
        ElseIf Me.optCatHistFreedmanDiaconis.Checked Then
            options.BinningRule = CategoricalHistogramBinningRule.FreedmanDiaconis
        Else
            options.BinningRule = CategoricalHistogramBinningRule.Sturges
        End If

        options.PrettyBreaks = Me.ckCategoricalHistogramPrettyBreaks.Checked
        Return options
    End Function

    Friend Function PrepareCategoricalHistogram(data As GroupedContinuousInputData) As CategoricalHistogramResult
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Return Global.BESHStatNG.Core.CategoricalHistogramCore.Compute(data.Values, data.Groups, CategoricalHistogramSelection())
    End Function

    Private Sub RunCategoricalHistogram(data As GroupedContinuousInputData)
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))

        Dim result As CategoricalHistogramResult
        Try
            result = PrepareCategoricalHistogram(data)
        Catch failure As OperationCanceledException
            Throw
        Catch failure As DocumentLifecycleException
            Throw
        Catch failure As Exception
            MsgBox("Categorical histogram unavailable (" & failure.GetType().Name & "): " & failure.Message, vbExclamation, "Histogram availability")
            Return
        End Try
        Dim options = result.Options

        Dim isComparative As Boolean = (options.PlotType = CategoricalHistogramPlotType.Comparative)
        Dim appearance As New CategoricalHistogramAppearance With {
            .ChartTitle = If(isComparative, "Comparative histogram - ", "Categorical histogram - ") & data.ContinuousName & " by " & data.GroupName,
            .XAxisTitle = data.ContinuousName,
            .ShowLegend = True,
            .GapWidth = CInt(Me.nudCatHistGapWidth.Value),
            .SeriesOverlap = If(isComparative, 100, CInt(Me.nudCatHistSeriesOverlap.Value)),
            .SeriesColors = Me.GetGroupedPlotPalette(Me.cmbCatHistPalette.SelectedIndex)
        }

        If Not options.PrettyBreaks Then appearance.ChartTitle &= " [raw bins" & If(result.Diagnostic = "", "", If(result.RequestedRule <> result.EffectiveRule, "; fallback", "; see diagnostic")) & "]"

        Dim WriteRes = GetResultWriter()
        Dim chartAnchor As Range = DirectCast(WriteRes.ws.Cells(WriteRes.RowID, WriteRes.ColID), Range)

        CategoricalHistogramExcel.AddChart(WriteRes.ws,
                                           result,
                                           appearance,
                                           CDbl(chartAnchor.Left),
                                           CDbl(chartAnchor.Top))
        If result.Diagnostic <> "" Then MsgBox(result.Diagnostic, vbExclamation, "Histogram availability")
    End Sub

    Private Sub RunViolinPlot(data As GroupedContinuousInputData)
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))

        Dim options As New ViolinPlotOptions With {
            .GridPoints = CInt(Me.nudViolinDensityPoints.Value),
            .Trim = Me.cmdViolinTrimDensity.Checked
        }

        Select Case Me.cmbViolinBandwidth.SelectedIndex
            Case 1
                options.BandwidthRule = ViolinBandwidthRule.Scott
                options.BandwidthAdjustment = CDbl(Me.nudViolinBandwidthAdjustment.Value)
            Case 2
                options.BandwidthRule = ViolinBandwidthRule.Manual
                options.ManualBandwidth = CDbl(Me.nudViolinBandwidthAdjustment.Value)
            Case Else
                options.BandwidthRule = ViolinBandwidthRule.Silverman
                options.BandwidthAdjustment = CDbl(Me.nudViolinBandwidthAdjustment.Value)
        End Select

        Select Case Me.cmdViolinScaling.SelectedIndex
            Case 1
                options.ScaleMode = ViolinScaleMode.EqualArea
            Case 2
                options.ScaleMode = ViolinScaleMode.Count
            Case Else
                options.ScaleMode = ViolinScaleMode.EqualMaximumWidth
        End Select

        Dim result As ViolinPlotResult = Global.BESHStatNG.Core.ViolinPlotCore.Compute(data.Values, data.Groups, options)

        Dim appearance As New ViolinPlotAppearance With {
            .ChartTitle = "Violin plot - " & data.ContinuousName & " by " & data.GroupName,
            .XAxisTitle = data.GroupName,
            .YAxisTitle = data.ContinuousName,
            .ShowHorizontalGridlines = Me.cbViolinHorizontalGridlines.Checked,
            .SeriesColors = Me.GetGroupedPlotPalette(Me.cmbViolinPalette.SelectedIndex),
            .FillTransparency = CSng(CDbl(Me.nudViolinFillTransparency.Value) / 100.0R),
            .ShowOutline = Me.cbViolinOutline.Checked,
            .ShowInnerBox = Me.cbViolinInnerBoxPlot.Checked,
            .ShowMedian = Me.cmdViolinMedian.Checked,
            .ShowMean = Me.cmdViolinMean.Checked,
            .ConnectMeans = Me.cbViolinConnectMeans.Checked,
            .ConnectMinima = Me.cbViolinConnectMinima.Checked,
            .ConnectMaxima = Me.cbViolinConnectMaxima.Checked,
            .ShowIndividualObservations = Me.cmdViolinIndividualObs.Checked
        }

        Dim WriteRes = GetResultWriter()
        Dim chartAnchor As Range = DirectCast(WriteRes.ws.Cells(WriteRes.RowID, WriteRes.ColID), Range)

        ViolinPlotExcel.AddChart(WriteRes.ws,
                                 result,
                                 appearance,
                                 CDbl(chartAnchor.Left),
                                 CDbl(chartAnchor.Top),
                                 CDbl(Me.nudViolinChartWidth.Value),
                                 CDbl(Me.nudViolinChartHeight.Value))
    End Sub

    Private Sub RunCDFPlot(data As MultiGroupsUnpairedData)
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        If data.X Is Nothing OrElse data.X.Length = 0 Then
            Throw New ArgumentException("No data are available for the CDF/ECDF plot.", NameOf(data))
        End If

        Dim options As New CumulativeDistributionPlotOptions

        Select Case Me.cmbCDFPlotType.SelectedIndex
            Case 0
                options.Mode = CumulativeDistributionPlotMode.EmpiricalOnly
            Case 2
                options.Mode = CumulativeDistributionPlotMode.FittedDistributionOnly
            Case Else
                options.Mode = CumulativeDistributionPlotMode.EmpiricalWithFittedDistribution
        End Select

        If Me.cmbCDFDistribution.SelectedIndex < 0 OrElse Me.cmbCDFDistribution.SelectedIndex > 13 Then
            Throw New ArgumentException("Select a fitted distribution.")
        End If
        options.Distribution = CType(Me.cmbCDFDistribution.SelectedIndex, CumulativeDistributionKind)

        options.YScale = If(Me.cmbCDFYScale.SelectedIndex = 0,
                            CumulativeDistributionYScale.Probability,
                            CumulativeDistributionYScale.Percent)

        options.EmpiricalMethod = If(Me.cmbCDFEmpiricalMethod.SelectedIndex = 1,
                                     CumulativeDistributionEmpiricalMethod.MinitabMedianRank,
                                     CumulativeDistributionEmpiricalMethod.ExactEcdf)

        If Me.ckCDFPercentileLines.Checked Then
            options.Percentiles = Me.ParseCDFPercentiles()
        Else
            options.Percentiles = Array.Empty(Of Double)()
        End If

        Dim results(data.X.Length - 1) As CumulativeDistributionPlotResult
        For i As Integer = 0 To data.X.Length - 1
            If data.X(i) Is Nothing OrElse data.X(i).Length = 0 Then
                Throw New ArgumentException("One of the selected samples contains no valid numeric observations.")
            End If

            Dim seriesName As String = "Sample " & (i + 1).ToString()
            If data.varNames IsNot Nothing AndAlso i < data.varNames.Length AndAlso
               Not String.IsNullOrWhiteSpace(data.varNames(i)) Then
                seriesName = data.varNames(i)
            End If

            results(i) = Global.BESHStatNG.Core.CumulativeDistributionPlotCore.Compute(data.X(i), seriesName, options)
        Next

        Dim resultSet As New CumulativeDistributionPlotSetResult(results)
        Dim palette() As Integer = Me.GetGroupedPlotPalette(Me.cmbCDFPalette.SelectedIndex)
        Dim appearance As New CumulativeDistributionPlotAppearance With {
            .ShowLegend = Me.ckCDFShowLegend.Checked,
            .LegendMode = If(Me.cmbCDFLegendMode.SelectedIndex = 1,
                             CumulativeDistributionLegendMode.AllCurves,
                             CumulativeDistributionLegendMode.GroupsOnly),
            .PaletteColors = palette,
            .SingleSeriesColor = palette(0),
            .ShowHorizontalGridlines = Me.ckCDFHorizontalGridlines.Checked,
            .ShowVerticalGridlines = Me.ckCDFVerticalGridlines.Checked,
            .ExtendEmpiricalToAxisBounds = Me.ckCDFExtendEmpirical.Checked,
            .ShowPercentileReferenceLines = Me.ckCDFPercentileLines.Checked,
            .ShowPercentileLabels = Me.ckCDFPercentileLines.Checked AndAlso Me.ckCDFPercentileLabels.Checked
        }

        Dim WriteRes = GetResultWriter()
        Dim chartAnchor As Range = DirectCast(WriteRes.ws.Cells(WriteRes.RowID, WriteRes.ColID), Range)
        Dim chartLeft As Double = CDbl(chartAnchor.Left)
        Dim chartTop As Double = CDbl(chartAnchor.Top)
        Dim chartWidth As Double = CDbl(Me.nudCDFChartWidth.Value)
        Dim chartHeight As Double = CDbl(Me.nudCDFChartHeight.Value)

        If Me.optCDFSeparate.Checked Then
            CumulativeDistributionPlotExcel.AddSeparateCharts(WriteRes.ws,
                                                              resultSet,
                                                              appearance,
                                                              chartLeft,
                                                              chartTop,
                                                              chartWidth,
                                                              chartHeight)
        Else
            CumulativeDistributionPlotExcel.AddOverlayChart(WriteRes.ws,
                                                             resultSet,
                                                             appearance,
                                                             chartLeft,
                                                             chartTop,
                                                             chartWidth,
                                                             chartHeight)
        End If
    End Sub

    Private Function ParseCDFPercentiles() As Double()
        Dim textValue As String = If(Me.txtCDFPercentiles.Text, String.Empty).Trim()
        If textValue = String.Empty Then
            Throw New ArgumentException("Enter at least one percentile between 0 and 100.")
        End If

        textValue = textValue.Replace(ControlChars.Cr, ";").Replace(ControlChars.Lf, ";").Replace(ControlChars.Tab, ";")

        Dim decimalSeparator As String = Globalization.CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator
        If decimalSeparator <> "," Then textValue = textValue.Replace(",", ";")

        Dim tokens() As String = textValue.Split(New Char() {";"c}, StringSplitOptions.RemoveEmptyEntries)
        Dim values As New List(Of Double)()

        For Each token As String In tokens
            Dim trimmed As String = token.Trim()
            If trimmed = String.Empty Then Continue For

            Dim percentile As Double
            Dim parsed As Boolean = Double.TryParse(trimmed,
                                                    Globalization.NumberStyles.Float,
                                                    Globalization.CultureInfo.CurrentCulture,
                                                    percentile)
            If Not parsed Then
                parsed = Double.TryParse(trimmed,
                                         Globalization.NumberStyles.Float,
                                         Globalization.CultureInfo.InvariantCulture,
                                         percentile)
            End If

            If Not parsed Then
                Throw New ArgumentException("Invalid percentile value '" & trimmed & "'. Use semicolons to separate values, for example 25; 50; 75.")
            End If
            If Double.IsNaN(percentile) OrElse Double.IsInfinity(percentile) OrElse percentile <= 0.0R OrElse percentile >= 100.0R Then
                Throw New ArgumentOutOfRangeException(NameOf(txtCDFPercentiles),
                                                      "Percentiles must be greater than 0 and less than 100.")
            End If

            If Not values.Any(Function(value As Double) Math.Abs(value - percentile) <= 0.000000000001R) Then
                values.Add(percentile)
            End If
        Next

        If values.Count = 0 Then
            Throw New ArgumentException("Enter at least one percentile between 0 and 100.")
        End If

        values.Sort()
        Return values.ToArray()
    End Function

    Private Function GetGroupedPlotPalette(selectedIndex As Integer) As Integer()
        Select Case selectedIndex
            Case 1 'Okabe-Ito
                Return {&H9FE6, &HE9B456, &H739E00, &H42E4F0, &HB27200, &H5ED5, &HA779CC, &H0}
            Case 2 'ColorBrewer Set1
                Return {&H1C1AE4, &HB87E37, &H4AAF4D, &HA34E98, &H7FFF, &H33FFFF, &H2856A6, &HBF81F7, &H999999}
            Case 3 'Grayscale
                Return {&H404040, &H606060, &H808080, &HA0A0A0, &HC0C0C0, &HE0E0E0}
            Case Else 'Tableau 10
                Return {&HB4771F, &HE7FFF, &H2CA02C, &H2827D6, &HBD6794, &H4B568C, &HC277E3, &H7F7F7F, &H22BDBC, &HCFBE17}
        End Select
    End Function

    Private Sub RunNormality(data As MultiGroupsUnpairedData)
        If Me.ckKolmogorovSmirnov.Checked Then
            RunNormalityKolmogorovSmirnovNormality(data) : Return
        End If
        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data,
            New AssumptionReportOptions(AssumptionReportKind.Normality,
                descriptive:=Me.ckDescriptiveStatistics.Checked, boxSummary:=Me.ckBoxPlot.Checked))
        Dim res = prepared.Tables
        Dim box = prepared.Box

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

        If Me.ckBoxPlot.Checked Then
            box.SetWs = WriteRes.ws
            box.AddBoxPlot()
        End If
    End Sub

    Private Sub RunDescStat(data As MultiGroupsUnpairedData)
        Dim stat = New List(Of String)

        If Me.ckN.Checked Then stat.Add("n")
        If Me.ckMean.Checked Then stat.Add("mean")
        If Me.ckMedian.Checked Then stat.Add("median")
        If Me.ckCV.Checked Then stat.Add("cv")
        If Me.ckVariance.Checked Then stat.Add("variance")

        If Me.ckSD.Checked Then stat.Add("sd")
        If Me.ckSEM.Checked Then stat.Add("sem")
        If Me.ckSkewness.Checked Then stat.Add("skewness")
        If Me.ckKurtosis.Checked Then stat.Add("kurtosis")
        If Me.ckQ1.Checked Then stat.Add("q1")

        If Me.ckQ3.Checked Then stat.Add("q3")
        If Me.ckIQR.Checked Then stat.Add("iqr")
        If Me.ckMin.Checked Then stat.Add("minimum")
        If Me.ckMax.Checked Then stat.Add("maximum")
        If Me.ckRange.Checked Then stat.Add("range")
        If Me.ckShapiroWilk.Checked Then
            stat.Add("swstat")
            stat.Add("swpvalue")
        End If

        Dim prepared = WindowsAssumptionReportAdapter.Prepare(data,
            New AssumptionReportOptions(AssumptionReportKind.Descriptive,
                statistics:=stat, boxSummary:=Me.ckBoxPlot_Descriptive.Checked))
        Dim res = prepared.Tables
        Dim box = prepared.Box

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

        If Me.ckBoxPlot_Descriptive.Checked Then
            box.SetWs = WriteRes.ws
            box.AddBoxPlot()
        End If
    End Sub

    Private Sub RunROC(data As MultiGroupsUnpairedData)
        Dim rroc = New graphics.ROC(data.X, data.varNames)
        rroc.compute(Me.spinBtnAlpha.Value)
        Dim res = rroc.wrapResults()

        'Compute descriptive statistics
        If Me.ckDescriptiveStatistics.Checked Then res.Add(Me.ComputeDescriptiveStats(data))

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)
        rroc.addROCplot(WriteRes.ws)
    End Sub

    Private Sub RunTtest(data As MultiGroupsUnpairedData)
        Dim box As graphics.BoxPlot = Nothing
        Dim res As New List(Of ResultTable)

        If Me.optHypothesisSuperiority_UTT.Checked Then
            Dim alphaValue As Double = CDbl(Me.spinBtnAlpha_UTT.Value)
            Dim ttest = New Global.BESHStatNG.Core.parametric.UnpairedTtest(data.X, data.varNames)
            ttest.compute(alphaValue)
            Dim core As List(Of ResultTable) = ttest.wrapResults()

            If Me.optVarianceEqual_UTT.Checked Then
                res.Add(core(0))
            Else
                res.Add(core(1))
            End If

        ElseIf Me.optHypothesisNonInferiority_UTT.Checked Then
            Dim ni = Global.BESHStatNG.Core.equivalencetests.EquivalenceNonInferiorityMethods.TestUnpairedMeansNonInferiority(
            controlSample:=data.X(0),
            experimentalSample:=data.X(1),
            nonInferiorityMargin:=Me.GetUnpairedTtestMargin(),
            alphaOneSided:=CDbl(Me.spinBtnAlpha_UTT.Value),
            assumeEqualVariances:=Me.optVarianceEqual_UTT.Checked)

            res.Add(Me.BuildUnpairedTtestNonInferiorityTable(ni, data.varNames))

        ElseIf Me.optHypothesisEquivalence_UTT.Checked Then
            Dim margin As Double = Me.GetUnpairedTtestMargin()
            Dim eqv = Global.BESHStatNG.Core.equivalencetests.EquivalenceNonInferiorityMethods.TestUnpairedMeansEquivalence(
            controlSample:=data.X(0),
            experimentalSample:=data.X(1),
            lowerMargin:=-margin,
            upperMargin:=margin,
            alphaOneSided:=CDbl(Me.spinBtnAlpha_UTT.Value),
            assumeEqualVariances:=Me.optVarianceEqual_UTT.Checked)

            res.Add(Me.BuildUnpairedTtestEquivalenceTable(eqv, data.varNames))
        End If

        'Compute descriptive statistics
        If Me.ckDescriptiveStatistics_UTT.Checked Then res.Add(Me.ComputeDescriptiveStats(data))

        'Box plot if requested
        If Me.ckBoxPlot_UTT.Checked Then
            box = New graphics.BoxPlot(data.X, data.varNames)
            box.Calculate()
            box.CalcForPlotting()
            res.Add(box.wrapResults())
        End If

        'Dump outputs
        Dim WriteRes = GetResultWriter()
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

        If Me.ckBoxPlot_UTT.Checked Then
            box.SetWs = WriteRes.ws
            box.AddBoxPlot()
        End If
    End Sub

    Friend Function CreateCochranGuiOptions() As CochranCOptions
        If (Me.Tag = HelpTopic.OneWayANOVA OrElse Me.Tag = HelpTopic.HomogeneityOfVariance) AndAlso Me.ckCochranC.Checked Then Return New CochranCOptions(variancePlot:=True)
        Return Nothing
    End Function
    Private Function GetHomogeneityMethods() As HomogeneityMethods
        Dim selected As HomogeneityMethods = HomogeneityMethods.None
        If Me.ckFlignerKilleen.Checked Then selected = selected Or HomogeneityMethods.FlignerKilleen
        If Me.ckLevene.Checked Then selected = selected Or HomogeneityMethods.LeveneMedian
        If Me.ckSquaredRanks.Checked Then selected = selected Or HomogeneityMethods.SquaredRanks
        If Me.ckBartlett.Checked Then selected = selected Or HomogeneityMethods.Bartlett
        Return selected
    End Function

    Private Function ComputeVarianceHomogeneity(data As MultiGroupsUnpairedData) As ResultTable
        Return WindowsAssumptionReportAdapter.Homogeneity(data, GetHomogeneityMethods())
    End Function

    Private Function ComputeDescriptiveStats(data As MultiGroupsUnpairedData, Optional statsToReturn As List(Of String) = Nothing) As ResultTable
        Return WindowsAssumptionReportAdapter.Descriptive(data, statsToReturn)
    End Function

    'Capture controls once on the owning UI thread. Subsequent computation and output
    'consume this immutable request, including the independent box selection.
    Friend Function CaptureGroupedAnalysisOptions(alpha As Double) As AnovaGroupedWorkflowOptions
        If Me.Tag = HelpTopic.OneWayANOVA Then
            Return New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,
                alpha:=alpha, welch:=Me.ckWelch.Checked, lsd:=Me.ckLSD.Checked,
                bonferroni:=Me.ckBonferroni.Checked, tukey:=Me.ckTukey.Checked, gamesHowell:=Me.ckGamesHowell.Checked,
                homogeneity:=GetHomogeneityMethods(), descriptive:=Me.ckDescriptiveStatistics.Checked,
                boxSummary:=Me.ckBoxPlot.Checked,
                dunnett:=CreateDunnettGuiOptions(), hsuMcb:=CreateHsuMcbGuiOptions(), cochranC:=CreateCochranGuiOptions())
        End If
        If Me.Tag = HelpTopic.KruskalWallisTest Then
            Return New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.KruskalWallis,
                alpha:=alpha, dunn:=True,
                homogeneity:=GetHomogeneityMethods(), descriptive:=Me.ckDescriptiveStatistics.Checked,
                boxSummary:=Me.ckBoxPlot.Checked)
        End If
        Throw New InvalidOperationException("Grouped ANOVA options require the one-way ANOVA or Kruskal-Wallis form.")
    End Function

    Private Async Function RunOneWayANOVA(data As MultiGroupsUnpairedData, diagnostic As WindowsDiagnosticRun) As System.Threading.Tasks.Task
        'Stage 3.03: all one-way ANOVA variants now cross the generic shared-analysis
        'request/result boundary. Welch and post-hoc procedures are orchestrated once in
        'BESHStat.Excel.Common instead of recreating a second Core ANOVA model in the host.
        Await RunOneWayANOVAThroughSharedLayer(data, diagnostic)
    End Function

    Private Async Function RunOneWayANOVAThroughSharedLayer(data As MultiGroupsUnpairedData, diagnostic As WindowsDiagnosticRun) As System.Threading.Tasks.Task
        Dim alpha As Double = AppGlobals.DefaultAlpha
        Dim box As graphics.BoxPlot = Nothing
        Dim options = CaptureGroupedAnalysisOptions(alpha)
        Dim workflow As AnovaGroupedWorkflowResult
        If options.Dunnett IsNot Nothing OrElse options.HsuMcb IsNot Nothing OrElse options.CochranC IsNot Nothing Then
            Dim captured = WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data)
            If options.Dunnett IsNot Nothing Then ValidateDunnettGuiRequest(options.Dunnett, captured, alpha)
            If options.HsuMcb IsNot Nothing Then options.HsuMcb.Validate(alpha)
            Dim token = executionRun.Execution.Token
            workflow = Await System.Threading.Tasks.Task.Run(Function() WindowsAnovaWorkflowAdapter.AnalyzeCapturedGrouped(captured, options, token))
            executionRun.Lifecycle.EnsureCurrent()
        Else
            workflow = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data, options, executionRun.Execution.Token)
        End If
        Dim analysisResult = workflow.LegacyAnalysis

        executionRun.Checkpoint(ExecutionStage.Analysis, 60)

        Dim sharedResult = TryCast(analysisResult.Detail, OneWayAnovaApplicationResult)
        If sharedResult Is Nothing Then
            Throw New InvalidOperationException("The shared one-way ANOVA dispatcher did not return its typed detail result.")
        End If
        Dim prepared = WindowsAnovaWorkflowAdapter.PrepareSupplements(workflow, executionRun.Execution.Token)
        Dim res = prepared.Tables
        box = prepared.Box
        Dim plotData = graphics.MultipleComparisonPlotExcel.PrepareLegacyCharts(workflow.ComparisonPlots,res)
        Dim chartDiagnostic As String = ""
        Dim dunnettChart = If(workflow.Dunnett Is Nothing, Nothing, DunnettMcp.Prepare(workflow.Dunnett.Result, chartDiagnostic))
        If workflow.Dunnett IsNot Nothing Then
            Dim tables = workflow.Dunnett.Tables.Select(Function(t) t.ToLegacyTable()).ToList()
            tables(0).AddFootnote("Windows standard Dunnett MCP chart: " & If(dunnettChart Is Nothing, chartDiagnostic, "available after successful report write; native validation NOT_RUN") & ". Portable scene availability is separate.")
            res.InsertRange(0, tables)
        End If
        If workflow.HsuMcb IsNot Nothing Then
            Dim offset = If(workflow.Dunnett Is Nothing, 0, workflow.Dunnett.Tables.Count)
            res.InsertRange(offset, workflow.HsuMcb.Tables.Select(Function(t) t.ToLegacyTable()).ToList())
        End If
        If workflow.CochranC IsNot Nothing Then res.InsertRange(If(workflow.Dunnett Is Nothing, 0, workflow.Dunnett.Tables.Count) + If(workflow.HsuMcb Is Nothing, 0, workflow.HsuMcb.Tables.Count), workflow.CochranC.Tables.Select(Function(t) t.ToLegacyTable()).ToList())
        Dim mcbChartDiagnostic As String = ""
        Dim mcbChart = HsuMcbMcp.Prepare(workflow.HsuMcb, mcbChartDiagnostic)
        If Not RunSharedOutput(Global.BESHStatNG.Excel.Common.AnalysisIds.OneWayAnova, analysisResult, res, alpha,
            Function(writer, totalColumns)
                Dim charts As New List(Of System.Action)()
                Dim dunnettPlot = dunnettChart IsNot Nothing
                Dim mcbPlot = mcbChart IsNot Nothing
                Dim cochranPlot = workflow.CochranC?.Plot
                Dim trackBox = dunnettPlot OrElse mcbPlot OrElse (cochranPlot IsNot Nothing AndAlso cochranPlot.Available)
                Dim boxBottom As Double? = Nothing
                If options.BoxSummary Then charts.Add(Sub()
                                                            box.SetWs = writer.ws
                                                            If trackBox Then box.CreatedStatisticalChart = Sub(shape) boxBottom = CDbl(shape.Top) + CDbl(shape.Height)
                                                            Try
                                                                box.AddBoxPlot()
                                                            Finally
                                                                If trackBox Then box.CreatedStatisticalChart = Nothing
                                                            End Try
                                                        End Sub)
                Dim chartTop As Double? = Nothing
                For Each pd As Global.BESHStatNG.Core.parametric.MultipleComparisonPlotData In plotData
                    Dim captured = pd
                    charts.Add(Sub()
                                   Dim chartLeft As Double = CDbl(writer.ws.Cells(writer.RowID, writer.ColID + totalColumns + 2).Left)
                                   If Not chartTop.HasValue Then chartTop = CDbl(writer.ws.Cells(writer.RowID, writer.ColID).Top)
                                   graphics.MultipleComparisonPlotExcel.AddPlot(writer.ws, captured, chartLeft, chartTop.Value)
                                   chartTop += graphics.MultipleComparisonPlotExcel.SuggestedHeight(captured) + 15.0
                               End Sub)
                Next
                If dunnettPlot Then charts.Add(Sub()
                                                   Dim left = CDbl(writer.ws.Cells(writer.RowID, writer.ColID + totalColumns + 2).Left)
                                                   Dim bottom = CDbl(writer.ws.Cells(writer.RowID + 1, writer.ColID).Top)
                                                   Dim top = DunnettPlotRenderer.NextTop(bottom, If(chartTop.HasValue, chartTop.Value, bottom), If(boxBottom.HasValue, boxBottom.Value, bottom))
                                                   graphics.MultipleComparisonPlotExcel.AddDunnettData(writer.ws, dunnettChart, left, top, Function() executionRun.Execution.Snapshot.IsCancellationRequested, ComparisonChartPolicy.DescribeDunnett(workflow.Dunnett.Result), DunnettMcp.MarkerStyles(workflow.Dunnett.Result))
                                                   chartTop = top + graphics.MultipleComparisonPlotExcel.SuggestedHeight(dunnettChart)
                                               End Sub)
                If mcbPlot Then charts.Add(Sub()
                                               Dim left = CDbl(writer.ws.Cells(writer.RowID, writer.ColID + totalColumns + 2).Left)
                                               Dim bottom = CDbl(writer.ws.Cells(writer.RowID + 1, writer.ColID).Top)
                                               Dim top = DunnettPlotRenderer.NextTop(bottom, If(chartTop.HasValue, chartTop.Value, bottom), If(boxBottom.HasValue, boxBottom.Value, bottom))
                                               graphics.MultipleComparisonPlotExcel.AddHsuMcbData(writer.ws, mcbChart, left, top, Function() executionRun.Execution.Snapshot.IsCancellationRequested, ComparisonChartPolicy.DescribeHsuMcb(workflow.HsuMcb.Result))
                                               chartTop = top + graphics.MultipleComparisonPlotExcel.SuggestedHeight(mcbChart)
                                           End Sub)
                If cochranPlot IsNot Nothing AndAlso cochranPlot.Available Then charts.Add(Sub()
                                                                                               Dim left = CDbl(writer.ws.Cells(writer.RowID, writer.ColID + totalColumns + 2).Left)
                                                                                               Dim bottom = CDbl(writer.ws.Cells(writer.RowID + 1, writer.ColID).Top)
                                                                                               Dim top = DunnettPlotRenderer.NextTop(bottom, If(chartTop.HasValue, chartTop.Value, bottom), If(boxBottom.HasValue, boxBottom.Value, bottom))
                                                                                               graphics.CochranVarianceExcel.AddPlot(writer.ws, cochranPlot, left, top, Function() executionRun.Execution.Snapshot.IsCancellationRequested)
                                                                                           End Sub)
                Return charts
            End Function, diagnostic) Then Return
    End Function

    Private Sub RunBoxAndWhiskers(data As MultiGroupsUnpairedData)
        Dim res = New List(Of ResultTable)
        Dim box = New graphics.BoxPlot(data.X, data.varNames)
        box.Calculate()
        box.CalcForPlotting()
        res.Add(box.wrapResults())

        'Compute descriptive statistics. The standalone box-plot page has its own
        'checkbox; the generic option remains reserved for analyses that optionally
        'add a box plot to another statistical procedure.
        If Me.ckDescriptiveStatistics_Box.Checked Then res.Add(Me.ComputeDescriptiveStats(data))

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

        box.SetWs = WriteRes.ws
        Dim appearance As graphics.BoxPlotAppearance = Me.GetStandaloneBoxPlotAppearance()
        If appearance Is Nothing Then
            'The special legacy preset intentionally uses the original AddBoxPlot()
            'path without custom dimensions or display settings, so its output is
            'identical to the historical BESHStat box plot.
            box.AddBoxPlot()
        Else
            box.AddBoxPlot(appearance,
                           CDbl(Me.nudBoxChartWidth.Value),
                           CDbl(Me.nudBoxChartHeight.Value))
        End If
    End Sub

    Private Function GetStandaloneBoxPlotAppearance() As graphics.BoxPlotAppearance
        If Me.cmbBoxPalette.SelectedIndex = BoxPlotLegacyPaletteIndex Then Return Nothing

        Return New graphics.BoxPlotAppearance With {
            .SeriesColors = Me.GetGroupedPlotPalette(Me.cmbBoxPalette.SelectedIndex),
            .FillTransparency = CSng(CDbl(Me.nudBoxFillTransparency.Value) / 100.0R),
            .ShowOutline = Me.cbBoxOutline.Checked,
            .ShowHorizontalGridlines = Me.cbBoxHorizontalGridlines.Checked,
            .ShowMean = Me.cmdBoxMean.Checked,
            .ConnectMeans = Me.cmdBoxMean.Checked AndAlso Me.ckBoxConnectMeans.Checked,
            .ShowIndividualObservations = Me.cmdBoxIndividualObs.Checked
        }
    End Function

    Private Sub RunKruskallWalis(data As MultiGroupsUnpairedData, diagnostic As WindowsDiagnosticRun)
        Dim alpha As Double = AppGlobals.DefaultAlpha
        Dim box As graphics.BoxPlot = Nothing
        Dim options = CaptureGroupedAnalysisOptions(alpha)
        Dim workflow = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data, options, executionRun.Execution.Token)
        Dim analysisResult = workflow.LegacyAnalysis

        executionRun.Checkpoint(ExecutionStage.Analysis, 60)

        Dim sharedResult = TryCast(analysisResult.Detail, KruskalWallisApplicationResult)
        If sharedResult Is Nothing Then
            Throw New InvalidOperationException("The shared Kruskal-Wallis dispatcher did not return its typed detail result.")
        End If
        Dim prepared = WindowsAnovaWorkflowAdapter.PrepareSupplements(workflow, executionRun.Execution.Token)
        Dim res = prepared.Tables
        box = prepared.Box

        If Not RunSharedOutput(Global.BESHStatNG.Excel.Common.AnalysisIds.KruskalWallis, analysisResult, res, alpha,
            Function(writer, totalColumns)
                Dim charts As New List(Of System.Action)()
                If options.BoxSummary Then charts.Add(Sub()
                                                            box.SetWs = writer.ws
                                                            box.AddBoxPlot()
                                                        End Sub)
                Return charts
            End Function, diagnostic) Then Exit Sub
    End Sub

    Friend Function AcquireGuardedMannWhitney(ByRef errorText As String) As TwoGroupsData
        optionalChartRun.EnsureCurrent()
        Dim data = Me.AcquireMannWhitneyInput(errorText)
        optionalChartRun.EnsureCurrent()
        Return data
    End Function
    Friend Sub ExecuteOptionalChart(guard As OptionalChartInputGuard, approved As Func(Of Boolean), write As System.Action, box As Func(Of Double), draw As Action(Of Double), reportBottom As Func(Of Double), failure As Action(Of Exception))
        OptionalChartOutput.Execute(Function() OptionalChartConsent(guard, approved), Sub() WriteOptionalChartTables(guard, write), box, draw, reportBottom, Function() If(guard Is Nothing, False, guard.Checkpoint()), failure)
    End Sub
    Friend Sub ExecuteMannWhitneyChartFirst(Of T As Class)(guard As OptionalChartInputGuard,approved As Func(Of Boolean),create As Func(Of T),write As System.Action,box As Func(Of Double),reportBottom As Func(Of Double),move As Action(Of T,Double),discard As Action(Of T),failure As Action(Of Exception))
        MannWhitneyChartOutput.Execute(Function() OptionalChartConsent(guard,approved),create,Sub() WriteOptionalChartTables(guard,write),box,reportBottom,move,discard,Function() If(guard Is Nothing,False,guard.Checkpoint()),failure)
    End Sub
    Friend Function PrepareMannWhitneyGui(data As MultiGroupsUnpairedData, Optional progress As IProgressReporter = Nothing) As WindowsPreparedMannWhitney
        If Me.Tag <> HelpTopic.MannWhitneyTest Then Throw New InvalidOperationException("Mann-Whitney GUI request requires its own workflow.")
        Return WindowsMannWhitneyChart.Prepare(data, Me.ckEstimateOfShift.Checked, Me.ckDescriptiveStatistics.Checked, Me.ckBoxPlot.Checked, True, CDbl(Me.spinBtnAlpha.Value), progress)
    End Function
    Private Sub RunMannWhitney(data As MultiGroupsUnpairedData)
        Dim inputGuard = optionalChartRun
        inputGuard.EnsureCurrent()
        Dim prepared = PrepareMannWhitneyGui(data, New GuardedChartProgress(inputGuard, New AppInfrastructure.WinFormsProgressReporter(Me.progressBarExactCalc)))
        Dim res = prepared.Tables, box = prepared.Box, histogram = prepared.Histogram

        inputGuard?.FreezeInput()
        'Dump outputs
        inputGuard?.EnsureCurrent()
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        BindOptionalOutput(inputGuard, WriteRes)
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        Dim approved As Func(Of Boolean) = Function() OptionalChartConsent(inputGuard, Function() Not AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) OrElse MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbYes)
        Dim reportBottom As Func(Of Double) = Function() CDbl(WriteRes.ws.Cells(WriteRes.RowID + 1, WriteRes.ColID).Top)
        Dim boxAction As Func(Of Double) = Nothing
        If box IsNot Nothing Then boxAction=Function()
            Dim bottom=reportBottom()
            box.SetWs=WriteRes.ws
            box.CreatedStatisticalChart=Sub(shape) bottom=Math.Max(bottom,CDbl(shape.Top)+CDbl(shape.Height))
            Try
                box.AddBoxPlot()
            Finally
                box.CreatedStatisticalChart=Nothing
            End Try
            Return bottom
        End Function
        Dim outputRow=WriteRes.RowID,outputColumn=WriteRes.ColID
        Dim originalWidth As Double,originalHeight As Double
        Dim create As Func(Of ChartObject)=Function()
            If histogram Is Nothing Then Throw New InvalidOperationException(prepared.HistogramDiagnostic)
            Dim appearance As New CategoricalHistogramAppearance With {
                .ChartTitle="Mann–Whitney U / comparative histogram",
                .XAxisTitle="Original measurements",
                .SeriesOverlap=100}
            Dim anchor=DirectCast(WriteRes.ws.Cells(outputRow,outputColumn),Range)
            Dim created=CategoricalHistogramExcel.AddChart(WriteRes.ws,histogram,appearance,CDbl(anchor.Left),CDbl(anchor.Top))
            Try
                Dim owned=DirectCast(created.Parent,ChartObject)
                originalWidth=owned.Width : originalHeight=owned.Height
                Return owned
            Catch
                'AddChart cleans incomplete creation; retain ownership after it returns too.
                Try : DirectCast(created.Parent,ChartObject).Delete() : Catch : End Try
                Throw
            End Try
        End Function
        Dim move As Action(Of ChartObject,Double)=Sub(owned,top)
            'AutoFit can change an anchored object's size; restore only observed changes.
            If owned.Width<>originalWidth Then owned.Width=originalWidth
            If owned.Height<>originalHeight Then owned.Height=originalHeight
            owned.Left=CDbl(WriteRes.ws.Cells(outputRow,outputColumn).Left)
            owned.Top=top
        End Sub
        ExecuteMannWhitneyChartFirst(inputGuard,approved,create,Sub() rr.writeToSheet(WriteRes,True),boxAction,reportBottom,move,Sub(owned) owned.Delete(),AddressOf OptionalChartFailure)
    End Sub

    Friend Property LastSharedWriteOutcome As Global.BESHStatNG.Excel.Common.WriteResult
    Private activeSharedOutputRun As ExcelDnaSharedOutputRun

    Private Sub ShowPilotFault(fault As UserFault, diagnostic As WindowsDiagnosticRun)
        If fault Is Nothing Then Return
        lastPilotFault = fault
        If IsDisposed Then Return
        MsgBox(UserFaultMapper.FormatDisplay(fault, If(diagnostic Is Nothing, Nothing, diagnostic.RunId)),
               If(fault.Severity = UserFaultSeverity.Information, vbInformation, vbExclamation), fault.Title)
    End Sub

    Private Function RunSharedOutput(analysisId As String, result As Global.BESHStatNG.Excel.Common.SpreadsheetAnalysisResult,
                                     supplementary As List(Of ResultTable), alpha As Double,
                                     charts As Func(Of ExcelDnaResultWriter, Integer, IReadOnlyList(Of System.Action)),
                                     diagnostic As WindowsDiagnosticRun) As Boolean
        executionRun.Checkpoint(ExecutionStage.Output, 90)
        executionCancel.Enabled = False ' No interruption/rollback of the synchronous write.
        diagnostic.OutputAttempted()
        activeSharedOutputRun = New ExcelDnaSharedOutputRun() With {.Diagnostics = diagnostic}
        Dim host As New ExcelDnaSharedOutputHost With {
            .Revalidate = Sub()
                              executionRun.Execution.ThrowIfCancellationRequested()
                              executionRun.Lifecycle.EnsureCurrent()
                          End Sub,
            .Acquire = Function(run) GetSharedResultWriter(analysisId, result, supplementary),
            .Target = Function(writer) New Global.BESHStatNG.Excel.Common.SpreadsheetOutputTarget With {
                .Destination = activeSharedOutputRun.RequestedTarget.Destination, .WorksheetName = CStr(writer.ws.Name),
                .StartRow = writer.RowID, .StartColumn = writer.ColID},
            .Identities = Function(writer) Tuple.Create(ExcelDnaOutputTargetAdapter.TargetIdentity(writer.wb), ExcelDnaOutputTargetAdapter.TargetIdentity(writer.ws)),
            .InspectCharts = Function(writer, intent) ExcelDnaOutputTargetAdapter.InspectChartSafety(intent, writer.wb, writer.ws),
            .ConfirmCharts = Function(observed) MsgBox("This sheet contains " & observed.ExistingShapeCount.ToString() &
                " existing chart(s) or shape(s). New charts will be added. Excel chooses some chart positions, so visual overlap cannot be checked in advance." &
                vbCrLf & "Continue adding charts and writing output?", vbYesNo + vbExclamation, "Add charts?") = vbYes,
            .Charts = charts,
            .Inspect = Function(writer, intent) ExcelDnaOutputTargetAdapter.InspectWrite(intent, writer.wb, writer.ws),
            .Confirm = Function(observed) MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbYes}
        executionRun.Write(Function()
                               LastSharedWriteOutcome = activeSharedOutputRun.Execute(result, supplementary, AppGlobals.PValuePresentation, alpha, host)
                               diagnostic.OutputFinished(LastSharedWriteOutcome.State)
                               Return LastSharedWriteOutcome.State
                           End Function)
        If LastSharedWriteOutcome.State = Global.BESHStatNG.Excel.Common.OutputWriteState.Completed Then Return True
        If LastSharedWriteOutcome.State <> Global.BESHStatNG.Excel.Common.OutputWriteState.CancelledByUser Then
            ShowPilotFault(UserFaultMapper.FromWriteResult(LastSharedWriteOutcome), diagnostic)
        End If
        Return False
    End Function
    ' Only ANOVA/KW: preserve validated target objects through native destination creation.
    Private Function GetSharedResultWriter(analysisId As String,
                                          result As Global.BESHStatNG.Excel.Common.SpreadsheetAnalysisResult,
                                          supplementary As List(Of ResultTable)) As ExcelDnaResultWriter
        inputContextCheck?.Invoke()
        executionRun.Lifecycle.EnsureCurrent()
        Dim target As New SpreadsheetOutputTarget With {.Destination = pilotTarget.Destination,
            .WorksheetName = pilotTarget.WorksheetName, .StartRow = pilotTarget.StartRow, .StartColumn = pilotTarget.StartColumn}
        Dim workbook As Workbook = pilotWorkbook
        Dim worksheet As Worksheet = pilotWorksheet
        activeSharedOutputRun.RequestedTarget = target
        Dim extras As New List(Of ResultTableOutputModel)
        For Each table As ResultTable In supplementary
            extras.Add(table.ToOutputModel())
        Next
        activeSharedOutputRun.Stage = "precreation-plan"
        Dim document = Global.BESHStatNG.Excel.Common.OutputDocument.FromResult(result)
        activeSharedOutputRun.Stage = "capability-check"
        ExcelDnaHostCapabilities.EnsureCanWrite(analysisId, target)
        activeSharedOutputRun.Stage = "target-facts"
        Dim facts = ExcelDnaOutputTargetAdapter.Inspect(workbook, worksheet, target.Destination)
        activeSharedOutputRun.Stage = "preflight"
        Dim bounds = ExcelDnaOutputTargetAdapter.Preflight(target, facts,
            document, extras)
        If worksheet IsNot Nothing Then
            Global.BESHStatNG.Excel.Common.TargetPlanner.Create(target, Global.BESHStatNG.Excel.Common.HostCapabilityProfiles.WindowsExcelDna(),
                ExcelDnaOutputTargetAdapter.Inspect(workbook, worksheet, target.Destination, bounds)).EnsureSupported()
        End If
        activeSharedOutputRun.RequestedTarget = target
        activeSharedOutputRun.Stage = "destination-creation"
        executionRun.Lifecycle.EnsureCurrent()
        ' Keep the exact objects validated above; do not re-read ActiveWorkbook after
        ' adding a sheet/book or re-resolve a potentially changed RefEdit destination.
        Dim writer As New ExcelDnaResultWriter(target.StartRow, target.StartColumn)
        If target.Destination = Global.BESHStatNG.Excel.Common.SpreadsheetOutputDestination.NewWorkbook Then
            activeSharedOutputRun.CreationAttempted = True
            writer.wb = AppGlobals.app.Workbooks.Add()
            activeSharedOutputRun.DestinationCreated = True
            writer.ws = DirectCast(writer.wb.Worksheets(1), Worksheet)
        ElseIf target.Destination = Global.BESHStatNG.Excel.Common.SpreadsheetOutputDestination.NewWorksheet Then
            writer.wb = workbook
            activeSharedOutputRun.CreationAttempted = True
            writer.ws = DirectCast(workbook.Worksheets.Add(), Worksheet)
            activeSharedOutputRun.DestinationCreated = True
        Else
            writer.wb = workbook
            writer.ws = worksheet
        End If
        Dim createdBook = writer.wb, createdSheet = writer.ws
        executionRun.Lifecycle.Watch(Function() WindowsDocumentLifecycle.Observe(AppGlobals.app, createdBook, createdSheet))
        Return writer
    End Function

    Private Function GetResultWriter() As ExcelDnaResultWriter
        inputContextCheck?.Invoke()
        If IsDisposed OrElse Disposing Then Throw New DocumentLifecycleException(DocumentInvalidationReason.ContextDisposed)
        If optionalChartRun IsNot Nothing Then
            Try
                optionalChartRun.EnsureCurrent()
                If optionalDestination Is Nothing OrElse optionalChartOperations Is Nothing Then Throw New InvalidOperationException("Capture the selected output destination before acquiring a writer.")
                Dim host = optionalChartOperations
                Return optionalDestination.AcquireWriter(host.NewWorkbookWriter, host.NewWorksheetWriter, host.RangeWriter)
            Catch
                EndOptionalChartRun()
                Throw
            End Try
        End If
        If UsesOptionalChartRun() Then Throw New InvalidOperationException("Capture a current optional-chart run before acquiring its output writer.")
        Return CreateRefEditResultWriter(Me.optWorkbook.Checked, Me.optWorksheet.Checked, Me.RefEditOutput, Me.RefEdit2.ExcelWorkBook)
    End Function

    Private Function CaptureFormInputContext() As System.Action
        Dim selected As New List(Of Excel2007RefEdit) From {Me.RefEdit2}
        Dim roles = UnivariateSelectionPolicy.InputRoles(Me.Tag = HelpTopic.MannWhitneyTest OrElse Me.Tag = HelpTopic.UnpairedTTest OrElse Me.Tag = HelpTopic.ROCCurve, Me.optByID.Checked)
        If roles.FirstInputRequired Then selected.Add(Me.RefEdit1)
        Return WindowsInputRanges.CaptureInputContext(selected)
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

    Private Sub optByColumn_Click(sender As Object, e As System.EventArgs) Handles optByColumn.Click
        If Me.Tag = HelpTopic.MannWhitneyTest Or Me.Tag = HelpTopic.UnpairedTTest Or Me.Tag = HelpTopic.ROCCurve Then
            If Me.Tag = HelpTopic.ROCCurve Then
                Me.lblRefedit1.Text = "Group with characteristic present (patients)"
                Me.lblRefedit2.Text = "Group with characteristic absent (controls)"
            ElseIf Me.Tag = HelpTopic.UnpairedTTest Then
                Me.ApplyUnpairedTtestInputLabels()
            Else
                Me.lblRefedit1.Text = "Data: Group 1"
                Me.lblRefedit2.Text = "Data: Group 2"
            End If

            Me.RefEdit1.txtAddress.Text = String.Empty
            Me.RefEdit1.txtAddress.Select()
        Else
            Me.RefEdit1.txtAddress.Text = String.Empty
            Me.RefEdit1.Enabled = False
            Me.lblRefedit1.Enabled = False
            If Me.Tag = HelpTopic.ViolinPlot OrElse Me.Tag = HelpTopic.CategoricalHistogram OrElse Me.Tag = HelpTopic.CDFplot Then
                Me.lblRefedit2.Text = "Data columns:"
            End If
            Me.RefEdit2.txtAddress.Select()
        End If
    End Sub

    Private Sub optByID_Click(sender As Object, e As System.EventArgs) Handles optByID.Click
        If Me.Tag = HelpTopic.MannWhitneyTest Or Me.Tag = HelpTopic.UnpairedTTest Or Me.Tag = HelpTopic.ROCCurve Then
            Me.RefEdit1.txtAddress.Text = String.Empty
            Me.RefEdit1.txtAddress.Select()
            Me.lblRefedit1.Text = "Group ID:"
            Me.lblRefedit2.Text = "Data:"
        Else
            Me.RefEdit1.Enabled = True
            Me.lblRefedit1.Enabled = True
            If Me.Tag = HelpTopic.ViolinPlot OrElse Me.Tag = HelpTopic.CategoricalHistogram OrElse Me.Tag = HelpTopic.CDFplot Then
                Me.lblRefedit1.Text = "Group ID:"
                Me.lblRefedit2.Text = "Data:"
            End If
        End If
        Me.RefEdit1.txtAddress.Select()
    End Sub

    Private Sub cmbCDFPlotType_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles cmbCDFPlotType.SelectedIndexChanged
        If Me.Tag = HelpTopic.CDFplot Then Me.UpdateCDFOptionState()
    End Sub

    Private Sub ckCDFPercentileLines_CheckedChanged(sender As Object, e As System.EventArgs) Handles ckCDFPercentileLines.CheckedChanged
        If Me.Tag = HelpTopic.CDFplot Then Me.UpdateCDFOptionState()
    End Sub

    Private Sub ckCDFShowLegend_CheckedChanged(sender As Object, e As System.EventArgs) Handles ckCDFShowLegend.CheckedChanged
        If Me.Tag = HelpTopic.CDFplot Then Me.UpdateCDFOptionState()
    End Sub

    Private Sub UpdateCDFOptionState()
        Dim empiricalOnly As Boolean = (Me.cmbCDFPlotType.SelectedIndex = 0)
        Dim fittedOnly As Boolean = (Me.cmbCDFPlotType.SelectedIndex = 2)

        Me.cmbCDFDistribution.Enabled = Not empiricalOnly
        Me.lblCDFDistribution.Enabled = Not empiricalOnly

        Me.cmbCDFEmpiricalMethod.Enabled = Not fittedOnly
        Me.lblCDFEmpiricalMethod.Enabled = Not fittedOnly
        Me.ckCDFExtendEmpirical.Enabled = Not fittedOnly

        Dim percentileOptionsEnabled As Boolean = Me.ckCDFPercentileLines.Checked
        Me.lblCDFPercentiles.Enabled = percentileOptionsEnabled
        Me.txtCDFPercentiles.Enabled = percentileOptionsEnabled
        Me.ckCDFPercentileLabels.Enabled = percentileOptionsEnabled

        Me.cmbCDFLegendMode.Enabled = Me.ckCDFShowLegend.Checked
        Me.lblCDFLegendMode.Enabled = Me.ckCDFShowLegend.Checked
    End Sub

    Private Sub cmdBoxMean_CheckedChanged(sender As Object, e As System.EventArgs) Handles cmdBoxMean.CheckedChanged
        If Me.Tag = HelpTopic.BoxAndWhiskers Then Me.UpdateBoxPlotOptionState()
    End Sub

    Private Sub cmbBoxPalette_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles cmbBoxPalette.SelectedIndexChanged
        If Me.Tag = HelpTopic.BoxAndWhiskers Then Me.UpdateBoxPlotOptionState()
    End Sub

    Private Sub UpdateBoxPlotOptionState()
        Dim useLegacyAppearance As Boolean = (Me.cmbBoxPalette.SelectedIndex = BoxPlotLegacyPaletteIndex)
        Dim customAppearanceEnabled As Boolean = Not useLegacyAppearance

        'The legacy palette is a preset for the complete historical renderer, not
        'only a grey colour palette. Disable controls that are intentionally ignored
        'while preserving their values so they are restored when another palette is
        'selected.
        Me.cmdBoxMean.Enabled = customAppearanceEnabled
        Me.cmdBoxIndividualObs.Enabled = customAppearanceEnabled
        Me.ckBoxConnectMeans.Enabled = customAppearanceEnabled AndAlso Me.cmdBoxMean.Checked

        Me.nudBoxFillTransparency.Enabled = customAppearanceEnabled
        Me.lblBoxFillTransparency.Enabled = customAppearanceEnabled
        Me.cbBoxHorizontalGridlines.Enabled = customAppearanceEnabled
        Me.cbBoxOutline.Enabled = customAppearanceEnabled
        Me.nudBoxChartWidth.Enabled = customAppearanceEnabled
        Me.lblBoxChartWidth.Enabled = customAppearanceEnabled
        Me.nudBoxChartHeight.Enabled = customAppearanceEnabled
        Me.lblBoxChartHeight.Enabled = customAppearanceEnabled
    End Sub

    Private Sub ViolinBandwidth_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles cmbViolinBandwidth.SelectedIndexChanged
        If Me.Tag = HelpTopic.ViolinPlot Then Me.UpdateViolinBandwidthOptionState()
    End Sub

    Private Sub UpdateViolinBandwidthOptionState()
        Dim manualBandwidth As Boolean = (Me.cmbViolinBandwidth.SelectedIndex = 2)

        If manualBandwidth Then
            Me.lblViolinBandwidthAdjustment.Text = "Manual bandwidth:"
            Me.nudViolinBandwidthAdjustment.DecimalPlaces = 6
            Me.nudViolinBandwidthAdjustment.Increment = 0.01D
            Me.nudViolinBandwidthAdjustment.Minimum = 0.000001D
            Me.nudViolinBandwidthAdjustment.Maximum = 1000000000D
        Else
            Me.lblViolinBandwidthAdjustment.Text = "Bandwidth Adjustment:"
            Me.nudViolinBandwidthAdjustment.DecimalPlaces = 2
            Me.nudViolinBandwidthAdjustment.Increment = 0.1D
            Me.nudViolinBandwidthAdjustment.Minimum = 0.01D
            Me.nudViolinBandwidthAdjustment.Maximum = 100D
        End If
    End Sub

    Private Sub CategoricalHistogramPlotType_CheckedChanged(sender As Object, e As System.EventArgs) Handles optCatHistBarsWithLegend.CheckedChanged,
                                                                                                             optCatHistStackedBar.CheckedChanged,
                                                                                                             optCatHistDifferentSampleSizes.CheckedChanged,
                                                                                                             optCatHistComparativeHorizontal.CheckedChanged,
                                                                                                             optCatHistComparativeVertical.CheckedChanged
        If Me.Tag = HelpTopic.CategoricalHistogram Then Me.UpdateCategoricalHistogramOptionState()
    End Sub

    Private Sub UpdateCategoricalHistogramOptionState()
        Dim isComparative As Boolean = Me.optCatHistComparativeHorizontal.Checked OrElse Me.optCatHistComparativeVertical.Checked
        Dim overlapEnabled As Boolean = Not Me.optCatHistStackedBar.Checked AndAlso Not isComparative
        Me.lblCatHistSeriesOverlap.Enabled = overlapEnabled
        Me.nudCatHistSeriesOverlap.Enabled = overlapEnabled
    End Sub

    Private Sub UnpairedTtestHypothesis_CheckedChanged(sender As Object, e As System.EventArgs) Handles optHypothesisSuperiority_UTT.CheckedChanged,
                                                                                                        optHypothesisNonInferiority_UTT.CheckedChanged,
                                                                                                        optHypothesisEquivalence_UTT.CheckedChanged
        If Me.Tag = HelpTopic.UnpairedTTest Then
            Me.UpdateUnpairedTtestOptionVisibility()
            Me.ApplyUnpairedTtestInputLabels()
        End If
    End Sub

    ' ====================================================================================
    ' Helperw
    ' ====================================================================================
    Private Sub ApplyUnpairedTtestInputLabels()
        If Me.optByColumn.Checked Then
            Me.lblRefedit1.Text = "Control / Reference group:"
            Me.lblRefedit2.Text = "Experimental / Test group:"
        Else
            Me.lblRefedit1.Text = "Group ID:"
            Me.lblRefedit2.Text = "Data:"
        End If
    End Sub

    Private Sub UpdateUnpairedTtestOptionVisibility()
        If Me.optHypothesisSuperiority_UTT.Checked Then
            Me.lblAlpha_UTT.Text = "Two-sided alpha:"
            Me.lblMargin_UTT.Visible = False
            Me.tbMargin_UTT.Visible = False
            Me.lblMarginHint_UTT.Visible = False
        ElseIf Me.optHypothesisNonInferiority_UTT.Checked Then
            Me.lblAlpha_UTT.Text = "One-sided alpha:"
            Me.lblMargin_UTT.Text = "NI margin:"
            Me.lblMargin_UTT.Visible = True
            Me.tbMargin_UTT.Visible = True
            Me.lblMarginHint_UTT.Visible = True
        ElseIf Me.optHypothesisEquivalence_UTT.Checked Then
            Me.lblAlpha_UTT.Text = "One-sided alpha:"
            Me.lblMargin_UTT.Text = "Equivalence margin (±):"
            Me.lblMargin_UTT.Visible = True
            Me.tbMargin_UTT.Visible = True
            Me.lblMarginHint_UTT.Visible = True
        End If
    End Sub

    Private Function ValidateUnpairedTtestOptionInputs() As Boolean
        If Me.Tag <> HelpTopic.UnpairedTTest Then Return False

        If (Me.optHypothesisNonInferiority_UTT.Checked OrElse Me.optHypothesisEquivalence_UTT.Checked) AndAlso Me.optByID.Checked Then
            MsgBox("For noninferiority or equivalence, use 'By Column' input so the direction is explicit: control/reference in Input 1 and experimental/test in Input 2.", vbExclamation)
            Me.TabControl1.SelectedIndex = 0
            Return True
        End If

        If Me.optHypothesisNonInferiority_UTT.Checked OrElse Me.optHypothesisEquivalence_UTT.Checked Then
            Dim marginValue As Double
            If Not Double.TryParse(Me.tbMargin_UTT.Text, Globalization.NumberStyles.Float, Globalization.CultureInfo.InvariantCulture, marginValue) Then
                MsgBox("Enter a numeric positive margin using '.' as the decimal separator.", vbExclamation)
                Return True
            End If
            If marginValue <= 0 Then
                MsgBox("Margin must be greater than zero.", vbExclamation)
                Return True
            End If
        End If

        Return False
    End Function

    Private Function GetUnpairedTtestMargin() As Double
        Dim marginValue As Double
        If Not Double.TryParse(Me.tbMargin_UTT.Text, Globalization.NumberStyles.Float, Globalization.CultureInfo.InvariantCulture, marginValue) Then
            CoreServices.Errors.LogAndThrow(New ArgumentException("A numeric positive margin is required for noninferiority / equivalence."))
        End If
        If marginValue <= 0 Then
            CoreServices.Errors.LogAndThrow(New ArgumentException("Margin must be greater than zero."))
        End If
        Return marginValue
    End Function

    Private Function BuildUnpairedTtestNonInferiorityTable(resNi As Global.BESHStatNG.Core.equivalencetests.MeanNonInferiorityResult, groupNames() As String) As ResultTable
        Dim t = New ResultTable
        Dim varianceLabel As String = If(resNi.AssumeEqualVariances, "Equal variances (pooled)", "Welch unequal variances")

        t.AddHeaderTopRow({"Unpaired T-test", ""})
        t.AddHeaderTopRow({"Noninferiority", ""})
        t.SetBody({
                {"Control / Reference group", groupNames(0)},
                {"Experimental / Test group", groupNames(1)},
                {"Variance assumption", varianceLabel},
                {"Mean difference (Experimental - Control)", resNi.DifferenceExperimentalMinusControl},
                {"SE", resNi.StandardError},
                {"df", resNi.DegreesOfFreedom},
                {"One-sided alpha", resNi.AlphaOneSided},
                {"NI margin", resNi.NonInferiorityMargin},
                {"NI limit", resNi.NonInferiorityLimit},
                {"t", resNi.TestStatistic},
                {"One-sided p-value", resNi.PValue},
                {"Lower one-sided confidence limit", resNi.LowerOneSidedConfidenceLimit},
                {"Two-sided confidence interval", resNi.TwoSidedEquivalentConfidenceInterval.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Conclusion", resNi.Conclusion}
            })
        t.AddPvalueCellToFormat(11, 2)
        Return t
    End Function

    Private Function BuildUnpairedTtestEquivalenceTable(resEq As Global.BESHStatNG.Core.equivalencetests.MeanEquivalenceResult, groupNames() As String) As ResultTable
        Dim t = New ResultTable
        Dim varianceLabel As String = If(resEq.AssumeEqualVariances, "Equal variances (pooled)", "Welch unequal variances")

        t.AddHeaderTopRow({"Unpaired T-test", ""})
        t.AddHeaderTopRow({"Equivalence (TOST)", ""})
        t.SetBody({
                {"Control / Reference group", groupNames(0)},
                {"Experimental / Test group", groupNames(1)},
                {"Variance assumption", varianceLabel},
                {"Mean difference (Experimental - Control)", resEq.DifferenceExperimentalMinusControl},
                {"SE", resEq.StandardError},
                {"df", resEq.DegreesOfFreedom},
                {"One-sided alpha", resEq.AlphaOneSided},
                {"Lower margin", resEq.LowerMargin},
                {"Upper margin", resEq.UpperMargin},
                {"Lower-component t", resEq.LowerComponentStatistic},
                {"Lower-component p-value", resEq.LowerComponentPValue},
                {"Upper-component t", resEq.UpperComponentStatistic},
                {"Upper-component p-value", resEq.UpperComponentPValue},
                {"TOST p-value", resEq.TostPValue},
                {"Equivalent confidence interval", resEq.EquivalentConfidenceInterval.strConfidenceInterval(CIformat.LL_to_UL)},
                {"Conclusion", resEq.Conclusion}
            })
        t.AddPvalueCellToFormat(11, 2)
        t.AddPvalueCellToFormat(13, 2)
        t.AddPvalueCellToFormat(14, 2)
        Return t
    End Function

End Class
