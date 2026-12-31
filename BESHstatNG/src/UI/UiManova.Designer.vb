Option Strict On

Imports System.Drawing
Imports System.Windows.Forms

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Public Class UiManova
    Inherits Form

    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(UiManova))
        Me.tabs = New System.Windows.Forms.TabControl()
        Me.tabInput = New System.Windows.Forms.TabPage()
        Me.lblRange = New System.Windows.Forms.Label()
        Me.btnReadColumns = New System.Windows.Forms.Button()
        Me.chkHeadings = New System.Windows.Forms.CheckBox()
        Me.chkSkip = New System.Windows.Forms.CheckBox()
        Me.lblA = New System.Windows.Forms.Label()
        Me.cboA = New System.Windows.Forms.ComboBox()
        Me.lblB = New System.Windows.Forms.Label()
        Me.cboB = New System.Windows.Forms.ComboBox()
        Me.lblId = New System.Windows.Forms.Label()
        Me.cboLabel = New System.Windows.Forms.ComboBox()
        Me.lblAvailable = New System.Windows.Forms.Label()
        Me.lstAvailable = New System.Windows.Forms.ListBox()
        Me.btnAdd = New System.Windows.Forms.Button()
        Me.btnRemove = New System.Windows.Forms.Button()
        Me.btnUp = New System.Windows.Forms.Button()
        Me.btnDown = New System.Windows.Forms.Button()
        Me.lblResponses = New System.Windows.Forms.Label()
        Me.lstResponses = New System.Windows.Forms.ListBox()
        Me.txtSummary = New System.Windows.Forms.TextBox()
        Me.tabModel = New System.Windows.Forms.TabPage()
        Me.lblDesign = New System.Windows.Forms.Label()
        Me.cboDesign = New System.Windows.Forms.ComboBox()
        Me.chkRepeated = New System.Windows.Forms.CheckBox()
        Me.lblSS = New System.Windows.Forms.Label()
        Me.cboSS = New System.Windows.Forms.ComboBox()
        Me.lblPrimary = New System.Windows.Forms.Label()
        Me.cboPrimary = New System.Windows.Forms.ComboBox()
        Me.lblAlpha = New System.Windows.Forms.Label()
        Me.txtAlpha = New System.Windows.Forms.TextBox()
        Me.lblModelNote = New System.Windows.Forms.Label()
        Me.tabFollow = New System.Windows.Forms.TabPage()
        Me.lblAdjustment = New System.Windows.Forms.Label()
        Me.cboAdjustment = New System.Windows.Forms.ComboBox()
        Me.chkResponse = New System.Windows.Forms.CheckBox()
        Me.chkPairs = New System.Windows.Forms.CheckBox()
        Me.chkMarginal = New System.Windows.Forms.CheckBox()
        Me.chkCells = New System.Windows.Forms.CheckBox()
        Me.chkTukey = New System.Windows.Forms.CheckBox()
        Me.lblContrasts = New System.Windows.Forms.Label()
        Me.txtContrasts = New System.Windows.Forms.TextBox()
        Me.tabDiagnostics = New System.Windows.Forms.TabPage()
        Me.chkDiagnostics = New System.Windows.Forms.CheckBox()
        Me.lblDiagnostics = New System.Windows.Forms.Label()
        Me.chkDiagnosticCharts = New System.Windows.Forms.CheckBox()
        Me.lblDiagnosticPair = New System.Windows.Forms.Label()
        Me.numDiagnosticX = New System.Windows.Forms.NumericUpDown()
        Me.numDiagnosticY = New System.Windows.Forms.NumericUpDown()
        Me.tabOutput = New System.Windows.Forms.TabPage()
        Me.lblDestination = New System.Windows.Forms.Label()
        Me.cboDestination = New System.Windows.Forms.ComboBox()
        Me.chkCovariance = New System.Windows.Forms.CheckBox()
        Me.chkRows = New System.Windows.Forms.CheckBox()
        Me.chkMeans = New System.Windows.Forms.CheckBox()
        Me.chkIntervals = New System.Windows.Forms.CheckBox()
        Me.chkObserved = New System.Windows.Forms.CheckBox()
        Me.chkSwap = New System.Windows.Forms.CheckBox()
        Me.chkCanonical = New System.Windows.Forms.CheckBox()
        Me.chkHe = New System.Windows.Forms.CheckBox()
        Me.lblPlot = New System.Windows.Forms.Label()
        Me.cboPlotEffect = New System.Windows.Forms.ComboBox()
        Me.lblPlotCoordinates = New System.Windows.Forms.Label()
        Me.numPlotX = New System.Windows.Forms.NumericUpDown()
        Me.numPlotY = New System.Windows.Forms.NumericUpDown()
        Me.btnHelp = New System.Windows.Forms.Button()
        Me.btnReset = New System.Windows.Forms.Button()
        Me.btnValidate = New System.Windows.Forms.Button()
        Me.btnCompute = New System.Windows.Forms.Button()
        Me.btnCancel = New System.Windows.Forms.Button()
        Me.inputRange = New BESHStatNG.Excel2007RefEdit()
        Me.outputRange = New BESHStatNG.Excel2007RefEdit()
        Me.tabs.SuspendLayout()
        Me.tabInput.SuspendLayout()
        Me.tabModel.SuspendLayout()
        Me.tabFollow.SuspendLayout()
        Me.tabDiagnostics.SuspendLayout()
        CType(Me.numDiagnosticX, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.numDiagnosticY, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.tabOutput.SuspendLayout()
        CType(Me.numPlotX, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.numPlotY, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'tabs
        '
        Me.tabs.Controls.Add(Me.tabInput)
        Me.tabs.Controls.Add(Me.tabModel)
        Me.tabs.Controls.Add(Me.tabFollow)
        Me.tabs.Controls.Add(Me.tabDiagnostics)
        Me.tabs.Controls.Add(Me.tabOutput)
        Me.tabs.Location = New System.Drawing.Point(13, 12)
        Me.tabs.Name = "tabs"
        Me.tabs.SelectedIndex = 0
        Me.tabs.Size = New System.Drawing.Size(695, 504)
        Me.tabs.TabIndex = 0
        '
        'tabInput
        '
        Me.tabInput.Controls.Add(Me.inputRange)
        Me.tabInput.Controls.Add(Me.lblRange)
        Me.tabInput.Controls.Add(Me.btnReadColumns)
        Me.tabInput.Controls.Add(Me.chkHeadings)
        Me.tabInput.Controls.Add(Me.chkSkip)
        Me.tabInput.Controls.Add(Me.lblA)
        Me.tabInput.Controls.Add(Me.cboA)
        Me.tabInput.Controls.Add(Me.lblB)
        Me.tabInput.Controls.Add(Me.cboB)
        Me.tabInput.Controls.Add(Me.lblId)
        Me.tabInput.Controls.Add(Me.cboLabel)
        Me.tabInput.Controls.Add(Me.lblAvailable)
        Me.tabInput.Controls.Add(Me.lstAvailable)
        Me.tabInput.Controls.Add(Me.btnAdd)
        Me.tabInput.Controls.Add(Me.btnRemove)
        Me.tabInput.Controls.Add(Me.btnUp)
        Me.tabInput.Controls.Add(Me.btnDown)
        Me.tabInput.Controls.Add(Me.lblResponses)
        Me.tabInput.Controls.Add(Me.lstResponses)
        Me.tabInput.Controls.Add(Me.txtSummary)
        Me.tabInput.Location = New System.Drawing.Point(4, 29)
        Me.tabInput.Name = "tabInput"
        Me.tabInput.Size = New System.Drawing.Size(687, 471)
        Me.tabInput.TabIndex = 0
        Me.tabInput.Text = "Input"
        Me.tabInput.UseVisualStyleBackColor = True
        '
        'lblRange
        '
        Me.lblRange.Location = New System.Drawing.Point(16, 12)
        Me.lblRange.Name = "lblRange"
        Me.lblRange.Size = New System.Drawing.Size(470, 21)
        Me.lblRange.TabIndex = 0
        Me.lblRange.Text = "Input range"
        '
        'btnReadColumns
        '
        Me.btnReadColumns.Location = New System.Drawing.Point(507, 38)
        Me.btnReadColumns.Name = "btnReadColumns"
        Me.btnReadColumns.Size = New System.Drawing.Size(170, 28)
        Me.btnReadColumns.TabIndex = 2
        Me.btnReadColumns.Text = "Load columns"
        '
        'chkHeadings
        '
        Me.chkHeadings.Location = New System.Drawing.Point(16, 77)
        Me.chkHeadings.Name = "chkHeadings"
        Me.chkHeadings.Size = New System.Drawing.Size(290, 24)
        Me.chkHeadings.TabIndex = 3
        Me.chkHeadings.Text = "First row contains headings"
        '
        'chkSkip
        '
        Me.chkSkip.Location = New System.Drawing.Point(327, 77)
        Me.chkSkip.Name = "chkSkip"
        Me.chkSkip.Size = New System.Drawing.Size(344, 24)
        Me.chkSkip.TabIndex = 4
        Me.chkSkip.Text = "Skip incomplete observations"
        '
        'lblA
        '
        Me.lblA.Location = New System.Drawing.Point(16, 110)
        Me.lblA.Name = "lblA"
        Me.lblA.Size = New System.Drawing.Size(200, 20)
        Me.lblA.TabIndex = 5
        Me.lblA.Text = "Factor A"
        '
        'cboA
        '
        Me.cboA.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboA.Location = New System.Drawing.Point(16, 133)
        Me.cboA.Name = "cboA"
        Me.cboA.Size = New System.Drawing.Size(205, 28)
        Me.cboA.TabIndex = 6
        '
        'lblB
        '
        Me.lblB.Location = New System.Drawing.Point(242, 110)
        Me.lblB.Name = "lblB"
        Me.lblB.Size = New System.Drawing.Size(200, 20)
        Me.lblB.TabIndex = 7
        Me.lblB.Text = "Factor B"
        '
        'cboB
        '
        Me.cboB.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboB.Location = New System.Drawing.Point(242, 133)
        Me.cboB.Name = "cboB"
        Me.cboB.Size = New System.Drawing.Size(205, 28)
        Me.cboB.TabIndex = 8
        '
        'lblId
        '
        Me.lblId.Location = New System.Drawing.Point(468, 110)
        Me.lblId.Name = "lblId"
        Me.lblId.Size = New System.Drawing.Size(205, 20)
        Me.lblId.TabIndex = 9
        Me.lblId.Text = "Observation / subject ID"
        '
        'cboLabel
        '
        Me.cboLabel.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboLabel.Location = New System.Drawing.Point(468, 133)
        Me.cboLabel.Name = "cboLabel"
        Me.cboLabel.Size = New System.Drawing.Size(205, 28)
        Me.cboLabel.TabIndex = 10
        '
        'lblAvailable
        '
        Me.lblAvailable.Location = New System.Drawing.Point(16, 172)
        Me.lblAvailable.Name = "lblAvailable"
        Me.lblAvailable.Size = New System.Drawing.Size(255, 23)
        Me.lblAvailable.TabIndex = 11
        Me.lblAvailable.Text = "Available columns"
        '
        'lstAvailable
        '
        Me.lstAvailable.IntegralHeight = False
        Me.lstAvailable.ItemHeight = 20
        Me.lstAvailable.Location = New System.Drawing.Point(16, 201)
        Me.lstAvailable.Name = "lstAvailable"
        Me.lstAvailable.Size = New System.Drawing.Size(245, 129)
        Me.lstAvailable.TabIndex = 12
        '
        'btnAdd
        '
        Me.btnAdd.Location = New System.Drawing.Point(272, 202)
        Me.btnAdd.Name = "btnAdd"
        Me.btnAdd.Size = New System.Drawing.Size(99, 27)
        Me.btnAdd.TabIndex = 13
        Me.btnAdd.Text = "Add →"
        '
        'btnRemove
        '
        Me.btnRemove.Location = New System.Drawing.Point(272, 233)
        Me.btnRemove.Name = "btnRemove"
        Me.btnRemove.Size = New System.Drawing.Size(99, 27)
        Me.btnRemove.TabIndex = 14
        Me.btnRemove.Text = "Remove"
        '
        'btnUp
        '
        Me.btnUp.Location = New System.Drawing.Point(272, 264)
        Me.btnUp.Name = "btnUp"
        Me.btnUp.Size = New System.Drawing.Size(99, 27)
        Me.btnUp.TabIndex = 15
        Me.btnUp.Text = "Move up"
        '
        'btnDown
        '
        Me.btnDown.Location = New System.Drawing.Point(272, 295)
        Me.btnDown.Name = "btnDown"
        Me.btnDown.Size = New System.Drawing.Size(99, 27)
        Me.btnDown.TabIndex = 16
        Me.btnDown.Text = "Move down"
        '
        'lblResponses
        '
        Me.lblResponses.Location = New System.Drawing.Point(383, 172)
        Me.lblResponses.Name = "lblResponses"
        Me.lblResponses.Size = New System.Drawing.Size(288, 23)
        Me.lblResponses.TabIndex = 17
        Me.lblResponses.Text = "Responses in selected order"
        '
        'lstResponses
        '
        Me.lstResponses.IntegralHeight = False
        Me.lstResponses.ItemHeight = 20
        Me.lstResponses.Location = New System.Drawing.Point(383, 201)
        Me.lstResponses.Name = "lstResponses"
        Me.lstResponses.Size = New System.Drawing.Size(291, 129)
        Me.lstResponses.TabIndex = 18
        '
        'txtSummary
        '
        Me.txtSummary.Location = New System.Drawing.Point(16, 345)
        Me.txtSummary.Multiline = True
        Me.txtSummary.Name = "txtSummary"
        Me.txtSummary.ReadOnly = True
        Me.txtSummary.ScrollBars = System.Windows.Forms.ScrollBars.Both
        Me.txtSummary.Size = New System.Drawing.Size(658, 119)
        Me.txtSummary.TabIndex = 19
        Me.txtSummary.WordWrap = False
        '
        'tabModel
        '
        Me.tabModel.Controls.Add(Me.lblDesign)
        Me.tabModel.Controls.Add(Me.cboDesign)
        Me.tabModel.Controls.Add(Me.chkRepeated)
        Me.tabModel.Controls.Add(Me.lblSS)
        Me.tabModel.Controls.Add(Me.cboSS)
        Me.tabModel.Controls.Add(Me.lblPrimary)
        Me.tabModel.Controls.Add(Me.cboPrimary)
        Me.tabModel.Controls.Add(Me.lblAlpha)
        Me.tabModel.Controls.Add(Me.txtAlpha)
        Me.tabModel.Controls.Add(Me.lblModelNote)
        Me.tabModel.Location = New System.Drawing.Point(4, 29)
        Me.tabModel.Name = "tabModel"
        Me.tabModel.Size = New System.Drawing.Size(687, 471)
        Me.tabModel.TabIndex = 1
        Me.tabModel.Text = "Model"
        Me.tabModel.UseVisualStyleBackColor = True
        '
        'lblDesign
        '
        Me.lblDesign.Location = New System.Drawing.Point(18, 22)
        Me.lblDesign.Name = "lblDesign"
        Me.lblDesign.Size = New System.Drawing.Size(237, 24)
        Me.lblDesign.TabIndex = 0
        Me.lblDesign.Text = "Design"
        '
        'cboDesign
        '
        Me.cboDesign.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboDesign.Location = New System.Drawing.Point(276, 20)
        Me.cboDesign.Name = "cboDesign"
        Me.cboDesign.Size = New System.Drawing.Size(390, 28)
        Me.cboDesign.TabIndex = 1
        '
        'chkRepeated
        '
        Me.chkRepeated.Location = New System.Drawing.Point(18, 65)
        Me.chkRepeated.Name = "chkRepeated"
        Me.chkRepeated.Size = New System.Drawing.Size(652, 28)
        Me.chkRepeated.TabIndex = 2
        Me.chkRepeated.Text = "Repeated columns (same quantity in each ordered column)"
        '
        'lblSS
        '
        Me.lblSS.Location = New System.Drawing.Point(18, 111)
        Me.lblSS.Name = "lblSS"
        Me.lblSS.Size = New System.Drawing.Size(237, 24)
        Me.lblSS.TabIndex = 3
        Me.lblSS.Text = "Hypothesis type"
        '
        'cboSS
        '
        Me.cboSS.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboSS.Location = New System.Drawing.Point(276, 109)
        Me.cboSS.Name = "cboSS"
        Me.cboSS.Size = New System.Drawing.Size(390, 28)
        Me.cboSS.TabIndex = 4
        '
        'lblPrimary
        '
        Me.lblPrimary.Location = New System.Drawing.Point(18, 153)
        Me.lblPrimary.Name = "lblPrimary"
        Me.lblPrimary.Size = New System.Drawing.Size(237, 24)
        Me.lblPrimary.TabIndex = 5
        Me.lblPrimary.Text = "Primary criterion"
        '
        'cboPrimary
        '
        Me.cboPrimary.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboPrimary.Location = New System.Drawing.Point(276, 151)
        Me.cboPrimary.Name = "cboPrimary"
        Me.cboPrimary.Size = New System.Drawing.Size(390, 28)
        Me.cboPrimary.TabIndex = 6
        '
        'lblAlpha
        '
        Me.lblAlpha.Location = New System.Drawing.Point(18, 195)
        Me.lblAlpha.Name = "lblAlpha"
        Me.lblAlpha.Size = New System.Drawing.Size(237, 24)
        Me.lblAlpha.TabIndex = 7
        Me.lblAlpha.Text = "Significance level (alpha)"
        '
        'txtAlpha
        '
        Me.txtAlpha.Location = New System.Drawing.Point(276, 193)
        Me.txtAlpha.Name = "txtAlpha"
        Me.txtAlpha.Size = New System.Drawing.Size(210, 27)
        Me.txtAlpha.TabIndex = 8
        '
        'lblModelNote
        '
        Me.lblModelNote.Location = New System.Drawing.Point(18, 244)
        Me.lblModelNote.Name = "lblModelNote"
        Me.lblModelNote.Size = New System.Drawing.Size(652, 55)
        Me.lblModelNote.TabIndex = 9
        Me.lblModelNote.Text = "Type I follows A, then B, then the interaction. Type III uses equal-weight fitted" &
    " margins."
        '
        'tabFollow
        '
        Me.tabFollow.Controls.Add(Me.lblAdjustment)
        Me.tabFollow.Controls.Add(Me.cboAdjustment)
        Me.tabFollow.Controls.Add(Me.chkResponse)
        Me.tabFollow.Controls.Add(Me.chkPairs)
        Me.tabFollow.Controls.Add(Me.chkMarginal)
        Me.tabFollow.Controls.Add(Me.chkCells)
        Me.tabFollow.Controls.Add(Me.chkTukey)
        Me.tabFollow.Controls.Add(Me.lblContrasts)
        Me.tabFollow.Controls.Add(Me.txtContrasts)
        Me.tabFollow.Location = New System.Drawing.Point(4, 29)
        Me.tabFollow.Name = "tabFollow"
        Me.tabFollow.Size = New System.Drawing.Size(687, 471)
        Me.tabFollow.TabIndex = 2
        Me.tabFollow.Text = "Follow-ups"
        Me.tabFollow.UseVisualStyleBackColor = True
        '
        'lblAdjustment
        '
        Me.lblAdjustment.Location = New System.Drawing.Point(18, 20)
        Me.lblAdjustment.Name = "lblAdjustment"
        Me.lblAdjustment.Size = New System.Drawing.Size(235, 24)
        Me.lblAdjustment.TabIndex = 0
        Me.lblAdjustment.Text = "Multiplicity adjustment"
        '
        'cboAdjustment
        '
        Me.cboAdjustment.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboAdjustment.Location = New System.Drawing.Point(268, 18)
        Me.cboAdjustment.Name = "cboAdjustment"
        Me.cboAdjustment.Size = New System.Drawing.Size(390, 28)
        Me.cboAdjustment.TabIndex = 1
        '
        'chkResponse
        '
        Me.chkResponse.Location = New System.Drawing.Point(18, 57)
        Me.chkResponse.Name = "chkResponse"
        Me.chkResponse.Size = New System.Drawing.Size(646, 27)
        Me.chkResponse.TabIndex = 2
        Me.chkResponse.Text = "Per-response ANOVAs"
        '
        'chkPairs
        '
        Me.chkPairs.Location = New System.Drawing.Point(18, 89)
        Me.chkPairs.Name = "chkPairs"
        Me.chkPairs.Size = New System.Drawing.Size(646, 27)
        Me.chkPairs.TabIndex = 3
        Me.chkPairs.Text = "Recommended comparisons for this design"
        '
        'chkMarginal
        '
        Me.chkMarginal.Location = New System.Drawing.Point(18, 121)
        Me.chkMarginal.Name = "chkMarginal"
        Me.chkMarginal.Size = New System.Drawing.Size(646, 27)
        Me.chkMarginal.TabIndex = 4
        Me.chkMarginal.Text = "Marginal mean-vector pairs"
        '
        'chkCells
        '
        Me.chkCells.Location = New System.Drawing.Point(18, 153)
        Me.chkCells.Name = "chkCells"
        Me.chkCells.Size = New System.Drawing.Size(646, 27)
        Me.chkCells.TabIndex = 5
        Me.chkCells.Text = "All cell mean-vector pairs"
        '
        'chkTukey
        '
        Me.chkTukey.Location = New System.Drawing.Point(18, 185)
        Me.chkTukey.Name = "chkTukey"
        Me.chkTukey.Size = New System.Drawing.Size(646, 27)
        Me.chkTukey.TabIndex = 6
        Me.chkTukey.Text = "Tukey–Kramer per-response all-pair tests"
        '
        'lblContrasts
        '
        Me.lblContrasts.Location = New System.Drawing.Point(18, 224)
        Me.lblContrasts.Name = "lblContrasts"
        Me.lblContrasts.Size = New System.Drawing.Size(646, 41)
        Me.lblContrasts.TabIndex = 7
        Me.lblContrasts.Text = "Planned contrasts. Paste the worksheet template with tab-separated coefficients."
        '
        'txtContrasts
        '
        Me.txtContrasts.AcceptsReturn = True
        Me.txtContrasts.Location = New System.Drawing.Point(18, 270)
        Me.txtContrasts.Multiline = True
        Me.txtContrasts.Name = "txtContrasts"
        Me.txtContrasts.ScrollBars = System.Windows.Forms.ScrollBars.Both
        Me.txtContrasts.Size = New System.Drawing.Size(646, 185)
        Me.txtContrasts.TabIndex = 8
        Me.txtContrasts.WordWrap = False
        '
        'tabDiagnostics
        '
        Me.tabDiagnostics.Controls.Add(Me.chkDiagnostics)
        Me.tabDiagnostics.Controls.Add(Me.lblDiagnostics)
        Me.tabDiagnostics.Controls.Add(Me.chkDiagnosticCharts)
        Me.tabDiagnostics.Controls.Add(Me.lblDiagnosticPair)
        Me.tabDiagnostics.Controls.Add(Me.numDiagnosticX)
        Me.tabDiagnostics.Controls.Add(Me.numDiagnosticY)
        Me.tabDiagnostics.Location = New System.Drawing.Point(4, 29)
        Me.tabDiagnostics.Name = "tabDiagnostics"
        Me.tabDiagnostics.Size = New System.Drawing.Size(687, 471)
        Me.tabDiagnostics.TabIndex = 3
        Me.tabDiagnostics.Text = "Diagnostics"
        Me.tabDiagnostics.UseVisualStyleBackColor = True
        '
        'chkDiagnostics
        '
        Me.chkDiagnostics.Location = New System.Drawing.Point(18, 24)
        Me.chkDiagnostics.Name = "chkDiagnostics"
        Me.chkDiagnostics.Size = New System.Drawing.Size(650, 42)
        Me.chkDiagnostics.TabIndex = 0
        Me.chkDiagnostics.Text = "Box’s M, Brown–Forsythe, Henze–Zirkler and Mahalanobis screening"
        '
        'lblDiagnostics
        '
        Me.lblDiagnostics.Location = New System.Drawing.Point(18, 79)
        Me.lblDiagnostics.Name = "lblDiagnostics"
        Me.lblDiagnostics.Size = New System.Drawing.Size(650, 52)
        Me.lblDiagnostics.TabIndex = 1
        Me.lblDiagnostics.Text = "The report flags observations and keeps them in the fit."
        '
        'chkDiagnosticCharts
        '
        Me.chkDiagnosticCharts.Location = New System.Drawing.Point(18, 139)
        Me.chkDiagnosticCharts.Name = "chkDiagnosticCharts"
        Me.chkDiagnosticCharts.Size = New System.Drawing.Size(650, 36)
        Me.chkDiagnosticCharts.TabIndex = 2
        Me.chkDiagnosticCharts.Text = "Diagnostic plots"
        '
        'lblDiagnosticPair
        '
        Me.lblDiagnosticPair.Location = New System.Drawing.Point(18, 191)
        Me.lblDiagnosticPair.Name = "lblDiagnosticPair"
        Me.lblDiagnosticPair.Size = New System.Drawing.Size(650, 28)
        Me.lblDiagnosticPair.TabIndex = 3
        Me.lblDiagnosticPair.Text = "Observed pair · horizontal and vertical response numbers"
        '
        'numDiagnosticX
        '
        Me.numDiagnosticX.AccessibleName = "Observed pair horizontal response number"
        Me.numDiagnosticX.Location = New System.Drawing.Point(18, 224)
        Me.numDiagnosticX.Maximum = New Decimal(New Integer() {16384, 0, 0, 0})
        Me.numDiagnosticX.Minimum = New Decimal(New Integer() {1, 0, 0, 0})
        Me.numDiagnosticX.Name = "numDiagnosticX"
        Me.numDiagnosticX.Size = New System.Drawing.Size(85, 27)
        Me.numDiagnosticX.TabIndex = 3
        Me.numDiagnosticX.Value = New Decimal(New Integer() {1, 0, 0, 0})
        '
        'numDiagnosticY
        '
        Me.numDiagnosticY.AccessibleName = "Observed pair vertical response number"
        Me.numDiagnosticY.Location = New System.Drawing.Point(126, 224)
        Me.numDiagnosticY.Maximum = New Decimal(New Integer() {16384, 0, 0, 0})
        Me.numDiagnosticY.Minimum = New Decimal(New Integer() {1, 0, 0, 0})
        Me.numDiagnosticY.Name = "numDiagnosticY"
        Me.numDiagnosticY.Size = New System.Drawing.Size(85, 27)
        Me.numDiagnosticY.TabIndex = 4
        Me.numDiagnosticY.Value = New Decimal(New Integer() {2, 0, 0, 0})
        '
        'tabOutput
        '
        Me.tabOutput.Controls.Add(Me.outputRange)
        Me.tabOutput.Controls.Add(Me.lblDestination)
        Me.tabOutput.Controls.Add(Me.cboDestination)
        Me.tabOutput.Controls.Add(Me.chkCovariance)
        Me.tabOutput.Controls.Add(Me.chkRows)
        Me.tabOutput.Controls.Add(Me.chkMeans)
        Me.tabOutput.Controls.Add(Me.chkIntervals)
        Me.tabOutput.Controls.Add(Me.chkObserved)
        Me.tabOutput.Controls.Add(Me.chkSwap)
        Me.tabOutput.Controls.Add(Me.chkCanonical)
        Me.tabOutput.Controls.Add(Me.chkHe)
        Me.tabOutput.Controls.Add(Me.lblPlot)
        Me.tabOutput.Controls.Add(Me.cboPlotEffect)
        Me.tabOutput.Controls.Add(Me.lblPlotCoordinates)
        Me.tabOutput.Controls.Add(Me.numPlotX)
        Me.tabOutput.Controls.Add(Me.numPlotY)
        Me.tabOutput.Location = New System.Drawing.Point(4, 29)
        Me.tabOutput.Name = "tabOutput"
        Me.tabOutput.Size = New System.Drawing.Size(687, 471)
        Me.tabOutput.TabIndex = 4
        Me.tabOutput.Text = "Output && Plots"
        Me.tabOutput.UseVisualStyleBackColor = True
        '
        'lblDestination
        '
        Me.lblDestination.Location = New System.Drawing.Point(18, 19)
        Me.lblDestination.Name = "lblDestination"
        Me.lblDestination.Size = New System.Drawing.Size(205, 26)
        Me.lblDestination.TabIndex = 0
        Me.lblDestination.Text = "Destination"
        '
        'cboDestination
        '
        Me.cboDestination.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboDestination.Location = New System.Drawing.Point(18, 47)
        Me.cboDestination.Name = "cboDestination"
        Me.cboDestination.Size = New System.Drawing.Size(230, 28)
        Me.cboDestination.TabIndex = 1
        '
        'chkCovariance
        '
        Me.chkCovariance.Location = New System.Drawing.Point(18, 102)
        Me.chkCovariance.Name = "chkCovariance"
        Me.chkCovariance.Size = New System.Drawing.Size(648, 26)
        Me.chkCovariance.TabIndex = 3
        Me.chkCovariance.Text = "SSCP, covariance and correlation tables"
        '
        'chkRows
        '
        Me.chkRows.Location = New System.Drawing.Point(18, 137)
        Me.chkRows.Name = "chkRows"
        Me.chkRows.Size = New System.Drawing.Size(648, 26)
        Me.chkRows.TabIndex = 4
        Me.chkRows.Text = "Grouped source rows with fitted values and residuals"
        '
        'chkMeans
        '
        Me.chkMeans.Location = New System.Drawing.Point(18, 172)
        Me.chkMeans.Name = "chkMeans"
        Me.chkMeans.Size = New System.Drawing.Size(648, 26)
        Me.chkMeans.TabIndex = 5
        Me.chkMeans.Text = "Editable fitted profiles and selected diagnostics"
        '
        'chkIntervals
        '
        Me.chkIntervals.Location = New System.Drawing.Point(18, 207)
        Me.chkIntervals.Name = "chkIntervals"
        Me.chkIntervals.Size = New System.Drawing.Size(648, 26)
        Me.chkIntervals.TabIndex = 6
        Me.chkIntervals.Text = "Editable contrast interval charts"
        '
        'chkObserved
        '
        Me.chkObserved.Location = New System.Drawing.Point(18, 242)
        Me.chkObserved.Name = "chkObserved"
        Me.chkObserved.Size = New System.Drawing.Size(648, 26)
        Me.chkObserved.TabIndex = 7
        Me.chkObserved.Text = "Use observed proportions for marginal means and pairs"
        '
        'chkSwap
        '
        Me.chkSwap.Location = New System.Drawing.Point(18, 277)
        Me.chkSwap.Name = "chkSwap"
        Me.chkSwap.Size = New System.Drawing.Size(648, 26)
        Me.chkSwap.TabIndex = 8
        Me.chkSwap.Text = "Plot factor B on the horizontal axis"
        '
        'chkCanonical
        '
        Me.chkCanonical.Location = New System.Drawing.Point(18, 312)
        Me.chkCanonical.Name = "chkCanonical"
        Me.chkCanonical.Size = New System.Drawing.Size(309, 26)
        Me.chkCanonical.TabIndex = 9
        Me.chkCanonical.Text = "Canonical scores and cell centroids"
        '
        'chkHe
        '
        Me.chkHe.Location = New System.Drawing.Point(338, 312)
        Me.chkHe.Name = "chkHe"
        Me.chkHe.Size = New System.Drawing.Size(325, 26)
        Me.chkHe.TabIndex = 10
        Me.chkHe.Text = "Hypothesis and error contours"
        '
        'lblPlot
        '
        Me.lblPlot.Location = New System.Drawing.Point(18, 351)
        Me.lblPlot.Name = "lblPlot"
        Me.lblPlot.Size = New System.Drawing.Size(145, 24)
        Me.lblPlot.TabIndex = 11
        Me.lblPlot.Text = "Plotted effect"
        '
        'cboPlotEffect
        '
        Me.cboPlotEffect.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboPlotEffect.Location = New System.Drawing.Point(181, 348)
        Me.cboPlotEffect.Name = "cboPlotEffect"
        Me.cboPlotEffect.Size = New System.Drawing.Size(245, 28)
        Me.cboPlotEffect.TabIndex = 11
        '
        'lblPlotCoordinates
        '
        Me.lblPlotCoordinates.Location = New System.Drawing.Point(18, 390)
        Me.lblPlotCoordinates.Name = "lblPlotCoordinates"
        Me.lblPlotCoordinates.Size = New System.Drawing.Size(145, 27)
        Me.lblPlotCoordinates.TabIndex = 12
        Me.lblPlotCoordinates.Text = "H/E coordinates X, Y"
        '
        'numPlotX
        '
        Me.numPlotX.AccessibleName = "Horizontal coordinate number"
        Me.numPlotX.Location = New System.Drawing.Point(181, 387)
        Me.numPlotX.Maximum = New Decimal(New Integer() {16384, 0, 0, 0})
        Me.numPlotX.Minimum = New Decimal(New Integer() {1, 0, 0, 0})
        Me.numPlotX.Name = "numPlotX"
        Me.numPlotX.Size = New System.Drawing.Size(72, 27)
        Me.numPlotX.TabIndex = 12
        Me.numPlotX.Value = New Decimal(New Integer() {1, 0, 0, 0})
        '
        'numPlotY
        '
        Me.numPlotY.AccessibleName = "Vertical coordinate number"
        Me.numPlotY.Location = New System.Drawing.Point(270, 387)
        Me.numPlotY.Maximum = New Decimal(New Integer() {16384, 0, 0, 0})
        Me.numPlotY.Minimum = New Decimal(New Integer() {1, 0, 0, 0})
        Me.numPlotY.Name = "numPlotY"
        Me.numPlotY.Size = New System.Drawing.Size(72, 27)
        Me.numPlotY.TabIndex = 13
        Me.numPlotY.Value = New Decimal(New Integer() {2, 0, 0, 0})
        '
        'btnHelp
        '
        Me.btnHelp.Location = New System.Drawing.Point(13, 523)
        Me.btnHelp.Name = "btnHelp"
        Me.btnHelp.Size = New System.Drawing.Size(86, 32)
        Me.btnHelp.TabIndex = 1
        Me.btnHelp.Text = "Help"
        '
        'btnReset
        '
        Me.btnReset.Location = New System.Drawing.Point(108, 523)
        Me.btnReset.Name = "btnReset"
        Me.btnReset.Size = New System.Drawing.Size(86, 32)
        Me.btnReset.TabIndex = 2
        Me.btnReset.Text = "Reset"
        '
        'btnValidate
        '
        Me.btnValidate.Location = New System.Drawing.Point(359, 523)
        Me.btnValidate.Name = "btnValidate"
        Me.btnValidate.Size = New System.Drawing.Size(102, 32)
        Me.btnValidate.TabIndex = 3
        Me.btnValidate.Text = "Validate"
        '
        'btnCompute
        '
        Me.btnCompute.Location = New System.Drawing.Point(470, 523)
        Me.btnCompute.Name = "btnCompute"
        Me.btnCompute.Size = New System.Drawing.Size(122, 32)
        Me.btnCompute.TabIndex = 4
        Me.btnCompute.Text = "Compute"
        '
        'btnCancel
        '
        Me.btnCancel.Location = New System.Drawing.Point(601, 523)
        Me.btnCancel.Name = "btnCancel"
        Me.btnCancel.Size = New System.Drawing.Size(107, 32)
        Me.btnCancel.TabIndex = 5
        Me.btnCancel.Text = "Cancel"
        '
        'inputRange
        '
        Me.inputRange.Address = ""
        Me.inputRange.BackColor = System.Drawing.Color.Transparent
        Me.inputRange.Enabled = False
        Me.inputRange.ExcelConnector = Nothing
        Me.inputRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.inputRange.ImageMinimized = CType(resources.GetObject("inputRange.ImageMinimized"), System.Drawing.Image)
        Me.inputRange.Location = New System.Drawing.Point(20, 33)
        Me.inputRange.Margin = New System.Windows.Forms.Padding(4, 5, 4, 5)
        Me.inputRange.Name = "inputRange"
        Me.inputRange.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.inputRange.Size = New System.Drawing.Size(480, 40)
        Me.inputRange.TabIndex = 20
        '
        'outputRange
        '
        Me.outputRange.Address = ""
        Me.outputRange.BackColor = System.Drawing.Color.Transparent
        Me.outputRange.Enabled = False
        Me.outputRange.ExcelConnector = Nothing
        Me.outputRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.outputRange.ImageMinimized = CType(resources.GetObject("outputRange.ImageMinimized"), System.Drawing.Image)
        Me.outputRange.Location = New System.Drawing.Point(258, 40)
        Me.outputRange.Margin = New System.Windows.Forms.Padding(4, 5, 4, 5)
        Me.outputRange.Name = "outputRange"
        Me.outputRange.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.outputRange.Size = New System.Drawing.Size(408, 40)
        Me.outputRange.TabIndex = 14
        '
        'UiManova
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 20.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(721, 570)
        Me.Controls.Add(Me.btnHelp)
        Me.Controls.Add(Me.btnReset)
        Me.Controls.Add(Me.btnValidate)
        Me.Controls.Add(Me.btnCompute)
        Me.Controls.Add(Me.btnCancel)
        Me.Controls.Add(Me.tabs)
        Me.Font = New System.Drawing.Font("Segoe UI", 9.0!)
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "UiManova"
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "MANOVA (one-way and two-way)"
        Me.tabs.ResumeLayout(False)
        Me.tabInput.ResumeLayout(False)
        Me.tabInput.PerformLayout()
        Me.tabModel.ResumeLayout(False)
        Me.tabModel.PerformLayout()
        Me.tabFollow.ResumeLayout(False)
        Me.tabFollow.PerformLayout()
        Me.tabDiagnostics.ResumeLayout(False)
        CType(Me.numDiagnosticX, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.numDiagnosticY, System.ComponentModel.ISupportInitialize).EndInit()
        Me.tabOutput.ResumeLayout(False)
        CType(Me.numPlotX, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.numPlotY, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub

    Friend WithEvents tabs As TabControl
    Friend WithEvents tabInput As TabPage
    Friend WithEvents tabModel As TabPage
    Friend WithEvents tabFollow As TabPage
    Friend WithEvents tabDiagnostics As TabPage
    Friend WithEvents tabOutput As TabPage
    Friend WithEvents lblRange As Label
    Friend WithEvents btnReadColumns As Button
    Friend WithEvents chkHeadings As CheckBox
    Friend WithEvents chkSkip As CheckBox
    Friend WithEvents lblA As Label
    Friend WithEvents cboA As ComboBox
    Friend WithEvents lblB As Label
    Friend WithEvents cboB As ComboBox
    Friend WithEvents lblId As Label
    Friend WithEvents cboLabel As ComboBox
    Friend WithEvents lblAvailable As Label
    Friend WithEvents lstAvailable As ListBox
    Friend WithEvents btnAdd As Button
    Friend WithEvents btnRemove As Button
    Friend WithEvents btnUp As Button
    Friend WithEvents btnDown As Button
    Friend WithEvents lblResponses As Label
    Friend WithEvents lstResponses As ListBox
    Friend WithEvents txtSummary As TextBox
    Friend WithEvents lblDesign As Label
    Friend WithEvents cboDesign As ComboBox
    Friend WithEvents chkRepeated As CheckBox
    Friend WithEvents lblSS As Label
    Friend WithEvents cboSS As ComboBox
    Friend WithEvents lblPrimary As Label
    Friend WithEvents cboPrimary As ComboBox
    Friend WithEvents lblAlpha As Label
    Friend WithEvents txtAlpha As TextBox
    Friend WithEvents lblModelNote As Label
    Friend WithEvents lblAdjustment As Label
    Friend WithEvents cboAdjustment As ComboBox
    Friend WithEvents chkResponse As CheckBox
    Friend WithEvents chkPairs As CheckBox
    Friend WithEvents chkMarginal As CheckBox
    Friend WithEvents chkCells As CheckBox
    Friend WithEvents chkTukey As CheckBox
    Friend WithEvents lblContrasts As Label
    Friend WithEvents txtContrasts As TextBox
    Friend WithEvents chkDiagnostics As CheckBox
    Friend WithEvents chkDiagnosticCharts As CheckBox
    Friend WithEvents lblDiagnosticPair As Label
    Friend WithEvents numDiagnosticX As NumericUpDown
    Friend WithEvents numDiagnosticY As NumericUpDown
    Friend WithEvents lblDiagnostics As Label
    Friend WithEvents lblDestination As Label
    Friend WithEvents cboDestination As ComboBox
    Friend WithEvents chkCovariance As CheckBox
    Friend WithEvents chkRows As CheckBox
    Friend WithEvents chkMeans As CheckBox
    Friend WithEvents chkIntervals As CheckBox
    Friend WithEvents chkObserved As CheckBox
    Friend WithEvents chkSwap As CheckBox
    Friend WithEvents chkCanonical As CheckBox
    Friend WithEvents chkHe As CheckBox
    Friend WithEvents lblPlot As Label
    Friend WithEvents cboPlotEffect As ComboBox
    Friend WithEvents lblPlotCoordinates As Label
    Friend WithEvents numPlotX As NumericUpDown
    Friend WithEvents numPlotY As NumericUpDown
    Friend WithEvents btnHelp As Button
    Friend WithEvents btnReset As Button
    Friend WithEvents btnValidate As Button
    Friend WithEvents btnCompute As Button
    Friend WithEvents btnCancel As Button
    Friend WithEvents inputRange As Excel2007RefEdit
    Friend WithEvents outputRange As Excel2007RefEdit
End Class
