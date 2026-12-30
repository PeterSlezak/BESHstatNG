Option Strict On

Imports System
Imports System.Drawing
Imports System.Windows.Forms

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Public Class UiAncova
    Inherits Form

    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(UiAncova))
        Me.tabs = New System.Windows.Forms.TabControl()
        Me.tabInput = New System.Windows.Forms.TabPage()
        Me.lblRange = New System.Windows.Forms.Label()
        Me.btnReadColumns = New System.Windows.Forms.Button()
        Me.chkHeadings = New System.Windows.Forms.CheckBox()
        Me.chkSkip = New System.Windows.Forms.CheckBox()
        Me.lblY = New System.Windows.Forms.Label()
        Me.cboY = New System.Windows.Forms.ComboBox()
        Me.lblA = New System.Windows.Forms.Label()
        Me.cboA = New System.Windows.Forms.ComboBox()
        Me.lblB = New System.Windows.Forms.Label()
        Me.cboB = New System.Windows.Forms.ComboBox()
        Me.lblId = New System.Windows.Forms.Label()
        Me.cboLabel = New System.Windows.Forms.ComboBox()
        Me.lblSummary = New System.Windows.Forms.Label()
        Me.txtSummary = New System.Windows.Forms.TextBox()
        Me.tabModel = New System.Windows.Forms.TabPage()
        Me.lblDesign = New System.Windows.Forms.Label()
        Me.cboDesign = New System.Windows.Forms.ComboBox()
        Me.lblSS = New System.Windows.Forms.Label()
        Me.cboSS = New System.Windows.Forms.ComboBox()
        Me.chkSlopes = New System.Windows.Forms.CheckBox()
        Me.lblAlpha = New System.Windows.Forms.Label()
        Me.txtAlpha = New System.Windows.Forms.TextBox()
        Me.lblCovars = New System.Windows.Forms.Label()
        Me.gridCovariates = New System.Windows.Forms.DataGridView()
        Me.colUse = New System.Windows.Forms.DataGridViewCheckBoxColumn()
        Me.colName = New System.Windows.Forms.DataGridViewTextBoxColumn()
        Me.colRef = New System.Windows.Forms.DataGridViewTextBoxColumn()
        Me.btnResetReference = New System.Windows.Forms.Button()
        Me.tabMeans = New System.Windows.Forms.TabPage()
        Me.lblAdj = New System.Windows.Forms.Label()
        Me.cboAdjustment = New System.Windows.Forms.ComboBox()
        Me.chkMarginal = New System.Windows.Forms.CheckBox()
        Me.chkSimple = New System.Windows.Forms.CheckBox()
        Me.chkCells = New System.Windows.Forms.CheckBox()
        Me.chkSlopePairs = New System.Windows.Forms.CheckBox()
        Me.chkJN = New System.Windows.Forms.CheckBox()
        Me.tabOutput = New System.Windows.Forms.TabPage()
        Me.lblDest = New System.Windows.Forms.Label()
        Me.cboDestination = New System.Windows.Forms.ComboBox()
        Me.chkCoefficients = New System.Windows.Forms.CheckBox()
        Me.chkResiduals = New System.Windows.Forms.CheckBox()
        Me.chkMeansChart = New System.Windows.Forms.CheckBox()
        Me.chkFitChart = New System.Windows.Forms.CheckBox()
        Me.lblPlotCovariate = New System.Windows.Forms.Label()
        Me.cboPlotCovariate = New System.Windows.Forms.ComboBox()
        Me.chkResidualChart = New System.Windows.Forms.CheckBox()
        Me.btnHelp = New System.Windows.Forms.Button()
        Me.btnValidate = New System.Windows.Forms.Button()
        Me.btnCompute = New System.Windows.Forms.Button()
        Me.btnCancel = New System.Windows.Forms.Button()
        Me.inputRange = New BESHStatNG.Excel2007RefEdit()
        Me.outputRange = New BESHStatNG.Excel2007RefEdit()
        Me.tabs.SuspendLayout()
        Me.tabInput.SuspendLayout()
        Me.tabModel.SuspendLayout()
        CType(Me.gridCovariates, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.tabMeans.SuspendLayout()
        Me.tabOutput.SuspendLayout()
        Me.SuspendLayout()
        '
        'tabs
        '
        Me.tabs.Controls.Add(Me.tabInput)
        Me.tabs.Controls.Add(Me.tabModel)
        Me.tabs.Controls.Add(Me.tabMeans)
        Me.tabs.Controls.Add(Me.tabOutput)
        Me.tabs.Location = New System.Drawing.Point(14, 13)
        Me.tabs.Name = "tabs"
        Me.tabs.SelectedIndex = 0
        Me.tabs.Size = New System.Drawing.Size(709, 419)
        Me.tabs.TabIndex = 0
        '
        'tabInput
        '
        Me.tabInput.Controls.Add(Me.inputRange)
        Me.tabInput.Controls.Add(Me.lblRange)
        Me.tabInput.Controls.Add(Me.btnReadColumns)
        Me.tabInput.Controls.Add(Me.chkHeadings)
        Me.tabInput.Controls.Add(Me.chkSkip)
        Me.tabInput.Controls.Add(Me.lblY)
        Me.tabInput.Controls.Add(Me.cboY)
        Me.tabInput.Controls.Add(Me.lblA)
        Me.tabInput.Controls.Add(Me.cboA)
        Me.tabInput.Controls.Add(Me.lblB)
        Me.tabInput.Controls.Add(Me.cboB)
        Me.tabInput.Controls.Add(Me.lblId)
        Me.tabInput.Controls.Add(Me.cboLabel)
        Me.tabInput.Controls.Add(Me.lblSummary)
        Me.tabInput.Controls.Add(Me.txtSummary)
        Me.tabInput.Location = New System.Drawing.Point(4, 25)
        Me.tabInput.Name = "tabInput"
        Me.tabInput.Size = New System.Drawing.Size(701, 390)
        Me.tabInput.TabIndex = 0
        Me.tabInput.Text = "Input"
        Me.tabInput.UseVisualStyleBackColor = True
        '
        'lblRange
        '
        Me.lblRange.Location = New System.Drawing.Point(14, 11)
        Me.lblRange.Name = "lblRange"
        Me.lblRange.Size = New System.Drawing.Size(286, 23)
        Me.lblRange.TabIndex = 0
        Me.lblRange.Text = "Input &range"
        '
        'btnReadColumns
        '
        Me.btnReadColumns.Location = New System.Drawing.Point(503, 31)
        Me.btnReadColumns.Name = "btnReadColumns"
        Me.btnReadColumns.Size = New System.Drawing.Size(173, 31)
        Me.btnReadColumns.TabIndex = 2
        Me.btnReadColumns.Text = "&Load columns"
        '
        'chkHeadings
        '
        Me.chkHeadings.Checked = True
        Me.chkHeadings.CheckState = System.Windows.Forms.CheckState.Checked
        Me.chkHeadings.Location = New System.Drawing.Point(16, 66)
        Me.chkHeadings.Name = "chkHeadings"
        Me.chkHeadings.Size = New System.Drawing.Size(251, 27)
        Me.chkHeadings.TabIndex = 3
        Me.chkHeadings.Text = "First row contains &headings"
        '
        'chkSkip
        '
        Me.chkSkip.Checked = True
        Me.chkSkip.CheckState = System.Windows.Forms.CheckState.Checked
        Me.chkSkip.Location = New System.Drawing.Point(297, 66)
        Me.chkSkip.Name = "chkSkip"
        Me.chkSkip.Size = New System.Drawing.Size(297, 27)
        Me.chkSkip.TabIndex = 4
        Me.chkSkip.Text = "&Skip incomplete observations"
        '
        'lblY
        '
        Me.lblY.Location = New System.Drawing.Point(16, 101)
        Me.lblY.Name = "lblY"
        Me.lblY.Size = New System.Drawing.Size(313, 23)
        Me.lblY.TabIndex = 5
        Me.lblY.Text = "&Response (Y)"
        '
        'cboY
        '
        Me.cboY.AccessibleName = "Response"
        Me.cboY.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboY.Location = New System.Drawing.Point(16, 126)
        Me.cboY.Name = "cboY"
        Me.cboY.Size = New System.Drawing.Size(315, 24)
        Me.cboY.TabIndex = 6
        '
        'lblA
        '
        Me.lblA.Location = New System.Drawing.Point(354, 101)
        Me.lblA.Name = "lblA"
        Me.lblA.Size = New System.Drawing.Size(313, 23)
        Me.lblA.TabIndex = 7
        Me.lblA.Text = "Factor &A"
        '
        'cboA
        '
        Me.cboA.AccessibleName = "Factor A"
        Me.cboA.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboA.Location = New System.Drawing.Point(354, 126)
        Me.cboA.Name = "cboA"
        Me.cboA.Size = New System.Drawing.Size(315, 24)
        Me.cboA.TabIndex = 8
        '
        'lblB
        '
        Me.lblB.Location = New System.Drawing.Point(16, 161)
        Me.lblB.Name = "lblB"
        Me.lblB.Size = New System.Drawing.Size(313, 23)
        Me.lblB.TabIndex = 9
        Me.lblB.Text = "Factor &B (two-way)"
        '
        'cboB
        '
        Me.cboB.AccessibleName = "Factor B"
        Me.cboB.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboB.Location = New System.Drawing.Point(16, 186)
        Me.cboB.Name = "cboB"
        Me.cboB.Size = New System.Drawing.Size(315, 24)
        Me.cboB.TabIndex = 10
        '
        'lblId
        '
        Me.lblId.Location = New System.Drawing.Point(354, 161)
        Me.lblId.Name = "lblId"
        Me.lblId.Size = New System.Drawing.Size(313, 23)
        Me.lblId.TabIndex = 11
        Me.lblId.Text = "Observation &label (optional)"
        '
        'cboLabel
        '
        Me.cboLabel.AccessibleName = "Observation label"
        Me.cboLabel.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboLabel.Location = New System.Drawing.Point(354, 186)
        Me.cboLabel.Name = "cboLabel"
        Me.cboLabel.Size = New System.Drawing.Size(315, 24)
        Me.cboLabel.TabIndex = 12
        '
        'lblSummary
        '
        Me.lblSummary.Location = New System.Drawing.Point(16, 222)
        Me.lblSummary.Name = "lblSummary"
        Me.lblSummary.Size = New System.Drawing.Size(343, 23)
        Me.lblSummary.TabIndex = 13
        Me.lblSummary.Text = "Input summary"
        '
        'txtSummary
        '
        Me.txtSummary.AccessibleName = "Input summary"
        Me.txtSummary.Location = New System.Drawing.Point(16, 247)
        Me.txtSummary.Multiline = True
        Me.txtSummary.Name = "txtSummary"
        Me.txtSummary.ReadOnly = True
        Me.txtSummary.ScrollBars = System.Windows.Forms.ScrollBars.Both
        Me.txtSummary.Size = New System.Drawing.Size(653, 122)
        Me.txtSummary.TabIndex = 14
        Me.txtSummary.WordWrap = False
        '
        'tabModel
        '
        Me.tabModel.Controls.Add(Me.lblDesign)
        Me.tabModel.Controls.Add(Me.cboDesign)
        Me.tabModel.Controls.Add(Me.lblSS)
        Me.tabModel.Controls.Add(Me.cboSS)
        Me.tabModel.Controls.Add(Me.chkSlopes)
        Me.tabModel.Controls.Add(Me.lblAlpha)
        Me.tabModel.Controls.Add(Me.txtAlpha)
        Me.tabModel.Controls.Add(Me.lblCovars)
        Me.tabModel.Controls.Add(Me.gridCovariates)
        Me.tabModel.Controls.Add(Me.btnResetReference)
        Me.tabModel.Location = New System.Drawing.Point(4, 25)
        Me.tabModel.Name = "tabModel"
        Me.tabModel.Size = New System.Drawing.Size(701, 390)
        Me.tabModel.TabIndex = 1
        Me.tabModel.Text = "Model"
        Me.tabModel.UseVisualStyleBackColor = True
        '
        'lblDesign
        '
        Me.lblDesign.Location = New System.Drawing.Point(16, 11)
        Me.lblDesign.Name = "lblDesign"
        Me.lblDesign.Size = New System.Drawing.Size(314, 23)
        Me.lblDesign.TabIndex = 0
        Me.lblDesign.Text = "&Design"
        '
        'cboDesign
        '
        Me.cboDesign.AccessibleName = "Design"
        Me.cboDesign.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboDesign.Location = New System.Drawing.Point(16, 36)
        Me.cboDesign.Name = "cboDesign"
        Me.cboDesign.Size = New System.Drawing.Size(315, 24)
        Me.cboDesign.TabIndex = 1
        '
        'lblSS
        '
        Me.lblSS.Location = New System.Drawing.Point(354, 11)
        Me.lblSS.Name = "lblSS"
        Me.lblSS.Size = New System.Drawing.Size(314, 23)
        Me.lblSS.TabIndex = 2
        Me.lblSS.Text = "Sums of squares"
        '
        'cboSS
        '
        Me.cboSS.AccessibleName = "Sums of squares"
        Me.cboSS.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboSS.Location = New System.Drawing.Point(354, 36)
        Me.cboSS.Name = "cboSS"
        Me.cboSS.Size = New System.Drawing.Size(315, 24)
        Me.cboSS.TabIndex = 3
        '
        'chkSlopes
        '
        Me.chkSlopes.Location = New System.Drawing.Point(16, 70)
        Me.chkSlopes.Name = "chkSlopes"
        Me.chkSlopes.Size = New System.Drawing.Size(320, 27)
        Me.chkSlopes.TabIndex = 4
        Me.chkSlopes.Text = "Fit factor-dependent &slopes"
        '
        'lblAlpha
        '
        Me.lblAlpha.Location = New System.Drawing.Point(354, 73)
        Me.lblAlpha.Name = "lblAlpha"
        Me.lblAlpha.Size = New System.Drawing.Size(142, 23)
        Me.lblAlpha.TabIndex = 5
        Me.lblAlpha.Text = "&Alpha"
        '
        'txtAlpha
        '
        Me.txtAlpha.AccessibleName = "Alpha"
        Me.txtAlpha.Location = New System.Drawing.Point(503, 70)
        Me.txtAlpha.Name = "txtAlpha"
        Me.txtAlpha.Size = New System.Drawing.Size(165, 22)
        Me.txtAlpha.TabIndex = 6
        '
        'lblCovars
        '
        Me.lblCovars.Location = New System.Drawing.Point(16, 108)
        Me.lblCovars.Name = "lblCovars"
        Me.lblCovars.Size = New System.Drawing.Size(654, 23)
        Me.lblCovars.TabIndex = 7
        Me.lblCovars.Text = "Covariates and reference values (blank uses the pooled mean)"
        '
        'gridCovariates
        '
        Me.gridCovariates.AccessibleName = "Covariates and reference values"
        Me.gridCovariates.AllowUserToAddRows = False
        Me.gridCovariates.AllowUserToDeleteRows = False
        Me.gridCovariates.AllowUserToResizeRows = False
        Me.gridCovariates.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill
        Me.gridCovariates.ColumnHeadersHeight = 29
        Me.gridCovariates.Columns.AddRange(New System.Windows.Forms.DataGridViewColumn() {Me.colUse, Me.colName, Me.colRef})
        Me.gridCovariates.Location = New System.Drawing.Point(16, 131)
        Me.gridCovariates.Name = "gridCovariates"
        Me.gridCovariates.RowHeadersVisible = False
        Me.gridCovariates.RowHeadersWidth = 51
        Me.gridCovariates.Size = New System.Drawing.Size(654, 191)
        Me.gridCovariates.TabIndex = 8
        '
        'colUse
        '
        Me.colUse.FillWeight = 15.0!
        Me.colUse.HeaderText = "Use"
        Me.colUse.MinimumWidth = 6
        Me.colUse.Name = "colUse"
        '
        'colName
        '
        Me.colName.FillWeight = 55.0!
        Me.colName.HeaderText = "Worksheet column"
        Me.colName.MinimumWidth = 6
        Me.colName.Name = "colName"
        Me.colName.ReadOnly = True
        '
        'colRef
        '
        Me.colRef.FillWeight = 30.0!
        Me.colRef.HeaderText = "Fixed reference"
        Me.colRef.MinimumWidth = 6
        Me.colRef.Name = "colRef"
        '
        'btnResetReference
        '
        Me.btnResetReference.Location = New System.Drawing.Point(16, 331)
        Me.btnResetReference.Name = "btnResetReference"
        Me.btnResetReference.Size = New System.Drawing.Size(200, 31)
        Me.btnResetReference.TabIndex = 9
        Me.btnResetReference.Text = "&Restore pooled means"
        '
        'tabMeans
        '
        Me.tabMeans.Controls.Add(Me.lblAdj)
        Me.tabMeans.Controls.Add(Me.cboAdjustment)
        Me.tabMeans.Controls.Add(Me.chkMarginal)
        Me.tabMeans.Controls.Add(Me.chkSimple)
        Me.tabMeans.Controls.Add(Me.chkCells)
        Me.tabMeans.Controls.Add(Me.chkSlopePairs)
        Me.tabMeans.Controls.Add(Me.chkJN)
        Me.tabMeans.Location = New System.Drawing.Point(4, 25)
        Me.tabMeans.Name = "tabMeans"
        Me.tabMeans.Size = New System.Drawing.Size(701, 390)
        Me.tabMeans.TabIndex = 2
        Me.tabMeans.Text = "Adjusted Means"
        Me.tabMeans.UseVisualStyleBackColor = True
        '
        'lblAdj
        '
        Me.lblAdj.Location = New System.Drawing.Point(16, 14)
        Me.lblAdj.Name = "lblAdj"
        Me.lblAdj.Size = New System.Drawing.Size(354, 23)
        Me.lblAdj.TabIndex = 0
        Me.lblAdj.Text = "Pairwise p-value adjustment"
        '
        'cboAdjustment
        '
        Me.cboAdjustment.AccessibleName = "Pairwise p-value adjustment"
        Me.cboAdjustment.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboAdjustment.Location = New System.Drawing.Point(16, 39)
        Me.cboAdjustment.Name = "cboAdjustment"
        Me.cboAdjustment.Size = New System.Drawing.Size(274, 24)
        Me.cboAdjustment.TabIndex = 1
        '
        'chkMarginal
        '
        Me.chkMarginal.Location = New System.Drawing.Point(16, 82)
        Me.chkMarginal.Name = "chkMarginal"
        Me.chkMarginal.Size = New System.Drawing.Size(594, 27)
        Me.chkMarginal.TabIndex = 2
        Me.chkMarginal.Text = "Pairwise marginal means"
        '
        'chkSimple
        '
        Me.chkSimple.Location = New System.Drawing.Point(16, 118)
        Me.chkSimple.Name = "chkSimple"
        Me.chkSimple.Size = New System.Drawing.Size(594, 27)
        Me.chkSimple.TabIndex = 3
        Me.chkSimple.Text = "Simple effects and pairwise means within each level of the other factor"
        '
        'chkCells
        '
        Me.chkCells.Location = New System.Drawing.Point(16, 155)
        Me.chkCells.Name = "chkCells"
        Me.chkCells.Size = New System.Drawing.Size(594, 27)
        Me.chkCells.TabIndex = 4
        Me.chkCells.Text = "Pairwise adjusted cell means"
        '
        'chkSlopePairs
        '
        Me.chkSlopePairs.Location = New System.Drawing.Point(16, 191)
        Me.chkSlopePairs.Name = "chkSlopePairs"
        Me.chkSlopePairs.Size = New System.Drawing.Size(594, 27)
        Me.chkSlopePairs.TabIndex = 5
        Me.chkSlopePairs.Text = "Pairwise differences in estimated slopes"
        '
        'chkJN
        '
        Me.chkJN.Location = New System.Drawing.Point(16, 227)
        Me.chkJN.Name = "chkJN"
        Me.chkJN.Size = New System.Drawing.Size(594, 27)
        Me.chkJN.TabIndex = 6
        Me.chkJN.Text = "Johnson–Neyman intervals (one-way, two levels, one covariate)"
        '
        'tabOutput
        '
        Me.tabOutput.Controls.Add(Me.outputRange)
        Me.tabOutput.Controls.Add(Me.lblDest)
        Me.tabOutput.Controls.Add(Me.cboDestination)
        Me.tabOutput.Controls.Add(Me.chkCoefficients)
        Me.tabOutput.Controls.Add(Me.chkResiduals)
        Me.tabOutput.Controls.Add(Me.chkMeansChart)
        Me.tabOutput.Controls.Add(Me.chkFitChart)
        Me.tabOutput.Controls.Add(Me.lblPlotCovariate)
        Me.tabOutput.Controls.Add(Me.cboPlotCovariate)
        Me.tabOutput.Controls.Add(Me.chkResidualChart)
        Me.tabOutput.Location = New System.Drawing.Point(4, 25)
        Me.tabOutput.Name = "tabOutput"
        Me.tabOutput.Size = New System.Drawing.Size(701, 390)
        Me.tabOutput.TabIndex = 3
        Me.tabOutput.Text = "Output && Plots"
        Me.tabOutput.UseVisualStyleBackColor = True
        '
        'lblDest
        '
        Me.lblDest.Location = New System.Drawing.Point(16, 13)
        Me.lblDest.Name = "lblDest"
        Me.lblDest.Size = New System.Drawing.Size(297, 23)
        Me.lblDest.TabIndex = 0
        Me.lblDest.Text = "Destination"
        '
        'cboDestination
        '
        Me.cboDestination.AccessibleName = "Output destination"
        Me.cboDestination.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboDestination.Location = New System.Drawing.Point(16, 36)
        Me.cboDestination.Name = "cboDestination"
        Me.cboDestination.Size = New System.Drawing.Size(244, 24)
        Me.cboDestination.TabIndex = 1
        '
        'chkCoefficients
        '
        Me.chkCoefficients.Location = New System.Drawing.Point(16, 84)
        Me.chkCoefficients.Name = "chkCoefficients"
        Me.chkCoefficients.Size = New System.Drawing.Size(594, 27)
        Me.chkCoefficients.TabIndex = 3
        Me.chkCoefficients.Text = "Coefficient table"
        '
        'chkResiduals
        '
        Me.chkResiduals.Location = New System.Drawing.Point(16, 119)
        Me.chkResiduals.Name = "chkResiduals"
        Me.chkResiduals.Size = New System.Drawing.Size(594, 27)
        Me.chkResiduals.TabIndex = 4
        Me.chkResiduals.Text = "Fitted responses and residuals"
        '
        'chkMeansChart
        '
        Me.chkMeansChart.Location = New System.Drawing.Point(16, 155)
        Me.chkMeansChart.Name = "chkMeansChart"
        Me.chkMeansChart.Size = New System.Drawing.Size(594, 27)
        Me.chkMeansChart.TabIndex = 5
        Me.chkMeansChart.Text = "Adjusted means chart"
        '
        'chkFitChart
        '
        Me.chkFitChart.Location = New System.Drawing.Point(16, 190)
        Me.chkFitChart.Name = "chkFitChart"
        Me.chkFitChart.Size = New System.Drawing.Size(594, 27)
        Me.chkFitChart.TabIndex = 6
        Me.chkFitChart.Text = "Observed responses and fitted lines chart"
        '
        'lblPlotCovariate
        '
        Me.lblPlotCovariate.Location = New System.Drawing.Point(34, 225)
        Me.lblPlotCovariate.Name = "lblPlotCovariate"
        Me.lblPlotCovariate.Size = New System.Drawing.Size(274, 23)
        Me.lblPlotCovariate.TabIndex = 7
        Me.lblPlotCovariate.Text = "Covariate on the horizontal axis"
        '
        'cboPlotCovariate
        '
        Me.cboPlotCovariate.AccessibleName = "Fitted-line chart covariate"
        Me.cboPlotCovariate.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cboPlotCovariate.Location = New System.Drawing.Point(331, 222)
        Me.cboPlotCovariate.Name = "cboPlotCovariate"
        Me.cboPlotCovariate.Size = New System.Drawing.Size(338, 24)
        Me.cboPlotCovariate.TabIndex = 8
        '
        'chkResidualChart
        '
        Me.chkResidualChart.Location = New System.Drawing.Point(16, 265)
        Me.chkResidualChart.Name = "chkResidualChart"
        Me.chkResidualChart.Size = New System.Drawing.Size(594, 27)
        Me.chkResidualChart.TabIndex = 9
        Me.chkResidualChart.Text = "Residuals versus fitted chart"
        '
        'btnHelp
        '
        Me.btnHelp.Location = New System.Drawing.Point(14, 445)
        Me.btnHelp.Name = "btnHelp"
        Me.btnHelp.Size = New System.Drawing.Size(114, 31)
        Me.btnHelp.TabIndex = 1
        Me.btnHelp.Text = "&Help"
        '
        'btnValidate
        '
        Me.btnValidate.Location = New System.Drawing.Point(269, 445)
        Me.btnValidate.Name = "btnValidate"
        Me.btnValidate.Size = New System.Drawing.Size(149, 31)
        Me.btnValidate.TabIndex = 2
        Me.btnValidate.Text = "&Validate input"
        '
        'btnCompute
        '
        Me.btnCompute.Location = New System.Drawing.Point(432, 445)
        Me.btnCompute.Name = "btnCompute"
        Me.btnCompute.Size = New System.Drawing.Size(158, 31)
        Me.btnCompute.TabIndex = 3
        Me.btnCompute.Text = "&Compute"
        '
        'btnCancel
        '
        Me.btnCancel.Location = New System.Drawing.Point(605, 445)
        Me.btnCancel.Name = "btnCancel"
        Me.btnCancel.Size = New System.Drawing.Size(118, 31)
        Me.btnCancel.TabIndex = 4
        Me.btnCancel.Text = "Cancel"
        '
        'inputRange
        '
        Me.inputRange.Address = ""
        Me.inputRange.BackColor = System.Drawing.Color.Transparent
        Me.inputRange.ExcelConnector = Nothing
        Me.inputRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.inputRange.ImageMinimized = Global.BESHStatNG.My.Resources.Resources.imgMinimized
        Me.inputRange.Location = New System.Drawing.Point(19, 31)
        Me.inputRange.Margin = New System.Windows.Forms.Padding(4)
        Me.inputRange.Name = "inputRange"
        Me.inputRange.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.inputRange.Size = New System.Drawing.Size(477, 32)
        Me.inputRange.TabIndex = 15
        '
        'outputRange
        '
        Me.outputRange.AccessibleName = "Output range"
        Me.outputRange.Address = ""
        Me.outputRange.BackColor = System.Drawing.Color.Transparent
        Me.outputRange.Enabled = False
        Me.outputRange.ExcelConnector = Nothing
        Me.outputRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.outputRange.ImageMinimized = CType(resources.GetObject("outputRange.ImageMinimized"), System.Drawing.Image)
        Me.outputRange.Location = New System.Drawing.Point(305, 28)
        Me.outputRange.Margin = New System.Windows.Forms.Padding(4)
        Me.outputRange.Name = "outputRange"
        Me.outputRange.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.outputRange.Size = New System.Drawing.Size(364, 32)
        Me.outputRange.TabIndex = 10
        '
        'UiAncova
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 16.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(736, 490)
        Me.Controls.Add(Me.tabs)
        Me.Controls.Add(Me.btnHelp)
        Me.Controls.Add(Me.btnValidate)
        Me.Controls.Add(Me.btnCompute)
        Me.Controls.Add(Me.btnCancel)
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "UiAncova"
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "Analysis of Covariance (ANCOVA)"
        Me.tabs.ResumeLayout(False)
        Me.tabInput.ResumeLayout(False)
        Me.tabInput.PerformLayout()
        Me.tabModel.ResumeLayout(False)
        Me.tabModel.PerformLayout()
        CType(Me.gridCovariates, System.ComponentModel.ISupportInitialize).EndInit()
        Me.tabMeans.ResumeLayout(False)
        Me.tabOutput.ResumeLayout(False)
        Me.ResumeLayout(False)

    End Sub

    Friend WithEvents tabs As TabControl
    Friend WithEvents tabInput As TabPage
    Friend WithEvents tabModel As TabPage
    Friend WithEvents tabMeans As TabPage
    Friend WithEvents tabOutput As TabPage
    Friend WithEvents lblRange As Label
    Friend WithEvents btnReadColumns As Button
    Friend WithEvents chkHeadings As CheckBox
    Friend WithEvents chkSkip As CheckBox
    Friend WithEvents lblY As Label
    Friend WithEvents cboY As ComboBox
    Friend WithEvents lblA As Label
    Friend WithEvents cboA As ComboBox
    Friend WithEvents lblB As Label
    Friend WithEvents cboB As ComboBox
    Friend WithEvents lblId As Label
    Friend WithEvents cboLabel As ComboBox
    Friend WithEvents lblSummary As Label
    Friend WithEvents txtSummary As TextBox
    Friend WithEvents lblDesign As Label
    Friend WithEvents cboDesign As ComboBox
    Friend WithEvents lblSS As Label
    Friend WithEvents cboSS As ComboBox
    Friend WithEvents chkSlopes As CheckBox
    Friend WithEvents lblAlpha As Label
    Friend WithEvents txtAlpha As TextBox
    Friend WithEvents lblCovars As Label
    Friend WithEvents gridCovariates As DataGridView
    Friend WithEvents colUse As DataGridViewCheckBoxColumn
    Friend WithEvents colName As DataGridViewTextBoxColumn
    Friend WithEvents colRef As DataGridViewTextBoxColumn
    Friend WithEvents btnResetReference As Button
    Friend WithEvents lblAdj As Label
    Friend WithEvents cboAdjustment As ComboBox
    Friend WithEvents chkMarginal As CheckBox
    Friend WithEvents chkSimple As CheckBox
    Friend WithEvents chkCells As CheckBox
    Friend WithEvents chkSlopePairs As CheckBox
    Friend WithEvents chkJN As CheckBox
    Friend WithEvents lblDest As Label
    Friend WithEvents cboDestination As ComboBox
    Friend WithEvents chkCoefficients As CheckBox
    Friend WithEvents chkResiduals As CheckBox
    Friend WithEvents chkMeansChart As CheckBox
    Friend WithEvents chkFitChart As CheckBox
    Friend WithEvents lblPlotCovariate As Label
    Friend WithEvents cboPlotCovariate As ComboBox
    Friend WithEvents chkResidualChart As CheckBox
    Friend WithEvents btnHelp As Button
    Friend WithEvents btnValidate As Button
    Friend WithEvents btnCompute As Button
    Friend WithEvents btnCancel As Button
    Friend WithEvents inputRange As Excel2007RefEdit
    Friend WithEvents outputRange As Excel2007RefEdit
End Class
