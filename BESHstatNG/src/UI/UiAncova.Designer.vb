Option Strict On

Imports System
Imports System.Drawing
Imports System.Windows.Forms

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Public Class UiAncova
    Inherits Form

    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Me.SuspendLayout()
        tabs = New TabControl()
        tabs.Name = "tabs"
        tabs.Location = New Drawing.Point(12, 12)
        tabs.Size = New Drawing.Size(620, 393)
        tabs.TabIndex = 0
        Me.Controls.Add(tabs)
        tabInput = New TabPage()
        tabInput.Name = "tabInput"
        tabInput.Text = "Input"
        tabInput.UseVisualStyleBackColor = True
        tabInput.TabIndex = 0
        tabs.TabPages.Add(tabInput)
        tabModel = New TabPage()
        tabModel.Name = "tabModel"
        tabModel.Text = "Model"
        tabModel.UseVisualStyleBackColor = True
        tabModel.TabIndex = 1
        tabs.TabPages.Add(tabModel)
        tabMeans = New TabPage()
        tabMeans.Name = "tabMeans"
        tabMeans.Text = "Adjusted Means"
        tabMeans.UseVisualStyleBackColor = True
        tabMeans.TabIndex = 2
        tabs.TabPages.Add(tabMeans)
        tabOutput = New TabPage()
        tabOutput.Name = "tabOutput"
        tabOutput.Text = "Output && Plots"
        tabOutput.UseVisualStyleBackColor = True
        tabOutput.TabIndex = 3
        tabs.TabPages.Add(tabOutput)
        lblRange = New Label()
        lblRange.Name = "lblRange"
        lblRange.Location = New Drawing.Point(12, 10)
        lblRange.Size = New Drawing.Size(250, 22)
        lblRange.TabIndex = 0
        lblRange.Text = "Input &range"
        tabInput.Controls.Add(lblRange)
        inputRange = New Excel2007RefEdit()
        inputRange.Name = "inputRange"
        inputRange.Location = New Drawing.Point(14, 32)
        inputRange.Size = New Drawing.Size(410, 25)
        inputRange.TabIndex = 1
        inputRange.AccessibleName = "Input range"
        tabInput.Controls.Add(inputRange)
        btnReadColumns = New Button()
        btnReadColumns.Name = "btnReadColumns"
        btnReadColumns.Location = New Drawing.Point(440, 29)
        btnReadColumns.Size = New Drawing.Size(151, 29)
        btnReadColumns.TabIndex = 2
        btnReadColumns.Text = "&Load columns"
        tabInput.Controls.Add(btnReadColumns)
        chkHeadings = New CheckBox()
        chkHeadings.Name = "chkHeadings"
        chkHeadings.Location = New Drawing.Point(14, 62)
        chkHeadings.Size = New Drawing.Size(220, 25)
        chkHeadings.TabIndex = 3
        chkHeadings.Text = "First row contains &headings"
        chkHeadings.Checked = True
        tabInput.Controls.Add(chkHeadings)
        chkSkip = New CheckBox()
        chkSkip.Name = "chkSkip"
        chkSkip.Location = New Drawing.Point(260, 62)
        chkSkip.Size = New Drawing.Size(260, 25)
        chkSkip.TabIndex = 4
        chkSkip.Text = "&Skip incomplete observations"
        chkSkip.Checked = True
        tabInput.Controls.Add(chkSkip)
        lblY = New Label()
        lblY.Name = "lblY"
        lblY.Location = New Drawing.Point(14, 95)
        lblY.Size = New Drawing.Size(274, 22)
        lblY.TabIndex = 5
        lblY.Text = "&Response (Y)"
        tabInput.Controls.Add(lblY)
        cboY = New ComboBox()
        cboY.Name = "cboY"
        cboY.Location = New Drawing.Point(14, 118)
        cboY.Size = New Drawing.Size(276, 24)
        cboY.TabIndex = 6
        cboY.DropDownStyle = ComboBoxStyle.DropDownList
        cboY.AccessibleName = "Response"
        tabInput.Controls.Add(cboY)
        lblA = New Label()
        lblA.Name = "lblA"
        lblA.Location = New Drawing.Point(310, 95)
        lblA.Size = New Drawing.Size(274, 22)
        lblA.TabIndex = 7
        lblA.Text = "Factor &A"
        tabInput.Controls.Add(lblA)
        cboA = New ComboBox()
        cboA.Name = "cboA"
        cboA.Location = New Drawing.Point(310, 118)
        cboA.Size = New Drawing.Size(276, 24)
        cboA.TabIndex = 8
        cboA.DropDownStyle = ComboBoxStyle.DropDownList
        cboA.AccessibleName = "Factor A"
        tabInput.Controls.Add(cboA)
        lblB = New Label()
        lblB.Name = "lblB"
        lblB.Location = New Drawing.Point(14, 151)
        lblB.Size = New Drawing.Size(274, 22)
        lblB.TabIndex = 9
        lblB.Text = "Factor &B (two-way)"
        tabInput.Controls.Add(lblB)
        cboB = New ComboBox()
        cboB.Name = "cboB"
        cboB.Location = New Drawing.Point(14, 174)
        cboB.Size = New Drawing.Size(276, 24)
        cboB.TabIndex = 10
        cboB.DropDownStyle = ComboBoxStyle.DropDownList
        cboB.AccessibleName = "Factor B"
        tabInput.Controls.Add(cboB)
        lblId = New Label()
        lblId.Name = "lblId"
        lblId.Location = New Drawing.Point(310, 151)
        lblId.Size = New Drawing.Size(274, 22)
        lblId.TabIndex = 11
        lblId.Text = "Observation &label (optional)"
        tabInput.Controls.Add(lblId)
        cboLabel = New ComboBox()
        cboLabel.Name = "cboLabel"
        cboLabel.Location = New Drawing.Point(310, 174)
        cboLabel.Size = New Drawing.Size(276, 24)
        cboLabel.TabIndex = 12
        cboLabel.DropDownStyle = ComboBoxStyle.DropDownList
        cboLabel.AccessibleName = "Observation label"
        tabInput.Controls.Add(cboLabel)
        lblSummary = New Label()
        lblSummary.Name = "lblSummary"
        lblSummary.Location = New Drawing.Point(14, 208)
        lblSummary.Size = New Drawing.Size(300, 22)
        lblSummary.TabIndex = 13
        lblSummary.Text = "Input summary"
        tabInput.Controls.Add(lblSummary)
        txtSummary = New TextBox()
        txtSummary.Name = "txtSummary"
        txtSummary.Location = New Drawing.Point(14, 232)
        txtSummary.Size = New Drawing.Size(572, 115)
        txtSummary.TabIndex = 14
        txtSummary.Multiline = True
        txtSummary.ReadOnly = True
        txtSummary.ScrollBars = ScrollBars.Both
        txtSummary.WordWrap = False
        txtSummary.AccessibleName = "Input summary"
        tabInput.Controls.Add(txtSummary)
        lblDesign = New Label()
        lblDesign.Name = "lblDesign"
        lblDesign.Location = New Drawing.Point(14, 10)
        lblDesign.Size = New Drawing.Size(275, 22)
        lblDesign.TabIndex = 0
        lblDesign.Text = "&Design"
        tabModel.Controls.Add(lblDesign)
        cboDesign = New ComboBox()
        cboDesign.Name = "cboDesign"
        cboDesign.Location = New Drawing.Point(14, 34)
        cboDesign.Size = New Drawing.Size(276, 24)
        cboDesign.TabIndex = 1
        cboDesign.DropDownStyle = ComboBoxStyle.DropDownList
        cboDesign.AccessibleName = "Design"
        tabModel.Controls.Add(cboDesign)
        lblSS = New Label()
        lblSS.Name = "lblSS"
        lblSS.Location = New Drawing.Point(310, 10)
        lblSS.Size = New Drawing.Size(275, 22)
        lblSS.TabIndex = 2
        lblSS.Text = "Sums of squares"
        tabModel.Controls.Add(lblSS)
        cboSS = New ComboBox()
        cboSS.Name = "cboSS"
        cboSS.Location = New Drawing.Point(310, 34)
        cboSS.Size = New Drawing.Size(276, 24)
        cboSS.TabIndex = 3
        cboSS.DropDownStyle = ComboBoxStyle.DropDownList
        cboSS.AccessibleName = "Sums of squares"
        tabModel.Controls.Add(cboSS)
        chkSlopes = New CheckBox()
        chkSlopes.Name = "chkSlopes"
        chkSlopes.Location = New Drawing.Point(14, 66)
        chkSlopes.Size = New Drawing.Size(280, 25)
        chkSlopes.TabIndex = 4
        chkSlopes.Text = "Fit factor-dependent &slopes"
        tabModel.Controls.Add(chkSlopes)
        lblAlpha = New Label()
        lblAlpha.Name = "lblAlpha"
        lblAlpha.Location = New Drawing.Point(310, 68)
        lblAlpha.Size = New Drawing.Size(124, 22)
        lblAlpha.TabIndex = 5
        lblAlpha.Text = "&Alpha"
        tabModel.Controls.Add(lblAlpha)
        txtAlpha = New TextBox()
        txtAlpha.Name = "txtAlpha"
        txtAlpha.Location = New Drawing.Point(440, 66)
        txtAlpha.Size = New Drawing.Size(145, 24)
        txtAlpha.TabIndex = 6
        txtAlpha.AccessibleName = "Alpha"
        tabModel.Controls.Add(txtAlpha)
        lblCovars = New Label()
        lblCovars.Name = "lblCovars"
        lblCovars.Location = New Drawing.Point(14, 101)
        lblCovars.Size = New Drawing.Size(572, 22)
        lblCovars.TabIndex = 7
        lblCovars.Text = "Covariates and reference values (blank uses the pooled mean)"
        tabModel.Controls.Add(lblCovars)
        gridCovariates = New DataGridView()
        gridCovariates.Name = "gridCovariates"
        gridCovariates.Location = New Drawing.Point(14, 123)
        gridCovariates.Size = New Drawing.Size(572, 179)
        gridCovariates.TabIndex = 8
        gridCovariates.AccessibleName = "Covariates and reference values"
        gridCovariates.AllowUserToAddRows = False
        gridCovariates.AllowUserToDeleteRows = False
        gridCovariates.AllowUserToResizeRows = False
        gridCovariates.RowHeadersVisible = False
        gridCovariates.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        tabModel.Controls.Add(gridCovariates)
        colUse = New DataGridViewCheckBoxColumn()
        colUse.Name = "colUse"
        colUse.HeaderText = "Use"
        colUse.FillWeight = 15
        gridCovariates.Columns.Add(colUse)
        colName = New DataGridViewTextBoxColumn()
        colName.Name = "colName"
        colName.HeaderText = "Worksheet column"
        colName.FillWeight = 55
        colName.ReadOnly = True
        gridCovariates.Columns.Add(colName)
        colRef = New DataGridViewTextBoxColumn()
        colRef.Name = "colRef"
        colRef.HeaderText = "Fixed reference"
        colRef.FillWeight = 30
        gridCovariates.Columns.Add(colRef)
        btnResetReference = New Button()
        btnResetReference.Name = "btnResetReference"
        btnResetReference.Location = New Drawing.Point(14, 310)
        btnResetReference.Size = New Drawing.Size(175, 29)
        btnResetReference.TabIndex = 9
        btnResetReference.Text = "&Restore pooled means"
        tabModel.Controls.Add(btnResetReference)
        lblAdj = New Label()
        lblAdj.Name = "lblAdj"
        lblAdj.Location = New Drawing.Point(14, 13)
        lblAdj.Size = New Drawing.Size(310, 22)
        lblAdj.TabIndex = 0
        lblAdj.Text = "Pairwise p-value adjustment"
        tabMeans.Controls.Add(lblAdj)
        cboAdjustment = New ComboBox()
        cboAdjustment.Name = "cboAdjustment"
        cboAdjustment.Location = New Drawing.Point(14, 37)
        cboAdjustment.Size = New Drawing.Size(240, 24)
        cboAdjustment.TabIndex = 1
        cboAdjustment.DropDownStyle = ComboBoxStyle.DropDownList
        cboAdjustment.AccessibleName = "Pairwise p-value adjustment"
        tabMeans.Controls.Add(cboAdjustment)
        chkMarginal = New CheckBox()
        chkMarginal.Name = "chkMarginal"
        chkMarginal.Location = New Drawing.Point(14, 77)
        chkMarginal.Size = New Drawing.Size(520, 25)
        chkMarginal.TabIndex = 2
        chkMarginal.Text = "Pairwise marginal means"
        tabMeans.Controls.Add(chkMarginal)
        chkSimple = New CheckBox()
        chkSimple.Name = "chkSimple"
        chkSimple.Location = New Drawing.Point(14, 111)
        chkSimple.Size = New Drawing.Size(520, 25)
        chkSimple.TabIndex = 3
        chkSimple.Text = "Simple effects and pairwise means within each level of the other factor"
        tabMeans.Controls.Add(chkSimple)
        chkCells = New CheckBox()
        chkCells.Name = "chkCells"
        chkCells.Location = New Drawing.Point(14, 145)
        chkCells.Size = New Drawing.Size(520, 25)
        chkCells.TabIndex = 4
        chkCells.Text = "Pairwise adjusted cell means"
        tabMeans.Controls.Add(chkCells)
        chkSlopePairs = New CheckBox()
        chkSlopePairs.Name = "chkSlopePairs"
        chkSlopePairs.Location = New Drawing.Point(14, 179)
        chkSlopePairs.Size = New Drawing.Size(520, 25)
        chkSlopePairs.TabIndex = 5
        chkSlopePairs.Text = "Pairwise differences in estimated slopes"
        tabMeans.Controls.Add(chkSlopePairs)
        chkJN = New CheckBox()
        chkJN.Name = "chkJN"
        chkJN.Location = New Drawing.Point(14, 213)
        chkJN.Size = New Drawing.Size(520, 25)
        chkJN.TabIndex = 6
        chkJN.Text = "Johnson–Neyman intervals (one-way, two levels, one covariate)"
        tabMeans.Controls.Add(chkJN)
        lblDest = New Label()
        lblDest.Name = "lblDest"
        lblDest.Location = New Drawing.Point(14, 12)
        lblDest.Size = New Drawing.Size(260, 22)
        lblDest.TabIndex = 0
        lblDest.Text = "Destination"
        tabOutput.Controls.Add(lblDest)
        cboDestination = New ComboBox()
        cboDestination.Name = "cboDestination"
        cboDestination.Location = New Drawing.Point(14, 34)
        cboDestination.Size = New Drawing.Size(214, 24)
        cboDestination.TabIndex = 1
        cboDestination.DropDownStyle = ComboBoxStyle.DropDownList
        cboDestination.AccessibleName = "Output destination"
        tabOutput.Controls.Add(cboDestination)
        outputRange = New Excel2007RefEdit()
        outputRange.Name = "outputRange"
        outputRange.Location = New Drawing.Point(252, 34)
        outputRange.Size = New Drawing.Size(334, 25)
        outputRange.TabIndex = 2
        outputRange.AccessibleName = "Output range"
        tabOutput.Controls.Add(outputRange)
        chkCoefficients = New CheckBox()
        chkCoefficients.Name = "chkCoefficients"
        chkCoefficients.Location = New Drawing.Point(14, 79)
        chkCoefficients.Size = New Drawing.Size(520, 25)
        chkCoefficients.TabIndex = 3
        chkCoefficients.Text = "Coefficient table"
        tabOutput.Controls.Add(chkCoefficients)
        chkResiduals = New CheckBox()
        chkResiduals.Name = "chkResiduals"
        chkResiduals.Location = New Drawing.Point(14, 112)
        chkResiduals.Size = New Drawing.Size(520, 25)
        chkResiduals.TabIndex = 4
        chkResiduals.Text = "Fitted responses and residuals"
        tabOutput.Controls.Add(chkResiduals)
        chkMeansChart = New CheckBox()
        chkMeansChart.Name = "chkMeansChart"
        chkMeansChart.Location = New Drawing.Point(14, 145)
        chkMeansChart.Size = New Drawing.Size(520, 25)
        chkMeansChart.TabIndex = 5
        chkMeansChart.Text = "Adjusted means chart"
        tabOutput.Controls.Add(chkMeansChart)
        chkFitChart = New CheckBox()
        chkFitChart.Name = "chkFitChart"
        chkFitChart.Location = New Drawing.Point(14, 178)
        chkFitChart.Size = New Drawing.Size(520, 25)
        chkFitChart.TabIndex = 6
        chkFitChart.Text = "Observed responses and fitted lines chart"
        tabOutput.Controls.Add(chkFitChart)
        lblPlotCovariate = New Label()
        lblPlotCovariate.Name = "lblPlotCovariate"
        lblPlotCovariate.Location = New Drawing.Point(30, 211)
        lblPlotCovariate.Size = New Drawing.Size(240, 22)
        lblPlotCovariate.TabIndex = 7
        lblPlotCovariate.Text = "Covariate on the horizontal axis"
        tabOutput.Controls.Add(lblPlotCovariate)
        cboPlotCovariate = New ComboBox()
        cboPlotCovariate.Name = "cboPlotCovariate"
        cboPlotCovariate.Location = New Drawing.Point(290, 208)
        cboPlotCovariate.Size = New Drawing.Size(296, 24)
        cboPlotCovariate.TabIndex = 8
        cboPlotCovariate.DropDownStyle = ComboBoxStyle.DropDownList
        cboPlotCovariate.AccessibleName = "Fitted-line chart covariate"
        tabOutput.Controls.Add(cboPlotCovariate)
        chkResidualChart = New CheckBox()
        chkResidualChart.Name = "chkResidualChart"
        chkResidualChart.Location = New Drawing.Point(14, 248)
        chkResidualChart.Size = New Drawing.Size(520, 25)
        chkResidualChart.TabIndex = 9
        chkResidualChart.Text = "Residuals versus fitted chart"
        tabOutput.Controls.Add(chkResidualChart)
        btnHelp = New Button()
        btnHelp.Name = "btnHelp"
        btnHelp.Location = New Drawing.Point(12, 417)
        btnHelp.Size = New Drawing.Size(100, 29)
        btnHelp.TabIndex = 1
        btnHelp.Text = "&Help"
        Me.Controls.Add(btnHelp)
        btnValidate = New Button()
        btnValidate.Name = "btnValidate"
        btnValidate.Location = New Drawing.Point(235, 417)
        btnValidate.Size = New Drawing.Size(130, 29)
        btnValidate.TabIndex = 2
        btnValidate.Text = "&Validate input"
        Me.Controls.Add(btnValidate)
        btnCompute = New Button()
        btnCompute.Name = "btnCompute"
        btnCompute.Location = New Drawing.Point(378, 417)
        btnCompute.Size = New Drawing.Size(138, 29)
        btnCompute.TabIndex = 3
        btnCompute.Text = "&Compute"
        Me.Controls.Add(btnCompute)
        btnCancel = New Button()
        btnCancel.Name = "btnCancel"
        btnCancel.Location = New Drawing.Point(529, 417)
        btnCancel.Size = New Drawing.Size(103, 29)
        btnCancel.TabIndex = 4
        btnCancel.Text = "Cancel"
        Me.Controls.Add(btnCancel)

        Me.AutoScaleDimensions = New SizeF(7.0!, 15.0!)
        Me.AutoScaleMode = AutoScaleMode.Font
        Me.ClientSize = New Size(644, 459)
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.StartPosition = FormStartPosition.CenterParent
        Me.Name = "UiAncova"
        Me.Text = "Analysis of Covariance (ANCOVA)"
        Me.ResumeLayout(False)
    End Sub

    Friend WithEvents tabs As TabControl
    Friend WithEvents tabInput As TabPage
    Friend WithEvents tabModel As TabPage
    Friend WithEvents tabMeans As TabPage
    Friend WithEvents tabOutput As TabPage
    Friend WithEvents lblRange As Label
    Friend WithEvents inputRange As Excel2007RefEdit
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
    Friend WithEvents outputRange As Excel2007RefEdit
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
End Class
