Option Strict On

Imports System.Drawing
Imports System.Windows.Forms

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Public Class UiManova
    Inherits Form

    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Me.tabs = New TabControl()
        Me.tabInput = New TabPage()
        Me.tabModel = New TabPage()
        Me.tabFollow = New TabPage()
        Me.tabDiagnostics = New TabPage()
        Me.tabOutput = New TabPage()
        Me.lblRange = New Label()
        Me.inputRange = New Excel2007RefEdit()
        Me.btnReadColumns = New Button()
        Me.chkHeadings = New CheckBox()
        Me.chkSkip = New CheckBox()
        Me.lblA = New Label()
        Me.cboA = New ComboBox()
        Me.lblB = New Label()
        Me.cboB = New ComboBox()
        Me.lblId = New Label()
        Me.cboLabel = New ComboBox()
        Me.lblAvailable = New Label()
        Me.lstAvailable = New ListBox()
        Me.btnAdd = New Button()
        Me.btnRemove = New Button()
        Me.btnUp = New Button()
        Me.btnDown = New Button()
        Me.lblResponses = New Label()
        Me.lstResponses = New ListBox()
        Me.txtSummary = New TextBox()
        Me.lblDesign = New Label()
        Me.cboDesign = New ComboBox()
        Me.chkRepeated = New CheckBox()
        Me.lblSS = New Label()
        Me.cboSS = New ComboBox()
        Me.lblPrimary = New Label()
        Me.cboPrimary = New ComboBox()
        Me.lblAlpha = New Label()
        Me.txtAlpha = New TextBox()
        Me.lblModelNote = New Label()
        Me.lblAdjustment = New Label()
        Me.cboAdjustment = New ComboBox()
        Me.chkResponse = New CheckBox()
        Me.chkPairs = New CheckBox()
        Me.chkMarginal = New CheckBox()
        Me.chkCells = New CheckBox()
        Me.chkTukey = New CheckBox()
        Me.lblContrasts = New Label()
        Me.txtContrasts = New TextBox()
        Me.chkDiagnostics = New CheckBox()
        Me.chkDiagnosticCharts = New CheckBox()
        Me.lblDiagnosticPair = New Label()
        Me.numDiagnosticX = New NumericUpDown()
        Me.numDiagnosticY = New NumericUpDown()
        Me.lblDiagnostics = New Label()
        Me.lblDestination = New Label()
        Me.cboDestination = New ComboBox()
        Me.outputRange = New Excel2007RefEdit()
        Me.chkCovariance = New CheckBox()
        Me.chkRows = New CheckBox()
        Me.chkMeans = New CheckBox()
        Me.chkIntervals = New CheckBox()
        Me.chkObserved = New CheckBox()
        Me.chkSwap = New CheckBox()
        Me.chkCanonical = New CheckBox()
        Me.chkHe = New CheckBox()
        Me.lblPlot = New Label()
        Me.cboPlotEffect = New ComboBox()
        Me.lblPlotCoordinates = New Label()
        Me.numPlotX = New NumericUpDown()
        Me.numPlotY = New NumericUpDown()
        Me.btnHelp = New Button()
        Me.btnReset = New Button()
        Me.btnValidate = New Button()
        Me.btnCompute = New Button()
        Me.btnCancel = New Button()
        Me.tabs.SuspendLayout()
        Me.SuspendLayout()
        Me.tabs.Location = New Point(13, 12)
        Me.tabs.Size = New Size(695, 504)
        Me.tabs.Name = "tabs"
        Me.tabs.TabIndex = 0
        Me.tabInput.SuspendLayout()
        Me.tabInput.Name = "tabInput"
        Me.tabInput.Text = "Input"
        Me.tabInput.UseVisualStyleBackColor = True
        Me.tabs.Controls.Add(Me.tabInput)
        Me.tabModel.SuspendLayout()
        Me.tabModel.Name = "tabModel"
        Me.tabModel.Text = "Model"
        Me.tabModel.UseVisualStyleBackColor = True
        Me.tabs.Controls.Add(Me.tabModel)
        Me.tabFollow.SuspendLayout()
        Me.tabFollow.Name = "tabFollow"
        Me.tabFollow.Text = "Follow-ups"
        Me.tabFollow.UseVisualStyleBackColor = True
        Me.tabs.Controls.Add(Me.tabFollow)
        Me.tabDiagnostics.SuspendLayout()
        Me.tabDiagnostics.Name = "tabDiagnostics"
        Me.tabDiagnostics.Text = "Diagnostics"
        Me.tabDiagnostics.UseVisualStyleBackColor = True
        Me.tabs.Controls.Add(Me.tabDiagnostics)
        Me.tabOutput.SuspendLayout()
        Me.tabOutput.Name = "tabOutput"
        Me.tabOutput.Text = "Output && Plots"
        Me.tabOutput.UseVisualStyleBackColor = True
        Me.tabs.Controls.Add(Me.tabOutput)
        Me.lblRange.Location = New Point(16, 12)
        Me.lblRange.Size = New Size(470, 21)
        Me.lblRange.Name = "lblRange"
        Me.lblRange.TabIndex = 0
        Me.lblRange.Text = "Input range"
        Me.tabInput.Controls.Add(Me.lblRange)
        Me.inputRange.Location = New Point(16, 38)
        Me.inputRange.Size = New Size(478, 30)
        Me.inputRange.Name = "inputRange"
        Me.inputRange.TabIndex = 1
        Me.inputRange.AccessibleName = "Input range"
        Me.inputRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.inputRange.ImageMinimized = Global.BESHStatNG.My.Resources.Resources.imgMinimized
        Me.tabInput.Controls.Add(Me.inputRange)
        Me.btnReadColumns.Location = New Point(507, 38)
        Me.btnReadColumns.Size = New Size(170, 28)
        Me.btnReadColumns.Name = "btnReadColumns"
        Me.btnReadColumns.TabIndex = 2
        Me.btnReadColumns.Text = "Load columns"
        Me.tabInput.Controls.Add(Me.btnReadColumns)
        Me.chkHeadings.Location = New Point(16, 77)
        Me.chkHeadings.Size = New Size(290, 24)
        Me.chkHeadings.Name = "chkHeadings"
        Me.chkHeadings.TabIndex = 3
        Me.chkHeadings.Text = "First row contains headings"
        Me.tabInput.Controls.Add(Me.chkHeadings)
        Me.chkSkip.Location = New Point(327, 77)
        Me.chkSkip.Size = New Size(344, 24)
        Me.chkSkip.Name = "chkSkip"
        Me.chkSkip.TabIndex = 4
        Me.chkSkip.Text = "Skip incomplete observations"
        Me.tabInput.Controls.Add(Me.chkSkip)
        Me.lblA.Location = New Point(16, 110)
        Me.lblA.Size = New Size(200, 20)
        Me.lblA.Name = "lblA"
        Me.lblA.TabIndex = 5
        Me.lblA.Text = "Factor A"
        Me.tabInput.Controls.Add(Me.lblA)
        Me.cboA.Location = New Point(16, 133)
        Me.cboA.Size = New Size(205, 27)
        Me.cboA.Name = "cboA"
        Me.cboA.TabIndex = 6
        Me.cboA.DropDownStyle = ComboBoxStyle.DropDownList
        Me.tabInput.Controls.Add(Me.cboA)
        Me.lblB.Location = New Point(242, 110)
        Me.lblB.Size = New Size(200, 20)
        Me.lblB.Name = "lblB"
        Me.lblB.TabIndex = 7
        Me.lblB.Text = "Factor B"
        Me.tabInput.Controls.Add(Me.lblB)
        Me.cboB.Location = New Point(242, 133)
        Me.cboB.Size = New Size(205, 27)
        Me.cboB.Name = "cboB"
        Me.cboB.TabIndex = 8
        Me.cboB.DropDownStyle = ComboBoxStyle.DropDownList
        Me.tabInput.Controls.Add(Me.cboB)
        Me.lblId.Location = New Point(468, 110)
        Me.lblId.Size = New Size(205, 20)
        Me.lblId.Name = "lblId"
        Me.lblId.TabIndex = 9
        Me.lblId.Text = "Observation / subject ID"
        Me.tabInput.Controls.Add(Me.lblId)
        Me.cboLabel.Location = New Point(468, 133)
        Me.cboLabel.Size = New Size(205, 27)
        Me.cboLabel.Name = "cboLabel"
        Me.cboLabel.TabIndex = 10
        Me.cboLabel.DropDownStyle = ComboBoxStyle.DropDownList
        Me.tabInput.Controls.Add(Me.cboLabel)
        Me.lblAvailable.Location = New Point(16, 172)
        Me.lblAvailable.Size = New Size(255, 23)
        Me.lblAvailable.Name = "lblAvailable"
        Me.lblAvailable.TabIndex = 11
        Me.lblAvailable.Text = "Available columns"
        Me.tabInput.Controls.Add(Me.lblAvailable)
        Me.lstAvailable.Location = New Point(16, 201)
        Me.lstAvailable.Size = New Size(245, 129)
        Me.lstAvailable.Name = "lstAvailable"
        Me.lstAvailable.TabIndex = 12
        Me.lstAvailable.IntegralHeight = False
        Me.tabInput.Controls.Add(Me.lstAvailable)
        Me.btnAdd.Location = New Point(272, 202)
        Me.btnAdd.Size = New Size(99, 27)
        Me.btnAdd.Name = "btnAdd"
        Me.btnAdd.TabIndex = 13
        Me.btnAdd.Text = "Add →"
        Me.tabInput.Controls.Add(Me.btnAdd)
        Me.btnRemove.Location = New Point(272, 233)
        Me.btnRemove.Size = New Size(99, 27)
        Me.btnRemove.Name = "btnRemove"
        Me.btnRemove.TabIndex = 14
        Me.btnRemove.Text = "Remove"
        Me.tabInput.Controls.Add(Me.btnRemove)
        Me.btnUp.Location = New Point(272, 264)
        Me.btnUp.Size = New Size(99, 27)
        Me.btnUp.Name = "btnUp"
        Me.btnUp.TabIndex = 15
        Me.btnUp.Text = "Move up"
        Me.tabInput.Controls.Add(Me.btnUp)
        Me.btnDown.Location = New Point(272, 295)
        Me.btnDown.Size = New Size(99, 27)
        Me.btnDown.Name = "btnDown"
        Me.btnDown.TabIndex = 16
        Me.btnDown.Text = "Move down"
        Me.tabInput.Controls.Add(Me.btnDown)
        Me.lblResponses.Location = New Point(383, 172)
        Me.lblResponses.Size = New Size(288, 23)
        Me.lblResponses.Name = "lblResponses"
        Me.lblResponses.TabIndex = 17
        Me.lblResponses.Text = "Responses in selected order"
        Me.tabInput.Controls.Add(Me.lblResponses)
        Me.lstResponses.Location = New Point(383, 201)
        Me.lstResponses.Size = New Size(291, 129)
        Me.lstResponses.Name = "lstResponses"
        Me.lstResponses.TabIndex = 18
        Me.lstResponses.IntegralHeight = False
        Me.tabInput.Controls.Add(Me.lstResponses)
        Me.txtSummary.Location = New Point(16, 345)
        Me.txtSummary.Size = New Size(658, 119)
        Me.txtSummary.Name = "txtSummary"
        Me.txtSummary.TabIndex = 19
        Me.txtSummary.Multiline = True
        Me.txtSummary.ScrollBars = ScrollBars.Both
        Me.txtSummary.WordWrap = False
        Me.txtSummary.ReadOnly = True
        Me.tabInput.Controls.Add(Me.txtSummary)
        Me.lblDesign.Location = New Point(18, 22)
        Me.lblDesign.Size = New Size(237, 24)
        Me.lblDesign.Name = "lblDesign"
        Me.lblDesign.TabIndex = 0
        Me.lblDesign.Text = "Design"
        Me.tabModel.Controls.Add(Me.lblDesign)
        Me.cboDesign.Location = New Point(276, 20)
        Me.cboDesign.Size = New Size(390, 29)
        Me.cboDesign.Name = "cboDesign"
        Me.cboDesign.TabIndex = 1
        Me.cboDesign.DropDownStyle = ComboBoxStyle.DropDownList
        Me.tabModel.Controls.Add(Me.cboDesign)
        Me.chkRepeated.Location = New Point(18, 65)
        Me.chkRepeated.Size = New Size(652, 28)
        Me.chkRepeated.Name = "chkRepeated"
        Me.chkRepeated.TabIndex = 2
        Me.chkRepeated.Text = "Repeated columns (same quantity in each ordered column)"
        Me.tabModel.Controls.Add(Me.chkRepeated)
        Me.lblSS.Location = New Point(18, 111)
        Me.lblSS.Size = New Size(237, 24)
        Me.lblSS.Name = "lblSS"
        Me.lblSS.TabIndex = 3
        Me.lblSS.Text = "Hypothesis type"
        Me.tabModel.Controls.Add(Me.lblSS)
        Me.cboSS.Location = New Point(276, 109)
        Me.cboSS.Size = New Size(390, 29)
        Me.cboSS.Name = "cboSS"
        Me.cboSS.TabIndex = 4
        Me.cboSS.DropDownStyle = ComboBoxStyle.DropDownList
        Me.tabModel.Controls.Add(Me.cboSS)
        Me.lblPrimary.Location = New Point(18, 153)
        Me.lblPrimary.Size = New Size(237, 24)
        Me.lblPrimary.Name = "lblPrimary"
        Me.lblPrimary.TabIndex = 5
        Me.lblPrimary.Text = "Primary criterion"
        Me.tabModel.Controls.Add(Me.lblPrimary)
        Me.cboPrimary.Location = New Point(276, 151)
        Me.cboPrimary.Size = New Size(390, 29)
        Me.cboPrimary.Name = "cboPrimary"
        Me.cboPrimary.TabIndex = 6
        Me.cboPrimary.DropDownStyle = ComboBoxStyle.DropDownList
        Me.tabModel.Controls.Add(Me.cboPrimary)
        Me.lblAlpha.Location = New Point(18, 195)
        Me.lblAlpha.Size = New Size(237, 24)
        Me.lblAlpha.Name = "lblAlpha"
        Me.lblAlpha.TabIndex = 7
        Me.lblAlpha.Text = "Significance level (alpha)"
        Me.tabModel.Controls.Add(Me.lblAlpha)
        Me.txtAlpha.Location = New Point(276, 193)
        Me.txtAlpha.Size = New Size(210, 29)
        Me.txtAlpha.Name = "txtAlpha"
        Me.txtAlpha.TabIndex = 8
        Me.tabModel.Controls.Add(Me.txtAlpha)
        Me.lblModelNote.Location = New Point(18, 244)
        Me.lblModelNote.Size = New Size(652, 55)
        Me.lblModelNote.Name = "lblModelNote"
        Me.lblModelNote.TabIndex = 9
        Me.lblModelNote.Text = "Type I follows A, then B, then the interaction. Type III uses equal-weight fitted margins."
        Me.tabModel.Controls.Add(Me.lblModelNote)
        Me.lblAdjustment.Location = New Point(18, 20)
        Me.lblAdjustment.Size = New Size(235, 24)
        Me.lblAdjustment.Name = "lblAdjustment"
        Me.lblAdjustment.TabIndex = 0
        Me.lblAdjustment.Text = "Multiplicity adjustment"
        Me.tabFollow.Controls.Add(Me.lblAdjustment)
        Me.cboAdjustment.Location = New Point(268, 18)
        Me.cboAdjustment.Size = New Size(390, 27)
        Me.cboAdjustment.Name = "cboAdjustment"
        Me.cboAdjustment.TabIndex = 1
        Me.cboAdjustment.DropDownStyle = ComboBoxStyle.DropDownList
        Me.tabFollow.Controls.Add(Me.cboAdjustment)
        Me.chkResponse.Location = New Point(18, 57)
        Me.chkResponse.Size = New Size(646, 27)
        Me.chkResponse.Name = "chkResponse"
        Me.chkResponse.TabIndex = 2
        Me.chkResponse.Text = "Per-response ANOVAs"
        Me.tabFollow.Controls.Add(Me.chkResponse)
        Me.chkPairs.Location = New Point(18, 89)
        Me.chkPairs.Size = New Size(646, 27)
        Me.chkPairs.Name = "chkPairs"
        Me.chkPairs.TabIndex = 3
        Me.chkPairs.Text = "Recommended comparisons for this design"
        Me.tabFollow.Controls.Add(Me.chkPairs)
        Me.chkMarginal.Location = New Point(18, 121)
        Me.chkMarginal.Size = New Size(646, 27)
        Me.chkMarginal.Name = "chkMarginal"
        Me.chkMarginal.TabIndex = 4
        Me.chkMarginal.Text = "Marginal mean-vector pairs"
        Me.tabFollow.Controls.Add(Me.chkMarginal)
        Me.chkCells.Location = New Point(18, 153)
        Me.chkCells.Size = New Size(646, 27)
        Me.chkCells.Name = "chkCells"
        Me.chkCells.TabIndex = 5
        Me.chkCells.Text = "All cell mean-vector pairs"
        Me.tabFollow.Controls.Add(Me.chkCells)
        Me.chkTukey.Location = New Point(18, 185)
        Me.chkTukey.Size = New Size(646, 27)
        Me.chkTukey.Name = "chkTukey"
        Me.chkTukey.TabIndex = 6
        Me.chkTukey.Text = "Tukey–Kramer per-response all-pair tests"
        Me.tabFollow.Controls.Add(Me.chkTukey)
        Me.lblContrasts.Location = New Point(18, 224)
        Me.lblContrasts.Size = New Size(646, 41)
        Me.lblContrasts.Name = "lblContrasts"
        Me.lblContrasts.TabIndex = 7
        Me.lblContrasts.Text = "Planned contrasts. Paste the worksheet template with tab-separated coefficients."
        Me.tabFollow.Controls.Add(Me.lblContrasts)
        Me.txtContrasts.Location = New Point(18, 270)
        Me.txtContrasts.Size = New Size(646, 185)
        Me.txtContrasts.Name = "txtContrasts"
        Me.txtContrasts.TabIndex = 8
        Me.txtContrasts.Multiline = True
        Me.txtContrasts.ScrollBars = ScrollBars.Both
        Me.txtContrasts.WordWrap = False
        Me.txtContrasts.AcceptsReturn = True
        Me.tabFollow.Controls.Add(Me.txtContrasts)
        Me.chkDiagnostics.Location = New Point(18, 24)
        Me.chkDiagnostics.Size = New Size(650, 42)
        Me.chkDiagnostics.Name = "chkDiagnostics"
        Me.chkDiagnostics.TabIndex = 0
        Me.chkDiagnostics.Text = "Box’s M, Brown–Forsythe, Henze–Zirkler and Mahalanobis screening"
        Me.tabDiagnostics.Controls.Add(Me.chkDiagnostics)
        Me.lblDiagnostics.Location = New Point(18, 79)
        Me.lblDiagnostics.Size = New Size(650, 52)
        Me.lblDiagnostics.Name = "lblDiagnostics"
        Me.lblDiagnostics.TabIndex = 1
        Me.lblDiagnostics.Text = "The report flags observations and keeps them in the fit."
        Me.tabDiagnostics.Controls.Add(Me.lblDiagnostics)
        Me.chkDiagnosticCharts.Location = New Point(18, 139)
        Me.chkDiagnosticCharts.Size = New Size(650, 36)
        Me.chkDiagnosticCharts.Name = "chkDiagnosticCharts"
        Me.chkDiagnosticCharts.TabIndex = 2
        Me.chkDiagnosticCharts.Text = "Diagnostic plots"
        Me.tabDiagnostics.Controls.Add(Me.chkDiagnosticCharts)
        Me.lblDiagnosticPair.Location = New Point(18, 191)
        Me.lblDiagnosticPair.Size = New Size(650, 28)
        Me.lblDiagnosticPair.Name = "lblDiagnosticPair"
        Me.lblDiagnosticPair.Text = "Observed pair · horizontal and vertical response numbers"
        Me.tabDiagnostics.Controls.Add(Me.lblDiagnosticPair)
        Me.numDiagnosticX.Location = New Point(18, 224)
        Me.numDiagnosticX.Size = New Size(85, 27)
        Me.numDiagnosticX.Name = "numDiagnosticX"
        Me.numDiagnosticX.AccessibleName = "Observed pair horizontal response number"
        Me.numDiagnosticX.Minimum = 1D
        Me.numDiagnosticX.Maximum = 16384D
        Me.numDiagnosticX.TabIndex = 3
        Me.tabDiagnostics.Controls.Add(Me.numDiagnosticX)
        Me.numDiagnosticY.Location = New Point(126, 224)
        Me.numDiagnosticY.Size = New Size(85, 27)
        Me.numDiagnosticY.Name = "numDiagnosticY"
        Me.numDiagnosticY.AccessibleName = "Observed pair vertical response number"
        Me.numDiagnosticY.Minimum = 1D
        Me.numDiagnosticY.Maximum = 16384D
        Me.numDiagnosticY.Value = 2D
        Me.numDiagnosticY.TabIndex = 4
        Me.tabDiagnostics.Controls.Add(Me.numDiagnosticY)
        Me.lblDestination.Location = New Point(18, 19)
        Me.lblDestination.Size = New Size(205, 26)
        Me.lblDestination.Name = "lblDestination"
        Me.lblDestination.TabIndex = 0
        Me.lblDestination.Text = "Destination"
        Me.tabOutput.Controls.Add(Me.lblDestination)
        Me.cboDestination.Location = New Point(18, 47)
        Me.cboDestination.Size = New Size(230, 30)
        Me.cboDestination.Name = "cboDestination"
        Me.cboDestination.TabIndex = 1
        Me.cboDestination.DropDownStyle = ComboBoxStyle.DropDownList
        Me.tabOutput.Controls.Add(Me.cboDestination)
        Me.outputRange.Location = New Point(261, 47)
        Me.outputRange.Size = New Size(408, 30)
        Me.outputRange.Name = "outputRange"
        Me.outputRange.TabIndex = 2
        Me.outputRange.AccessibleName = "Output range"
        Me.outputRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.outputRange.ImageMinimized = Global.BESHStatNG.My.Resources.Resources.imgMinimized
        Me.tabOutput.Controls.Add(Me.outputRange)
        Me.chkCovariance.Location = New Point(18, 102)
        Me.chkCovariance.Size = New Size(648, 26)
        Me.chkCovariance.Name = "chkCovariance"
        Me.chkCovariance.TabIndex = 3
        Me.chkCovariance.Text = "SSCP, covariance and correlation tables"
        Me.tabOutput.Controls.Add(Me.chkCovariance)
        Me.chkRows.Location = New Point(18, 137)
        Me.chkRows.Size = New Size(648, 26)
        Me.chkRows.Name = "chkRows"
        Me.chkRows.TabIndex = 4
        Me.chkRows.Text = "Grouped source rows with fitted values and residuals"
        Me.tabOutput.Controls.Add(Me.chkRows)
        Me.chkMeans.Location = New Point(18, 172)
        Me.chkMeans.Size = New Size(648, 26)
        Me.chkMeans.Name = "chkMeans"
        Me.chkMeans.TabIndex = 5
        Me.chkMeans.Text = "Editable fitted profiles and selected diagnostics"
        Me.tabOutput.Controls.Add(Me.chkMeans)
        Me.chkIntervals.Location = New Point(18, 207)
        Me.chkIntervals.Size = New Size(648, 26)
        Me.chkIntervals.Name = "chkIntervals"
        Me.chkIntervals.TabIndex = 6
        Me.chkIntervals.Text = "Editable contrast interval charts"
        Me.tabOutput.Controls.Add(Me.chkIntervals)
        Me.chkObserved.Location = New Point(18, 242)
        Me.chkObserved.Size = New Size(648, 26)
        Me.chkObserved.Name = "chkObserved"
        Me.chkObserved.TabIndex = 7
        Me.chkObserved.Text = "Use observed proportions for marginal means and pairs"
        Me.tabOutput.Controls.Add(Me.chkObserved)
        Me.chkSwap.Location = New Point(18, 277)
        Me.chkSwap.Size = New Size(648, 26)
        Me.chkSwap.Name = "chkSwap"
        Me.chkSwap.TabIndex = 8
        Me.chkSwap.Text = "Plot factor B on the horizontal axis"
        Me.tabOutput.Controls.Add(Me.chkSwap)
        Me.chkCanonical.Location = New Point(18, 312)
        Me.chkCanonical.Size = New Size(309, 26)
        Me.chkCanonical.Name = "chkCanonical"
        Me.chkCanonical.TabIndex = 9
        Me.chkCanonical.Text = "Canonical scores and cell centroids"
        Me.tabOutput.Controls.Add(Me.chkCanonical)
        Me.chkHe.Location = New Point(338, 312)
        Me.chkHe.Size = New Size(325, 26)
        Me.chkHe.Name = "chkHe"
        Me.chkHe.TabIndex = 10
        Me.chkHe.Text = "Hypothesis and error contours"
        Me.tabOutput.Controls.Add(Me.chkHe)
        Me.lblPlot.Location = New Point(18, 351)
        Me.lblPlot.Size = New Size(145, 24)
        Me.lblPlot.Name = "lblPlot"
        Me.lblPlot.Text = "Plotted effect"
        Me.tabOutput.Controls.Add(Me.lblPlot)
        Me.cboPlotEffect.Location = New Point(181, 348)
        Me.cboPlotEffect.Size = New Size(245, 27)
        Me.cboPlotEffect.Name = "cboPlotEffect"
        Me.cboPlotEffect.TabIndex = 11
        Me.cboPlotEffect.DropDownStyle = ComboBoxStyle.DropDownList
        Me.tabOutput.Controls.Add(Me.cboPlotEffect)
        Me.lblPlotCoordinates.Location = New Point(18, 390)
        Me.lblPlotCoordinates.Size = New Size(145, 27)
        Me.lblPlotCoordinates.Name = "lblPlotCoordinates"
        Me.lblPlotCoordinates.Text = "H/E coordinates X, Y"
        Me.tabOutput.Controls.Add(Me.lblPlotCoordinates)
        Me.numPlotX.Location = New Point(181, 387)
        Me.numPlotX.Size = New Size(72, 27)
        Me.numPlotX.Name = "numPlotX"
        Me.numPlotX.AccessibleName = "Horizontal coordinate number"
        Me.numPlotX.Minimum = 1D
        Me.numPlotX.Maximum = 16384D
        Me.numPlotX.Value = 1D
        Me.numPlotX.TabIndex = 12
        Me.tabOutput.Controls.Add(Me.numPlotX)
        Me.numPlotY.Location = New Point(270, 387)
        Me.numPlotY.Size = New Size(72, 27)
        Me.numPlotY.Name = "numPlotY"
        Me.numPlotY.AccessibleName = "Vertical coordinate number"
        Me.numPlotY.Minimum = 1D
        Me.numPlotY.Maximum = 16384D
        Me.numPlotY.Value = 2D
        Me.numPlotY.TabIndex = 13
        Me.tabOutput.Controls.Add(Me.numPlotY)
        Me.btnHelp.Location = New Point(13, 523)
        Me.btnHelp.Size = New Size(86, 32)
        Me.btnHelp.Name = "btnHelp"
        Me.btnHelp.TabIndex = 1
        Me.btnHelp.Text = "Help"
        Me.Controls.Add(Me.btnHelp)
        Me.btnReset.Location = New Point(108, 523)
        Me.btnReset.Size = New Size(86, 32)
        Me.btnReset.Name = "btnReset"
        Me.btnReset.TabIndex = 2
        Me.btnReset.Text = "Reset"
        Me.Controls.Add(Me.btnReset)
        Me.btnValidate.Location = New Point(359, 523)
        Me.btnValidate.Size = New Size(102, 32)
        Me.btnValidate.Name = "btnValidate"
        Me.btnValidate.TabIndex = 3
        Me.btnValidate.Text = "Validate"
        Me.Controls.Add(Me.btnValidate)
        Me.btnCompute.Location = New Point(470, 523)
        Me.btnCompute.Size = New Size(122, 32)
        Me.btnCompute.Name = "btnCompute"
        Me.btnCompute.TabIndex = 4
        Me.btnCompute.Text = "Compute"
        Me.Controls.Add(Me.btnCompute)
        Me.btnCancel.Location = New Point(601, 523)
        Me.btnCancel.Size = New Size(107, 32)
        Me.btnCancel.Name = "btnCancel"
        Me.btnCancel.TabIndex = 5
        Me.btnCancel.Text = "Cancel"
        Me.Controls.Add(Me.btnCancel)
        Me.Controls.Add(Me.tabs)
        Me.AutoScaleDimensions = New SizeF(7.0!, 15.0!)
        Me.AutoScaleMode = AutoScaleMode.Font
        Me.ClientSize = New Size(721, 570)
        Me.Font = New Font("Segoe UI", 9.0!)
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "UiManova"
        Me.Text = "MANOVA (one-way and two-way)"
        Me.StartPosition = FormStartPosition.CenterParent
        Me.tabInput.ResumeLayout(False)
        Me.tabInput.PerformLayout()
        Me.tabModel.ResumeLayout(False)
        Me.tabModel.PerformLayout()
        Me.tabFollow.ResumeLayout(False)
        Me.tabFollow.PerformLayout()
        Me.tabDiagnostics.ResumeLayout(False)
        Me.tabDiagnostics.PerformLayout()
        Me.tabOutput.ResumeLayout(False)
        Me.tabOutput.PerformLayout()
        Me.tabs.ResumeLayout(False)
        Me.ResumeLayout(False)
    End Sub

    Friend WithEvents tabs As TabControl
    Friend WithEvents tabInput As TabPage
    Friend WithEvents tabModel As TabPage
    Friend WithEvents tabFollow As TabPage
    Friend WithEvents tabDiagnostics As TabPage
    Friend WithEvents tabOutput As TabPage
    Friend WithEvents lblRange As Label
    Friend WithEvents inputRange As Excel2007RefEdit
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
    Friend WithEvents outputRange As Excel2007RefEdit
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
End Class
