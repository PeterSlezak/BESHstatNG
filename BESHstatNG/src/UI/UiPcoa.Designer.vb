Option Explicit On
Option Strict On

Imports System.Drawing
Imports System.Windows.Forms

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Public Class UiPcoa
    Inherits Form

    <Global.System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(UiPcoa))
        Me.tabs = New System.Windows.Forms.TabControl()
        Me.sourcePage = New System.Windows.Forms.TabPage()
        Me.inputRangeLabel = New System.Windows.Forms.Label()
        Me.modeChoiceLabel = New System.Windows.Forms.Label()
        Me.modeChoice = New System.Windows.Forms.ComboBox()
        Me.layoutChoiceLabel = New System.Windows.Forms.Label()
        Me.layoutChoice = New System.Windows.Forms.ComboBox()
        Me.labelRangeLabel = New System.Windows.Forms.Label()
        Me.weightRangeLabel = New System.Windows.Forms.Label()
        Me.descriptorRangeLabel = New System.Windows.Forms.Label()
        Me.featureTextLabel = New System.Windows.Forms.Label()
        Me.featureText = New System.Windows.Forms.TextBox()
        Me.groupTextLabel = New System.Windows.Forms.Label()
        Me.groupText = New System.Windows.Forms.TextBox()
        Me.idTextLabel = New System.Windows.Forms.Label()
        Me.idText = New System.Windows.Forms.TextBox()
        Me.weightTextLabel = New System.Windows.Forms.Label()
        Me.weightText = New System.Windows.Forms.TextBox()
        Me.modelPage = New System.Windows.Forms.TabPage()
        Me.metricChoiceLabel = New System.Windows.Forms.Label()
        Me.metricChoice = New System.Windows.Forms.ComboBox()
        Me.powerTextLabel = New System.Windows.Forms.Label()
        Me.powerText = New System.Windows.Forms.TextBox()
        Me.correctionChoiceLabel = New System.Windows.Forms.Label()
        Me.correctionChoice = New System.Windows.Forms.ComboBox()
        Me.dimensionsTextLabel = New System.Windows.Forms.Label()
        Me.dimensionsText = New System.Windows.Forms.TextBox()
        Me.warningTextLabel = New System.Windows.Forms.Label()
        Me.warningText = New System.Windows.Forms.TextBox()
        Me.scaleBox = New System.Windows.Forms.CheckBox()
        Me.omitBox = New System.Windows.Forms.CheckBox()
        Me.descriptorHeaders = New System.Windows.Forms.CheckBox()
        Me.reportPage = New System.Windows.Forms.TabPage()
        Me.matrixChoiceLabel = New System.Windows.Forms.Label()
        Me.matrixChoice = New System.Windows.Forms.ComboBox()
        Me.xTextLabel = New System.Windows.Forms.Label()
        Me.xText = New System.Windows.Forms.TextBox()
        Me.yTextLabel = New System.Windows.Forms.Label()
        Me.yText = New System.Windows.Forms.TextBox()
        Me.mapBox = New System.Windows.Forms.CheckBox()
        Me.labelsBox = New System.Windows.Forms.CheckBox()
        Me.screeBox = New System.Windows.Forms.CheckBox()
        Me.cumulativeBox = New System.Windows.Forms.CheckBox()
        Me.shepardBox = New System.Windows.Forms.CheckBox()
        Me.pairsBox = New System.Windows.Forms.CheckBox()
        Me.negativeBox = New System.Windows.Forms.CheckBox()
        Me.vectorsBox = New System.Windows.Forms.CheckBox()
        Me.pcoaHelp = New System.Windows.Forms.Button()
        Me.resetButton = New System.Windows.Forms.Button()
        Me.validateButton = New System.Windows.Forms.Button()
        Me.runButton = New System.Windows.Forms.Button()
        Me.stopButton = New System.Windows.Forms.Button()
        Me.statusText = New System.Windows.Forms.TextBox()
        Me.descriptorRange = New BESHStatNG.Excel2007RefEdit()
        Me.weightRange = New BESHStatNG.Excel2007RefEdit()
        Me.labelRange = New BESHStatNG.Excel2007RefEdit()
        Me.inputRange = New BESHStatNG.Excel2007RefEdit()
        Me.grpOutput = New System.Windows.Forms.GroupBox()
        Me.RefEditOutput = New BESHStatNG.Excel2007RefEdit()
        Me.optWorkbook = New System.Windows.Forms.RadioButton()
        Me.optWorksheet = New System.Windows.Forms.RadioButton()
        Me.optOutputRange = New System.Windows.Forms.RadioButton()
        Me.tabs.SuspendLayout()
        Me.sourcePage.SuspendLayout()
        Me.modelPage.SuspendLayout()
        Me.reportPage.SuspendLayout()
        Me.grpOutput.SuspendLayout()
        Me.SuspendLayout()
        '
        'tabs
        '
        Me.tabs.Controls.Add(Me.sourcePage)
        Me.tabs.Controls.Add(Me.modelPage)
        Me.tabs.Controls.Add(Me.reportPage)
        Me.tabs.Location = New System.Drawing.Point(14, 13)
        Me.tabs.Name = "tabs"
        Me.tabs.SelectedIndex = 0
        Me.tabs.Size = New System.Drawing.Size(672, 400)
        Me.tabs.TabIndex = 0
        '
        'sourcePage
        '
        Me.sourcePage.AutoScroll = True
        Me.sourcePage.Controls.Add(Me.descriptorRange)
        Me.sourcePage.Controls.Add(Me.weightRange)
        Me.sourcePage.Controls.Add(Me.labelRange)
        Me.sourcePage.Controls.Add(Me.inputRange)
        Me.sourcePage.Controls.Add(Me.inputRangeLabel)
        Me.sourcePage.Controls.Add(Me.modeChoiceLabel)
        Me.sourcePage.Controls.Add(Me.modeChoice)
        Me.sourcePage.Controls.Add(Me.layoutChoiceLabel)
        Me.sourcePage.Controls.Add(Me.layoutChoice)
        Me.sourcePage.Controls.Add(Me.labelRangeLabel)
        Me.sourcePage.Controls.Add(Me.weightRangeLabel)
        Me.sourcePage.Controls.Add(Me.descriptorRangeLabel)
        Me.sourcePage.Controls.Add(Me.featureTextLabel)
        Me.sourcePage.Controls.Add(Me.featureText)
        Me.sourcePage.Controls.Add(Me.groupTextLabel)
        Me.sourcePage.Controls.Add(Me.groupText)
        Me.sourcePage.Controls.Add(Me.idTextLabel)
        Me.sourcePage.Controls.Add(Me.idText)
        Me.sourcePage.Controls.Add(Me.weightTextLabel)
        Me.sourcePage.Controls.Add(Me.weightText)
        Me.sourcePage.Location = New System.Drawing.Point(4, 25)
        Me.sourcePage.Name = "sourcePage"
        Me.sourcePage.Size = New System.Drawing.Size(664, 371)
        Me.sourcePage.TabIndex = 0
        Me.sourcePage.Text = "Input"
        '
        'inputRangeLabel
        '
        Me.inputRangeLabel.AutoSize = True
        Me.inputRangeLabel.Location = New System.Drawing.Point(11, 16)
        Me.inputRangeLabel.Name = "inputRangeLabel"
        Me.inputRangeLabel.Size = New System.Drawing.Size(137, 16)
        Me.inputRangeLabel.TabIndex = 0
        Me.inputRangeLabel.Text = "Input worksheet range"
        '
        'modeChoiceLabel
        '
        Me.modeChoiceLabel.AutoSize = True
        Me.modeChoiceLabel.Location = New System.Drawing.Point(11, 50)
        Me.modeChoiceLabel.Name = "modeChoiceLabel"
        Me.modeChoiceLabel.Size = New System.Drawing.Size(73, 16)
        Me.modeChoiceLabel.TabIndex = 2
        Me.modeChoiceLabel.Text = "Input mode"
        '
        'modeChoice
        '
        Me.modeChoice.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.modeChoice.Location = New System.Drawing.Point(297, 47)
        Me.modeChoice.Name = "modeChoice"
        Me.modeChoice.Size = New System.Drawing.Size(342, 24)
        Me.modeChoice.TabIndex = 3
        '
        'layoutChoiceLabel
        '
        Me.layoutChoiceLabel.AutoSize = True
        Me.layoutChoiceLabel.Location = New System.Drawing.Point(11, 84)
        Me.layoutChoiceLabel.Name = "layoutChoiceLabel"
        Me.layoutChoiceLabel.Size = New System.Drawing.Size(74, 16)
        Me.layoutChoiceLabel.TabIndex = 4
        Me.layoutChoiceLabel.Text = "Input layout"
        '
        'layoutChoice
        '
        Me.layoutChoice.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.layoutChoice.Location = New System.Drawing.Point(297, 81)
        Me.layoutChoice.Name = "layoutChoice"
        Me.layoutChoice.Size = New System.Drawing.Size(342, 24)
        Me.layoutChoice.TabIndex = 5
        '
        'labelRangeLabel
        '
        Me.labelRangeLabel.AutoSize = True
        Me.labelRangeLabel.Location = New System.Drawing.Point(11, 118)
        Me.labelRangeLabel.Name = "labelRangeLabel"
        Me.labelRangeLabel.Size = New System.Drawing.Size(151, 16)
        Me.labelRangeLabel.TabIndex = 6
        Me.labelRangeLabel.Text = "Optional object ID range"
        '
        'weightRangeLabel
        '
        Me.weightRangeLabel.AutoSize = True
        Me.weightRangeLabel.Location = New System.Drawing.Point(11, 153)
        Me.weightRangeLabel.Name = "weightRangeLabel"
        Me.weightRangeLabel.Size = New System.Drawing.Size(169, 16)
        Me.weightRangeLabel.TabIndex = 8
        Me.weightRangeLabel.Text = "Optional case weight range"
        '
        'descriptorRangeLabel
        '
        Me.descriptorRangeLabel.AutoSize = True
        Me.descriptorRangeLabel.Location = New System.Drawing.Point(11, 187)
        Me.descriptorRangeLabel.Name = "descriptorRangeLabel"
        Me.descriptorRangeLabel.Size = New System.Drawing.Size(206, 16)
        Me.descriptorRangeLabel.TabIndex = 10
        Me.descriptorRangeLabel.Text = "Optional aligned descriptor range"
        '
        'featureTextLabel
        '
        Me.featureTextLabel.AutoSize = True
        Me.featureTextLabel.Location = New System.Drawing.Point(11, 221)
        Me.featureTextLabel.Name = "featureTextLabel"
        Me.featureTextLabel.Size = New System.Drawing.Size(253, 16)
        Me.featureTextLabel.TabIndex = 12
        Me.featureTextLabel.Text = "Raw feature columns (comma-separated)"
        '
        'featureText
        '
        Me.featureText.Location = New System.Drawing.Point(297, 218)
        Me.featureText.Name = "featureText"
        Me.featureText.Size = New System.Drawing.Size(342, 22)
        Me.featureText.TabIndex = 13
        '
        'groupTextLabel
        '
        Me.groupTextLabel.AutoSize = True
        Me.groupTextLabel.Location = New System.Drawing.Point(11, 255)
        Me.groupTextLabel.Name = "groupTextLabel"
        Me.groupTextLabel.Size = New System.Drawing.Size(177, 16)
        Me.groupTextLabel.TabIndex = 14
        Me.groupTextLabel.Text = "Raw group column (optional)"
        '
        'groupText
        '
        Me.groupText.Location = New System.Drawing.Point(297, 252)
        Me.groupText.Name = "groupText"
        Me.groupText.Size = New System.Drawing.Size(342, 22)
        Me.groupText.TabIndex = 15
        '
        'idTextLabel
        '
        Me.idTextLabel.AutoSize = True
        Me.idTextLabel.Location = New System.Drawing.Point(11, 289)
        Me.idTextLabel.Name = "idTextLabel"
        Me.idTextLabel.Size = New System.Drawing.Size(155, 16)
        Me.idTextLabel.TabIndex = 16
        Me.idTextLabel.Text = "Raw ID column (optional)"
        '
        'idText
        '
        Me.idText.Location = New System.Drawing.Point(297, 286)
        Me.idText.Name = "idText"
        Me.idText.Size = New System.Drawing.Size(342, 22)
        Me.idText.TabIndex = 17
        '
        'weightTextLabel
        '
        Me.weightTextLabel.AutoSize = True
        Me.weightTextLabel.Location = New System.Drawing.Point(11, 323)
        Me.weightTextLabel.Name = "weightTextLabel"
        Me.weightTextLabel.Size = New System.Drawing.Size(180, 16)
        Me.weightTextLabel.TabIndex = 18
        Me.weightTextLabel.Text = "Raw weight column (optional)"
        '
        'weightText
        '
        Me.weightText.Location = New System.Drawing.Point(297, 320)
        Me.weightText.Name = "weightText"
        Me.weightText.Size = New System.Drawing.Size(342, 22)
        Me.weightText.TabIndex = 19
        '
        'modelPage
        '
        Me.modelPage.AutoScroll = True
        Me.modelPage.Controls.Add(Me.metricChoiceLabel)
        Me.modelPage.Controls.Add(Me.metricChoice)
        Me.modelPage.Controls.Add(Me.powerTextLabel)
        Me.modelPage.Controls.Add(Me.powerText)
        Me.modelPage.Controls.Add(Me.correctionChoiceLabel)
        Me.modelPage.Controls.Add(Me.correctionChoice)
        Me.modelPage.Controls.Add(Me.dimensionsTextLabel)
        Me.modelPage.Controls.Add(Me.dimensionsText)
        Me.modelPage.Controls.Add(Me.warningTextLabel)
        Me.modelPage.Controls.Add(Me.warningText)
        Me.modelPage.Controls.Add(Me.scaleBox)
        Me.modelPage.Controls.Add(Me.omitBox)
        Me.modelPage.Controls.Add(Me.descriptorHeaders)
        Me.modelPage.Location = New System.Drawing.Point(4, 25)
        Me.modelPage.Name = "modelPage"
        Me.modelPage.Size = New System.Drawing.Size(664, 371)
        Me.modelPage.TabIndex = 1
        Me.modelPage.Text = "Model"
        '
        'metricChoiceLabel
        '
        Me.metricChoiceLabel.AutoSize = True
        Me.metricChoiceLabel.Location = New System.Drawing.Point(11, 16)
        Me.metricChoiceLabel.Name = "metricChoiceLabel"
        Me.metricChoiceLabel.Size = New System.Drawing.Size(43, 16)
        Me.metricChoiceLabel.TabIndex = 0
        Me.metricChoiceLabel.Text = "Metric"
        '
        'metricChoice
        '
        Me.metricChoice.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.metricChoice.Location = New System.Drawing.Point(297, 13)
        Me.metricChoice.Name = "metricChoice"
        Me.metricChoice.Size = New System.Drawing.Size(342, 24)
        Me.metricChoice.TabIndex = 1
        '
        'powerTextLabel
        '
        Me.powerTextLabel.AutoSize = True
        Me.powerTextLabel.Location = New System.Drawing.Point(11, 50)
        Me.powerTextLabel.Name = "powerTextLabel"
        Me.powerTextLabel.Size = New System.Drawing.Size(80, 16)
        Me.powerTextLabel.TabIndex = 2
        Me.powerTextLabel.Text = "Minkowski p"
        '
        'powerText
        '
        Me.powerText.Location = New System.Drawing.Point(297, 47)
        Me.powerText.Name = "powerText"
        Me.powerText.Size = New System.Drawing.Size(342, 22)
        Me.powerText.TabIndex = 3
        '
        'correctionChoiceLabel
        '
        Me.correctionChoiceLabel.AutoSize = True
        Me.correctionChoiceLabel.Location = New System.Drawing.Point(11, 84)
        Me.correctionChoiceLabel.Name = "correctionChoiceLabel"
        Me.correctionChoiceLabel.Size = New System.Drawing.Size(68, 16)
        Me.correctionChoiceLabel.TabIndex = 4
        Me.correctionChoiceLabel.Text = "Correction"
        '
        'correctionChoice
        '
        Me.correctionChoice.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.correctionChoice.Location = New System.Drawing.Point(297, 81)
        Me.correctionChoice.Name = "correctionChoice"
        Me.correctionChoice.Size = New System.Drawing.Size(342, 24)
        Me.correctionChoice.TabIndex = 5
        '
        'dimensionsTextLabel
        '
        Me.dimensionsTextLabel.AutoSize = True
        Me.dimensionsTextLabel.Location = New System.Drawing.Point(11, 118)
        Me.dimensionsTextLabel.Name = "dimensionsTextLabel"
        Me.dimensionsTextLabel.Size = New System.Drawing.Size(250, 16)
        Me.dimensionsTextLabel.TabIndex = 6
        Me.dimensionsTextLabel.Text = "Dimensions (integer, all, fraction or blank)"
        '
        'dimensionsText
        '
        Me.dimensionsText.Location = New System.Drawing.Point(297, 115)
        Me.dimensionsText.Name = "dimensionsText"
        Me.dimensionsText.Size = New System.Drawing.Size(342, 22)
        Me.dimensionsText.TabIndex = 7
        '
        'warningTextLabel
        '
        Me.warningTextLabel.AutoSize = True
        Me.warningTextLabel.Location = New System.Drawing.Point(11, 153)
        Me.warningTextLabel.Name = "warningTextLabel"
        Me.warningTextLabel.Size = New System.Drawing.Size(241, 16)
        Me.warningTextLabel.TabIndex = 8
        Me.warningTextLabel.Text = "Negative ratio threshold (blank turns off)"
        '
        'warningText
        '
        Me.warningText.Location = New System.Drawing.Point(297, 149)
        Me.warningText.Name = "warningText"
        Me.warningText.Size = New System.Drawing.Size(342, 22)
        Me.warningText.TabIndex = 9
        '
        'scaleBox
        '
        Me.scaleBox.Location = New System.Drawing.Point(11, 183)
        Me.scaleBox.Name = "scaleBox"
        Me.scaleBox.Size = New System.Drawing.Size(571, 26)
        Me.scaleBox.TabIndex = 10
        Me.scaleBox.Text = "Sample column z-scores"
        '
        'omitBox
        '
        Me.omitBox.Location = New System.Drawing.Point(11, 218)
        Me.omitBox.Name = "omitBox"
        Me.omitBox.Size = New System.Drawing.Size(571, 26)
        Me.omitBox.TabIndex = 11
        Me.omitBox.Text = "Omit raw rows with blank features"
        '
        'descriptorHeaders
        '
        Me.descriptorHeaders.Location = New System.Drawing.Point(11, 252)
        Me.descriptorHeaders.Name = "descriptorHeaders"
        Me.descriptorHeaders.Size = New System.Drawing.Size(571, 26)
        Me.descriptorHeaders.TabIndex = 12
        Me.descriptorHeaders.Text = "Separate descriptor range has headings"
        '
        'reportPage
        '
        Me.reportPage.AutoScroll = True
        Me.reportPage.Controls.Add(Me.grpOutput)
        Me.reportPage.Controls.Add(Me.matrixChoiceLabel)
        Me.reportPage.Controls.Add(Me.matrixChoice)
        Me.reportPage.Controls.Add(Me.xTextLabel)
        Me.reportPage.Controls.Add(Me.xText)
        Me.reportPage.Controls.Add(Me.yTextLabel)
        Me.reportPage.Controls.Add(Me.yText)
        Me.reportPage.Controls.Add(Me.mapBox)
        Me.reportPage.Controls.Add(Me.labelsBox)
        Me.reportPage.Controls.Add(Me.screeBox)
        Me.reportPage.Controls.Add(Me.cumulativeBox)
        Me.reportPage.Controls.Add(Me.shepardBox)
        Me.reportPage.Controls.Add(Me.pairsBox)
        Me.reportPage.Controls.Add(Me.negativeBox)
        Me.reportPage.Controls.Add(Me.vectorsBox)
        Me.reportPage.Location = New System.Drawing.Point(4, 25)
        Me.reportPage.Name = "reportPage"
        Me.reportPage.Size = New System.Drawing.Size(664, 371)
        Me.reportPage.TabIndex = 2
        Me.reportPage.Text = "Output"
        '
        'matrixChoiceLabel
        '
        Me.matrixChoiceLabel.AutoSize = True
        Me.matrixChoiceLabel.Location = New System.Drawing.Point(11, 156)
        Me.matrixChoiceLabel.Name = "matrixChoiceLabel"
        Me.matrixChoiceLabel.Size = New System.Drawing.Size(95, 16)
        Me.matrixChoiceLabel.TabIndex = 4
        Me.matrixChoiceLabel.Text = "Optional matrix"
        '
        'matrixChoice
        '
        Me.matrixChoice.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.matrixChoice.Location = New System.Drawing.Point(297, 153)
        Me.matrixChoice.Name = "matrixChoice"
        Me.matrixChoice.Size = New System.Drawing.Size(342, 24)
        Me.matrixChoice.TabIndex = 5
        '
        'xTextLabel
        '
        Me.xTextLabel.AutoSize = True
        Me.xTextLabel.Location = New System.Drawing.Point(11, 183)
        Me.xTextLabel.Name = "xTextLabel"
        Me.xTextLabel.Size = New System.Drawing.Size(144, 16)
        Me.xTextLabel.TabIndex = 6
        Me.xTextLabel.Text = "Horizontal positive axis"
        '
        'xText
        '
        Me.xText.Location = New System.Drawing.Point(297, 180)
        Me.xText.Name = "xText"
        Me.xText.Size = New System.Drawing.Size(342, 22)
        Me.xText.TabIndex = 7
        '
        'yTextLabel
        '
        Me.yTextLabel.AutoSize = True
        Me.yTextLabel.Location = New System.Drawing.Point(11, 210)
        Me.yTextLabel.Name = "yTextLabel"
        Me.yTextLabel.Size = New System.Drawing.Size(129, 16)
        Me.yTextLabel.TabIndex = 8
        Me.yTextLabel.Text = "Vertical positive axis"
        '
        'yText
        '
        Me.yText.Location = New System.Drawing.Point(297, 206)
        Me.yText.Name = "yText"
        Me.yText.Size = New System.Drawing.Size(342, 22)
        Me.yText.TabIndex = 9
        '
        'mapBox
        '
        Me.mapBox.Location = New System.Drawing.Point(297, 237)
        Me.mapBox.Name = "mapBox"
        Me.mapBox.Size = New System.Drawing.Size(260, 26)
        Me.mapBox.TabIndex = 10
        Me.mapBox.Text = "Object map"
        '
        'labelsBox
        '
        Me.labelsBox.Location = New System.Drawing.Point(11, 237)
        Me.labelsBox.Name = "labelsBox"
        Me.labelsBox.Size = New System.Drawing.Size(260, 26)
        Me.labelsBox.TabIndex = 11
        Me.labelsBox.Text = "Object labels"
        '
        'screeBox
        '
        Me.screeBox.Location = New System.Drawing.Point(297, 269)
        Me.screeBox.Name = "screeBox"
        Me.screeBox.Size = New System.Drawing.Size(260, 26)
        Me.screeBox.TabIndex = 12
        Me.screeBox.Text = "Signed scree"
        '
        'cumulativeBox
        '
        Me.cumulativeBox.Location = New System.Drawing.Point(11, 269)
        Me.cumulativeBox.Name = "cumulativeBox"
        Me.cumulativeBox.Size = New System.Drawing.Size(260, 26)
        Me.cumulativeBox.TabIndex = 13
        Me.cumulativeBox.Text = "Cumulative positive inertia"
        '
        'shepardBox
        '
        Me.shepardBox.Location = New System.Drawing.Point(297, 301)
        Me.shepardBox.Name = "shepardBox"
        Me.shepardBox.Size = New System.Drawing.Size(260, 26)
        Me.shepardBox.TabIndex = 14
        Me.shepardBox.Text = "Shepard plot"
        '
        'pairsBox
        '
        Me.pairsBox.Location = New System.Drawing.Point(11, 301)
        Me.pairsBox.Name = "pairsBox"
        Me.pairsBox.Size = New System.Drawing.Size(260, 26)
        Me.pairsBox.TabIndex = 15
        Me.pairsBox.Text = "Pair table"
        '
        'negativeBox
        '
        Me.negativeBox.Location = New System.Drawing.Point(297, 333)
        Me.negativeBox.Name = "negativeBox"
        Me.negativeBox.Size = New System.Drawing.Size(260, 26)
        Me.negativeBox.TabIndex = 16
        Me.negativeBox.Text = "Negative-axis coordinates"
        '
        'vectorsBox
        '
        Me.vectorsBox.Location = New System.Drawing.Point(11, 333)
        Me.vectorsBox.Name = "vectorsBox"
        Me.vectorsBox.Size = New System.Drawing.Size(260, 26)
        Me.vectorsBox.TabIndex = 17
        Me.vectorsBox.Text = "Supplementary correlations and rays"
        '
        'pcoaHelp
        '
        Me.pcoaHelp.Location = New System.Drawing.Point(14, 529)
        Me.pcoaHelp.Name = "pcoaHelp"
        Me.pcoaHelp.Size = New System.Drawing.Size(104, 30)
        Me.pcoaHelp.TabIndex = 2
        Me.pcoaHelp.Text = "&Help"
        '
        'resetButton
        '
        Me.resetButton.Location = New System.Drawing.Point(126, 529)
        Me.resetButton.Name = "resetButton"
        Me.resetButton.Size = New System.Drawing.Size(104, 30)
        Me.resetButton.TabIndex = 3
        Me.resetButton.Text = "&Reset"
        '
        'validateButton
        '
        Me.validateButton.Location = New System.Drawing.Point(238, 529)
        Me.validateButton.Name = "validateButton"
        Me.validateButton.Size = New System.Drawing.Size(104, 30)
        Me.validateButton.TabIndex = 4
        Me.validateButton.Text = "&Validate"
        '
        'runButton
        '
        Me.runButton.Location = New System.Drawing.Point(462, 529)
        Me.runButton.Name = "runButton"
        Me.runButton.Size = New System.Drawing.Size(104, 30)
        Me.runButton.TabIndex = 5
        Me.runButton.Text = "&Run"
        '
        'stopButton
        '
        Me.stopButton.DialogResult = System.Windows.Forms.DialogResult.Cancel
        Me.stopButton.Location = New System.Drawing.Point(574, 529)
        Me.stopButton.Name = "stopButton"
        Me.stopButton.Size = New System.Drawing.Size(104, 30)
        Me.stopButton.TabIndex = 6
        Me.stopButton.Text = "&Close"
        '
        'statusText
        '
        Me.statusText.AccessibleName = "Validation and fit status"
        Me.statusText.Location = New System.Drawing.Point(14, 421)
        Me.statusText.Multiline = True
        Me.statusText.Name = "statusText"
        Me.statusText.ReadOnly = True
        Me.statusText.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.statusText.Size = New System.Drawing.Size(671, 96)
        Me.statusText.TabIndex = 1
        '
        'descriptorRange
        '
        Me.descriptorRange.Address = ""
        Me.descriptorRange.BackColor = System.Drawing.Color.Transparent
        Me.descriptorRange.ExcelConnector = Nothing
        Me.descriptorRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.descriptorRange.ImageMinimized = Global.BESHStatNG.My.Resources.Resources.imgMinimized
        Me.descriptorRange.Location = New System.Drawing.Point(297, 179)
        Me.descriptorRange.Margin = New System.Windows.Forms.Padding(4)
        Me.descriptorRange.Name = "descriptorRange"
        Me.descriptorRange.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.descriptorRange.Size = New System.Drawing.Size(342, 32)
        Me.descriptorRange.TabIndex = 23
        '
        'weightRange
        '
        Me.weightRange.Address = ""
        Me.weightRange.BackColor = System.Drawing.Color.Transparent
        Me.weightRange.ExcelConnector = Nothing
        Me.weightRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.weightRange.ImageMinimized = Global.BESHStatNG.My.Resources.Resources.imgMinimized
        Me.weightRange.Location = New System.Drawing.Point(297, 143)
        Me.weightRange.Margin = New System.Windows.Forms.Padding(4)
        Me.weightRange.Name = "weightRange"
        Me.weightRange.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.weightRange.Size = New System.Drawing.Size(342, 32)
        Me.weightRange.TabIndex = 22
        '
        'labelRange
        '
        Me.labelRange.Address = ""
        Me.labelRange.BackColor = System.Drawing.Color.Transparent
        Me.labelRange.ExcelConnector = Nothing
        Me.labelRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.labelRange.ImageMinimized = Global.BESHStatNG.My.Resources.Resources.imgMinimized
        Me.labelRange.Location = New System.Drawing.Point(297, 112)
        Me.labelRange.Margin = New System.Windows.Forms.Padding(4)
        Me.labelRange.Name = "labelRange"
        Me.labelRange.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.labelRange.Size = New System.Drawing.Size(342, 32)
        Me.labelRange.TabIndex = 21
        '
        'inputRange
        '
        Me.inputRange.Address = ""
        Me.inputRange.BackColor = System.Drawing.Color.Transparent
        Me.inputRange.ExcelConnector = Nothing
        Me.inputRange.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.inputRange.ImageMinimized = Global.BESHStatNG.My.Resources.Resources.imgMinimized
        Me.inputRange.Location = New System.Drawing.Point(297, 8)
        Me.inputRange.Margin = New System.Windows.Forms.Padding(4)
        Me.inputRange.Name = "inputRange"
        Me.inputRange.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.inputRange.Size = New System.Drawing.Size(342, 32)
        Me.inputRange.TabIndex = 20
        '
        'grpOutput
        '
        Me.grpOutput.Controls.Add(Me.RefEditOutput)
        Me.grpOutput.Controls.Add(Me.optWorkbook)
        Me.grpOutput.Controls.Add(Me.optWorksheet)
        Me.grpOutput.Controls.Add(Me.optOutputRange)
        Me.grpOutput.Location = New System.Drawing.Point(14, 17)
        Me.grpOutput.Name = "grpOutput"
        Me.grpOutput.Size = New System.Drawing.Size(625, 116)
        Me.grpOutput.TabIndex = 18
        Me.grpOutput.TabStop = False
        Me.grpOutput.Text = "Output"
        '
        'RefEditOutput
        '
        Me.RefEditOutput.Address = ""
        Me.RefEditOutput.BackColor = System.Drawing.Color.Transparent
        Me.RefEditOutput.Enabled = False
        Me.RefEditOutput.ExcelConnector = Nothing
        Me.RefEditOutput.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.RefEditOutput.ImageMinimized = CType(resources.GetObject("RefEditOutput.ImageMinimized"), System.Drawing.Image)
        Me.RefEditOutput.Location = New System.Drawing.Point(283, 22)
        Me.RefEditOutput.Margin = New System.Windows.Forms.Padding(4)
        Me.RefEditOutput.Name = "RefEditOutput"
        Me.RefEditOutput.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.RefEditOutput.Size = New System.Drawing.Size(335, 32)
        Me.RefEditOutput.TabIndex = 3
        '
        'optWorkbook
        '
        Me.optWorkbook.AutoSize = True
        Me.optWorkbook.Location = New System.Drawing.Point(19, 80)
        Me.optWorkbook.Name = "optWorkbook"
        Me.optWorkbook.Size = New System.Drawing.Size(121, 20)
        Me.optWorkbook.TabIndex = 2
        Me.optWorkbook.Text = "New Workbook"
        Me.optWorkbook.UseVisualStyleBackColor = True
        '
        'optWorksheet
        '
        Me.optWorksheet.AutoSize = True
        Me.optWorksheet.Checked = True
        Me.optWorksheet.Location = New System.Drawing.Point(19, 54)
        Me.optWorksheet.Name = "optWorksheet"
        Me.optWorksheet.Size = New System.Drawing.Size(123, 20)
        Me.optWorksheet.TabIndex = 1
        Me.optWorksheet.TabStop = True
        Me.optWorksheet.Text = "New Worksheet"
        Me.optWorksheet.UseVisualStyleBackColor = True
        '
        'optOutputRange
        '
        Me.optOutputRange.AutoSize = True
        Me.optOutputRange.Location = New System.Drawing.Point(20, 28)
        Me.optOutputRange.Name = "optOutputRange"
        Me.optOutputRange.Size = New System.Drawing.Size(110, 20)
        Me.optOutputRange.TabIndex = 0
        Me.optOutputRange.Text = "Output Range"
        Me.optOutputRange.UseVisualStyleBackColor = True
        '
        'UiPcoa
        '
        Me.AcceptButton = Me.runButton
        Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 16.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.CancelButton = Me.stopButton
        Me.ClientSize = New System.Drawing.Size(699, 572)
        Me.Controls.Add(Me.pcoaHelp)
        Me.Controls.Add(Me.resetButton)
        Me.Controls.Add(Me.validateButton)
        Me.Controls.Add(Me.runButton)
        Me.Controls.Add(Me.stopButton)
        Me.Controls.Add(Me.statusText)
        Me.Controls.Add(Me.tabs)
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "UiPcoa"
        Me.Text = "Principal Coordinates Analysis (PCoA)"
        Me.tabs.ResumeLayout(False)
        Me.sourcePage.ResumeLayout(False)
        Me.sourcePage.PerformLayout()
        Me.modelPage.ResumeLayout(False)
        Me.modelPage.PerformLayout()
        Me.reportPage.ResumeLayout(False)
        Me.reportPage.PerformLayout()
        Me.grpOutput.ResumeLayout(False)
        Me.grpOutput.PerformLayout()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub

    Private tabs As TabControl
    Private WithEvents statusText As TextBox
    Private sourcePage As TabPage
    Private inputRangeLabel As Label
    Private modeChoiceLabel As Label
    Private WithEvents modeChoice As ComboBox
    Private layoutChoiceLabel As Label
    Private WithEvents layoutChoice As ComboBox
    Private labelRangeLabel As Label
    Private weightRangeLabel As Label
    Private descriptorRangeLabel As Label
    Private featureTextLabel As Label
    Private WithEvents featureText As TextBox
    Private groupTextLabel As Label
    Private WithEvents groupText As TextBox
    Private idTextLabel As Label
    Private WithEvents idText As TextBox
    Private weightTextLabel As Label
    Private WithEvents weightText As TextBox
    Private modelPage As TabPage
    Private metricChoiceLabel As Label
    Private WithEvents metricChoice As ComboBox
    Private powerTextLabel As Label
    Private WithEvents powerText As TextBox
    Private correctionChoiceLabel As Label
    Private WithEvents correctionChoice As ComboBox
    Private dimensionsTextLabel As Label
    Private WithEvents dimensionsText As TextBox
    Private warningTextLabel As Label
    Private WithEvents warningText As TextBox
    Private WithEvents scaleBox As CheckBox
    Private WithEvents omitBox As CheckBox
    Private WithEvents descriptorHeaders As CheckBox
    Private reportPage As TabPage
    Private matrixChoiceLabel As Label
    Private WithEvents matrixChoice As ComboBox
    Private xTextLabel As Label
    Private WithEvents xText As TextBox
    Private yTextLabel As Label
    Private WithEvents yText As TextBox
    Private WithEvents mapBox As CheckBox
    Private WithEvents labelsBox As CheckBox
    Private WithEvents screeBox As CheckBox
    Private WithEvents cumulativeBox As CheckBox
    Private WithEvents shepardBox As CheckBox
    Private WithEvents pairsBox As CheckBox
    Private WithEvents negativeBox As CheckBox
    Private WithEvents vectorsBox As CheckBox
    Private WithEvents pcoaHelp As Button
    Private WithEvents resetButton As Button
    Private WithEvents validateButton As Button
    Private WithEvents runButton As Button
    Private WithEvents stopButton As Button
    Friend WithEvents descriptorRange As Excel2007RefEdit
    Friend WithEvents weightRange As Excel2007RefEdit
    Friend WithEvents labelRange As Excel2007RefEdit
    Friend WithEvents inputRange As Excel2007RefEdit
    Friend WithEvents grpOutput As GroupBox
    Friend WithEvents RefEditOutput As Excel2007RefEdit
    Friend WithEvents optWorkbook As RadioButton
    Friend WithEvents optWorksheet As RadioButton
    Friend WithEvents optOutputRange As RadioButton
End Class
