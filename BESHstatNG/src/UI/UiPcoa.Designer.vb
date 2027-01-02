Option Explicit On
Option Strict On

Imports System.Drawing
Imports System.Windows.Forms

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Public Class UiPcoa
    Inherits Form

    <Global.System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Me.SuspendLayout()
        Me.tabs = New TabControl()
        Me.tabs.Location = New Point(12, 12)
        Me.tabs.Size = New Size(588, 375)
        Me.tabs.TabIndex = 0

        Me.sourcePage = New TabPage()
        Me.sourcePage.Name = "sourcePage"
        Me.sourcePage.Text = "Input"
        Me.sourcePage.AutoScroll = True
        Me.tabs.Controls.Add(Me.sourcePage)

        Me.inputRangeLabel = New Label()
        Me.inputRangeLabel.AutoSize = True
        Me.inputRangeLabel.Text = "Input worksheet range"
        Me.inputRangeLabel.Location = New Point(10, 15)
        Me.inputRangeLabel.TabIndex = 0
        Me.sourcePage.Controls.Add(Me.inputRangeLabel)

        Me.inputRange = New Excel2007RefEdit()
        Me.inputRange.Name = "inputRange"
        Me.inputRange.Location = New Point(260, 12)
        Me.inputRange.Size = New Size(300, 25)
        Me.inputRange.TabIndex = 1
        Me.sourcePage.Controls.Add(Me.inputRange)

        Me.modeChoiceLabel = New Label()
        Me.modeChoiceLabel.AutoSize = True
        Me.modeChoiceLabel.Text = "Input mode"
        Me.modeChoiceLabel.Location = New Point(10, 47)
        Me.modeChoiceLabel.TabIndex = 2
        Me.sourcePage.Controls.Add(Me.modeChoiceLabel)

        Me.modeChoice = New ComboBox()
        Me.modeChoice.Name = "modeChoice"
        Me.modeChoice.Location = New Point(260, 44)
        Me.modeChoice.Size = New Size(300, 24)
        Me.modeChoice.TabIndex = 3
        Me.modeChoice.DropDownStyle = ComboBoxStyle.DropDownList
        Me.sourcePage.Controls.Add(Me.modeChoice)

        Me.layoutChoiceLabel = New Label()
        Me.layoutChoiceLabel.AutoSize = True
        Me.layoutChoiceLabel.Text = "Input layout"
        Me.layoutChoiceLabel.Location = New Point(10, 79)
        Me.layoutChoiceLabel.TabIndex = 4
        Me.sourcePage.Controls.Add(Me.layoutChoiceLabel)

        Me.layoutChoice = New ComboBox()
        Me.layoutChoice.Name = "layoutChoice"
        Me.layoutChoice.Location = New Point(260, 76)
        Me.layoutChoice.Size = New Size(300, 24)
        Me.layoutChoice.TabIndex = 5
        Me.layoutChoice.DropDownStyle = ComboBoxStyle.DropDownList
        Me.sourcePage.Controls.Add(Me.layoutChoice)

        Me.labelRangeLabel = New Label()
        Me.labelRangeLabel.AutoSize = True
        Me.labelRangeLabel.Text = "Optional object ID range"
        Me.labelRangeLabel.Location = New Point(10, 111)
        Me.labelRangeLabel.TabIndex = 6
        Me.sourcePage.Controls.Add(Me.labelRangeLabel)

        Me.labelRange = New Excel2007RefEdit()
        Me.labelRange.Name = "labelRange"
        Me.labelRange.Location = New Point(260, 108)
        Me.labelRange.Size = New Size(300, 25)
        Me.labelRange.TabIndex = 7
        Me.sourcePage.Controls.Add(Me.labelRange)

        Me.weightRangeLabel = New Label()
        Me.weightRangeLabel.AutoSize = True
        Me.weightRangeLabel.Text = "Optional case weight range"
        Me.weightRangeLabel.Location = New Point(10, 143)
        Me.weightRangeLabel.TabIndex = 8
        Me.sourcePage.Controls.Add(Me.weightRangeLabel)

        Me.weightRange = New Excel2007RefEdit()
        Me.weightRange.Name = "weightRange"
        Me.weightRange.Location = New Point(260, 140)
        Me.weightRange.Size = New Size(300, 25)
        Me.weightRange.TabIndex = 9
        Me.sourcePage.Controls.Add(Me.weightRange)

        Me.descriptorRangeLabel = New Label()
        Me.descriptorRangeLabel.AutoSize = True
        Me.descriptorRangeLabel.Text = "Optional aligned descriptor range"
        Me.descriptorRangeLabel.Location = New Point(10, 175)
        Me.descriptorRangeLabel.TabIndex = 10
        Me.sourcePage.Controls.Add(Me.descriptorRangeLabel)

        Me.descriptorRange = New Excel2007RefEdit()
        Me.descriptorRange.Name = "descriptorRange"
        Me.descriptorRange.Location = New Point(260, 172)
        Me.descriptorRange.Size = New Size(300, 25)
        Me.descriptorRange.TabIndex = 11
        Me.sourcePage.Controls.Add(Me.descriptorRange)

        Me.featureTextLabel = New Label()
        Me.featureTextLabel.AutoSize = True
        Me.featureTextLabel.Text = "Raw feature columns (comma-separated)"
        Me.featureTextLabel.Location = New Point(10, 207)
        Me.featureTextLabel.TabIndex = 12
        Me.sourcePage.Controls.Add(Me.featureTextLabel)

        Me.featureText = New TextBox()
        Me.featureText.Name = "featureText"
        Me.featureText.Location = New Point(260, 204)
        Me.featureText.Size = New Size(300, 24)
        Me.featureText.TabIndex = 13
        Me.sourcePage.Controls.Add(Me.featureText)

        Me.groupTextLabel = New Label()
        Me.groupTextLabel.AutoSize = True
        Me.groupTextLabel.Text = "Raw group column (optional)"
        Me.groupTextLabel.Location = New Point(10, 239)
        Me.groupTextLabel.TabIndex = 14
        Me.sourcePage.Controls.Add(Me.groupTextLabel)

        Me.groupText = New TextBox()
        Me.groupText.Name = "groupText"
        Me.groupText.Location = New Point(260, 236)
        Me.groupText.Size = New Size(300, 24)
        Me.groupText.TabIndex = 15
        Me.sourcePage.Controls.Add(Me.groupText)

        Me.idTextLabel = New Label()
        Me.idTextLabel.AutoSize = True
        Me.idTextLabel.Text = "Raw ID column (optional)"
        Me.idTextLabel.Location = New Point(10, 271)
        Me.idTextLabel.TabIndex = 16
        Me.sourcePage.Controls.Add(Me.idTextLabel)

        Me.idText = New TextBox()
        Me.idText.Name = "idText"
        Me.idText.Location = New Point(260, 268)
        Me.idText.Size = New Size(300, 24)
        Me.idText.TabIndex = 17
        Me.sourcePage.Controls.Add(Me.idText)

        Me.weightTextLabel = New Label()
        Me.weightTextLabel.AutoSize = True
        Me.weightTextLabel.Text = "Raw weight column (optional)"
        Me.weightTextLabel.Location = New Point(10, 303)
        Me.weightTextLabel.TabIndex = 18
        Me.sourcePage.Controls.Add(Me.weightTextLabel)

        Me.weightText = New TextBox()
        Me.weightText.Name = "weightText"
        Me.weightText.Location = New Point(260, 300)
        Me.weightText.Size = New Size(300, 24)
        Me.weightText.TabIndex = 19
        Me.sourcePage.Controls.Add(Me.weightText)

        Me.modelPage = New TabPage()
        Me.modelPage.Name = "modelPage"
        Me.modelPage.Text = "Model"
        Me.modelPage.AutoScroll = True
        Me.tabs.Controls.Add(Me.modelPage)

        Me.metricChoiceLabel = New Label()
        Me.metricChoiceLabel.AutoSize = True
        Me.metricChoiceLabel.Text = "Metric"
        Me.metricChoiceLabel.Location = New Point(10, 15)
        Me.metricChoiceLabel.TabIndex = 0
        Me.modelPage.Controls.Add(Me.metricChoiceLabel)

        Me.metricChoice = New ComboBox()
        Me.metricChoice.Name = "metricChoice"
        Me.metricChoice.Location = New Point(260, 12)
        Me.metricChoice.Size = New Size(300, 24)
        Me.metricChoice.TabIndex = 1
        Me.metricChoice.DropDownStyle = ComboBoxStyle.DropDownList
        Me.modelPage.Controls.Add(Me.metricChoice)

        Me.powerTextLabel = New Label()
        Me.powerTextLabel.AutoSize = True
        Me.powerTextLabel.Text = "Minkowski p"
        Me.powerTextLabel.Location = New Point(10, 47)
        Me.powerTextLabel.TabIndex = 2
        Me.modelPage.Controls.Add(Me.powerTextLabel)

        Me.powerText = New TextBox()
        Me.powerText.Name = "powerText"
        Me.powerText.Location = New Point(260, 44)
        Me.powerText.Size = New Size(300, 24)
        Me.powerText.TabIndex = 3
        Me.modelPage.Controls.Add(Me.powerText)

        Me.correctionChoiceLabel = New Label()
        Me.correctionChoiceLabel.AutoSize = True
        Me.correctionChoiceLabel.Text = "Correction"
        Me.correctionChoiceLabel.Location = New Point(10, 79)
        Me.correctionChoiceLabel.TabIndex = 4
        Me.modelPage.Controls.Add(Me.correctionChoiceLabel)

        Me.correctionChoice = New ComboBox()
        Me.correctionChoice.Name = "correctionChoice"
        Me.correctionChoice.Location = New Point(260, 76)
        Me.correctionChoice.Size = New Size(300, 24)
        Me.correctionChoice.TabIndex = 5
        Me.correctionChoice.DropDownStyle = ComboBoxStyle.DropDownList
        Me.modelPage.Controls.Add(Me.correctionChoice)

        Me.dimensionsTextLabel = New Label()
        Me.dimensionsTextLabel.AutoSize = True
        Me.dimensionsTextLabel.Text = "Dimensions (integer, all, fraction or blank)"
        Me.dimensionsTextLabel.Location = New Point(10, 111)
        Me.dimensionsTextLabel.TabIndex = 6
        Me.modelPage.Controls.Add(Me.dimensionsTextLabel)

        Me.dimensionsText = New TextBox()
        Me.dimensionsText.Name = "dimensionsText"
        Me.dimensionsText.Location = New Point(260, 108)
        Me.dimensionsText.Size = New Size(300, 24)
        Me.dimensionsText.TabIndex = 7
        Me.modelPage.Controls.Add(Me.dimensionsText)

        Me.warningTextLabel = New Label()
        Me.warningTextLabel.AutoSize = True
        Me.warningTextLabel.Text = "Negative ratio threshold (blank turns off)"
        Me.warningTextLabel.Location = New Point(10, 143)
        Me.warningTextLabel.TabIndex = 8
        Me.modelPage.Controls.Add(Me.warningTextLabel)

        Me.warningText = New TextBox()
        Me.warningText.Name = "warningText"
        Me.warningText.Location = New Point(260, 140)
        Me.warningText.Size = New Size(300, 24)
        Me.warningText.TabIndex = 9
        Me.modelPage.Controls.Add(Me.warningText)

        Me.scaleBox = New CheckBox()
        Me.scaleBox.Name = "scaleBox"
        Me.scaleBox.Location = New Point(10, 172)
        Me.scaleBox.Size = New Size(500, 24)
        Me.scaleBox.TabIndex = 10
        Me.scaleBox.Text = "Sample column z-scores"
        Me.modelPage.Controls.Add(Me.scaleBox)

        Me.omitBox = New CheckBox()
        Me.omitBox.Name = "omitBox"
        Me.omitBox.Location = New Point(10, 204)
        Me.omitBox.Size = New Size(500, 24)
        Me.omitBox.TabIndex = 11
        Me.omitBox.Text = "Omit raw rows with blank features"
        Me.modelPage.Controls.Add(Me.omitBox)

        Me.descriptorHeaders = New CheckBox()
        Me.descriptorHeaders.Name = "descriptorHeaders"
        Me.descriptorHeaders.Location = New Point(10, 236)
        Me.descriptorHeaders.Size = New Size(500, 24)
        Me.descriptorHeaders.TabIndex = 12
        Me.descriptorHeaders.Text = "Separate descriptor range has headings"
        Me.modelPage.Controls.Add(Me.descriptorHeaders)

        Me.reportPage = New TabPage()
        Me.reportPage.Name = "reportPage"
        Me.reportPage.Text = "Output"
        Me.reportPage.AutoScroll = True
        Me.tabs.Controls.Add(Me.reportPage)

        Me.destinationChoiceLabel = New Label()
        Me.destinationChoiceLabel.AutoSize = True
        Me.destinationChoiceLabel.Text = "Destination"
        Me.destinationChoiceLabel.Location = New Point(10, 15)
        Me.destinationChoiceLabel.TabIndex = 0
        Me.reportPage.Controls.Add(Me.destinationChoiceLabel)

        Me.destinationChoice = New ComboBox()
        Me.destinationChoice.Name = "destinationChoice"
        Me.destinationChoice.Location = New Point(260, 12)
        Me.destinationChoice.Size = New Size(300, 24)
        Me.destinationChoice.TabIndex = 1
        Me.destinationChoice.DropDownStyle = ComboBoxStyle.DropDownList
        Me.reportPage.Controls.Add(Me.destinationChoice)

        Me.outputRangeLabel = New Label()
        Me.outputRangeLabel.AutoSize = True
        Me.outputRangeLabel.Text = "Output range"
        Me.outputRangeLabel.Location = New Point(10, 40)
        Me.outputRangeLabel.TabIndex = 2
        Me.reportPage.Controls.Add(Me.outputRangeLabel)

        Me.outputRange = New Excel2007RefEdit()
        Me.outputRange.Name = "outputRange"
        Me.outputRange.Location = New Point(260, 37)
        Me.outputRange.Size = New Size(300, 25)
        Me.outputRange.TabIndex = 3
        Me.reportPage.Controls.Add(Me.outputRange)

        Me.matrixChoiceLabel = New Label()
        Me.matrixChoiceLabel.AutoSize = True
        Me.matrixChoiceLabel.Text = "Optional matrix"
        Me.matrixChoiceLabel.Location = New Point(10, 65)
        Me.matrixChoiceLabel.TabIndex = 4
        Me.reportPage.Controls.Add(Me.matrixChoiceLabel)

        Me.matrixChoice = New ComboBox()
        Me.matrixChoice.Name = "matrixChoice"
        Me.matrixChoice.Location = New Point(260, 62)
        Me.matrixChoice.Size = New Size(300, 24)
        Me.matrixChoice.TabIndex = 5
        Me.matrixChoice.DropDownStyle = ComboBoxStyle.DropDownList
        Me.reportPage.Controls.Add(Me.matrixChoice)

        Me.xTextLabel = New Label()
        Me.xTextLabel.AutoSize = True
        Me.xTextLabel.Text = "Horizontal positive axis"
        Me.xTextLabel.Location = New Point(10, 90)
        Me.xTextLabel.TabIndex = 6
        Me.reportPage.Controls.Add(Me.xTextLabel)

        Me.xText = New TextBox()
        Me.xText.Name = "xText"
        Me.xText.Location = New Point(260, 87)
        Me.xText.Size = New Size(300, 24)
        Me.xText.TabIndex = 7
        Me.reportPage.Controls.Add(Me.xText)

        Me.yTextLabel = New Label()
        Me.yTextLabel.AutoSize = True
        Me.yTextLabel.Text = "Vertical positive axis"
        Me.yTextLabel.Location = New Point(10, 115)
        Me.yTextLabel.TabIndex = 8
        Me.reportPage.Controls.Add(Me.yTextLabel)

        Me.yText = New TextBox()
        Me.yText.Name = "yText"
        Me.yText.Location = New Point(260, 112)
        Me.yText.Size = New Size(300, 24)
        Me.yText.TabIndex = 9
        Me.reportPage.Controls.Add(Me.yText)

        Me.mapBox = New CheckBox()
        Me.mapBox.Name = "mapBox"
        Me.mapBox.Location = New Point(10, 137)
        Me.mapBox.Size = New Size(500, 24)
        Me.mapBox.TabIndex = 10
        Me.mapBox.Text = "Object map"
        Me.reportPage.Controls.Add(Me.mapBox)

        Me.labelsBox = New CheckBox()
        Me.labelsBox.Name = "labelsBox"
        Me.labelsBox.Location = New Point(10, 162)
        Me.labelsBox.Size = New Size(500, 24)
        Me.labelsBox.TabIndex = 11
        Me.labelsBox.Text = "Object labels"
        Me.reportPage.Controls.Add(Me.labelsBox)

        Me.screeBox = New CheckBox()
        Me.screeBox.Name = "screeBox"
        Me.screeBox.Location = New Point(10, 187)
        Me.screeBox.Size = New Size(500, 24)
        Me.screeBox.TabIndex = 12
        Me.screeBox.Text = "Signed scree"
        Me.reportPage.Controls.Add(Me.screeBox)

        Me.cumulativeBox = New CheckBox()
        Me.cumulativeBox.Name = "cumulativeBox"
        Me.cumulativeBox.Location = New Point(10, 212)
        Me.cumulativeBox.Size = New Size(500, 24)
        Me.cumulativeBox.TabIndex = 13
        Me.cumulativeBox.Text = "Cumulative positive inertia"
        Me.reportPage.Controls.Add(Me.cumulativeBox)

        Me.shepardBox = New CheckBox()
        Me.shepardBox.Name = "shepardBox"
        Me.shepardBox.Location = New Point(10, 237)
        Me.shepardBox.Size = New Size(500, 24)
        Me.shepardBox.TabIndex = 14
        Me.shepardBox.Text = "Shepard plot"
        Me.reportPage.Controls.Add(Me.shepardBox)

        Me.pairsBox = New CheckBox()
        Me.pairsBox.Name = "pairsBox"
        Me.pairsBox.Location = New Point(10, 262)
        Me.pairsBox.Size = New Size(500, 24)
        Me.pairsBox.TabIndex = 15
        Me.pairsBox.Text = "Pair table"
        Me.reportPage.Controls.Add(Me.pairsBox)

        Me.negativeBox = New CheckBox()
        Me.negativeBox.Name = "negativeBox"
        Me.negativeBox.Location = New Point(10, 287)
        Me.negativeBox.Size = New Size(500, 24)
        Me.negativeBox.TabIndex = 16
        Me.negativeBox.Text = "Negative-axis coordinates"
        Me.reportPage.Controls.Add(Me.negativeBox)

        Me.vectorsBox = New CheckBox()
        Me.vectorsBox.Name = "vectorsBox"
        Me.vectorsBox.Location = New Point(10, 312)
        Me.vectorsBox.Size = New Size(500, 24)
        Me.vectorsBox.TabIndex = 17
        Me.vectorsBox.Text = "Supplementary correlations and rays"
        Me.reportPage.Controls.Add(Me.vectorsBox)

        Me.pcoaHelp = New Button()
        Me.pcoaHelp.Name = "pcoaHelp"
        Me.pcoaHelp.Text = "&Help"
        Me.pcoaHelp.Location = New Point(12, 496)
        Me.pcoaHelp.Size = New Size(91, 28)
        Me.pcoaHelp.TabIndex = 2
        Me.Controls.Add(Me.pcoaHelp)

        Me.resetButton = New Button()
        Me.resetButton.Name = "resetButton"
        Me.resetButton.Text = "&Reset"
        Me.resetButton.Location = New Point(110, 496)
        Me.resetButton.Size = New Size(91, 28)
        Me.resetButton.TabIndex = 3
        Me.Controls.Add(Me.resetButton)

        Me.validateButton = New Button()
        Me.validateButton.Name = "validateButton"
        Me.validateButton.Text = "&Validate"
        Me.validateButton.Location = New Point(208, 496)
        Me.validateButton.Size = New Size(91, 28)
        Me.validateButton.TabIndex = 4
        Me.Controls.Add(Me.validateButton)

        Me.runButton = New Button()
        Me.runButton.Name = "runButton"
        Me.runButton.Text = "&Run"
        Me.runButton.Location = New Point(404, 496)
        Me.runButton.Size = New Size(91, 28)
        Me.runButton.TabIndex = 5
        Me.Controls.Add(Me.runButton)

        Me.stopButton = New Button()
        Me.stopButton.Name = "stopButton"
        Me.stopButton.Text = "&Close"
        Me.stopButton.Location = New Point(502, 496)
        Me.stopButton.Size = New Size(91, 28)
        Me.stopButton.TabIndex = 6
        Me.Controls.Add(Me.stopButton)

        Me.statusText = New TextBox()
        Me.statusText.Name = "statusText"
        Me.statusText.AccessibleName = "Validation and fit status"
        Me.statusText.Location = New Point(12, 395)
        Me.statusText.Size = New Size(588, 90)
        Me.statusText.TabIndex = 1
        Me.statusText.Multiline = True
        Me.statusText.ReadOnly = True
        Me.statusText.ScrollBars = ScrollBars.Vertical
        Me.Controls.Add(Me.statusText)
        Me.Controls.Add(Me.tabs)
        Me.AcceptButton = Me.runButton
        Me.CancelButton = Me.stopButton
        Me.AutoScaleDimensions = New SizeF(7.0!, 15.0!)
        Me.AutoScaleMode = AutoScaleMode.Font
        Me.ClientSize = New Size(612, 536)
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "UiPcoa"
        Me.Text = "Principal Coordinates Analysis (PCoA)"
        Me.ResumeLayout(False)
        Me.PerformLayout()
    End Sub

    Private tabs As TabControl
    Private WithEvents statusText As TextBox
    Private sourcePage As TabPage
    Private inputRangeLabel As Label
    Private WithEvents inputRange As Excel2007RefEdit
    Private modeChoiceLabel As Label
    Private WithEvents modeChoice As ComboBox
    Private layoutChoiceLabel As Label
    Private WithEvents layoutChoice As ComboBox
    Private labelRangeLabel As Label
    Private WithEvents labelRange As Excel2007RefEdit
    Private weightRangeLabel As Label
    Private WithEvents weightRange As Excel2007RefEdit
    Private descriptorRangeLabel As Label
    Private WithEvents descriptorRange As Excel2007RefEdit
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
    Private destinationChoiceLabel As Label
    Private WithEvents destinationChoice As ComboBox
    Private outputRangeLabel As Label
    Private WithEvents outputRange As Excel2007RefEdit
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
End Class
