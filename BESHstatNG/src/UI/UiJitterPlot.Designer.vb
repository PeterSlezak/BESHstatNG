Option Explicit On
Option Strict On

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Friend Class UiJitterPlot
    Inherits Windows.Forms.Form

    <Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Dim resources As New ComponentModel.ComponentResourceManager(GetType(UiJitterPlot))
        Me.ReportTabs = New Windows.Forms.TabControl()
        Me.DataTab = New Windows.Forms.TabPage()
        Me.OptionsTab = New Windows.Forms.TabPage()
        Me.InputBox = New Windows.Forms.GroupBox()
        Me.GroupByColumn = New Windows.Forms.RadioButton()
        Me.GroupById = New Windows.Forms.RadioButton()
        Me.GroupIdsLabel = New Windows.Forms.Label()
        Me.GroupIds = New Global.BESHStatNG.Excel2007RefEdit()
        Me.MeasurementsLabel = New Windows.Forms.Label()
        Me.Measurements = New Global.BESHStatNG.Excel2007RefEdit()
        Me.HeadingsLabel = New Windows.Forms.Label()
        Me.Headings = New Windows.Forms.ComboBox()
        Me.DestinationBox = New Windows.Forms.GroupBox()
        Me.NewSheet = New Windows.Forms.RadioButton()
        Me.NewBook = New Windows.Forms.RadioButton()
        Me.ExistingSheet = New Windows.Forms.RadioButton()
        Me.OutputRange = New Global.BESHStatNG.Excel2007RefEdit()
        Me.LayoutLabel = New Windows.Forms.Label()
        Me.LayoutChoice = New Windows.Forms.ComboBox()
        Me.Hint = New Windows.Forms.Label()
        Me.OrientationLabel = New Windows.Forms.Label()
        Me.Orientation = New Windows.Forms.ComboBox()
        Me.SpreadLabel = New Windows.Forms.Label()
        Me.Spread = New Windows.Forms.TextBox()
        Me.MarkerLabel = New Windows.Forms.Label()
        Me.MarkerSize = New Windows.Forms.NumericUpDown()
        Me.PaletteLabel = New Windows.Forms.Label()
        Me.Palette = New Windows.Forms.ComboBox()
        Me.TitleLabel = New Windows.Forms.Label()
        Me.ChartTitle = New Windows.Forms.TextBox()
        Me.WidthLabel = New Windows.Forms.Label()
        Me.ChartWidth = New Windows.Forms.NumericUpDown()
        Me.HeightLabel = New Windows.Forms.Label()
        Me.ChartHeight = New Windows.Forms.NumericUpDown()
        Me.Grid = New Windows.Forms.CheckBox()
        Me.Counts = New Windows.Forms.CheckBox()
        Me.TablesOnly = New Windows.Forms.CheckBox()
        Me.ComputeButton = New Windows.Forms.Button()
        Me.ResetButton = New Windows.Forms.Button()
        Me.HelpButtonControl = New Windows.Forms.Button()
        Me.ReportTabs.SuspendLayout()
        Me.DataTab.SuspendLayout()
        Me.OptionsTab.SuspendLayout()
        Me.InputBox.SuspendLayout()
        Me.DestinationBox.SuspendLayout()
        CType(Me.MarkerSize, ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.ChartWidth, ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.ChartHeight, ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()

        Me.ReportTabs.Controls.Add(Me.DataTab)
        Me.ReportTabs.Controls.Add(Me.OptionsTab)
        Me.ReportTabs.Location = New Drawing.Point(12, 12)
        Me.ReportTabs.Name = "ReportTabs"
        Me.ReportTabs.Size = New Drawing.Size(532, 430)
        Me.ReportTabs.TabIndex = 0
        Me.ReportTabs.SelectedIndex = 0

        Me.DataTab.Controls.Add(Me.InputBox)
        Me.DataTab.Controls.Add(Me.DestinationBox)
        Me.DataTab.Location = New Drawing.Point(4, 22)
        Me.DataTab.Name = "DataTab"
        Me.DataTab.Size = New Drawing.Size(524, 404)
        Me.DataTab.TabIndex = 0
        Me.DataTab.Text = resources.GetString("DataTab")
        Me.DataTab.UseVisualStyleBackColor = True

        Me.OptionsTab.Controls.Add(Me.LayoutLabel)
        Me.OptionsTab.Controls.Add(Me.LayoutChoice)
        Me.OptionsTab.Controls.Add(Me.Hint)
        Me.OptionsTab.Controls.Add(Me.OrientationLabel)
        Me.OptionsTab.Controls.Add(Me.Orientation)
        Me.OptionsTab.Controls.Add(Me.SpreadLabel)
        Me.OptionsTab.Controls.Add(Me.Spread)
        Me.OptionsTab.Controls.Add(Me.MarkerLabel)
        Me.OptionsTab.Controls.Add(Me.MarkerSize)
        Me.OptionsTab.Controls.Add(Me.PaletteLabel)
        Me.OptionsTab.Controls.Add(Me.Palette)
        Me.OptionsTab.Controls.Add(Me.TitleLabel)
        Me.OptionsTab.Controls.Add(Me.ChartTitle)
        Me.OptionsTab.Controls.Add(Me.WidthLabel)
        Me.OptionsTab.Controls.Add(Me.ChartWidth)
        Me.OptionsTab.Controls.Add(Me.HeightLabel)
        Me.OptionsTab.Controls.Add(Me.ChartHeight)
        Me.OptionsTab.Controls.Add(Me.Grid)
        Me.OptionsTab.Controls.Add(Me.Counts)
        Me.OptionsTab.Controls.Add(Me.TablesOnly)
        Me.OptionsTab.Location = New Drawing.Point(4, 22)
        Me.OptionsTab.Name = "OptionsTab"
        Me.OptionsTab.Size = New Drawing.Size(524, 404)
        Me.OptionsTab.TabIndex = 1
        Me.OptionsTab.Text = resources.GetString("OptionsTab")
        Me.OptionsTab.UseVisualStyleBackColor = True

        Me.InputBox.Controls.Add(Me.GroupByColumn)
        Me.InputBox.Controls.Add(Me.GroupById)
        Me.InputBox.Controls.Add(Me.GroupIdsLabel)
        Me.InputBox.Controls.Add(Me.GroupIds)
        Me.InputBox.Controls.Add(Me.MeasurementsLabel)
        Me.InputBox.Controls.Add(Me.Measurements)
        Me.InputBox.Controls.Add(Me.HeadingsLabel)
        Me.InputBox.Controls.Add(Me.Headings)
        Me.InputBox.Location = New Drawing.Point(10, 10)
        Me.InputBox.Name = "InputBox"
        Me.InputBox.Size = New Drawing.Size(502, 175)
        Me.InputBox.TabIndex = 0
        Me.InputBox.Text = resources.GetString("InputBox")
        Me.InputBox.TabStop = False

        Me.GroupByColumn.Location = New Drawing.Point(13, 24)
        Me.GroupByColumn.Name = "GroupByColumn"
        Me.GroupByColumn.Size = New Drawing.Size(225, 24)
        Me.GroupByColumn.TabIndex = 0
        Me.GroupByColumn.Text = resources.GetString("Columns")
        Me.GroupByColumn.UseVisualStyleBackColor = True

        Me.GroupById.Location = New Drawing.Point(244, 24)
        Me.GroupById.Name = "GroupById"
        Me.GroupById.Size = New Drawing.Size(242, 24)
        Me.GroupById.TabIndex = 1
        Me.GroupById.Text = resources.GetString("Ids")
        Me.GroupById.UseVisualStyleBackColor = True

        Me.GroupIdsLabel.Location = New Drawing.Point(13, 60)
        Me.GroupIdsLabel.Name = "GroupIdsLabel"
        Me.GroupIdsLabel.Size = New Drawing.Size(182, 23)
        Me.GroupIdsLabel.TabIndex = 2
        Me.GroupIdsLabel.Text = resources.GetString("GroupIdsLabel")

        Me.GroupIds.Location = New Drawing.Point(202, 54)
        Me.GroupIds.Name = "GroupIds"
        Me.GroupIds.Size = New Drawing.Size(286, 31)
        Me.GroupIds.TabIndex = 3
        Me.GroupIds.AccessibleName = resources.GetString("GroupIdsLabel")

        Me.MeasurementsLabel.Location = New Drawing.Point(13, 97)
        Me.MeasurementsLabel.Name = "MeasurementsLabel"
        Me.MeasurementsLabel.Size = New Drawing.Size(182, 23)
        Me.MeasurementsLabel.TabIndex = 4
        Me.MeasurementsLabel.Text = resources.GetString("MeasurementsLabel")

        Me.Measurements.Location = New Drawing.Point(202, 91)
        Me.Measurements.Name = "Measurements"
        Me.Measurements.Size = New Drawing.Size(286, 31)
        Me.Measurements.TabIndex = 5
        Me.Measurements.AccessibleName = resources.GetString("MeasurementsLabel")

        Me.HeadingsLabel.Location = New Drawing.Point(13, 137)
        Me.HeadingsLabel.Name = "HeadingsLabel"
        Me.HeadingsLabel.Size = New Drawing.Size(182, 23)
        Me.HeadingsLabel.TabIndex = 6
        Me.HeadingsLabel.Text = resources.GetString("HeadingsLabel")

        Me.Headings.Location = New Drawing.Point(202, 132)
        Me.Headings.Name = "Headings"
        Me.Headings.Size = New Drawing.Size(272, 24)
        Me.Headings.TabIndex = 7
        Me.Headings.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList

        Me.DestinationBox.Controls.Add(Me.NewSheet)
        Me.DestinationBox.Controls.Add(Me.NewBook)
        Me.DestinationBox.Controls.Add(Me.ExistingSheet)
        Me.DestinationBox.Controls.Add(Me.OutputRange)
        Me.DestinationBox.Location = New Drawing.Point(10, 198)
        Me.DestinationBox.Name = "DestinationBox"
        Me.DestinationBox.Size = New Drawing.Size(502, 130)
        Me.DestinationBox.TabIndex = 1
        Me.DestinationBox.Text = resources.GetString("DestinationBox")
        Me.DestinationBox.TabStop = False

        Me.NewSheet.Location = New Drawing.Point(13, 23)
        Me.NewSheet.Name = "NewSheet"
        Me.NewSheet.Size = New Drawing.Size(180, 24)
        Me.NewSheet.TabIndex = 0
        Me.NewSheet.Text = resources.GetString("NewSheet")
        Me.NewSheet.UseVisualStyleBackColor = True

        Me.NewBook.Location = New Drawing.Point(13, 56)
        Me.NewBook.Name = "NewBook"
        Me.NewBook.Size = New Drawing.Size(180, 24)
        Me.NewBook.TabIndex = 1
        Me.NewBook.Text = resources.GetString("NewBook")
        Me.NewBook.UseVisualStyleBackColor = True

        Me.ExistingSheet.Location = New Drawing.Point(13, 89)
        Me.ExistingSheet.Name = "ExistingSheet"
        Me.ExistingSheet.Size = New Drawing.Size(180, 24)
        Me.ExistingSheet.TabIndex = 2
        Me.ExistingSheet.Text = resources.GetString("ExistingSheet")
        Me.ExistingSheet.UseVisualStyleBackColor = True

        Me.OutputRange.Location = New Drawing.Point(202, 86)
        Me.OutputRange.Name = "OutputRange"
        Me.OutputRange.Size = New Drawing.Size(286, 31)
        Me.OutputRange.TabIndex = 3
        Me.OutputRange.AccessibleName = resources.GetString("ExistingSheet")

        Me.LayoutLabel.Location = New Drawing.Point(13, 17)
        Me.LayoutLabel.Name = "LayoutLabel"
        Me.LayoutLabel.Size = New Drawing.Size(184, 23)
        Me.LayoutLabel.TabIndex = 0
        Me.LayoutLabel.Text = resources.GetString("LayoutLabel")

        Me.LayoutChoice.Location = New Drawing.Point(202, 12)
        Me.LayoutChoice.Name = "LayoutChoice"
        Me.LayoutChoice.Size = New Drawing.Size(272, 24)
        Me.LayoutChoice.TabIndex = 1
        Me.LayoutChoice.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList

        Me.Hint.Location = New Drawing.Point(13, 48)
        Me.Hint.Name = "Hint"
        Me.Hint.Size = New Drawing.Size(486, 44)
        Me.Hint.TabIndex = 2
        Me.Hint.Text = resources.GetString("Hint")

        Me.OrientationLabel.Location = New Drawing.Point(13, 103)
        Me.OrientationLabel.Name = "OrientationLabel"
        Me.OrientationLabel.Size = New Drawing.Size(184, 23)
        Me.OrientationLabel.TabIndex = 3
        Me.OrientationLabel.Text = resources.GetString("OrientationLabel")

        Me.Orientation.Location = New Drawing.Point(202, 98)
        Me.Orientation.Name = "Orientation"
        Me.Orientation.Size = New Drawing.Size(272, 24)
        Me.Orientation.TabIndex = 4
        Me.Orientation.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList

        Me.SpreadLabel.Location = New Drawing.Point(13, 137)
        Me.SpreadLabel.Name = "SpreadLabel"
        Me.SpreadLabel.Size = New Drawing.Size(184, 23)
        Me.SpreadLabel.TabIndex = 5
        Me.SpreadLabel.Text = resources.GetString("SpreadLabel")

        Me.Spread.Location = New Drawing.Point(202, 132)
        Me.Spread.Name = "Spread"
        Me.Spread.Size = New Drawing.Size(93, 24)
        Me.Spread.TabIndex = 6

        Me.MarkerLabel.Location = New Drawing.Point(13, 171)
        Me.MarkerLabel.Name = "MarkerLabel"
        Me.MarkerLabel.Size = New Drawing.Size(184, 23)
        Me.MarkerLabel.TabIndex = 7
        Me.MarkerLabel.Text = resources.GetString("MarkerLabel")

        Me.MarkerSize.Location = New Drawing.Point(202, 166)
        Me.MarkerSize.Name = "MarkerSize"
        Me.MarkerSize.Size = New Drawing.Size(78, 24)
        Me.MarkerSize.TabIndex = 8
        Me.MarkerSize.Minimum = 2D
        Me.MarkerSize.Maximum = 12D
        Me.MarkerSize.Value = 5D

        Me.PaletteLabel.Location = New Drawing.Point(13, 205)
        Me.PaletteLabel.Name = "PaletteLabel"
        Me.PaletteLabel.Size = New Drawing.Size(184, 23)
        Me.PaletteLabel.TabIndex = 9
        Me.PaletteLabel.Text = resources.GetString("PaletteLabel")

        Me.Palette.Location = New Drawing.Point(202, 200)
        Me.Palette.Name = "Palette"
        Me.Palette.Size = New Drawing.Size(272, 24)
        Me.Palette.TabIndex = 10
        Me.Palette.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList

        Me.TitleLabel.Location = New Drawing.Point(13, 239)
        Me.TitleLabel.Name = "TitleLabel"
        Me.TitleLabel.Size = New Drawing.Size(184, 23)
        Me.TitleLabel.TabIndex = 11
        Me.TitleLabel.Text = resources.GetString("TitleLabel")

        Me.ChartTitle.Location = New Drawing.Point(202, 234)
        Me.ChartTitle.Name = "ChartTitle"
        Me.ChartTitle.Size = New Drawing.Size(286, 24)
        Me.ChartTitle.TabIndex = 12
        Me.ChartTitle.MaxLength = 200

        Me.WidthLabel.Location = New Drawing.Point(13, 273)
        Me.WidthLabel.Name = "WidthLabel"
        Me.WidthLabel.Size = New Drawing.Size(102, 23)
        Me.WidthLabel.TabIndex = 13
        Me.WidthLabel.Text = resources.GetString("WidthLabel")

        Me.ChartWidth.Location = New Drawing.Point(118, 268)
        Me.ChartWidth.Name = "ChartWidth"
        Me.ChartWidth.Size = New Drawing.Size(78, 24)
        Me.ChartWidth.TabIndex = 14
        Me.ChartWidth.Minimum = 320D
        Me.ChartWidth.Maximum = 1200D
        Me.ChartWidth.Value = 720D

        Me.HeightLabel.Location = New Drawing.Point(224, 273)
        Me.HeightLabel.Name = "HeightLabel"
        Me.HeightLabel.Size = New Drawing.Size(108, 23)
        Me.HeightLabel.TabIndex = 15
        Me.HeightLabel.Text = resources.GetString("HeightLabel")

        Me.ChartHeight.Location = New Drawing.Point(339, 268)
        Me.ChartHeight.Name = "ChartHeight"
        Me.ChartHeight.Size = New Drawing.Size(78, 24)
        Me.ChartHeight.TabIndex = 16
        Me.ChartHeight.Minimum = 240D
        Me.ChartHeight.Maximum = 900D
        Me.ChartHeight.Value = 440D

        Me.Grid.Location = New Drawing.Point(13, 306)
        Me.Grid.Name = "Grid"
        Me.Grid.Size = New Drawing.Size(230, 25)
        Me.Grid.TabIndex = 17
        Me.Grid.Text = resources.GetString("Grid")
        Me.Grid.UseVisualStyleBackColor = True

        Me.Counts.Location = New Drawing.Point(252, 306)
        Me.Counts.Name = "Counts"
        Me.Counts.Size = New Drawing.Size(238, 25)
        Me.Counts.TabIndex = 18
        Me.Counts.Text = resources.GetString("Counts")
        Me.Counts.UseVisualStyleBackColor = True

        Me.TablesOnly.Location = New Drawing.Point(13, 341)
        Me.TablesOnly.Name = "TablesOnly"
        Me.TablesOnly.Size = New Drawing.Size(230, 25)
        Me.TablesOnly.TabIndex = 19
        Me.TablesOnly.Text = resources.GetString("TablesOnly")
        Me.TablesOnly.UseVisualStyleBackColor = True

        Me.ComputeButton.Location = New Drawing.Point(439, 454)
        Me.ComputeButton.Name = "ComputeButton"
        Me.ComputeButton.Size = New Drawing.Size(105, 29)
        Me.ComputeButton.TabIndex = 1
        Me.ComputeButton.Text = resources.GetString("ComputeButton")
        Me.ComputeButton.UseVisualStyleBackColor = True

        Me.ResetButton.Location = New Drawing.Point(213, 454)
        Me.ResetButton.Name = "ResetButton"
        Me.ResetButton.Size = New Drawing.Size(105, 29)
        Me.ResetButton.TabIndex = 2
        Me.ResetButton.Text = resources.GetString("ResetButton")
        Me.ResetButton.UseVisualStyleBackColor = True

        Me.HelpButtonControl.Location = New Drawing.Point(326, 454)
        Me.HelpButtonControl.Name = "HelpButtonControl"
        Me.HelpButtonControl.Size = New Drawing.Size(105, 29)
        Me.HelpButtonControl.TabIndex = 3
        Me.HelpButtonControl.Text = resources.GetString("HelpButtonControl")
        Me.HelpButtonControl.UseVisualStyleBackColor = True

        Me.AcceptButton = Me.ComputeButton
        Me.AutoScaleDimensions = New Drawing.SizeF(7.0!, 15.0!)
        Me.AutoScaleMode = Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New Drawing.Size(556, 495)
        Me.Controls.Add(Me.ReportTabs)
        Me.Controls.Add(Me.ComputeButton)
        Me.Controls.Add(Me.ResetButton)
        Me.Controls.Add(Me.HelpButtonControl)
        Me.FormBorderStyle = Windows.Forms.FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "UiJitterPlot"
        Me.Text = resources.GetString("Text")
        CType(Me.MarkerSize, ComponentModel.ISupportInitialize).EndInit()
        CType(Me.ChartWidth, ComponentModel.ISupportInitialize).EndInit()
        CType(Me.ChartHeight, ComponentModel.ISupportInitialize).EndInit()
        Me.DestinationBox.ResumeLayout(False)
        Me.DestinationBox.PerformLayout()
        Me.InputBox.ResumeLayout(False)
        Me.InputBox.PerformLayout()
        Me.OptionsTab.ResumeLayout(False)
        Me.OptionsTab.PerformLayout()
        Me.DataTab.ResumeLayout(False)
        Me.DataTab.PerformLayout()
        Me.ReportTabs.ResumeLayout(False)
        Me.ResumeLayout(False)
    End Sub

    Friend WithEvents ReportTabs As Windows.Forms.TabControl
    Friend WithEvents DataTab As Windows.Forms.TabPage
    Friend WithEvents OptionsTab As Windows.Forms.TabPage
    Friend WithEvents InputBox As Windows.Forms.GroupBox
    Friend WithEvents GroupByColumn As Windows.Forms.RadioButton
    Friend WithEvents GroupById As Windows.Forms.RadioButton
    Friend WithEvents GroupIdsLabel As Windows.Forms.Label
    Friend WithEvents GroupIds As Global.BESHStatNG.Excel2007RefEdit
    Friend WithEvents MeasurementsLabel As Windows.Forms.Label
    Friend WithEvents Measurements As Global.BESHStatNG.Excel2007RefEdit
    Friend WithEvents HeadingsLabel As Windows.Forms.Label
    Friend WithEvents Headings As Windows.Forms.ComboBox
    Friend WithEvents DestinationBox As Windows.Forms.GroupBox
    Friend WithEvents NewSheet As Windows.Forms.RadioButton
    Friend WithEvents NewBook As Windows.Forms.RadioButton
    Friend WithEvents ExistingSheet As Windows.Forms.RadioButton
    Friend WithEvents OutputRange As Global.BESHStatNG.Excel2007RefEdit
    Friend WithEvents LayoutLabel As Windows.Forms.Label
    Friend WithEvents LayoutChoice As Windows.Forms.ComboBox
    Friend WithEvents Hint As Windows.Forms.Label
    Friend WithEvents OrientationLabel As Windows.Forms.Label
    Friend WithEvents Orientation As Windows.Forms.ComboBox
    Friend WithEvents SpreadLabel As Windows.Forms.Label
    Friend WithEvents Spread As Windows.Forms.TextBox
    Friend WithEvents MarkerLabel As Windows.Forms.Label
    Friend WithEvents MarkerSize As Windows.Forms.NumericUpDown
    Friend WithEvents PaletteLabel As Windows.Forms.Label
    Friend WithEvents Palette As Windows.Forms.ComboBox
    Friend WithEvents TitleLabel As Windows.Forms.Label
    Friend WithEvents ChartTitle As Windows.Forms.TextBox
    Friend WithEvents WidthLabel As Windows.Forms.Label
    Friend WithEvents ChartWidth As Windows.Forms.NumericUpDown
    Friend WithEvents HeightLabel As Windows.Forms.Label
    Friend WithEvents ChartHeight As Windows.Forms.NumericUpDown
    Friend WithEvents Grid As Windows.Forms.CheckBox
    Friend WithEvents Counts As Windows.Forms.CheckBox
    Friend WithEvents TablesOnly As Windows.Forms.CheckBox
    Friend WithEvents ComputeButton As Windows.Forms.Button
    Friend WithEvents ResetButton As Windows.Forms.Button
    Friend WithEvents HelpButtonControl As Windows.Forms.Button
End Class
