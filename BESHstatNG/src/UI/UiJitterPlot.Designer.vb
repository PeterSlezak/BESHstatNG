Option Explicit On
Option Strict On

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Friend Class UiJitterPlot
    Inherits Windows.Forms.Form

    <Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(UiJitterPlot))
        Me.ReportTabs = New System.Windows.Forms.TabControl()
        Me.DataTab = New System.Windows.Forms.TabPage()
        Me.InputBox = New System.Windows.Forms.GroupBox()
        Me.GroupByColumn = New System.Windows.Forms.RadioButton()
        Me.GroupById = New System.Windows.Forms.RadioButton()
        Me.GroupIdsLabel = New System.Windows.Forms.Label()
        Me.GroupIds = New BESHStatNG.Excel2007RefEdit()
        Me.MeasurementsLabel = New System.Windows.Forms.Label()
        Me.Measurements = New BESHStatNG.Excel2007RefEdit()
        Me.HeadingsLabel = New System.Windows.Forms.Label()
        Me.Headings = New System.Windows.Forms.ComboBox()
        Me.DestinationBox = New System.Windows.Forms.GroupBox()
        Me.NewSheet = New System.Windows.Forms.RadioButton()
        Me.NewBook = New System.Windows.Forms.RadioButton()
        Me.ExistingSheet = New System.Windows.Forms.RadioButton()
        Me.OutputRange = New BESHStatNG.Excel2007RefEdit()
        Me.OptionsTab = New System.Windows.Forms.TabPage()
        Me.LayoutLabel = New System.Windows.Forms.Label()
        Me.LayoutChoice = New System.Windows.Forms.ComboBox()
        Me.Hint = New System.Windows.Forms.Label()
        Me.OrientationLabel = New System.Windows.Forms.Label()
        Me.Orientation = New System.Windows.Forms.ComboBox()
        Me.SpreadLabel = New System.Windows.Forms.Label()
        Me.Spread = New System.Windows.Forms.TextBox()
        Me.MarkerLabel = New System.Windows.Forms.Label()
        Me.MarkerSize = New System.Windows.Forms.NumericUpDown()
        Me.PaletteLabel = New System.Windows.Forms.Label()
        Me.Palette = New System.Windows.Forms.ComboBox()
        Me.TitleLabel = New System.Windows.Forms.Label()
        Me.ChartTitle = New System.Windows.Forms.TextBox()
        Me.WidthLabel = New System.Windows.Forms.Label()
        Me.ChartWidth = New System.Windows.Forms.NumericUpDown()
        Me.HeightLabel = New System.Windows.Forms.Label()
        Me.ChartHeight = New System.Windows.Forms.NumericUpDown()
        Me.Grid = New System.Windows.Forms.CheckBox()
        Me.Counts = New System.Windows.Forms.CheckBox()
        Me.TablesOnly = New System.Windows.Forms.CheckBox()
        Me.ComputeButton = New System.Windows.Forms.Button()
        Me.ResetButton = New System.Windows.Forms.Button()
        Me.HelpButtonControl = New System.Windows.Forms.Button()
        Me.ReportTabs.SuspendLayout()
        Me.DataTab.SuspendLayout()
        Me.InputBox.SuspendLayout()
        Me.DestinationBox.SuspendLayout()
        Me.OptionsTab.SuspendLayout()
        CType(Me.MarkerSize, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.ChartWidth, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.ChartHeight, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'ReportTabs
        '
        Me.ReportTabs.Controls.Add(Me.DataTab)
        Me.ReportTabs.Controls.Add(Me.OptionsTab)
        Me.ReportTabs.Location = New System.Drawing.Point(14, 13)
        Me.ReportTabs.Name = "ReportTabs"
        Me.ReportTabs.SelectedIndex = 0
        Me.ReportTabs.Size = New System.Drawing.Size(608, 459)
        Me.ReportTabs.TabIndex = 0
        '
        'DataTab
        '
        Me.DataTab.Controls.Add(Me.InputBox)
        Me.DataTab.Controls.Add(Me.DestinationBox)
        Me.DataTab.Location = New System.Drawing.Point(4, 25)
        Me.DataTab.Name = "DataTab"
        Me.DataTab.Size = New System.Drawing.Size(600, 430)
        Me.DataTab.TabIndex = 0
        Me.DataTab.Text = "Data"
        Me.DataTab.UseVisualStyleBackColor = True
        '
        'InputBox
        '
        Me.InputBox.Controls.Add(Me.GroupByColumn)
        Me.InputBox.Controls.Add(Me.GroupById)
        Me.InputBox.Controls.Add(Me.GroupIdsLabel)
        Me.InputBox.Controls.Add(Me.GroupIds)
        Me.InputBox.Controls.Add(Me.MeasurementsLabel)
        Me.InputBox.Controls.Add(Me.Measurements)
        Me.InputBox.Controls.Add(Me.HeadingsLabel)
        Me.InputBox.Controls.Add(Me.Headings)
        Me.InputBox.Location = New System.Drawing.Point(11, 11)
        Me.InputBox.Name = "InputBox"
        Me.InputBox.Size = New System.Drawing.Size(574, 187)
        Me.InputBox.TabIndex = 0
        Me.InputBox.TabStop = False
        Me.InputBox.Text = "Input"
        '
        'GroupByColumn
        '
        Me.GroupByColumn.Location = New System.Drawing.Point(15, 26)
        Me.GroupByColumn.Name = "GroupByColumn"
        Me.GroupByColumn.Size = New System.Drawing.Size(257, 26)
        Me.GroupByColumn.TabIndex = 0
        Me.GroupByColumn.Text = "Group by Column"
        Me.GroupByColumn.UseVisualStyleBackColor = True
        '
        'GroupById
        '
        Me.GroupById.Location = New System.Drawing.Point(279, 26)
        Me.GroupById.Name = "GroupById"
        Me.GroupById.Size = New System.Drawing.Size(277, 26)
        Me.GroupById.TabIndex = 1
        Me.GroupById.Text = "Group by ID"
        Me.GroupById.UseVisualStyleBackColor = True
        '
        'GroupIdsLabel
        '
        Me.GroupIdsLabel.Location = New System.Drawing.Point(15, 64)
        Me.GroupIdsLabel.Name = "GroupIdsLabel"
        Me.GroupIdsLabel.Size = New System.Drawing.Size(208, 25)
        Me.GroupIdsLabel.TabIndex = 2
        Me.GroupIdsLabel.Text = "Group IDs"
        '
        'GroupIds
        '
        Me.GroupIds.AccessibleName = "Group IDs"
        Me.GroupIds.Address = ""
        Me.GroupIds.BackColor = System.Drawing.Color.Transparent
        Me.GroupIds.ExcelConnector = Nothing
        Me.GroupIds.ImageMaximized = CType(resources.GetObject("GroupIds.ImageMaximized"), System.Drawing.Image)
        Me.GroupIds.ImageMinimized = CType(resources.GetObject("GroupIds.ImageMinimized"), System.Drawing.Image)
        Me.GroupIds.Location = New System.Drawing.Point(231, 58)
        Me.GroupIds.Margin = New System.Windows.Forms.Padding(5, 4, 5, 4)
        Me.GroupIds.Name = "GroupIds"
        Me.GroupIds.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.GroupIds.Size = New System.Drawing.Size(327, 33)
        Me.GroupIds.TabIndex = 3
        '
        'MeasurementsLabel
        '
        Me.MeasurementsLabel.Location = New System.Drawing.Point(15, 103)
        Me.MeasurementsLabel.Name = "MeasurementsLabel"
        Me.MeasurementsLabel.Size = New System.Drawing.Size(208, 25)
        Me.MeasurementsLabel.TabIndex = 4
        Me.MeasurementsLabel.Text = "Measurements"
        '
        'Measurements
        '
        Me.Measurements.AccessibleName = "Measurements"
        Me.Measurements.Address = ""
        Me.Measurements.BackColor = System.Drawing.Color.Transparent
        Me.Measurements.ExcelConnector = Nothing
        Me.Measurements.ImageMaximized = CType(resources.GetObject("Measurements.ImageMaximized"), System.Drawing.Image)
        Me.Measurements.ImageMinimized = CType(resources.GetObject("Measurements.ImageMinimized"), System.Drawing.Image)
        Me.Measurements.Location = New System.Drawing.Point(231, 97)
        Me.Measurements.Margin = New System.Windows.Forms.Padding(5, 4, 5, 4)
        Me.Measurements.Name = "Measurements"
        Me.Measurements.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Measurements.Size = New System.Drawing.Size(327, 33)
        Me.Measurements.TabIndex = 5
        '
        'HeadingsLabel
        '
        Me.HeadingsLabel.Location = New System.Drawing.Point(15, 146)
        Me.HeadingsLabel.Name = "HeadingsLabel"
        Me.HeadingsLabel.Size = New System.Drawing.Size(208, 25)
        Me.HeadingsLabel.TabIndex = 6
        Me.HeadingsLabel.Text = "Headings"
        '
        'Headings
        '
        Me.Headings.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.Headings.Location = New System.Drawing.Point(231, 141)
        Me.Headings.Name = "Headings"
        Me.Headings.Size = New System.Drawing.Size(310, 24)
        Me.Headings.TabIndex = 7
        '
        'DestinationBox
        '
        Me.DestinationBox.Controls.Add(Me.NewSheet)
        Me.DestinationBox.Controls.Add(Me.NewBook)
        Me.DestinationBox.Controls.Add(Me.ExistingSheet)
        Me.DestinationBox.Controls.Add(Me.OutputRange)
        Me.DestinationBox.Location = New System.Drawing.Point(11, 211)
        Me.DestinationBox.Name = "DestinationBox"
        Me.DestinationBox.Size = New System.Drawing.Size(574, 139)
        Me.DestinationBox.TabIndex = 1
        Me.DestinationBox.TabStop = False
        Me.DestinationBox.Text = "Output"
        '
        'NewSheet
        '
        Me.NewSheet.Checked = True
        Me.NewSheet.Location = New System.Drawing.Point(15, 60)
        Me.NewSheet.Name = "NewSheet"
        Me.NewSheet.Size = New System.Drawing.Size(206, 26)
        Me.NewSheet.TabIndex = 0
        Me.NewSheet.TabStop = True
        Me.NewSheet.Text = "New Worksheet"
        Me.NewSheet.UseVisualStyleBackColor = True
        '
        'NewBook
        '
        Me.NewBook.Location = New System.Drawing.Point(15, 92)
        Me.NewBook.Name = "NewBook"
        Me.NewBook.Size = New System.Drawing.Size(206, 26)
        Me.NewBook.TabIndex = 1
        Me.NewBook.Text = "New Workbook"
        Me.NewBook.UseVisualStyleBackColor = True
        '
        'ExistingSheet
        '
        Me.ExistingSheet.Location = New System.Drawing.Point(15, 28)
        Me.ExistingSheet.Name = "ExistingSheet"
        Me.ExistingSheet.Size = New System.Drawing.Size(206, 26)
        Me.ExistingSheet.TabIndex = 2
        Me.ExistingSheet.Text = "Output Range"
        Me.ExistingSheet.UseVisualStyleBackColor = True
        '
        'OutputRange
        '
        Me.OutputRange.AccessibleName = "Selected range"
        Me.OutputRange.Address = ""
        Me.OutputRange.BackColor = System.Drawing.Color.Transparent
        Me.OutputRange.ExcelConnector = Nothing
        Me.OutputRange.ImageMaximized = CType(resources.GetObject("OutputRange.ImageMaximized"), System.Drawing.Image)
        Me.OutputRange.ImageMinimized = CType(resources.GetObject("OutputRange.ImageMinimized"), System.Drawing.Image)
        Me.OutputRange.Location = New System.Drawing.Point(231, 22)
        Me.OutputRange.Margin = New System.Windows.Forms.Padding(5, 4, 5, 4)
        Me.OutputRange.Name = "OutputRange"
        Me.OutputRange.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.OutputRange.Size = New System.Drawing.Size(327, 33)
        Me.OutputRange.TabIndex = 3
        '
        'OptionsTab
        '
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
        Me.OptionsTab.Location = New System.Drawing.Point(4, 25)
        Me.OptionsTab.Name = "OptionsTab"
        Me.OptionsTab.Size = New System.Drawing.Size(600, 430)
        Me.OptionsTab.TabIndex = 1
        Me.OptionsTab.Text = "Options"
        Me.OptionsTab.UseVisualStyleBackColor = True
        '
        'LayoutLabel
        '
        Me.LayoutLabel.Location = New System.Drawing.Point(15, 18)
        Me.LayoutLabel.Name = "LayoutLabel"
        Me.LayoutLabel.Size = New System.Drawing.Size(210, 25)
        Me.LayoutLabel.TabIndex = 0
        Me.LayoutLabel.Text = "Layout"
        '
        'LayoutChoice
        '
        Me.LayoutChoice.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.LayoutChoice.Location = New System.Drawing.Point(231, 13)
        Me.LayoutChoice.Name = "LayoutChoice"
        Me.LayoutChoice.Size = New System.Drawing.Size(310, 24)
        Me.LayoutChoice.TabIndex = 1
        '
        'Hint
        '
        Me.Hint.Location = New System.Drawing.Point(15, 51)
        Me.Hint.Name = "Hint"
        Me.Hint.Size = New System.Drawing.Size(555, 47)
        Me.Hint.TabIndex = 2
        Me.Hint.Text = "Jitter spreads all points. Centered stacks spreads exact ties. Spread moves point" &
    "s along the group axis only."
        '
        'OrientationLabel
        '
        Me.OrientationLabel.Location = New System.Drawing.Point(15, 110)
        Me.OrientationLabel.Name = "OrientationLabel"
        Me.OrientationLabel.Size = New System.Drawing.Size(210, 25)
        Me.OrientationLabel.TabIndex = 3
        Me.OrientationLabel.Text = "Orientation"
        '
        'Orientation
        '
        Me.Orientation.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.Orientation.Location = New System.Drawing.Point(231, 105)
        Me.Orientation.Name = "Orientation"
        Me.Orientation.Size = New System.Drawing.Size(310, 24)
        Me.Orientation.TabIndex = 4
        '
        'SpreadLabel
        '
        Me.SpreadLabel.Location = New System.Drawing.Point(15, 146)
        Me.SpreadLabel.Name = "SpreadLabel"
        Me.SpreadLabel.Size = New System.Drawing.Size(210, 25)
        Me.SpreadLabel.TabIndex = 5
        Me.SpreadLabel.Text = "Spread (0–0.45)"
        '
        'Spread
        '
        Me.Spread.Location = New System.Drawing.Point(231, 141)
        Me.Spread.Name = "Spread"
        Me.Spread.Size = New System.Drawing.Size(106, 22)
        Me.Spread.TabIndex = 6
        '
        'MarkerLabel
        '
        Me.MarkerLabel.Location = New System.Drawing.Point(15, 182)
        Me.MarkerLabel.Name = "MarkerLabel"
        Me.MarkerLabel.Size = New System.Drawing.Size(210, 25)
        Me.MarkerLabel.TabIndex = 7
        Me.MarkerLabel.Text = "Marker size (pt)"
        '
        'MarkerSize
        '
        Me.MarkerSize.Location = New System.Drawing.Point(231, 177)
        Me.MarkerSize.Maximum = New Decimal(New Integer() {12, 0, 0, 0})
        Me.MarkerSize.Minimum = New Decimal(New Integer() {2, 0, 0, 0})
        Me.MarkerSize.Name = "MarkerSize"
        Me.MarkerSize.Size = New System.Drawing.Size(89, 22)
        Me.MarkerSize.TabIndex = 8
        Me.MarkerSize.Value = New Decimal(New Integer() {5, 0, 0, 0})
        '
        'PaletteLabel
        '
        Me.PaletteLabel.Location = New System.Drawing.Point(15, 219)
        Me.PaletteLabel.Name = "PaletteLabel"
        Me.PaletteLabel.Size = New System.Drawing.Size(210, 25)
        Me.PaletteLabel.TabIndex = 9
        Me.PaletteLabel.Text = "Group palette"
        '
        'Palette
        '
        Me.Palette.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.Palette.Location = New System.Drawing.Point(231, 213)
        Me.Palette.Name = "Palette"
        Me.Palette.Size = New System.Drawing.Size(310, 24)
        Me.Palette.TabIndex = 10
        '
        'TitleLabel
        '
        Me.TitleLabel.Location = New System.Drawing.Point(15, 255)
        Me.TitleLabel.Name = "TitleLabel"
        Me.TitleLabel.Size = New System.Drawing.Size(210, 25)
        Me.TitleLabel.TabIndex = 11
        Me.TitleLabel.Text = "Chart title"
        '
        'ChartTitle
        '
        Me.ChartTitle.Location = New System.Drawing.Point(231, 250)
        Me.ChartTitle.MaxLength = 200
        Me.ChartTitle.Name = "ChartTitle"
        Me.ChartTitle.Size = New System.Drawing.Size(326, 22)
        Me.ChartTitle.TabIndex = 12
        '
        'WidthLabel
        '
        Me.WidthLabel.Location = New System.Drawing.Point(15, 291)
        Me.WidthLabel.Name = "WidthLabel"
        Me.WidthLabel.Size = New System.Drawing.Size(117, 25)
        Me.WidthLabel.TabIndex = 13
        Me.WidthLabel.Text = "Width (pt)"
        '
        'ChartWidth
        '
        Me.ChartWidth.Location = New System.Drawing.Point(135, 286)
        Me.ChartWidth.Maximum = New Decimal(New Integer() {1200, 0, 0, 0})
        Me.ChartWidth.Minimum = New Decimal(New Integer() {320, 0, 0, 0})
        Me.ChartWidth.Name = "ChartWidth"
        Me.ChartWidth.Size = New System.Drawing.Size(89, 22)
        Me.ChartWidth.TabIndex = 14
        Me.ChartWidth.Value = New Decimal(New Integer() {720, 0, 0, 0})
        '
        'HeightLabel
        '
        Me.HeightLabel.Location = New System.Drawing.Point(256, 291)
        Me.HeightLabel.Name = "HeightLabel"
        Me.HeightLabel.Size = New System.Drawing.Size(123, 25)
        Me.HeightLabel.TabIndex = 15
        Me.HeightLabel.Text = "Height (pt)"
        '
        'ChartHeight
        '
        Me.ChartHeight.Location = New System.Drawing.Point(387, 286)
        Me.ChartHeight.Maximum = New Decimal(New Integer() {900, 0, 0, 0})
        Me.ChartHeight.Minimum = New Decimal(New Integer() {240, 0, 0, 0})
        Me.ChartHeight.Name = "ChartHeight"
        Me.ChartHeight.Size = New System.Drawing.Size(89, 22)
        Me.ChartHeight.TabIndex = 16
        Me.ChartHeight.Value = New Decimal(New Integer() {440, 0, 0, 0})
        '
        'Grid
        '
        Me.Grid.Location = New System.Drawing.Point(15, 326)
        Me.Grid.Name = "Grid"
        Me.Grid.Size = New System.Drawing.Size(263, 27)
        Me.Grid.TabIndex = 17
        Me.Grid.Text = "Measurement gridlines"
        Me.Grid.UseVisualStyleBackColor = True
        '
        'Counts
        '
        Me.Counts.Location = New System.Drawing.Point(288, 326)
        Me.Counts.Name = "Counts"
        Me.Counts.Size = New System.Drawing.Size(272, 27)
        Me.Counts.TabIndex = 18
        Me.Counts.Text = "Show sample sizes"
        Me.Counts.UseVisualStyleBackColor = True
        '
        'TablesOnly
        '
        Me.TablesOnly.Location = New System.Drawing.Point(15, 364)
        Me.TablesOnly.Name = "TablesOnly"
        Me.TablesOnly.Size = New System.Drawing.Size(263, 27)
        Me.TablesOnly.TabIndex = 19
        Me.TablesOnly.Text = "Tables only"
        Me.TablesOnly.UseVisualStyleBackColor = True
        '
        'ComputeButton
        '
        Me.ComputeButton.Location = New System.Drawing.Point(502, 484)
        Me.ComputeButton.Name = "ComputeButton"
        Me.ComputeButton.Size = New System.Drawing.Size(120, 31)
        Me.ComputeButton.TabIndex = 1
        Me.ComputeButton.Text = "Compute"
        Me.ComputeButton.UseVisualStyleBackColor = True
        '
        'ResetButton
        '
        Me.ResetButton.Location = New System.Drawing.Point(243, 484)
        Me.ResetButton.Name = "ResetButton"
        Me.ResetButton.Size = New System.Drawing.Size(120, 31)
        Me.ResetButton.TabIndex = 2
        Me.ResetButton.Text = "Reset"
        Me.ResetButton.UseVisualStyleBackColor = True
        '
        'HelpButtonControl
        '
        Me.HelpButtonControl.Location = New System.Drawing.Point(373, 484)
        Me.HelpButtonControl.Name = "HelpButtonControl"
        Me.HelpButtonControl.Size = New System.Drawing.Size(120, 31)
        Me.HelpButtonControl.TabIndex = 3
        Me.HelpButtonControl.Text = "Help"
        Me.HelpButtonControl.UseVisualStyleBackColor = True
        '
        'UiJitterPlot
        '
        Me.AcceptButton = Me.ComputeButton
        Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 16.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(635, 528)
        Me.Controls.Add(Me.ReportTabs)
        Me.Controls.Add(Me.ComputeButton)
        Me.Controls.Add(Me.ResetButton)
        Me.Controls.Add(Me.HelpButtonControl)
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "UiJitterPlot"
        Me.Text = "Jitter Plot"
        Me.ReportTabs.ResumeLayout(False)
        Me.DataTab.ResumeLayout(False)
        Me.InputBox.ResumeLayout(False)
        Me.DestinationBox.ResumeLayout(False)
        Me.OptionsTab.ResumeLayout(False)
        Me.OptionsTab.PerformLayout()
        CType(Me.MarkerSize, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.ChartWidth, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.ChartHeight, System.ComponentModel.ISupportInitialize).EndInit()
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
