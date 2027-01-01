Option Explicit On
Option Strict On

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Friend Class UiJitterPlot
    Inherits Windows.Forms.Form

    <Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Dim resources As New ComponentModel.ComponentResourceManager(GetType(UiJitterPlot))
        GroupingLabel = New Windows.Forms.Label()
        Grouping = New Windows.Forms.ComboBox()
        MeasurementsLabel = New Windows.Forms.Label()
        Measurements = New Global.BESHStatNG.Excel2007RefEdit()
        GroupIdsLabel = New Windows.Forms.Label()
        GroupIds = New Global.BESHStatNG.Excel2007RefEdit()
        HeadingsLabel = New Windows.Forms.Label()
        Headings = New Windows.Forms.ComboBox()
        LayoutLabel = New Windows.Forms.Label()
        LayoutChoice = New Windows.Forms.ComboBox()
        Hint = New Windows.Forms.Label()
        OrientationLabel = New Windows.Forms.Label()
        Orientation = New Windows.Forms.ComboBox()
        SpreadLabel = New Windows.Forms.Label()
        Spread = New Windows.Forms.TextBox()
        PaletteLabel = New Windows.Forms.Label()
        Palette = New Windows.Forms.ComboBox()
        MarkerLabel = New Windows.Forms.Label()
        MarkerSize = New Windows.Forms.NumericUpDown()
        TitleLabel = New Windows.Forms.Label()
        ChartTitle = New Windows.Forms.TextBox()
        WidthLabel = New Windows.Forms.Label()
        ChartWidth = New Windows.Forms.NumericUpDown()
        HeightLabel = New Windows.Forms.Label()
        ChartHeight = New Windows.Forms.NumericUpDown()
        Grid = New Windows.Forms.CheckBox()
        Counts = New Windows.Forms.CheckBox()
        DestinationBox = New Windows.Forms.GroupBox()
        ExistingSheet = New Windows.Forms.RadioButton()
        OutputRange = New Global.BESHStatNG.Excel2007RefEdit()
        NewSheet = New Windows.Forms.RadioButton()
        NewBook = New Windows.Forms.RadioButton()
        TablesOnly = New Windows.Forms.CheckBox()
        ComputeButton = New Windows.Forms.Button()
        ResetButton = New Windows.Forms.Button()
        HelpButtonControl = New Windows.Forms.Button()
        SuspendLayout()
        DestinationBox.SuspendLayout()
        GroupingLabel.Name = "GroupingLabel"
        GroupingLabel.Location = New Drawing.Point(12, 15)
        GroupingLabel.Size = New Drawing.Size(192, 21)
        GroupingLabel.TabIndex = 0
        GroupingLabel.Text = resources.GetString("GroupingLabel")
        Controls.Add(GroupingLabel)
        Grouping.Name = "Grouping"
        Grouping.Location = New Drawing.Point(211, 12)
        Grouping.Size = New Drawing.Size(238, 24)
        Grouping.TabIndex = 1
        Grouping.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList
        Controls.Add(Grouping)
        MeasurementsLabel.Name = "MeasurementsLabel"
        MeasurementsLabel.Location = New Drawing.Point(12, 46)
        MeasurementsLabel.Size = New Drawing.Size(192, 21)
        MeasurementsLabel.TabIndex = 2
        MeasurementsLabel.Text = resources.GetString("MeasurementsLabel")
        Controls.Add(MeasurementsLabel)
        Measurements.Name = "Measurements"
        Measurements.Location = New Drawing.Point(211, 39)
        Measurements.Size = New Drawing.Size(306, 31)
        Measurements.TabIndex = 3
        Controls.Add(Measurements)
        GroupIdsLabel.Name = "GroupIdsLabel"
        GroupIdsLabel.Location = New Drawing.Point(12, 81)
        GroupIdsLabel.Size = New Drawing.Size(192, 21)
        GroupIdsLabel.TabIndex = 4
        GroupIdsLabel.Text = resources.GetString("GroupIdsLabel")
        Controls.Add(GroupIdsLabel)
        GroupIds.Name = "GroupIds"
        GroupIds.Location = New Drawing.Point(211, 74)
        GroupIds.Size = New Drawing.Size(306, 31)
        GroupIds.TabIndex = 5
        Controls.Add(GroupIds)
        HeadingsLabel.Name = "HeadingsLabel"
        HeadingsLabel.Location = New Drawing.Point(12, 117)
        HeadingsLabel.Size = New Drawing.Size(192, 21)
        HeadingsLabel.TabIndex = 6
        HeadingsLabel.Text = resources.GetString("HeadingsLabel")
        Controls.Add(HeadingsLabel)
        Headings.Name = "Headings"
        Headings.Location = New Drawing.Point(211, 114)
        Headings.Size = New Drawing.Size(306, 24)
        Headings.TabIndex = 7
        Headings.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList
        Controls.Add(Headings)
        LayoutLabel.Name = "LayoutLabel"
        LayoutLabel.Location = New Drawing.Point(12, 149)
        LayoutLabel.Size = New Drawing.Size(192, 21)
        LayoutLabel.TabIndex = 8
        LayoutLabel.Text = resources.GetString("LayoutLabel")
        Controls.Add(LayoutLabel)
        LayoutChoice.Name = "LayoutChoice"
        LayoutChoice.Location = New Drawing.Point(211, 146)
        LayoutChoice.Size = New Drawing.Size(238, 24)
        LayoutChoice.TabIndex = 9
        LayoutChoice.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList
        Controls.Add(LayoutChoice)
        Hint.Name = "Hint"
        Hint.Location = New Drawing.Point(12, 177)
        Hint.Size = New Drawing.Size(505, 39)
        Hint.TabIndex = 10
        Hint.Text = resources.GetString("Hint")
        Controls.Add(Hint)
        OrientationLabel.Name = "OrientationLabel"
        OrientationLabel.Location = New Drawing.Point(12, 222)
        OrientationLabel.Size = New Drawing.Size(192, 21)
        OrientationLabel.TabIndex = 11
        OrientationLabel.Text = resources.GetString("OrientationLabel")
        Controls.Add(OrientationLabel)
        Orientation.Name = "Orientation"
        Orientation.Location = New Drawing.Point(211, 219)
        Orientation.Size = New Drawing.Size(238, 24)
        Orientation.TabIndex = 12
        Orientation.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList
        Controls.Add(Orientation)
        SpreadLabel.Name = "SpreadLabel"
        SpreadLabel.Location = New Drawing.Point(12, 254)
        SpreadLabel.Size = New Drawing.Size(192, 21)
        SpreadLabel.TabIndex = 13
        SpreadLabel.Text = resources.GetString("SpreadLabel")
        Controls.Add(SpreadLabel)
        Spread.Name = "Spread"
        Spread.Location = New Drawing.Point(211, 251)
        Spread.Size = New Drawing.Size(93, 24)
        Spread.TabIndex = 14
        Controls.Add(Spread)
        PaletteLabel.Name = "PaletteLabel"
        PaletteLabel.Location = New Drawing.Point(12, 286)
        PaletteLabel.Size = New Drawing.Size(192, 21)
        PaletteLabel.TabIndex = 15
        PaletteLabel.Text = resources.GetString("PaletteLabel")
        Controls.Add(PaletteLabel)
        Palette.Name = "Palette"
        Palette.Location = New Drawing.Point(211, 283)
        Palette.Size = New Drawing.Size(238, 24)
        Palette.TabIndex = 16
        Palette.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList
        Controls.Add(Palette)
        MarkerLabel.Name = "MarkerLabel"
        MarkerLabel.Location = New Drawing.Point(12, 318)
        MarkerLabel.Size = New Drawing.Size(192, 21)
        MarkerLabel.TabIndex = 17
        MarkerLabel.Text = resources.GetString("MarkerLabel")
        Controls.Add(MarkerLabel)
        MarkerSize.Name = "MarkerSize"
        MarkerSize.Location = New Drawing.Point(211, 315)
        MarkerSize.Size = New Drawing.Size(72, 24)
        MarkerSize.TabIndex = 18
        MarkerSize.Minimum = 2D
        MarkerSize.Maximum = 12D
        MarkerSize.Value = 5D
        Controls.Add(MarkerSize)
        TitleLabel.Name = "TitleLabel"
        TitleLabel.Location = New Drawing.Point(12, 350)
        TitleLabel.Size = New Drawing.Size(192, 21)
        TitleLabel.TabIndex = 19
        TitleLabel.Text = resources.GetString("TitleLabel")
        Controls.Add(TitleLabel)
        ChartTitle.Name = "ChartTitle"
        ChartTitle.Location = New Drawing.Point(211, 347)
        ChartTitle.Size = New Drawing.Size(306, 24)
        ChartTitle.TabIndex = 20
        ChartTitle.MaxLength = 200
        Controls.Add(ChartTitle)
        WidthLabel.Name = "WidthLabel"
        WidthLabel.Location = New Drawing.Point(12, 383)
        WidthLabel.Size = New Drawing.Size(80, 21)
        WidthLabel.TabIndex = 21
        WidthLabel.Text = resources.GetString("WidthLabel")
        Controls.Add(WidthLabel)
        ChartWidth.Name = "ChartWidth"
        ChartWidth.Location = New Drawing.Point(98, 380)
        ChartWidth.Size = New Drawing.Size(72, 24)
        ChartWidth.TabIndex = 22
        ChartWidth.Minimum = 320D
        ChartWidth.Maximum = 1200D
        ChartWidth.Value = 720D
        Controls.Add(ChartWidth)
        HeightLabel.Name = "HeightLabel"
        HeightLabel.Location = New Drawing.Point(211, 383)
        HeightLabel.Size = New Drawing.Size(107, 21)
        HeightLabel.TabIndex = 23
        HeightLabel.Text = resources.GetString("HeightLabel")
        Controls.Add(HeightLabel)
        ChartHeight.Name = "ChartHeight"
        ChartHeight.Location = New Drawing.Point(325, 380)
        ChartHeight.Size = New Drawing.Size(72, 24)
        ChartHeight.TabIndex = 24
        ChartHeight.Minimum = 240D
        ChartHeight.Maximum = 900D
        ChartHeight.Value = 440D
        Controls.Add(ChartHeight)
        Grid.Name = "Grid"
        Grid.Location = New Drawing.Point(12, 414)
        Grid.Size = New Drawing.Size(218, 25)
        Grid.TabIndex = 25
        Grid.Text = resources.GetString("Grid")
        Controls.Add(Grid)
        Counts.Name = "Counts"
        Counts.Location = New Drawing.Point(237, 414)
        Counts.Size = New Drawing.Size(268, 25)
        Counts.TabIndex = 26
        Counts.Text = resources.GetString("Counts")
        Controls.Add(Counts)
        DestinationBox.Name = "DestinationBox"
        DestinationBox.Location = New Drawing.Point(12, 446)
        DestinationBox.Size = New Drawing.Size(505, 117)
        DestinationBox.TabIndex = 27
        DestinationBox.Text = resources.GetString("DestinationBox")
        Controls.Add(DestinationBox)
        ExistingSheet.Name = "ExistingSheet"
        ExistingSheet.Location = New Drawing.Point(9, 25)
        ExistingSheet.Size = New Drawing.Size(184, 22)
        ExistingSheet.TabIndex = 28
        ExistingSheet.Text = resources.GetString("ExistingSheet")
        DestinationBox.Controls.Add(ExistingSheet)
        OutputRange.Name = "OutputRange"
        OutputRange.Location = New Drawing.Point(199, 17)
        OutputRange.Size = New Drawing.Size(294, 31)
        OutputRange.TabIndex = 29
        DestinationBox.Controls.Add(OutputRange)
        NewSheet.Name = "NewSheet"
        NewSheet.Location = New Drawing.Point(9, 54)
        NewSheet.Size = New Drawing.Size(184, 22)
        NewSheet.TabIndex = 30
        NewSheet.Text = resources.GetString("NewSheet")
        DestinationBox.Controls.Add(NewSheet)
        NewBook.Name = "NewBook"
        NewBook.Location = New Drawing.Point(9, 82)
        NewBook.Size = New Drawing.Size(184, 22)
        NewBook.TabIndex = 31
        NewBook.Text = resources.GetString("NewBook")
        DestinationBox.Controls.Add(NewBook)
        TablesOnly.Name = "TablesOnly"
        TablesOnly.Location = New Drawing.Point(199, 56)
        TablesOnly.Size = New Drawing.Size(294, 25)
        TablesOnly.TabIndex = 32
        TablesOnly.Text = resources.GetString("TablesOnly")
        DestinationBox.Controls.Add(TablesOnly)
        ComputeButton.Name = "ComputeButton"
        ComputeButton.Location = New Drawing.Point(12, 575)
        ComputeButton.Size = New Drawing.Size(105, 29)
        ComputeButton.TabIndex = 33
        ComputeButton.Text = resources.GetString("ComputeButton")
        Controls.Add(ComputeButton)
        ResetButton.Name = "ResetButton"
        ResetButton.Location = New Drawing.Point(125, 575)
        ResetButton.Size = New Drawing.Size(105, 29)
        ResetButton.TabIndex = 34
        ResetButton.Text = resources.GetString("ResetButton")
        Controls.Add(ResetButton)
        HelpButtonControl.Name = "HelpButtonControl"
        HelpButtonControl.Location = New Drawing.Point(412, 575)
        HelpButtonControl.Size = New Drawing.Size(105, 29)
        HelpButtonControl.TabIndex = 35
        HelpButtonControl.Text = resources.GetString("HelpButtonControl")
        Controls.Add(HelpButtonControl)
        Measurements.AccessibleName = resources.GetString("MeasurementsLabel")
        GroupIds.AccessibleName = resources.GetString("GroupIdsLabel")
        OutputRange.AccessibleName = resources.GetString("ExistingSheet")
        AcceptButton = ComputeButton
        AutoScaleDimensions = New Drawing.SizeF(7.0!, 15.0!)
        AutoScaleMode = Windows.Forms.AutoScaleMode.Font
        ClientSize = New Drawing.Size(532, 616)
        FormBorderStyle = Windows.Forms.FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        Name = "UiJitterPlot"
        Text = resources.GetString("Text")
        DestinationBox.ResumeLayout(False)
        ResumeLayout(False)
    End Sub

    Friend WithEvents GroupingLabel As Windows.Forms.Label
    Friend WithEvents Grouping As Windows.Forms.ComboBox
    Friend WithEvents MeasurementsLabel As Windows.Forms.Label
    Friend WithEvents Measurements As Global.BESHStatNG.Excel2007RefEdit
    Friend WithEvents GroupIdsLabel As Windows.Forms.Label
    Friend WithEvents GroupIds As Global.BESHStatNG.Excel2007RefEdit
    Friend WithEvents HeadingsLabel As Windows.Forms.Label
    Friend WithEvents Headings As Windows.Forms.ComboBox
    Friend WithEvents LayoutLabel As Windows.Forms.Label
    Friend WithEvents LayoutChoice As Windows.Forms.ComboBox
    Friend WithEvents Hint As Windows.Forms.Label
    Friend WithEvents OrientationLabel As Windows.Forms.Label
    Friend WithEvents Orientation As Windows.Forms.ComboBox
    Friend WithEvents SpreadLabel As Windows.Forms.Label
    Friend WithEvents Spread As Windows.Forms.TextBox
    Friend WithEvents PaletteLabel As Windows.Forms.Label
    Friend WithEvents Palette As Windows.Forms.ComboBox
    Friend WithEvents MarkerLabel As Windows.Forms.Label
    Friend WithEvents MarkerSize As Windows.Forms.NumericUpDown
    Friend WithEvents TitleLabel As Windows.Forms.Label
    Friend WithEvents ChartTitle As Windows.Forms.TextBox
    Friend WithEvents WidthLabel As Windows.Forms.Label
    Friend WithEvents ChartWidth As Windows.Forms.NumericUpDown
    Friend WithEvents HeightLabel As Windows.Forms.Label
    Friend WithEvents ChartHeight As Windows.Forms.NumericUpDown
    Friend WithEvents Grid As Windows.Forms.CheckBox
    Friend WithEvents Counts As Windows.Forms.CheckBox
    Friend WithEvents DestinationBox As Windows.Forms.GroupBox
    Friend WithEvents ExistingSheet As Windows.Forms.RadioButton
    Friend WithEvents OutputRange As Global.BESHStatNG.Excel2007RefEdit
    Friend WithEvents NewSheet As Windows.Forms.RadioButton
    Friend WithEvents NewBook As Windows.Forms.RadioButton
    Friend WithEvents TablesOnly As Windows.Forms.CheckBox
    Friend WithEvents ComputeButton As Windows.Forms.Button
    Friend WithEvents ResetButton As Windows.Forms.Button
    Friend WithEvents HelpButtonControl As Windows.Forms.Button
End Class
