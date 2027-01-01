Option Explicit On
Option Strict On

Imports System
Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Friend Class UiNca
    Inherits Form

    <Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Dim resources As New ComponentResourceManager(GetType(UiNca))
        SuspendLayout()
        WorkflowTabs = New TabControl With {
            .Name = "WorkflowTabs", .Location = New Point(12, 12), .Size = New Size(720, 486)
        }
        Me.Controls.Add(WorkflowTabs)
        InputPage = New TabPage(resources.GetString("InputTab")) With {.Name = "InputPage", .UseVisualStyleBackColor = True}
        WorkflowTabs.TabPages.Add(InputPage)
        OptionsPage = New TabPage(resources.GetString("OptionsTab")) With {.Name = "OptionsPage", .UseVisualStyleBackColor = True}
        WorkflowTabs.TabPages.Add(OptionsPage)
        ReviewPage = New TabPage(resources.GetString("ReviewTab")) With {.Name = "ReviewPage", .UseVisualStyleBackColor = True}
        WorkflowTabs.TabPages.Add(ReviewPage)
        SourceLabel = New Label With {
            .Name = "SourceLabel", .Location = New Point(12, 19), .Size = New Size(131, 22),
            .Text = resources.GetString("SourceLabel")
        }
        InputPage.Controls.Add(SourceLabel)
        ObservationRange = New Global.BESHStatNG.Excel2007RefEdit With {
            .Name = "ObservationRange", .Location = New Point(150, 12), .Size = New Size(546, 34),
            .AccessibleName = resources.GetString("SourceLabel")
        }
        InputPage.Controls.Add(ObservationRange)
        HasHeader = New CheckBox With {
            .Name = "HasHeader", .Location = New Point(150, 50), .Size = New Size(235, 26),
            .Text = resources.GetString("HasHeader")
        }
        InputPage.Controls.Add(HasHeader)
        Keyed = New CheckBox With {
            .Name = "Keyed", .Location = New Point(413, 50), .Size = New Size(268, 26),
            .Text = resources.GetString("Keyed")
        }
        InputPage.Controls.Add(Keyed)
        RoleHint = New Label With {
            .Name = "RoleHint", .Location = New Point(12, 87), .Size = New Size(683, 41),
            .Text = resources.GetString("RoleHint")
        }
        InputPage.Controls.Add(RoleHint)
        TimeColumnLabel = New Label With {
            .Name = "TimeColumnLabel", .Location = New Point(12, 135), .Size = New Size(187, 27),
            .Text = resources.GetString("TimeColumnLabel")
        }
        InputPage.Controls.Add(TimeColumnLabel)
        TimeColumn = New NumericUpDown With {
            .Name = "TimeColumn", .Location = New Point(210, 132), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 1D,
            .AccessibleName = resources.GetString("TimeColumnLabel")
        }
        InputPage.Controls.Add(TimeColumn)
        ConcentrationColumnLabel = New Label With {
            .Name = "ConcentrationColumnLabel", .Location = New Point(12, 175), .Size = New Size(187, 27),
            .Text = resources.GetString("ConcentrationColumnLabel")
        }
        InputPage.Controls.Add(ConcentrationColumnLabel)
        ConcentrationColumn = New NumericUpDown With {
            .Name = "ConcentrationColumn", .Location = New Point(210, 172), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 2D,
            .AccessibleName = resources.GetString("ConcentrationColumnLabel")
        }
        InputPage.Controls.Add(ConcentrationColumn)
        SubjectColumnLabel = New Label With {
            .Name = "SubjectColumnLabel", .Location = New Point(12, 215), .Size = New Size(187, 27),
            .Text = resources.GetString("SubjectColumnLabel")
        }
        InputPage.Controls.Add(SubjectColumnLabel)
        SubjectColumn = New NumericUpDown With {
            .Name = "SubjectColumn", .Location = New Point(210, 212), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("SubjectColumnLabel")
        }
        InputPage.Controls.Add(SubjectColumn)
        PeriodColumnLabel = New Label With {
            .Name = "PeriodColumnLabel", .Location = New Point(12, 255), .Size = New Size(187, 27),
            .Text = resources.GetString("PeriodColumnLabel")
        }
        InputPage.Controls.Add(PeriodColumnLabel)
        PeriodColumn = New NumericUpDown With {
            .Name = "PeriodColumn", .Location = New Point(210, 252), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("PeriodColumnLabel")
        }
        InputPage.Controls.Add(PeriodColumn)
        TreatmentColumnLabel = New Label With {
            .Name = "TreatmentColumnLabel", .Location = New Point(12, 295), .Size = New Size(187, 27),
            .Text = resources.GetString("TreatmentColumnLabel")
        }
        InputPage.Controls.Add(TreatmentColumnLabel)
        TreatmentColumn = New NumericUpDown With {
            .Name = "TreatmentColumn", .Location = New Point(210, 292), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("TreatmentColumnLabel")
        }
        InputPage.Controls.Add(TreatmentColumn)
        AnalyteColumnLabel = New Label With {
            .Name = "AnalyteColumnLabel", .Location = New Point(12, 335), .Size = New Size(187, 27),
            .Text = resources.GetString("AnalyteColumnLabel")
        }
        InputPage.Controls.Add(AnalyteColumnLabel)
        AnalyteColumn = New NumericUpDown With {
            .Name = "AnalyteColumn", .Location = New Point(210, 332), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("AnalyteColumnLabel")
        }
        InputPage.Controls.Add(AnalyteColumn)
        SequenceColumnLabel = New Label With {
            .Name = "SequenceColumnLabel", .Location = New Point(12, 375), .Size = New Size(187, 27),
            .Text = resources.GetString("SequenceColumnLabel")
        }
        InputPage.Controls.Add(SequenceColumnLabel)
        SequenceColumn = New NumericUpDown With {
            .Name = "SequenceColumn", .Location = New Point(210, 372), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("SequenceColumnLabel")
        }
        InputPage.Controls.Add(SequenceColumn)
        EventColumnLabel = New Label With {
            .Name = "EventColumnLabel", .Location = New Point(362, 135), .Size = New Size(187, 27),
            .Text = resources.GetString("EventColumnLabel")
        }
        InputPage.Controls.Add(EventColumnLabel)
        EventColumn = New NumericUpDown With {
            .Name = "EventColumn", .Location = New Point(560, 132), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("EventColumnLabel")
        }
        InputPage.Controls.Add(EventColumn)
        DoseColumnLabel = New Label With {
            .Name = "DoseColumnLabel", .Location = New Point(362, 175), .Size = New Size(187, 27),
            .Text = resources.GetString("DoseColumnLabel")
        }
        InputPage.Controls.Add(DoseColumnLabel)
        DoseColumn = New NumericUpDown With {
            .Name = "DoseColumn", .Location = New Point(560, 172), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("DoseColumnLabel")
        }
        InputPage.Controls.Add(DoseColumn)
        DoseTimeColumnLabel = New Label With {
            .Name = "DoseTimeColumnLabel", .Location = New Point(362, 215), .Size = New Size(187, 27),
            .Text = resources.GetString("DoseTimeColumnLabel")
        }
        InputPage.Controls.Add(DoseTimeColumnLabel)
        DoseTimeColumn = New NumericUpDown With {
            .Name = "DoseTimeColumn", .Location = New Point(560, 212), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("DoseTimeColumnLabel")
        }
        InputPage.Controls.Add(DoseTimeColumn)
        DurationColumnLabel = New Label With {
            .Name = "DurationColumnLabel", .Location = New Point(362, 255), .Size = New Size(187, 27),
            .Text = resources.GetString("DurationColumnLabel")
        }
        InputPage.Controls.Add(DurationColumnLabel)
        DurationColumn = New NumericUpDown With {
            .Name = "DurationColumn", .Location = New Point(560, 252), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("DurationColumnLabel")
        }
        InputPage.Controls.Add(DurationColumn)
        RateColumnLabel = New Label With {
            .Name = "RateColumnLabel", .Location = New Point(362, 295), .Size = New Size(187, 27),
            .Text = resources.GetString("RateColumnLabel")
        }
        InputPage.Controls.Add(RateColumnLabel)
        RateColumn = New NumericUpDown With {
            .Name = "RateColumn", .Location = New Point(560, 292), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("RateColumnLabel")
        }
        InputPage.Controls.Add(RateColumn)
        TerminalColumnLabel = New Label With {
            .Name = "TerminalColumnLabel", .Location = New Point(362, 335), .Size = New Size(187, 27),
            .Text = resources.GetString("TerminalColumnLabel")
        }
        InputPage.Controls.Add(TerminalColumnLabel)
        TerminalColumn = New NumericUpDown With {
            .Name = "TerminalColumn", .Location = New Point(560, 332), .Size = New Size(73, 27),
            .Maximum = 16384D,
            .Value = 0D,
            .AccessibleName = resources.GetString("TerminalColumnLabel")
        }
        InputPage.Controls.Add(TerminalColumn)
        RouteLabel = New Label With {
            .Name = "RouteLabel", .Location = New Point(12, 23), .Size = New Size(166, 32),
            .Text = resources.GetString("RouteLabel")
        }
        OptionsPage.Controls.Add(RouteLabel)
        Route = New ComboBox With {
            .Name = "Route", .Location = New Point(180, 20), .Size = New Size(168, 26),
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .AccessibleName = resources.GetString("RouteLabel")
        }
        OptionsPage.Controls.Add(Route)
        IntegrationLabel = New Label With {
            .Name = "IntegrationLabel", .Location = New Point(12, 65), .Size = New Size(166, 32),
            .Text = resources.GetString("IntegrationLabel")
        }
        OptionsPage.Controls.Add(IntegrationLabel)
        Integration = New ComboBox With {
            .Name = "Integration", .Location = New Point(180, 62), .Size = New Size(168, 26),
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .AccessibleName = resources.GetString("IntegrationLabel")
        }
        OptionsPage.Controls.Add(Integration)
        TimeUnitLabel = New Label With {
            .Name = "TimeUnitLabel", .Location = New Point(12, 107), .Size = New Size(166, 32),
            .Text = resources.GetString("TimeUnitLabel")
        }
        OptionsPage.Controls.Add(TimeUnitLabel)
        TimeUnit = New ComboBox With {
            .Name = "TimeUnit", .Location = New Point(180, 104), .Size = New Size(168, 26),
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .AccessibleName = resources.GetString("TimeUnitLabel")
        }
        OptionsPage.Controls.Add(TimeUnit)
        ConcentrationUnitLabel = New Label With {
            .Name = "ConcentrationUnitLabel", .Location = New Point(12, 149), .Size = New Size(166, 32),
            .Text = resources.GetString("ConcentrationUnitLabel")
        }
        OptionsPage.Controls.Add(ConcentrationUnitLabel)
        ConcentrationUnit = New ComboBox With {
            .Name = "ConcentrationUnit", .Location = New Point(180, 146), .Size = New Size(168, 26),
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .AccessibleName = resources.GetString("ConcentrationUnitLabel")
        }
        OptionsPage.Controls.Add(ConcentrationUnit)
        DoseUnitLabel = New Label With {
            .Name = "DoseUnitLabel", .Location = New Point(12, 191), .Size = New Size(166, 32),
            .Text = resources.GetString("DoseUnitLabel")
        }
        OptionsPage.Controls.Add(DoseUnitLabel)
        DoseUnit = New ComboBox With {
            .Name = "DoseUnit", .Location = New Point(180, 188), .Size = New Size(168, 26),
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .AccessibleName = resources.GetString("DoseUnitLabel")
        }
        OptionsPage.Controls.Add(DoseUnit)
        DoseLabel = New Label With {
            .Name = "DoseLabel", .Location = New Point(12, 233), .Size = New Size(166, 32),
            .Text = resources.GetString("DoseLabel")
        }
        OptionsPage.Controls.Add(DoseLabel)
        Dose = New TextBox With {
            .Name = "Dose", .Location = New Point(180, 230), .Size = New Size(168, 26),
            .AccessibleName = resources.GetString("DoseLabel")
        }
        OptionsPage.Controls.Add(Dose)
        DoseTimeLabel = New Label With {
            .Name = "DoseTimeLabel", .Location = New Point(12, 275), .Size = New Size(166, 32),
            .Text = resources.GetString("DoseTimeLabel")
        }
        OptionsPage.Controls.Add(DoseTimeLabel)
        DoseTime = New TextBox With {
            .Name = "DoseTime", .Location = New Point(180, 272), .Size = New Size(168, 26),
            .AccessibleName = resources.GetString("DoseTimeLabel")
        }
        OptionsPage.Controls.Add(DoseTime)
        OriginLabel = New Label With {
            .Name = "OriginLabel", .Location = New Point(362, 23), .Size = New Size(166, 32),
            .Text = resources.GetString("OriginLabel")
        }
        OptionsPage.Controls.Add(OriginLabel)
        Origin = New ComboBox With {
            .Name = "Origin", .Location = New Point(530, 20), .Size = New Size(168, 26),
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .AccessibleName = resources.GetString("OriginLabel")
        }
        OptionsPage.Controls.Add(Origin)
        SuppliedC0Label = New Label With {
            .Name = "SuppliedC0Label", .Location = New Point(362, 65), .Size = New Size(166, 32),
            .Text = resources.GetString("SuppliedC0Label")
        }
        OptionsPage.Controls.Add(SuppliedC0Label)
        SuppliedC0 = New TextBox With {
            .Name = "SuppliedC0", .Location = New Point(530, 62), .Size = New Size(168, 26),
            .AccessibleName = resources.GetString("SuppliedC0Label")
        }
        OptionsPage.Controls.Add(SuppliedC0)
        InfusionDurationLabel = New Label With {
            .Name = "InfusionDurationLabel", .Location = New Point(362, 107), .Size = New Size(166, 32),
            .Text = resources.GetString("InfusionDurationLabel")
        }
        OptionsPage.Controls.Add(InfusionDurationLabel)
        InfusionDuration = New TextBox With {
            .Name = "InfusionDuration", .Location = New Point(530, 104), .Size = New Size(168, 26),
            .AccessibleName = resources.GetString("InfusionDurationLabel")
        }
        OptionsPage.Controls.Add(InfusionDuration)
        InfusionRateLabel = New Label With {
            .Name = "InfusionRateLabel", .Location = New Point(362, 149), .Size = New Size(166, 32),
            .Text = resources.GetString("InfusionRateLabel")
        }
        OptionsPage.Controls.Add(InfusionRateLabel)
        InfusionRate = New TextBox With {
            .Name = "InfusionRate", .Location = New Point(530, 146), .Size = New Size(168, 26),
            .AccessibleName = resources.GetString("InfusionRateLabel")
        }
        OptionsPage.Controls.Add(InfusionRate)
        LloqLabel = New Label With {
            .Name = "LloqLabel", .Location = New Point(362, 191), .Size = New Size(166, 32),
            .Text = resources.GetString("LloqLabel")
        }
        OptionsPage.Controls.Add(LloqLabel)
        Lloq = New TextBox With {
            .Name = "Lloq", .Location = New Point(530, 188), .Size = New Size(168, 26),
            .AccessibleName = resources.GetString("LloqLabel")
        }
        OptionsPage.Controls.Add(Lloq)
        CutoffLabel = New Label With {
            .Name = "CutoffLabel", .Location = New Point(362, 233), .Size = New Size(166, 32),
            .Text = resources.GetString("CutoffLabel")
        }
        OptionsPage.Controls.Add(CutoffLabel)
        Cutoff = New TextBox With {
            .Name = "Cutoff", .Location = New Point(530, 230), .Size = New Size(168, 26),
            .AccessibleName = resources.GetString("CutoffLabel")
        }
        OptionsPage.Controls.Add(Cutoff)
        PartialStartLabel = New Label With {
            .Name = "PartialStartLabel", .Location = New Point(362, 275), .Size = New Size(166, 32),
            .Text = resources.GetString("PartialStartLabel")
        }
        OptionsPage.Controls.Add(PartialStartLabel)
        PartialStart = New TextBox With {
            .Name = "PartialStart", .Location = New Point(530, 272), .Size = New Size(168, 26),
            .AccessibleName = resources.GetString("PartialStartLabel")
        }
        OptionsPage.Controls.Add(PartialStart)
        PartialEndLabel = New Label With {
            .Name = "PartialEndLabel", .Location = New Point(362, 317), .Size = New Size(166, 32),
            .Text = resources.GetString("PartialEndLabel")
        }
        OptionsPage.Controls.Add(PartialEndLabel)
        PartialEnd = New TextBox With {
            .Name = "PartialEnd", .Location = New Point(530, 314), .Size = New Size(168, 26),
            .AccessibleName = resources.GetString("PartialEndLabel")
        }
        OptionsPage.Controls.Add(PartialEnd)
        ManualTerminal = New CheckBox With {
            .Name = "ManualTerminal", .Location = New Point(12, 327), .Size = New Size(320, 26),
            .Text = resources.GetString("ManualTerminal")
        }
        OptionsPage.Controls.Add(ManualTerminal)
        OptionHint = New Label With {
            .Name = "OptionHint", .Location = New Point(12, 369), .Size = New Size(678, 72),
            .Text = resources.GetString("OptionHint")
        }
        OptionsPage.Controls.Add(OptionHint)
        ArtifactLabel = New Label With {
            .Name = "ArtifactLabel", .Location = New Point(12, 16), .Size = New Size(131, 27),
            .Text = resources.GetString("ArtifactLabel")
        }
        ReviewPage.Controls.Add(ArtifactLabel)
        Artifact = New ComboBox With {
            .Name = "Artifact", .Location = New Point(142, 12), .Size = New Size(554, 26),
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .AccessibleName = resources.GetString("ArtifactLabel")
        }
        ReviewPage.Controls.Add(Artifact)
        PreviewGrid = New DataGridView With {
            .Name = "PreviewGrid", .Location = New Point(12, 48), .Size = New Size(684, 244),
            .ReadOnly = True,
            .VirtualMode = True,
            .AllowUserToAddRows = False,
            .AllowUserToDeleteRows = False,
            .RowHeadersVisible = False,
            .ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
            .SelectionMode = DataGridViewSelectionMode.CellSelect,
            .AccessibleName = resources.GetString("PreviewGrid")
        }
        ReviewPage.Controls.Add(PreviewGrid)
        PreviousPage = New Button With {
            .Name = "PreviousPage", .Location = New Point(12, 302), .Size = New Size(119, 30),
            .Text = resources.GetString("PreviousPage")
        }
        ReviewPage.Controls.Add(PreviousPage)
        NextPage = New Button With {
            .Name = "NextPage", .Location = New Point(139, 302), .Size = New Size(119, 30),
            .Text = resources.GetString("NextPage")
        }
        ReviewPage.Controls.Add(NextPage)
        PageStatus = New Label With {
            .Name = "PageStatus", .Location = New Point(273, 307), .Size = New Size(420, 26),
            .Text = resources.GetString("PageStatus")
        }
        ReviewPage.Controls.Add(PageStatus)
        DestinationBox = New GroupBox With {
            .Name = "DestinationBox", .Location = New Point(12, 342), .Size = New Size(684, 97),
            .Text = resources.GetString("DestinationBox")
        }
        ReviewPage.Controls.Add(DestinationBox)
        NewSheet = New RadioButton With {
            .Name = "NewSheet", .Location = New Point(12, 20), .Size = New Size(190, 27),
            .Text = resources.GetString("NewSheet"),
            .Checked = True
        }
        DestinationBox.Controls.Add(NewSheet)
        NewBook = New RadioButton With {
            .Name = "NewBook", .Location = New Point(213, 20), .Size = New Size(206, 27),
            .Text = resources.GetString("NewBook")
        }
        DestinationBox.Controls.Add(NewBook)
        ExistingSheet = New RadioButton With {
            .Name = "ExistingSheet", .Location = New Point(12, 54), .Size = New Size(190, 28),
            .Text = resources.GetString("ExistingSheet")
        }
        DestinationBox.Controls.Add(ExistingSheet)
        OutputRange = New Global.BESHStatNG.Excel2007RefEdit With {
            .Name = "OutputRange", .Location = New Point(213, 50), .Size = New Size(450, 34),
            .AccessibleName = resources.GetString("ExistingSheet")
        }
        DestinationBox.Controls.Add(OutputRange)
        ProgressBarControl = New ProgressBar With {
            .Name = "ProgressBarControl", .Location = New Point(12, 509), .Size = New Size(156, 19)
        }
        Me.Controls.Add(ProgressBarControl)
        StatusLabel = New Label With {
            .Name = "StatusLabel", .Location = New Point(178, 506), .Size = New Size(552, 43),
            .Text = resources.GetString("StatusLabel")
        }
        Me.Controls.Add(StatusLabel)
        ValidateButton = New Button With {
            .Name = "ValidateButton", .Location = New Point(12, 556), .Size = New Size(139, 34),
            .Text = resources.GetString("ValidateButton")
        }
        Me.Controls.Add(ValidateButton)
        RunButton = New Button With {
            .Name = "RunButton", .Location = New Point(155, 556), .Size = New Size(133, 34),
            .Text = resources.GetString("RunButton")
        }
        Me.Controls.Add(RunButton)
        PublishButton = New Button With {
            .Name = "PublishButton", .Location = New Point(292, 556), .Size = New Size(128, 34),
            .Text = resources.GetString("PublishButton")
        }
        Me.Controls.Add(PublishButton)
        CancelOperationButton = New Button With {
            .Name = "CancelOperationButton", .Location = New Point(424, 556), .Size = New Size(100, 34),
            .Text = resources.GetString("CancelOperationButton")
        }
        Me.Controls.Add(CancelOperationButton)
        ResetButton = New Button With {
            .Name = "ResetButton", .Location = New Point(528, 556), .Size = New Size(96, 34),
            .Text = resources.GetString("ResetButton")
        }
        Me.Controls.Add(ResetButton)
        HelpButtonControl = New Button With {
            .Name = "HelpButtonControl", .Location = New Point(628, 556), .Size = New Size(104, 34),
            .Text = resources.GetString("HelpButtonControl")
        }
        Me.Controls.Add(HelpButtonControl)
        AutoScaleDimensions = New SizeF(7.0!, 15.0!)
        AutoScaleMode = AutoScaleMode.Font
        ClientSize = New Size(744, 602)
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        Name = "UiNca"
        Text = resources.GetString("Text")
        ResumeLayout(False)
    End Sub

    Friend WorkflowTabs As TabControl
    Friend InputPage As TabPage
    Friend OptionsPage As TabPage
    Friend ReviewPage As TabPage
    Friend SourceLabel As Label
    Friend ObservationRange As Global.BESHStatNG.Excel2007RefEdit
    Friend HasHeader As CheckBox
    Friend Keyed As CheckBox
    Friend RoleHint As Label
    Friend TimeColumnLabel As Label
    Friend TimeColumn As NumericUpDown
    Friend ConcentrationColumnLabel As Label
    Friend ConcentrationColumn As NumericUpDown
    Friend SubjectColumnLabel As Label
    Friend SubjectColumn As NumericUpDown
    Friend PeriodColumnLabel As Label
    Friend PeriodColumn As NumericUpDown
    Friend TreatmentColumnLabel As Label
    Friend TreatmentColumn As NumericUpDown
    Friend AnalyteColumnLabel As Label
    Friend AnalyteColumn As NumericUpDown
    Friend SequenceColumnLabel As Label
    Friend SequenceColumn As NumericUpDown
    Friend EventColumnLabel As Label
    Friend EventColumn As NumericUpDown
    Friend DoseColumnLabel As Label
    Friend DoseColumn As NumericUpDown
    Friend DoseTimeColumnLabel As Label
    Friend DoseTimeColumn As NumericUpDown
    Friend DurationColumnLabel As Label
    Friend DurationColumn As NumericUpDown
    Friend RateColumnLabel As Label
    Friend RateColumn As NumericUpDown
    Friend TerminalColumnLabel As Label
    Friend TerminalColumn As NumericUpDown
    Friend RouteLabel As Label
    Friend Route As ComboBox
    Friend IntegrationLabel As Label
    Friend Integration As ComboBox
    Friend TimeUnitLabel As Label
    Friend TimeUnit As ComboBox
    Friend ConcentrationUnitLabel As Label
    Friend ConcentrationUnit As ComboBox
    Friend DoseUnitLabel As Label
    Friend DoseUnit As ComboBox
    Friend DoseLabel As Label
    Friend Dose As TextBox
    Friend DoseTimeLabel As Label
    Friend DoseTime As TextBox
    Friend OriginLabel As Label
    Friend Origin As ComboBox
    Friend SuppliedC0Label As Label
    Friend SuppliedC0 As TextBox
    Friend InfusionDurationLabel As Label
    Friend InfusionDuration As TextBox
    Friend InfusionRateLabel As Label
    Friend InfusionRate As TextBox
    Friend LloqLabel As Label
    Friend Lloq As TextBox
    Friend CutoffLabel As Label
    Friend Cutoff As TextBox
    Friend PartialStartLabel As Label
    Friend PartialStart As TextBox
    Friend PartialEndLabel As Label
    Friend PartialEnd As TextBox
    Friend ManualTerminal As CheckBox
    Friend OptionHint As Label
    Friend ArtifactLabel As Label
    Friend Artifact As ComboBox
    Friend PreviewGrid As DataGridView
    Friend PreviousPage As Button
    Friend NextPage As Button
    Friend PageStatus As Label
    Friend DestinationBox As GroupBox
    Friend NewSheet As RadioButton
    Friend NewBook As RadioButton
    Friend ExistingSheet As RadioButton
    Friend OutputRange As Global.BESHStatNG.Excel2007RefEdit
    Friend ProgressBarControl As ProgressBar
    Friend StatusLabel As Label
    Friend ValidateButton As Button
    Friend RunButton As Button
    Friend PublishButton As Button
    Friend CancelOperationButton As Button
    Friend ResetButton As Button
    Friend HelpButtonControl As Button
End Class
