Option Explicit On
Option Strict On

Imports System
Imports System.ComponentModel
Imports System.Globalization
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.ChartPreparation
Imports InteropExcel = Microsoft.Office.Interop.Excel

Friend Class UiJitterPlot
    Private ReadOnly session As New WorksheetReportSession()
    Private ReadOnly captions As New ComponentResourceManager(GetType(UiJitterPlot))
    Private fallbackUsed As Boolean

    Public Sub New(topic As Integer)
        InitializeComponent()
        Tag = topic
        For Each edit In {Measurements, GroupIds, OutputRange}
            edit.ExcelConnector = AppGlobals.app
        Next
        Grouping.Items.AddRange({Caption("Columns"), Caption("Ids")})
        Headings.Items.AddRange({Caption("Auto"), Caption("Required"), Caption("NoHeadings")})
        LayoutChoice.Items.AddRange({Caption("Jitter"), Caption("Centered")})
        Orientation.Items.AddRange({Caption("Vertical"), Caption("Horizontal")})
        Palette.Items.AddRange({"Tableau 10", "Okabe-Ito", "ColorBrewer Set1", Caption("Grayscale")})
        ResetOptions()
        Me.WireHelp(HelpButtonControl)
    End Sub

    Private Function Caption(key As String) As String
        Return captions.GetString(key)
    End Function

    Private Sub ResetOptions()
        Grouping.SelectedIndex = 0
        Headings.SelectedIndex = 0
        LayoutChoice.SelectedIndex = 0
        Orientation.SelectedIndex = 0
        Spread.Text = JitterPlotCore.DefaultSpread.ToString(CultureInfo.CurrentCulture)
        MarkerSize.Value = JitterChartPreparation.DefaultMarkerSize
        Palette.SelectedIndex = 0
        ChartTitle.Text = String.Empty
        ChartWidth.Value = JitterChartPreparation.DefaultWidth
        ChartHeight.Value = JitterChartPreparation.DefaultHeight
        Grid.Checked = True
        Counts.Checked = False
        TablesOnly.Checked = False
        NewSheet.Checked = True
        UpdateInputState()
    End Sub

    Private Sub Reset(sender As Object, args As Global.System.EventArgs) Handles ResetButton.Click
        session.Dispose()
        For Each edit In {Measurements, GroupIds, OutputRange}
            edit.Address = String.Empty
        Next
        ResetOptions()
    End Sub

    Private Sub InputChanged(sender As Object, args As Global.System.EventArgs) Handles Grouping.SelectedIndexChanged, ExistingSheet.CheckedChanged
        UpdateInputState()
    End Sub

    Private Sub UpdateInputState()
        GroupIds.Enabled = Grouping.SelectedIndex = 1
        GroupIdsLabel.Enabled = GroupIds.Enabled
        OutputRange.Enabled = ExistingSheet.Checked
    End Sub

    Private Function Destination() As Integer
        Return If(NewBook.Checked, 2, If(NewSheet.Checked, 1, 0))
    End Function

    Private Sub DisposeReport(sender As Object, args As Global.System.EventArgs) Handles Me.Disposed
        session.Dispose()
    End Sub

    Private Sub ExplainFallback()
        fallbackUsed = True
    End Sub

    Private Sub Compute(sender As Object, args As Global.System.EventArgs) Handles ComputeButton.Click
        ComputeButton.Enabled = False
        Try
            Using WindowsWorksheetIo.BeginCommand()
                Dim spreadValue As Double
                If Not JitterChartPreparation.TrySpread(Spread.Text, CultureInfo.CurrentCulture, spreadValue) Then
                    Throw New ArgumentException(Caption("InvalidSpread"))
                End If
                Dim useIds = Grouping.SelectedIndex = 1
                Dim sources = If(useIds, {Measurements, GroupIds}, {Measurements})
                Dim ranges = sources.Select(Function(edit) edit.ResolveInputRange()).ToArray()
                Dim book = DirectCast(ranges(0).Worksheet.Parent, InteropExcel.Workbook)
                If Not session.CanReplay() Then
                    If ranges.Any(Function(area) area.Areas.Count <> 1) Then Throw New ArgumentException(Caption("InvalidRange"))
                    If useIds AndAlso (ranges.Any(Function(area) area.Columns.Count <> 1) OrElse
                        Not Object.ReferenceEquals(ranges(0).Worksheet, ranges(1).Worksheet) OrElse
                        ranges(0).Row <> ranges(1).Row OrElse ranges(0).Rows.Count <> ranges(1).Rows.Count) Then
                        Throw New ArgumentException(Caption("InvalidPair"))
                    End If
                    session.Begin(Me, sources, {ExistingSheet, NewSheet, NewBook}, {Measurements, GroupIds})
                    Dim acquisition = WindowsPlotInputPlan.Create(ranges, New Integer(ranges.Length - 1) {},
                                                                  controls:=sources, rawValue2:=True)
                    Dim disclosure = WindowsWorksheetIo.InputDisclosure()
                    If Not String.IsNullOrEmpty(disclosure) AndAlso
                        MessageBox.Show(Me, disclosure, Caption("InputReview"), MessageBoxButtons.OKCancel, MessageBoxIcon.Warning) <>
                        DialogResult.OK Then Return
                    Dim data = Snapshot(acquisition, 0)
                    Dim ids = If(useIds, Snapshot(acquisition, 1), Nothing)
                    session.BindSourceCheck(AddressOf acquisition.EnsureCurrent)
                    Dim heading = {SpreadsheetHeaderMode.Auto, SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None}(Headings.SelectedIndex)
                    Dim culture = CultureInfo.CurrentUICulture
                    Dim prepared = JitterChartPreparation.Prepare(data, ids, heading, CType(LayoutChoice.SelectedIndex, JitterPlotLayout),
                        spreadValue, Orientation.SelectedIndex = 1, Counts.Checked, culture, numericCulture:=CultureInfo.CurrentCulture)
                    Dim titleText = If(String.IsNullOrWhiteSpace(ChartTitle.Text), Text, ChartTitle.Text.Trim())
                    Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
                    Dim output = JitterPlotExcel.Prepare(prepared, titleText, Palette.SelectedIndex, CInt(MarkerSize.Value),
                        Grid.Checked, CInt(ChartWidth.Value), CInt(ChartHeight.Value), TablesOnly.Checked, culture,
                        AddressOf ExplainFallback, drawings)
                    Dim notice = JitterChartPreparation.Notice(prepared) & Environment.NewLine & Caption("LinkedCells")
                    session.Complete(output, If(String.IsNullOrEmpty(disclosure), notice, disclosure & Environment.NewLine & notice),
                                     chartRequirements:=drawings)
                End If
                fallbackUsed = False
                session.Publish(Me, OutputRange, AddressOf Destination, newWorksheetBook:=book, sourceRanges:=ranges)
                If fallbackUsed Then MessageBox.Show(Me, Caption("KeyedLabels"), Text, MessageBoxButtons.OK, MessageBoxIcon.Information)
            End Using
        Catch ex As OperationCanceledException
            ' No worksheet mutation is requested after an acquisition cancellation.
        Catch ex As ArgumentException
            MessageBox.Show(Me, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning)
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True, Text)
        Finally
            ComputeButton.Enabled = True
        End Try
    End Sub

    Friend Shared Function Snapshot(plan As WindowsPlotInputPlan, role As Integer) As SpreadsheetRangeData
        Dim reference = plan.ReferenceAt(role)
        Return ExcelDnaSharedApplicationAdapter.SnapshotValueReader(reference, Function() plan.ReadMatrix(role), Nothing, Nothing,
                                                                   SpreadsheetDateSystem.Unknown)
    End Function
End Class
