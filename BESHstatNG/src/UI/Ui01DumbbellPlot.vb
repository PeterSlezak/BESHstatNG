Option Explicit On
Option Strict On
Option Infer On
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Globalization
Imports System.Windows.Forms
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Public Class Ui01DumbbellPlot

    Private NotInheritable Class ComboItem(Of T)
        Public Sub New(displayText As String, value As T)
            Me.DisplayText = displayText
            Me.Value = value
        End Sub

        Public ReadOnly Property DisplayText As String
        Public ReadOnly Property Value As T

        Public Overrides Function ToString() As String
            Return Me.DisplayText
        End Function
    End Class

    Public Sub New(tagn As Integer)
        InitializeComponent()
        Me.Tag = tagn

        Me.RefEdit_CategoryLabels.ExcelConnector = AppGlobals.app
        Me.RefEdit_FirstValues.ExcelConnector = AppGlobals.app
        Me.RefEdit_SecondValues.ExcelConnector = AppGlobals.app
        Me.RefEdit_AdditionalObservationValues.ExcelConnector = AppGlobals.app
        Me.RefEdit_AdditionalObservationCat.ExcelConnector = AppGlobals.app
        Me.RefEditOutput.ExcelConnector = AppGlobals.app

        Me.InitializeChoiceControls()
        Me.InitializeAppearanceControls()
        Me.UpdateOutputRangeState()
        Me.WireHelp(Me.btnHelp)
    End Sub

    ''' <summary>
    ''' Populates user-facing choice controls while retaining strongly typed values
    ''' for the backend and Excel renderer.
    ''' </summary>
    Private Sub InitializeChoiceControls()
        With Me.cmbSortMode
            .BeginUpdate()
            Try
                .Items.Clear()
                .DropDownStyle = ComboBoxStyle.DropDownList
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("Input order", DumbbellPlotSortMode.InputOrder))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("First value - ascending", DumbbellPlotSortMode.FirstAscending))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("First value - descending", DumbbellPlotSortMode.FirstDescending))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("Second value - ascending", DumbbellPlotSortMode.SecondAscending))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("Second value - descending", DumbbellPlotSortMode.SecondDescending))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("Difference - ascending", DumbbellPlotSortMode.DifferenceAscending))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("Difference - descending", DumbbellPlotSortMode.DifferenceDescending))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("Absolute difference - ascending", DumbbellPlotSortMode.AbsoluteDifferenceAscending))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("Absolute difference - descending", DumbbellPlotSortMode.AbsoluteDifferenceDescending))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("Category - ascending", DumbbellPlotSortMode.CategoryAscending))
                .Items.Add(New ComboItem(Of DumbbellPlotSortMode)("Category - descending", DumbbellPlotSortMode.CategoryDescending))
                SelectComboValue(Me.cmbSortMode, DumbbellPlotSortMode.InputOrder)
            Finally
                .EndUpdate()
            End Try
        End With

        'Shared endpoint marker-style selector.
        With Me.cmdMarkerStyle
            .BeginUpdate()
            Try
                .Items.Clear()
                .DropDownStyle = ComboBoxStyle.DropDownList
                .Items.Add(New ComboItem(Of XlMarkerStyle)("Circle", XlMarkerStyle.xlMarkerStyleCircle))
                .Items.Add(New ComboItem(Of XlMarkerStyle)("Square", XlMarkerStyle.xlMarkerStyleSquare))
                .Items.Add(New ComboItem(Of XlMarkerStyle)("Triangle", XlMarkerStyle.xlMarkerStyleTriangle))
                .Items.Add(New ComboItem(Of XlMarkerStyle)("Diamond", XlMarkerStyle.xlMarkerStyleDiamond))
                .Items.Add(New ComboItem(Of XlMarkerStyle)("X", XlMarkerStyle.xlMarkerStyleX))
                .Items.Add(New ComboItem(Of XlMarkerStyle)("Plus", XlMarkerStyle.xlMarkerStylePlus))
                .Items.Add(New ComboItem(Of XlMarkerStyle)("Star", XlMarkerStyle.xlMarkerStyleStar))
                .Items.Add(New ComboItem(Of XlMarkerStyle)("Dash", XlMarkerStyle.xlMarkerStyleDash))
                SelectComboValue(Me.cmdMarkerStyle, XlMarkerStyle.xlMarkerStyleCircle)
            Finally
                .EndUpdate()
            End Try
        End With

        With Me.cmbConnectorLineStyle
            .BeginUpdate()
            Try
                .Items.Clear()
                .DropDownStyle = ComboBoxStyle.DropDownList
                .Items.Add(New ComboItem(Of DumbbellConnectorLineStyle)("Solid", DumbbellConnectorLineStyle.Solid))
                .Items.Add(New ComboItem(Of DumbbellConnectorLineStyle)("Dash", DumbbellConnectorLineStyle.Dash))
                .Items.Add(New ComboItem(Of DumbbellConnectorLineStyle)("Dot", DumbbellConnectorLineStyle.Dot))
                .Items.Add(New ComboItem(Of DumbbellConnectorLineStyle)("Dash-dot", DumbbellConnectorLineStyle.DashDot))
                .Items.Add(New ComboItem(Of DumbbellConnectorLineStyle)("Dash-dot-dot", DumbbellConnectorLineStyle.DashDotDot))
                SelectComboValue(Me.cmbConnectorLineStyle, DumbbellConnectorLineStyle.Solid)
            Finally
                .EndUpdate()
            End Try
        End With
    End Sub

    ''' <summary>
    ''' Applies renderer colors to the preview panels. NumericUpDown and TextBox
    ''' defaults remain those selected in the current Windows Forms Designer.
    ''' </summary>
    Private Sub InitializeAppearanceControls()
        Dim defaults As New DumbbellPlotAppearance()

        Me.pnlFirstMarkerColor.BackColor = ColorTranslator.FromOle(defaults.FirstMarkerColor)
        Me.pnlSecondMarkerColor.BackColor = ColorTranslator.FromOle(defaults.SecondMarkerColor)
        Me.pnlConnectorColor.BackColor = ColorTranslator.FromOle(defaults.ConnectorColor)
        Me.pnlAddObsColor.BackColor = ColorTranslator.FromOle(defaults.AuxiliaryMarkerColor)

        Me.pnlFirstMarkerColor.BorderStyle = BorderStyle.FixedSingle
        Me.pnlSecondMarkerColor.BorderStyle = BorderStyle.FixedSingle
        Me.pnlConnectorColor.BorderStyle = BorderStyle.FixedSingle
        Me.pnlAddObsColor.BorderStyle = BorderStyle.FixedSingle
    End Sub

    Private Shared Sub SelectComboValue(Of T)(comboBox As ComboBox, value As T)
        For itemIndex As Integer = 0 To comboBox.Items.Count - 1
            Dim item As ComboItem(Of T) = TryCast(comboBox.Items(itemIndex), ComboItem(Of T))
            If item IsNot Nothing AndAlso EqualityComparer(Of T).Default.Equals(item.Value, value) Then
                comboBox.SelectedIndex = itemIndex
                Return
            End If
        Next

        If comboBox.Items.Count > 0 Then comboBox.SelectedIndex = 0
    End Sub

    Private Shared Function GetComboValue(Of T)(comboBox As ComboBox,
                                                 controlDescription As String) As T
        Dim item As ComboItem(Of T) = TryCast(comboBox.SelectedItem, ComboItem(Of T))
        If item Is Nothing Then
            Throw New InvalidOperationException("Select " & controlDescription & ".")
        End If
        Return item.Value
    End Function

    Private Sub optOutputRange_CheckedChanged(sender As Object, e As System.EventArgs) Handles optOutputRange.CheckedChanged
        Me.UpdateOutputRangeState()
    End Sub

    Private Sub optWorksheet_CheckedChanged(sender As Object, e As System.EventArgs) Handles optWorksheet.CheckedChanged
        Me.UpdateOutputRangeState()
    End Sub

    Private Sub optWorkbook_CheckedChanged(sender As Object, e As System.EventArgs) Handles optWorkbook.CheckedChanged
        Me.UpdateOutputRangeState()
    End Sub

    Private Sub UpdateOutputRangeState()
        Me.RefEditOutput.Enabled = Me.optOutputRange.Checked
        If Me.optOutputRange.Checked AndAlso Me.RefEditOutput.CanFocus Then
            Me.RefEditOutput.txtAddress.Select()
        End If
    End Sub

    ''' <summary>
    ''' Validates the selected endpoint ranges, optional observation pair, output
    ''' destination, and user-entered axis settings.
    ''' </summary>
    ''' <returns>True when validation failed.</returns>
    Private Function CheckInputs() As Boolean
        Dim inputWorkbook As Workbook = Me.GetPrimaryInputWorkbook()


        Dim categoryRange As Range = Nothing
        If Not Me.TryResolveRange(Me.RefEdit_CategoryLabels,
                                  "Category labels",
                                  requireSingleColumn:=True,
                                  requireSingleArea:=True,
                                  resolvedRange:=categoryRange) Then
            Return True
        End If

        Dim firstRange As Range = Nothing
        If Not Me.TryResolveRange(Me.RefEdit_FirstValues,
                                  "First values",
                                  requireSingleColumn:=True,
                                  requireSingleArea:=True,
                                  resolvedRange:=firstRange) Then
            Return True
        End If

        Dim secondRange As Range = Nothing
        If Not Me.TryResolveRange(Me.RefEdit_SecondValues,
                                  "Second values",
                                  requireSingleColumn:=True,
                                  requireSingleArea:=True,
                                  resolvedRange:=secondRange) Then
            Return True
        End If

        If Not AreRangesOnSameWorksheet(categoryRange, firstRange) OrElse
           Not AreRangesOnSameWorksheet(categoryRange, secondRange) Then
            MsgBox("Category labels, First values, and Second values must be on the same worksheet.",
                   vbExclamation,
                   AppGlobals.gsAPP_TITLE)
            Return True
        End If

        If Not AreRangesRowAligned(categoryRange, firstRange) OrElse
           Not AreRangesRowAligned(categoryRange, secondRange) Then
            MsgBox("Category labels, First values, and Second values must start on the same row and contain the same number of rows.",
                   vbExclamation,
                   AppGlobals.gsAPP_TITLE)
            Return True
        End If

        Dim hasAuxCategory As Boolean = Not String.IsNullOrWhiteSpace(Me.RefEdit_AdditionalObservationCat.Address)
        Dim hasAuxValue As Boolean = Not String.IsNullOrWhiteSpace(Me.RefEdit_AdditionalObservationValues.Address)

        If hasAuxCategory Xor hasAuxValue Then
            MsgBox("Additional observation categories and observation values must either both be selected or both be left blank.",
                   vbExclamation,
                   AppGlobals.gsAPP_TITLE)
            Return True
        End If

        If hasAuxCategory Then
            Dim auxiliaryCategoryRange As Range = Nothing
            If Not Me.TryResolveRange(Me.RefEdit_AdditionalObservationCat,
                                      "Observation categories",
                                      requireSingleColumn:=True,
                                      requireSingleArea:=True,
                                      resolvedRange:=auxiliaryCategoryRange) Then
                Return True
            End If

            Dim auxiliaryValueRange As Range = Nothing
            If Not Me.TryResolveRange(Me.RefEdit_AdditionalObservationValues,
                                      "Observation values",
                                      requireSingleColumn:=True,
                                      requireSingleArea:=True,
                                      resolvedRange:=auxiliaryValueRange) Then
                Return True
            End If

            If Not AreRangesOnSameWorksheet(auxiliaryCategoryRange, auxiliaryValueRange) Then
                MsgBox("Observation categories and observation values must be on the same worksheet.",
                       vbExclamation,
                       AppGlobals.gsAPP_TITLE)
                Return True
            End If

            If Not AreRangesRowAligned(auxiliaryCategoryRange, auxiliaryValueRange) Then
                MsgBox("Observation categories and observation values must start on the same row and contain the same number of rows.",
                       vbExclamation,
                       AppGlobals.gsAPP_TITLE)
                Return True
            End If
        End If

        If Me.optOutputRange.Checked Then
            Dim outputRange As Range = Nothing
            If Not Me.TryResolveRange(Me.RefEditOutput,
                                      "Output range",
                                      requireSingleColumn:=False,
                                      requireSingleArea:=True,
                                      resolvedRange:=outputRange) Then
                Return True
            End If
        End If

        Try
            'Build both objects once during validation so an invalid sort/marker/axis
            'setting is reported before Excel chart creation begins.
            Dim ignoredOptions As DumbbellPlotOptions = Me.GetPlotOptions()
            Dim ignoredAppearance As DumbbellPlotAppearance = Me.GetPlotAppearance()
        Catch ex As ArgumentException
            MsgBox(ex.Message, vbExclamation, AppGlobals.gsAPP_TITLE)
            Return True
        Catch ex As InvalidOperationException
            MsgBox(ex.Message, vbExclamation, AppGlobals.gsAPP_TITLE)
            Return True
        End Try

        Return False
    End Function

    ''' <summary>
    ''' Resolves a RefEdit against the workbook captured by that RefEdit.
    ''' </summary>
    Private Function TryResolveRange(refEdit As Excel2007RefEdit,
                                     displayName As String,
                                     requireSingleColumn As Boolean,
                                     requireSingleArea As Boolean,
                                     ByRef resolvedRange As Range) As Boolean
        resolvedRange = Nothing

        If refEdit Is Nothing OrElse String.IsNullOrWhiteSpace(refEdit.Address) Then
            MsgBox(displayName & " range is empty. Please select a range.",
                   vbExclamation,
                   AppGlobals.gsAPP_TITLE)
            Return False
        End If

        Try
            If Object.ReferenceEquals(refEdit, Me.RefEditOutput) Then
                Dim address = refEdit.OutputAddress()
                Dim wb As Workbook = refEdit.ExcelWorkBook
                If wb Is Nothing Then Throw New ArgumentException("The selected output workbook is unavailable; select the destination again.")
                Dim ws As Worksheet = WorksheetFromRefAdress(address, wb)
                resolvedRange = ws.Range(Global.BESHStatNG.Excel.Common.SpreadsheetRangeAddress.Parse(address).Address)
            Else
                resolvedRange = refEdit.ResolveInputRange()
            End If

            If requireSingleArea AndAlso resolvedRange.Areas.Count <> 1 Then
                MsgBox(displayName & " must be one continuous range.",
                       vbExclamation,
                       AppGlobals.gsAPP_TITLE)
                Return False
            End If

            If requireSingleColumn AndAlso resolvedRange.Columns.Count <> 1 Then
                MsgBox(displayName & " must contain exactly one column.",
                       vbExclamation,
                       AppGlobals.gsAPP_TITLE)
                Return False
            End If

            Return True
        Catch ex As Exception
            MsgBox(displayName & ": " & ex.Message,
                   vbExclamation,
                   AppGlobals.gsAPP_TITLE)
            Return False
        End Try
    End Function

    Private Function ResolveRefEditRange(refEdit As Excel2007RefEdit) As Range
        If refEdit Is Nothing Then Throw New ArgumentNullException(NameOf(refEdit))
        Return refEdit.ResolveInputRange()
    End Function

    Private Shared Function AreRangesRowAligned(firstRange As Range, secondRange As Range) As Boolean
        If firstRange Is Nothing OrElse secondRange Is Nothing Then Return False
        Return WindowsPlotInputPlan.CanShareRows(
            WindowsInputRanges.PlanningReference(ExcelDnaSharedApplicationAdapter.ToRangeReference(firstRange), CInt(DirectCast(firstRange.Worksheet, Worksheet).Rows.Count)),
            WindowsInputRanges.PlanningReference(ExcelDnaSharedApplicationAdapter.ToRangeReference(secondRange), CInt(DirectCast(secondRange.Worksheet, Worksheet).Rows.Count)))
    End Function

    Private Shared Function AreRangesOnSameWorksheet(firstRange As Range, secondRange As Range) As Boolean
        If firstRange Is Nothing OrElse secondRange Is Nothing Then Return False

        Dim firstWorksheet As Worksheet = TryCast(firstRange.Parent, Worksheet)
        Dim secondWorksheet As Worksheet = TryCast(secondRange.Parent, Worksheet)
        If firstWorksheet Is Nothing OrElse secondWorksheet Is Nothing Then Return False

        Dim firstWorkbook As Workbook = TryCast(firstWorksheet.Parent, Workbook)
        Dim secondWorkbook As Workbook = TryCast(secondWorksheet.Parent, Workbook)
        If firstWorkbook Is Nothing OrElse secondWorkbook Is Nothing Then Return False

        Return String.Equals(firstWorkbook.FullName,
                             secondWorkbook.FullName,
                             StringComparison.OrdinalIgnoreCase) AndAlso
               String.Equals(firstWorksheet.Name,
                             secondWorksheet.Name,
                             StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function GetPrimaryInputWorkbook() As Workbook
        Dim wb As Workbook = Me.RefEdit_CategoryLabels.ExcelWorkBook
        If wb Is Nothing Then Throw New ArgumentException("The selected input workbook is unavailable; select the range again.")
        Return wb
    End Function

    Private Shared Function IsAxisDataValue(rawValue As Object) As Boolean
        If rawValue Is Nothing OrElse rawValue Is DBNull.Value Then Return False

        If TypeOf rawValue Is DateTime Then Return True

        Dim numericValue As Double
        If TypeOf rawValue Is Byte OrElse
           TypeOf rawValue Is SByte OrElse
           TypeOf rawValue Is Short OrElse
           TypeOf rawValue Is UShort OrElse
           TypeOf rawValue Is Integer OrElse
           TypeOf rawValue Is UInteger OrElse
           TypeOf rawValue Is Long OrElse
           TypeOf rawValue Is ULong OrElse
           TypeOf rawValue Is Single OrElse
           TypeOf rawValue Is Double OrElse
           TypeOf rawValue Is Decimal Then
            Try
                numericValue = Convert.ToDouble(rawValue, CultureInfo.InvariantCulture)
                Return Not Double.IsNaN(numericValue) AndAlso Not Double.IsInfinity(numericValue)
            Catch
                Return False
            End Try
        End If

        Dim text As String = TryCast(rawValue, String)
        If text Is Nothing Then Return False
        text = text.Trim()
        If text.Length = 0 Then Return False

        If Double.TryParse(text,
                           NumberStyles.Float Or NumberStyles.AllowThousands,
                           CultureInfo.CurrentCulture,
                           numericValue) OrElse
           Double.TryParse(text,
                           NumberStyles.Float Or NumberStyles.AllowThousands,
                           CultureInfo.InvariantCulture,
                           numericValue) Then
            Return Not Double.IsNaN(numericValue) AndAlso Not Double.IsInfinity(numericValue)
        End If

        Dim dateValue As DateTime
        Return DateTime.TryParse(text,
                                 CultureInfo.CurrentCulture,
                                 DateTimeStyles.AllowWhiteSpaces,
                                 dateValue) OrElse
               DateTime.TryParse(text,
                                 CultureInfo.InvariantCulture,
                                 DateTimeStyles.AllowWhiteSpaces,
                                 dateValue)
    End Function

    ''' <summary>
    ''' Removes one leading header row when the first endpoint row is not valid axis
    ''' data but the following row is. This allows convenient full-column selections
    ''' such as A:A, B:B and C:C when row 1 contains column headings.
    ''' </summary>
    Private Shared Sub RemoveEndpointHeaderIfPresent(ByRef categories As Object(),
                                                      ByRef firstValues As Object(),
                                                      ByRef secondValues As Object())
        If categories Is Nothing OrElse firstValues Is Nothing OrElse secondValues Is Nothing Then Return
        If categories.Length < 2 OrElse firstValues.Length < 2 OrElse secondValues.Length < 2 Then Return

        Dim firstRowIsData As Boolean = IsAxisDataValue(firstValues(0)) AndAlso IsAxisDataValue(secondValues(0))
        Dim secondRowIsData As Boolean = IsAxisDataValue(firstValues(1)) AndAlso IsAxisDataValue(secondValues(1))

        If Not firstRowIsData AndAlso secondRowIsData Then
            categories = Global.BESHStatNG.Excel.Common.VectorHeaderTailPolicy.DropFirstOrEmpty(categories)
            firstValues = Global.BESHStatNG.Excel.Common.VectorHeaderTailPolicy.DropFirstOrEmpty(firstValues)
            secondValues = Global.BESHStatNG.Excel.Common.VectorHeaderTailPolicy.DropFirstOrEmpty(secondValues)
        End If
    End Sub

    ''' <summary>
    ''' Removes one leading header row from the optional observation pair when its
    ''' value column starts with text and the following row contains numeric/date data.
    ''' </summary>
    Private Shared Sub RemoveAuxiliaryHeaderIfPresent(ByRef categories As Object(),
                                                       ByRef values As Object())
        If categories Is Nothing OrElse values Is Nothing Then Return
        If categories.Length < 2 OrElse values.Length < 2 Then Return

        If Not IsAxisDataValue(values(0)) AndAlso IsAxisDataValue(values(1)) Then
            categories = Global.BESHStatNG.Excel.Common.VectorHeaderTailPolicy.DropFirstOrEmpty(categories)
            values = Global.BESHStatNG.Excel.Common.VectorHeaderTailPolicy.DropFirstOrEmpty(values)
        End If
    End Sub

    Private Function GetPlotOptions() As DumbbellPlotOptions
        Return New DumbbellPlotOptions With {
            .SortMode = GetComboValue(Of DumbbellPlotSortMode)(Me.cmbSortMode, "how categories should be sorted"),
            .ReverseCategoryOrder = Me.ckReverseCategoryOrder.Checked,
            .OmitIncompleteRows = Me.ckOmitIncompleteRows.Checked,
            .AuxiliaryJitterFraction = CDbl(Me.nudAddObsJitter.Value)
        }
    End Function

    Private Function GetPlotAppearance() As DumbbellPlotAppearance
        Dim xMinimum As Nullable(Of Double) = ParseOptionalAxisValue(Me.txtXAxisMinimum.Text, "X minimum", allowDate:=True)
        Dim xMaximum As Nullable(Of Double) = ParseOptionalAxisValue(Me.txtXAxisMaximum.Text, "X maximum", allowDate:=True)
        Dim majorUnit As Nullable(Of Double) = ParseOptionalAxisValue(Me.txtXAxisMajorUnit.Text, "Major interval", allowDate:=False)

        If majorUnit.HasValue AndAlso majorUnit.Value <= 0.0R Then
            Throw New ArgumentException("Major interval must be greater than zero.")
        End If
        If xMinimum.HasValue AndAlso xMaximum.HasValue AndAlso xMinimum.Value >= xMaximum.Value Then
            Throw New ArgumentException("X minimum must be smaller than X maximum.")
        End If

        Dim markerStyle As XlMarkerStyle = GetComboValue(Of XlMarkerStyle)(Me.cmdMarkerStyle, "an endpoint marker style")
        Dim hasAuxiliary As Boolean = Not String.IsNullOrWhiteSpace(Me.RefEdit_AdditionalObservationCat.Address) AndAlso
                                      Not String.IsNullOrWhiteSpace(Me.RefEdit_AdditionalObservationValues.Address)

        Return New DumbbellPlotAppearance With {
            .ChartTitle = Me.txtChartTitle.Text.Trim(),
            .XAxisTitle = Me.txtXAxisTitle.Text.Trim(),
            .FirstSeriesName = Me.txtFirstSeriesName.Text.Trim(),
            .SecondSeriesName = Me.txtSecondSeriesName.Text.Trim(),
            .AuxiliarySeriesName = Me.txtAdditionalSeriesName.Text.Trim(),
            .ShowLegend = Me.ckShowLegend.Checked,
            .ShowConnectors = True,
            .ShowAuxiliaryObservations = hasAuxiliary,
            .ShowCategoryLabels = True,
            .ShowEndpointValueLabels = Me.ckShowEndpointValueLabels.Checked,
            .FirstMarkerStyle = markerStyle,
            .SecondMarkerStyle = markerStyle,
            .AuxiliaryMarkerStyle = XlMarkerStyle.xlMarkerStyleCircle,
            .FirstMarkerSize = Decimal.ToInt32(Me.nudMarkerSize.Value),
            .SecondMarkerSize = Decimal.ToInt32(Me.nudMarkerSize.Value),
            .AuxiliaryMarkerSize = Decimal.ToInt32(Me.nudAddObsMarkerSize.Value),
            .FirstMarkerColor = ColorTranslator.ToOle(Me.pnlFirstMarkerColor.BackColor),
            .SecondMarkerColor = ColorTranslator.ToOle(Me.pnlSecondMarkerColor.BackColor),
            .AuxiliaryMarkerColor = ColorTranslator.ToOle(Me.pnlAddObsColor.BackColor),
            .AuxiliaryMarkerTransparency = CSng(Me.nudAddObsTransparency.Value / 100D),
            .ConnectorColor = ColorTranslator.ToOle(Me.pnlConnectorColor.BackColor),
            .ConnectorWeight = CSng(Me.nudConnectorWidth.Value),
            .ConnectorTransparency = CSng(Me.nudConnectorTransparency.Value / 100D),
            .ConnectorLineStyle = GetComboValue(Of DumbbellConnectorLineStyle)(Me.cmbConnectorLineStyle, "a connector line style"),
            .ShowVerticalGridlines = Me.ckShowVerticalGridlines.Checked,
            .ShowHorizontalGridlines = Me.ckShowHorizontalGridlines.Checked,
            .XAxisMinimum = xMinimum,
            .XAxisMaximum = xMaximum,
            .XAxisMajorUnit = majorUnit,
            .XAxisNumberFormat = Me.txtXAxisNumberFormat.Text.Trim()
        }
    End Function

    Private Shared Function ParseOptionalAxisValue(text As String,
                                                   displayName As String,
                                                   allowDate As Boolean) As Nullable(Of Double)
        If String.IsNullOrWhiteSpace(text) Then Return Nothing

        Dim trimmed As String = text.Trim()
        Dim numericValue As Double
        If Double.TryParse(trimmed,
                           NumberStyles.Float Or NumberStyles.AllowThousands,
                           CultureInfo.CurrentCulture,
                           numericValue) OrElse
           Double.TryParse(trimmed,
                           NumberStyles.Float Or NumberStyles.AllowThousands,
                           CultureInfo.InvariantCulture,
                           numericValue) Then
            If Double.IsNaN(numericValue) OrElse Double.IsInfinity(numericValue) Then
                Throw New ArgumentException(displayName & " must be finite.")
            End If
            Return numericValue
        End If

        If allowDate Then
            Dim dateValue As DateTime
            If DateTime.TryParse(trimmed,
                                 CultureInfo.CurrentCulture,
                                 DateTimeStyles.AllowWhiteSpaces,
                                 dateValue) OrElse
               DateTime.TryParse(trimmed,
                                 CultureInfo.InvariantCulture,
                                 DateTimeStyles.AllowWhiteSpaces,
                                 dateValue) Then
                Return dateValue.ToOADate()
            End If
        End If

        If allowDate Then
            Throw New ArgumentException(displayName & " must be a valid number or date.")
        End If
        Throw New ArgumentException(displayName & " must be a valid number.")
    End Function

    Private Sub btCompute_Click(sender As Object, e As System.EventArgs) Handles btCompute.Click
        Dim previousCursor As Cursor = Me.Cursor

        Try
            If Me.CheckInputs() Then Exit Sub

            Me.Cursor = Cursors.WaitCursor
            Me.btCompute.Enabled = False

            Dim inputWorkbook As Workbook = Me.GetPrimaryInputWorkbook()
            If inputWorkbook Is Nothing Then Throw New InvalidOperationException("No input workbook is available.")


            Dim categoryRange As Range = Me.ResolveRefEditRange(Me.RefEdit_CategoryLabels)
            Dim firstRange As Range = Me.ResolveRefEditRange(Me.RefEdit_FirstValues)
            Dim secondRange As Range = Me.ResolveRefEditRange(Me.RefEdit_SecondValues)

            Dim inputRanges As New List(Of Range) From {categoryRange, firstRange, secondRange}
            Dim inputControls As New List(Of Excel2007RefEdit) From {Me.RefEdit_CategoryLabels, Me.RefEdit_FirstValues, Me.RefEdit_SecondValues}
            Dim alignmentGroups As New List(Of Integer) From {0, 0, 0}
            Dim hasAuxiliary As Boolean = Not String.IsNullOrWhiteSpace(Me.RefEdit_AdditionalObservationCat.Address) AndAlso
                                          Not String.IsNullOrWhiteSpace(Me.RefEdit_AdditionalObservationValues.Address)
            If hasAuxiliary Then
                inputRanges.Add(Me.ResolveRefEditRange(Me.RefEdit_AdditionalObservationCat))
                inputRanges.Add(Me.ResolveRefEditRange(Me.RefEdit_AdditionalObservationValues))
                inputControls.Add(Me.RefEdit_AdditionalObservationCat)
                inputControls.Add(Me.RefEdit_AdditionalObservationValues)
                alignmentGroups.Add(1) : alignmentGroups.Add(1)
            End If
            Dim acquisition = WindowsPlotInputPlan.Create(inputRanges, alignmentGroups.ToArray(), controls:=inputControls.ToArray())
            Dim categories As Object() = acquisition.ReadVector(0)
            Dim firstValues As Object() = acquisition.ReadVector(1)
            Dim secondValues As Object() = acquisition.ReadVector(2)
            RemoveEndpointHeaderIfPresent(categories, firstValues, secondValues)

            Dim options As DumbbellPlotOptions = Me.GetPlotOptions()
            Dim result As DumbbellPlotResult

            If hasAuxiliary Then
                Dim auxiliaryCategories As Object() = acquisition.ReadVector(3)
                Dim auxiliaryValues As Object() = acquisition.ReadVector(4)
                RemoveAuxiliaryHeaderIfPresent(auxiliaryCategories, auxiliaryValues)

                result = Global.BESHStatNG.Core.DumbbellPlotCore.ComputeWithAuxiliary(categories,
                                                           firstValues,
                                                           secondValues,
                                                           auxiliaryCategories,
                                                           auxiliaryValues,
                                                           options)
            Else
                result = Global.BESHStatNG.Core.DumbbellPlotCore.Compute(categories, firstValues, secondValues, options)
            End If

            Dim appearance As DumbbellPlotAppearance = Me.GetPlotAppearance()
            Dim outputWorksheet As Worksheet = Nothing
            Dim chartAnchor As Range = Nothing
            acquisition.EnsureCurrent()
            Me.ResolveOutputTarget(inputWorkbook, outputWorksheet, chartAnchor)

            DirectCast(outputWorksheet.Parent, Workbook).Activate()
            outputWorksheet.Activate()

            DumbbellPlotExcel.AddChart(outputWorksheet,
                                       result,
                                       appearance,
                                       CDbl(chartAnchor.Left),
                                       CDbl(chartAnchor.Top),
                                       CDbl(Me.nudChartWidth.Value),
                                       CDbl(Me.nudChartHeight.Value))
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex,
                                            False,
                                            True,
                                            "Unable to create the dumbbell plot")
        Finally
            Me.btCompute.Enabled = True
            Me.Cursor = previousCursor
        End Try
    End Sub

    ''' <summary>
    ''' Resolves the standard BESHStatNG graphical output choices to one worksheet
    ''' and top-left chart anchor. No cells are overwritten by the chart renderer.
    ''' </summary>
    Private Sub ResolveOutputTarget(inputWorkbook As Workbook,
                                    ByRef outputWorksheet As Worksheet,
                                    ByRef chartAnchor As Range)
        outputWorksheet = Nothing
        chartAnchor = Nothing

        If Me.optWorkbook.Checked Then
            Dim wb As Workbook = AppGlobals.app.Workbooks.Add()
            outputWorksheet = DirectCast(wb.Worksheets(1), Worksheet)
            chartAnchor = DirectCast(outputWorksheet.Cells(1, 1), Range)
            Return
        End If

        If Me.optWorksheet.Checked Then
            If inputWorkbook Is Nothing Then Throw New ArgumentNullException(NameOf(inputWorkbook))

            outputWorksheet = DirectCast(inputWorkbook.Worksheets.Add(), Worksheet)
            chartAnchor = DirectCast(outputWorksheet.Cells(1, 1), Range)
            Return
        End If

        If Me.optOutputRange.Checked Then
            Dim selectedRange As Range = Nothing
            If Not Me.TryResolveRange(Me.RefEditOutput,
                                      "Output range",
                                      requireSingleColumn:=False,
                                      requireSingleArea:=True,
                                      resolvedRange:=selectedRange) Then
                Throw New ArgumentException("A valid output range is required.")
            End If

            outputWorksheet = TryCast(selectedRange.Parent, Worksheet)
            If outputWorksheet Is Nothing Then Throw New InvalidOperationException("Unable to resolve the output worksheet.")
            chartAnchor = DirectCast(selectedRange.Cells(1, 1), Range)
            Return
        End If

        Throw New InvalidOperationException("Select an output destination.")
    End Sub

    Private Sub btnFirstMarkerColor_Click(sender As Object, e As System.EventArgs) Handles btnFirstMarkerColor.Click
        SelectColor(Me.pnlFirstMarkerColor)
    End Sub

    Private Sub btnSecondMarkerColor_Click(sender As Object, e As System.EventArgs) Handles btnSecondMarkerColor.Click
        SelectColor(Me.pnlSecondMarkerColor)
    End Sub

    Private Sub btnConnectorColor_Click(sender As Object, e As System.EventArgs) Handles btnConnectorColor.Click
        SelectColor(Me.pnlConnectorColor)
    End Sub

    Private Sub btnAddObsColor_Click(sender As Object, e As System.EventArgs) Handles btnAddObsColor.Click
        SelectColor(Me.pnlAddObsColor)
    End Sub

    Private Shared Sub SelectColor(previewPanel As Panel)
        Using dialog As New ColorDialog()
            dialog.AllowFullOpen = True
            dialog.AnyColor = True
            dialog.FullOpen = True
            dialog.Color = previewPanel.BackColor

            If dialog.ShowDialog() = DialogResult.OK Then
                previewPanel.BackColor = dialog.Color
            End If
        End Using
    End Sub

End Class
