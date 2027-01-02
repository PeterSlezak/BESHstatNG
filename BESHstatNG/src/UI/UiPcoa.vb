Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

Public Class UiPcoa
    Private ReadOnly reportSession As New WorksheetReportSession()
    Private request As CancellationTokenSource
    Private fitted As PcoaAnalysisResult
    Private descriptorSnapshot As SpreadsheetRangeData
    Private retainedRanges As InteropExcel.Range()
    Private inputNotice As String
    Private loading As Boolean = True
#If DEBUG Then
    Friend BeforeFitEvaluation As Action(Of CancellationToken)
#End If

    Public Sub New()
        InitializeComponent()
        Tag = HelpTopic.PrincipalCoordinatesAnalysis
        Me.WireHelp(pcoaHelp)
        For Each edit In {inputRange, labelRange, weightRange, descriptorRange, RefEditOutput}
            edit.ExcelConnector = AppGlobals.app
        Next
        modeChoice.Items.AddRange({"Distance matrix", "Raw observations", "Condensed distances"})
        layoutChoice.Items.AddRange({"Numeric block", "Column headings", "Leading IDs", "Column headings and leading IDs"})
        metricChoice.Items.AddRange({"Euclidean", "Manhattan", "Maximum (Chebyshev)", "Minkowski", "Canberra", "Binary (Jaccard)", "Bray–Curtis"})
        correctionChoice.Items.AddRange({"None", "Lingoes", "Cailliez"})
        matrixChoice.Items.AddRange({"None", "Original dissimilarities", "Effective dissimilarities", "Centered Gram B", "Weighted Gram S",
                                     "Centered squared distances −2B", "Weighted centered squared distances −2S", "Fitted distances", "Residuals"})
        RestoreDefaults()
    End Sub

    Private Sub RestoreDefaults()
        loading = True
        modeChoice.SelectedIndex = 0
        layoutChoice.SelectedIndex = 0
        metricChoice.SelectedIndex = 0
        correctionChoice.SelectedIndex = 0
        optWorksheet.Checked = True
        matrixChoice.SelectedIndex = 0
        xText.Text = "1"
        yText.Text = "2"
        powerText.Text = "2"
        warningText.Text = 0.01.ToString(CultureInfo.CurrentCulture)
        For Each box In {scaleBox, omitBox, labelsBox, screeBox, cumulativeBox, shepardBox, pairsBox, negativeBox, vectorsBox}
            box.Checked = False
        Next
        mapBox.Checked = True
        descriptorHeaders.Checked = True
        For Each box In {featureText, groupText, idText, weightText, dimensionsText}
            box.Clear()
        Next
        loading = False
        ClearFit()
        UpdateControls()
    End Sub

    Private Sub ClearFit()
        request?.Cancel()
        reportSession.Dispose()
        fitted = Nothing
        descriptorSnapshot = Nothing
        retainedRanges = Nothing
        statusText.Clear()
    End Sub

    Private Sub InputEdited(sender As Object, args As Global.System.EventArgs) Handles inputRange.Changed, labelRange.Changed,
            weightRange.Changed, descriptorRange.Changed, modeChoice.SelectedIndexChanged, layoutChoice.SelectedIndexChanged,
            metricChoice.SelectedIndexChanged, correctionChoice.SelectedIndexChanged, featureText.TextChanged,
            groupText.TextChanged, idText.TextChanged, weightText.TextChanged, dimensionsText.TextChanged,
            powerText.TextChanged, warningText.TextChanged, scaleBox.CheckedChanged, omitBox.CheckedChanged
        If loading Then Return
        If modeChoice.SelectedIndex = CInt(PcoaInputMode.Condensed) AndAlso layoutChoice.SelectedIndex <> 0 Then
            layoutChoice.SelectedIndex = 0
        End If
        ClearFit()
        UpdateControls()
    End Sub

    Private Function SelectedDestination() As Integer
        If optOutputRange.Checked Then Return CInt(SpreadsheetOutputDestination.CurrentWorksheet)
        If optWorksheet.Checked Then Return CInt(SpreadsheetOutputDestination.NewWorksheet)
        If optWorkbook.Checked Then Return CInt(SpreadsheetOutputDestination.NewWorkbook)
        Throw New InvalidOperationException("Choose an output destination.")
    End Function

    Private Sub OutputEdited(sender As Object, args As Global.System.EventArgs) Handles optOutputRange.CheckedChanged,
            optWorksheet.CheckedChanged, optWorkbook.CheckedChanged, RefEditOutput.Changed,
            matrixChoice.SelectedIndexChanged, xText.TextChanged, yText.TextChanged, mapBox.CheckedChanged,
            labelsBox.CheckedChanged, screeBox.CheckedChanged, cumulativeBox.CheckedChanged, shepardBox.CheckedChanged,
            pairsBox.CheckedChanged, negativeBox.CheckedChanged, vectorsBox.CheckedChanged, descriptorHeaders.CheckedChanged
        If loading Then Return
        request?.Cancel()
        UpdateControls()
        If sender Is optOutputRange AndAlso optOutputRange.Checked AndAlso RefEditOutput.CanFocus Then
            RefEditOutput.txtAddress.Select()
        End If
    End Sub

    Private Sub UpdateControls()
        Dim raw = modeChoice.SelectedIndex = CInt(PcoaInputMode.Raw)
        Dim scalable = raw AndAlso metricChoice.SelectedIndex <> CInt(PcoaMetric.Binary) AndAlso metricChoice.SelectedIndex <> CInt(PcoaMetric.BrayCurtis)
        layoutChoice.Enabled = modeChoice.SelectedIndex <> CInt(PcoaInputMode.Condensed)
        metricChoice.Enabled = raw
        powerText.Enabled = raw AndAlso metricChoice.SelectedIndex = CInt(PcoaMetric.Minkowski)
        scaleBox.Enabled = scalable
        omitBox.Enabled = raw
        featureText.Enabled = raw
        groupText.Enabled = raw
        idText.Enabled = raw AndAlso layoutChoice.SelectedIndex < CInt(PcoaInputLayout.Rows)
        weightText.Enabled = raw
        labelRange.Enabled = layoutChoice.SelectedIndex < CInt(PcoaInputLayout.Rows)
        RefEditOutput.Enabled = optOutputRange.Checked
        labelsBox.Enabled = mapBox.Checked
        xText.Enabled = mapBox.Checked
        yText.Enabled = mapBox.Checked
        runButton.Text = If(fitted Is Nothing, "&Run", "&Write results")
    End Sub

    Private Function OptionsSnapshot() As PcoaAnalysisOptions
        Dim mode = CType(modeChoice.SelectedIndex, PcoaInputMode)
        Dim metric = CType(metricChoice.SelectedIndex, PcoaMetric)
        Dim dimensions = dimensionsText.Text.Trim()
        Dim selected = PcoaWorksheetContract.ReadOptions(
            SpreadsheetCellValue.TextCell(mode.ToString()),
            If(String.Equals(dimensions, "all", StringComparison.OrdinalIgnoreCase), SpreadsheetCellValue.TextCell("all"), OptionalNumber(dimensions, "dimensions")),
            SpreadsheetCellValue.TextCell(CType(correctionChoice.SelectedIndex, PcoaCorrection).ToString()),
            If(mode = PcoaInputMode.Raw, SpreadsheetCellValue.TextCell(metric.ToString()), Nothing),
            If(mode = PcoaInputMode.Raw, SpreadsheetCellValue.BooleanCell(scaleBox.Enabled AndAlso scaleBox.Checked), Nothing),
            SpreadsheetCellValue.TextCell(CType(layoutChoice.SelectedIndex, PcoaInputLayout).ToString()),
            If(powerText.Enabled, OptionalNumber(powerText.Text, "Minkowski p"), Nothing),
            If(mode = PcoaInputMode.Raw AndAlso omitBox.Checked, SpreadsheetCellValue.TextCell("listwise"), Nothing),
            If(String.IsNullOrWhiteSpace(warningText.Text), SpreadsheetCellValue.BooleanCell(False), OptionalNumber(warningText.Text, "warning threshold")))
        If mode = PcoaInputMode.Raw Then
            selected.LabelColumn = If(idText.Enabled, ColumnNumber(idText.Text) - 1, -1)
            selected.WeightColumn = ColumnNumber(weightText.Text) - 1
            selected.GroupColumn = ColumnNumber(groupText.Text) - 1
            If Not String.IsNullOrWhiteSpace(featureText.Text) Then
                selected.FeatureColumns = featureText.Text.Split(","c).Select(Function(value) ColumnNumber(value) - 1).ToArray()
            End If
        End If
        selected.ShowMap = mapBox.Checked
        selected.ShowLabels = labelsBox.Checked
        selected.ShowScree = screeBox.Checked
        selected.ShowCumulative = cumulativeBox.Checked
        selected.ShowShepard = shepardBox.Checked
        selected.ShowPairs = pairsBox.Checked
        selected.ShowNegativeAxes = negativeBox.Checked
        selected.ShowVectors = vectorsBox.Checked
        selected.ShowMatrix = If(matrixChoice.SelectedIndex > 0, CType(matrixChoice.SelectedIndex - 1, PcoaMatrix?), Nothing)
        If mapBox.Checked Then
            selected.AxisX = ColumnNumber(xText.Text)
            selected.AxisY = ColumnNumber(yText.Text)
            If selected.AxisX < 1 OrElse selected.AxisY < 1 OrElse selected.AxisX = selected.AxisY Then
                Throw New ArgumentException("Choose two distinct positive axis numbers.")
            End If
        End If
        Return selected
    End Function

    Private Shared Function OptionalNumber(text As String, role As String) As SpreadsheetCellValue
        If String.IsNullOrWhiteSpace(text) Then Return Nothing
        Dim value As Double
        If Not Double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, value) OrElse
            Double.IsInfinity(value) OrElse Double.IsNaN(value) Then Throw New ArgumentException($"Enter a finite number for {role}.")
        Return SpreadsheetCellValue.NumberCell(value)
    End Function

    Private Shared Function ColumnNumber(text As String) As Integer
        If String.IsNullOrWhiteSpace(text) Then Return 0
        Dim value As Integer
        If Not Integer.TryParse(text, NumberStyles.Integer, CultureInfo.CurrentCulture, value) OrElse value < 0 Then
            Throw New ArgumentException("Enter a nonnegative whole column or axis number.")
        End If
        Return value
    End Function

    Private Sub ValidateClick(sender As Object, args As Global.System.EventArgs) Handles validateButton.Click
        WindowsCompetingRiskWorkflow.StartOnFormThread(Me, Sub() StartFit(True))
    End Sub

    Private Sub RunClick(sender As Object, args As Global.System.EventArgs) Handles runButton.Click
        WindowsCompetingRiskWorkflow.StartOnFormThread(Me, Sub() StartFit(False))
    End Sub

    Private Async Sub StartFit(validateOnly As Boolean)
        Await Execute(validateOnly)
    End Sub

    Friend Async Function Execute(validateOnly As Boolean) As Task
        If request IsNot Nothing Then Return
        request = New CancellationTokenSource()
        Dim token = request.Token
        runButton.Enabled = False
        validateButton.Enabled = False
        stopButton.Text = "&Cancel"
        Try
            Dim options = OptionsSnapshot()
            Dim headers = descriptorHeaders.Checked
            Dim destination = SelectedDestination()
            Dim useRange = (destination = CInt(SpreadsheetOutputDestination.CurrentWorksheet))
            Dim outputAddress = If(useRange, RefEditOutput.OutputAddress(), Nothing)
            Dim outputBook = If(useRange, RefEditOutput.ExcelWorkBook, Nothing)
            Dim checkDestination As Action = Sub()
                token.ThrowIfCancellationRequested()
                If SelectedDestination() <> destination OrElse
                    (useRange AndAlso (RefEditOutput.OutputAddress() <> outputAddress OrElse RefEditOutput.ExcelWorkBook IsNot outputBook)) Then
                    Throw New InvalidOperationException("The selected destination changed during PCoA.")
                End If
            End Sub
            Dim model = fitted
            Dim descriptors = descriptorSnapshot
            If model IsNot Nothing Then
                Try
                    reportSession.EnsureCurrent()
                Catch ex As Exception When TypeOf ex Is DocumentLifecycleException OrElse TypeOf ex Is ArgumentException OrElse
                    TypeOf ex Is Runtime.InteropServices.COMException
                    ClearFit()
                    Throw
                End Try
            End If
            If model Is Nothing Then
                Dim main As SpreadsheetRangeData
                Dim labels As SpreadsheetRangeData = Nothing
                Dim weights As SpreadsheetRangeData = Nothing
                Dim keepLabels = labelRange.Enabled AndAlso Not String.IsNullOrWhiteSpace(labelRange.Address)
                Dim keepWeights = Not String.IsNullOrWhiteSpace(weightRange.Address)
                Dim keepDescriptors = Not String.IsNullOrWhiteSpace(descriptorRange.Address)
                Dim refs As New List(Of Excel2007RefEdit) From {inputRange}
                If keepLabels Then refs.Add(labelRange)
                If keepWeights Then refs.Add(weightRange)
                If keepDescriptors Then refs.Add(descriptorRange)
                Using WindowsWorksheetIo.BeginCommand()
                    ' A typed address can populate a previously empty role without a sheet selection event.
                    Dim roles = {inputRange, labelRange, weightRange, descriptorRange}
                    Dim addresses = roles.Select(Function(edit) edit.Address).ToArray()
                    reportSession.Begin(refs.ToArray(), Function() Not IsDisposed AndAlso
                        addresses.SequenceEqual(roles.Select(Function(edit) edit.Address), StringComparer.Ordinal))
                    retainedRanges = refs.Select(Function(edit) edit.ResolveInputRange()).ToArray()
                    Dim shape = ExcelDnaSharedApplicationAdapter.ToRangeReference(retainedRanges(0))
                    Dim count = PcoaApplicationService.CheckSelection(shape.RowCount, shape.ColumnCount, options)
                    Dim index = 1
                    If keepLabels Then
                        VerifyVector(ExcelDnaSharedApplicationAdapter.ToRangeReference(retainedRanges(index)), count)
                        index += 1
                    End If
                    If keepWeights Then
                        VerifyVector(ExcelDnaSharedApplicationAdapter.ToRangeReference(retainedRanges(index)), count)
                        index += 1
                    End If
                    If keepDescriptors Then
                        Dim descriptorShape = ExcelDnaSharedApplicationAdapter.ToRangeReference(retainedRanges(index))
                        If descriptorShape.RowCount <> count + If(headers, 1, 0) OrElse
                            descriptorShape.ColumnCount > PcoaDistances.MaximumFeatures Then
                            Throw New ArgumentException("Use one descriptor row per input object, with the selected heading convention.")
                        End If
                    End If
                    Dim allowance = WindowsWorksheetIo.Capture().Input.BeginAcquisition()
                    For Each range In retainedRanges
                        token.ThrowIfCancellationRequested()
                        If range.Areas.Count <> 1 Then Throw New ArgumentException("Select one contiguous range for each PCoA role.")
                        Dim reference = ExcelDnaSharedApplicationAdapter.ToRangeReference(range)
                        Dim sheet = DirectCast(range.Worksheet, InteropExcel.Worksheet)
                        Dim admitted = allowance.AdmitRectangle(WindowsWorksheetIo.Identity(sheet.Parent), WindowsWorksheetIo.Identity(sheet),
                            reference.RowCount, Enumerable.Range(reference.StartColumn, reference.ColumnCount).ToArray(),
                            Enumerable.Repeat(reference.StartRow, reference.ColumnCount).ToArray())
                        If admitted.WasTruncated Then Throw New ArgumentException("The selected PCoA ranges exceed the worksheet input allowance.")
                    Next
                    Dim snapshots = ExcelDnaSharedApplicationAdapter.ToRangeSetData(retainedRanges, InputSizeLimits.NativeWorksheet, token)
                    main = snapshots.Ranges(0)
                    index = 1
                    If keepLabels Then
                        labels = snapshots.Ranges(index)
                        index += 1
                    End If
                    If keepWeights Then
                        weights = snapshots.Ranges(index)
                        index += 1
                    End If
                    descriptors = If(keepDescriptors, snapshots.Ranges(index), Nothing)
                    inputNotice = WindowsWorksheetIo.InputDisclosure()
                End Using
#If DEBUG Then
                Dim beforeFit = BeforeFitEvaluation
#End If
                model = Await Task.Run(Function()
#If DEBUG Then
                                           beforeFit?.Invoke(token)
#End If
                                           Return PcoaApplicationService.Fit(main, options, labels, weights, token)
                                       End Function, token)
                token.ThrowIfCancellationRequested()
                reportSession.EnsureCurrent()
                checkDestination()
                fitted = model
                descriptorSnapshot = descriptors
            End If
            Dim captured = model
            Dim output = Await Task.Run(Function() PcoaReport.Create(captured, options, token, descriptors, headers), token)
            token.ThrowIfCancellationRequested()
            reportSession.EnsureCurrent()
            checkDestination()
            Dim summary = PcoaWorksheetContract.Summary(model)
            Dim lines As New List(Of String)
            For i = 1 To summary.GetUpperBound(0)
                lines.Add(Convert.ToString(summary(i, 0), CultureInfo.CurrentCulture) & "  " &
                          Convert.ToString(summary(i, 1), CultureInfo.CurrentCulture))
            Next
            For Each plot In output.Artifacts.OfType(Of OutputPlotArtifact)()
                Dim chart = plot.Data.PreparedXY
                If chart.Availability = ChartAvailability.ScientificUnavailable Then lines.Add(chart.Diagnostic)
                lines.AddRange(chart.Warnings.Select(Function(note) note.Text))
            Next
            statusText.Lines = lines.ToArray()
            If validateOnly Then Return

            Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
            Dim ready = AncovaChartExcel.Prepare(output, drawings)
            reportSession.Complete(ready, inputNotice, Nothing, drawings)
            reportSession.Publish(Me, RefEditOutput, AddressOf SelectedDestination, verify:=checkDestination,
                newWorksheetBook:=inputRange.ExcelWorkBook, sourceRanges:=retainedRanges,
                reportNotice:=Sub(message) statusText.AppendText(Environment.NewLine & message))
        Catch ex As OperationCanceledException
            If Not IsDisposed Then statusText.Text = "PCoA cancelled."
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException OrElse
            TypeOf ex Is ArithmeticException OrElse TypeOf ex Is Runtime.InteropServices.COMException
            If Not IsDisposed Then statusText.Text = ex.Message
        Finally
            request.Dispose()
            request = Nothing
            If Not IsDisposed Then
                runButton.Enabled = True
                validateButton.Enabled = True
                stopButton.Text = "&Close"
                UpdateControls()
            End If
        End Try
    End Function

    Private Shared Sub VerifyVector(shape As SpreadsheetRangeReference, count As Integer)
        If Not ((shape.RowCount = 1 AndAlso shape.ColumnCount = count) OrElse (shape.ColumnCount = 1 AndAlso shape.RowCount = count)) Then
            Throw New ArgumentException("Supply exactly one ID or weight per input object in a single row or column.")
        End If
    End Sub

    Private Sub ResetClick(sender As Object, args As Global.System.EventArgs) Handles resetButton.Click
        RestoreDefaults()
    End Sub

    Private Sub CancelClick(sender As Object, args As Global.System.EventArgs) Handles stopButton.Click
        If request Is Nothing Then
            Close()
        Else
            request.Cancel()
        End If
    End Sub

    Private Sub Retire(sender As Object, args As Global.System.EventArgs) Handles Me.Disposed
        request?.Cancel()
        reportSession.Dispose()
    End Sub
End Class
