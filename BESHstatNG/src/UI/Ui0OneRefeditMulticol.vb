Option Explicit On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Core.contingencytable
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Excel.Common
Imports System.IO
Imports System.Security.Cryptography
Imports System.Windows.Forms.VisualStyles.VisualStyleElement
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports ExcelDna.Integration
Imports Microsoft.Office.Interop.Excel

Public Class Ui0OneRefeditMulticol
    Private inputContextCheck As System.Action
    Friend Property InputOperationFactory As Func(Of String(), Boolean(), System.Action, WindowsImportOperation)
    Private ReadOnly iccSourceAxes As New System.Runtime.CompilerServices.ConditionalWeakTable(Of MultiGroupsUnpairedData, AgreementInputAxis)
    Private ReadOnly iccRaggedInputs As New System.Runtime.CompilerServices.ConditionalWeakTable(Of MultiGroupsUnpairedData, PreparedAgreementIcc)
    Private ReadOnly iccCompleteInputs As New System.Runtime.CompilerServices.ConditionalWeakTable(Of MultiGroupsPairedData, PreparedAgreementIcc)

    Private Const KiteChartWidthPoints As Double = 720.0R
    Private Const KiteChartHeightPoints As Double = 440.0R

    Friend NotInheritable Class KiteChartInput
        Friend Values As Double(,)
        Friend SeriesNames As String()
        Friend CategoryLabels As Object()
        Friend CategoryAxisTitle As String
    End Class

    Sub New(analysis As String, tagn As Integer)
        ' This call is required by the designer.
        InitializeComponent()

        Me.RefEdit1.ExcelConnector = AppGlobals.app
        Me.RefEditOutput.ExcelConnector = AppGlobals.app
        Me.Text = analysis
        Me.Tag = tagn
        Me.spinBtnAlphaICC.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlphaICC.Minimum, Me.spinBtnAlphaICC.Maximum)

        Me.TabPage_Options.Parent = Nothing
        Me.TabPage_OptionsRxC.Parent = Nothing
        Me.TabPage_OptionsICC.Parent = Nothing
        ConfigureFriedmanControls(Me.ckFriedmanCD, Me.ckFriedmanMeanRank, Me.Tag = HelpTopic.FriedmanTest)

        If Me.Tag = HelpTopic.FriedmanTest Then
            Me.TabPage_Options.Parent = Me.TabMultipage
            Me.ckDescriptiveStatistics.Visible = True
            Me.ckBoxPlot.Visible = True

        ElseIf Me.Tag = HelpTopic.OneWayRepeatedMeasuresANOVA Then
            Me.TabPage_Options.Parent = Me.TabMultipage
            Me.ckDescriptiveStatistics.Visible = True
            Me.ckBoxPlot.Visible = True
            Me.grpRmANOVAsphericity.Visible = True
            Me.grpMCP.Visible = True

        ElseIf Me.Tag = HelpTopic.CochranSQTest Then
        ElseIf Me.Tag = HelpTopic.RxCTable Then
            Me.TabPage_OptionsRxC.Parent = Me.TabMultipage
            ' Reuse the existing alpha controls for ordinal-association confidence intervals.
            Me.TabPage_OptionsRxC.Controls.Add(Me.lblAlphaICC)
            Me.TabPage_OptionsRxC.Controls.Add(Me.spinBtnAlphaICC)
            Me.lblAlphaICC.Visible = True
            Me.spinBtnAlphaICC.Visible = True
            Me.lblAlphaICC.Location = New System.Drawing.Point(20, 132)
            Me.spinBtnAlphaICC.Location = New System.Drawing.Point(68, 130)

        ElseIf Me.Tag = HelpTopic.MantelHaenszelTest Then
            Me.TabPage_OptionsICC.Parent = Me.TabMultipage
            Me.grpICCtype.Visible = False
            Me.ckRepeatabilityCoefficient.Visible = False
            Me.lblAlphaICC.Visible = True
            Me.spinBtnAlphaICC.Visible = True
            Me.lblAlphaICC.Location = New System.Drawing.Point(20, 20)
            Me.spinBtnAlphaICC.Location = New System.Drawing.Point(68, 18)

        ElseIf Me.Tag = HelpTopic.SkillingsMackTest Then
        ElseIf Me.Tag = HelpTopic.CorrespondenceAnalysis Then
            Me.ckLabels.Visible = True

        ElseIf Me.Tag = HelpTopic.IntraclassCorrelationCoefficients Then
            Me.TabPage_OptionsICC.Parent = Me.TabMultipage

        ElseIf Me.Tag = HelpTopic.KiteChart Then
            Me.ckLabels.Visible = True
            Me.ckLabels.Checked = True

        End If

        Me.RefEdit1.txtAddress.Select()
        Me.WireHelp(Me.btnHelp)
    End Sub

    Private Function checkInputs() As Boolean
        Dim bOut As Boolean
        'check input data1------------------------------
        If CheckRefEdit(Me.RefEdit1.InputAddress()) Then
            Me.TabMultipage.SelectedIndex = 0
            RefEditReset(Me.RefEdit1)
            bOut = True
        End If

        If Not bOut AndAlso Me.Tag = HelpTopic.KiteChart Then
            If Me.CheckKiteInputRange() Then bOut = True
        End If

        If Me.optOutputRange.Checked Then
            If CheckRefEdit(Me.RefEditOutput.OutputAddress()) Then
                Me.TabMultipage.SelectedIndex = 0
                RefEditReset(Me.RefEditOutput)
                bOut = True
            End If
        End If

        Return bOut
    End Function

    ''' <summary>
    ''' Validates the single rectangular kite-chart selection. When labels are selected,
    ''' the first row contains series names and the first column contains position labels.
    ''' </summary>
    ''' <returns><see langword="True"/> when validation failed.</returns>
    Private Function CheckKiteInputRange() As Boolean
        Try
            Dim selectedRange As Range = Me.RefEdit1.ResolveInputRange()

            If selectedRange.Areas.Count <> 1 Then
                MsgBox("The kite-chart input must be one continuous rectangular range.",
                       vbExclamation,
                       AppGlobals.gsAPP_TITLE)
                RefEditReset(Me.RefEdit1)
                Return True
            End If

            Dim minimumRows As Integer = If(Me.ckLabels.Checked, 3, 2)
            Dim minimumColumns As Integer = If(Me.ckLabels.Checked, 2, 1)

            If selectedRange.Rows.Count < minimumRows OrElse
               selectedRange.Columns.Count < minimumColumns Then
                Dim message As String
                If Me.ckLabels.Checked Then
                    message = "With row and column labels selected, include a header row, " &
                              "a row-label column, at least two data rows, and at least one data series."
                Else
                    message = "A kite chart requires at least two data rows and one data column."
                End If

                MsgBox(message, vbExclamation, AppGlobals.gsAPP_TITLE)
                Return True
            End If

            Return False
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex,
                                            False,
                                            True,
                                            "Unable to validate the kite-chart input range")
            Return True
        End Try
    End Function

    Friend Function PrepareTableInput() As WindowsImportOperation
        inputContextCheck?.Invoke()
        Dim selected = Me.RefEdit1.InputAddress()
        Dim areas = WindowsInputRanges.Areas(selected)
        If Me.Tag = HelpTopic.KiteChart AndAlso areas.Length <> 1 Then Throw New ArgumentException("The kite-chart input must be one continuous rectangular range.")
        If Me.Tag = HelpTopic.KiteChart AndAlso areas(0).ColumnCount < If(Me.ckLabels.Checked, 2, 1) Then Throw New ArgumentException("The kite-chart selection does not contain its required numeric series and optional label column.")
        Dim guard = WindowsInputRanges.CaptureInputContext({Me.RefEdit1})
        Dim checkpoint As System.Action = Sub()
                                              inputContextCheck?.Invoke()
                                              guard()
                                          End Sub
        checkpoint()
        Dim operation As WindowsImportOperation
        If InputOperationFactory IsNot Nothing Then
            operation = InputOperationFactory({selected}, {True}, checkpoint)
        Else
            operation = ExcelDnaDataImporter.PrepareImports({selected}, {True}, Me.RefEdit1.ExcelWorkBook, checkpoint:=checkpoint)
        End If
        If Me.Tag = HelpTopic.KiteChart Then
            Dim planned = operation.PlannedSelection(0)
            Dim first = planned.Max(Function(address) WindowsInputRanges.Areas(address, "Input")(0).StartRow)
            Dim last = planned.Min(Function(address) WindowsInputRanges.Areas(address, "Input")(0).EndRow)
            If last - first + 1 < If(Me.ckLabels.Checked, 3, 2) Then Throw New ArgumentException("A kite chart requires at least two data rows below any selected heading row.")
        End If
        Return operation
    End Function

    Friend Function getDataMultipleGroups(ByRef strErr As String) As MultiGroupsPairedData
        If Me.Tag = HelpTopic.MantelHaenszelTest Then
            Dim parsed = AcquireMantelHaenszelInput()
            If Not parsed.Success Then
                strErr = parsed.Validation.Issues.First(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error).Message
                Return Nothing
            End If
            Dim counts = parsed.Data.Counts.Table.Counts
            Dim matrix(counts.Length - 1, 1) As Double
            For r = 0 To counts.Length - 1
                matrix(r, 0) = counts(r)(0)
                matrix(r, 1) = counts(r)(1)
            Next
            Return New MultiGroupsPairedData With {
                .X = matrix, .varNames = parsed.Data.Counts.Table.ColumnLevels.Select(Function(level) level.DisplayText).ToArray()}
        End If
        If Me.Text <> "Skillings-Mack Test" Then
            Dim out = New MultiGroupsPairedData
            Dim columData = New DataObj
            Dim operation = PrepareTableInput()
            operation.ImportInto(0, columData)
            If columData.bZeroValid OrElse columData.FinalData Is Nothing OrElse columData.nRows = 0 Then
                strErr = "The selected input range contains no valid numeric observations."
                Return Nothing
            End If
            If Me.Tag = HelpTopic.FriedmanTest OrElse Me.Tag = HelpTopic.OneWayRepeatedMeasuresANOVA Then
                Return WindowsPairedInputAdapter.SelectBlocks(columData, strErr)
            End If
            out.X = columData.DataDbl()
            out.varNames = columData.varNames
            If Me.Tag = HelpTopic.IntraclassCorrelationCoefficients Then iccCompleteInputs.Add(out, WindowsPairedInputAdapter.CaptureIcc(columData, out.X, False, operation))

            Return out
        Else
            Return Nothing
        End If
    End Function

    Friend Function getCAdata(ByRef strErr As String) As DataObj
        Dim out = New MultiGroupsPairedData
        Dim columData = New DataObj
        Dim operation = PrepareTableInput()
        operation.ImportInto(0, columData, If(Me.ckLabels.Checked, 0, -1))
        If columData.bZeroValid OrElse columData.FinalData Is Nothing OrElse columData.nRows = 0 Then
            strErr = "The selected table contains no valid observations."
            Return Nothing
        End If

        Return columData
    End Function

    Friend Function getDataICC11(ByRef strErr As String) As MultiGroupsUnpairedData

        Dim columData = New DataObj
        Dim out = New MultiGroupsUnpairedData

        columData.bAllowMissing = True 'allow missing values
        Dim operation = PrepareTableInput()
        operation.ImportInto(0, columData)
        If columData.bZeroValid OrElse columData.FinalData Is Nothing OrElse columData.nRows = 0 Then
            strErr = "The selected ICC range contains no valid numeric observations."
            Return Nothing
        End If
        Dim tmp(,) As Double = columData.DataDbl()
        Dim g As Integer = tmp.GetLength(0)
        Dim t As Integer = tmp.GetLength(1)
        Dim outData(g - 1)() As Double

        For i = 0 To g - 1
            Dim tm(t - 1) As Double
            Dim k = 0
            For j = 0 To t - 1
                If Not Double.IsNaN(tmp(i, j)) Then
                    tm(k) = tmp(i, j)
                    k += 1
                End If
            Next
            ReDim Preserve tm(k - 1)
            outData(i) = tm
        Next

        out.X = outData
        Dim varnames(g - 1) As String
        out.varNames = varnames
        iccSourceAxes.Add(out, New AgreementInputAxis(g, columData.varNames, columData.RowIds))
        iccRaggedInputs.Add(out, WindowsPairedInputAdapter.CaptureIcc(columData, tmp, True, operation))
        Return out
    End Function

    Private Sub btCompute_Click(sender As Object, e As System.EventArgs) Handles btCompute.Click
        If inputContextCheck IsNot Nothing Then Return
        Try
            If ordinalPlotRunning Then Throw New InvalidOperationException("An ordinal-association plot analysis is already running on this form.")
            Dim errText As String = String.Empty
            Dim data As MultiGroupsPairedData = Nothing, CAdata As DataObj = Nothing

            'Validate Inputs
            If Me.checkInputs() Then Exit Sub
            inputContextCheck = WindowsInputRanges.CaptureInputContext({Me.RefEdit1})

            If Me.Tag = HelpTopic.KiteChart Then
                Me.RunKiteChart()
                Exit Sub
            End If

            If Me.Tag = HelpTopic.RxCTable Then
                Me.RunRxC()
                Exit Sub
            End If
            If Me.Tag = HelpTopic.MantelHaenszelTest Then
                Me.RunMantelHaenszel()
                Exit Sub
            End If

            If Me.Tag = HelpTopic.SkillingsMackTest Then
                Me.RunSkillingsMack()
                Exit Sub
            End If

            'Get Data
            If Me.Tag = HelpTopic.CorrespondenceAnalysis Then
                CAdata = getCAdata(errText)
            ElseIf Me.Tag = HelpTopic.IntraclassCorrelationCoefficients Then
                'RunICC acquires the selected ICC layout once below.
            Else
                data = Me.getDataMultipleGroups(errText)
            End If
            If errText <> String.Empty Then
                MsgBox(errText, vbExclamation)
                Exit Sub
            End If

            If Me.Tag = HelpTopic.FriedmanTest Then
                Me.RunFriedman(data)
            ElseIf Me.Tag = HelpTopic.OneWayRepeatedMeasuresANOVA Then
                Me.Run1WayRmANOVA(data)
            ElseIf Me.Tag = HelpTopic.CochranSQTest Then
                Me.RunCochran(data)
            ElseIf Me.Tag = HelpTopic.CorrespondenceAnalysis Then
                Me.RunCA(CAdata)
            ElseIf Me.Tag = HelpTopic.IntraclassCorrelationCoefficients Then
                Me.RunICC()
            End If
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True)
        Finally
            inputContextCheck = Nothing
        End Try
    End Sub


    ''' <summary>
    ''' Imports the selected kite-chart table. The checked label layout is:
    ''' top row = series names, first column = ordered position labels.
    ''' </summary>
    Friend Function GetKiteChartInput(ByRef errorText As String) As KiteChartInput
        Dim labelsSelected As Boolean = Me.ckLabels.Checked
        Dim columnData As New DataObj With {.bAllowMissing = True}
        Dim operation = PrepareTableInput()
        operation.ImportInto(0, columnData, If(labelsSelected, 0, -1), If(labelsSelected, 1, 0))

        If columnData.bZeroValid OrElse columnData.FinalData Is Nothing Then
            errorText = "No usable kite-chart observations were found in the selected range."
            Return Nothing
        End If

        Dim firstValueColumn As Integer = If(labelsSelected, 1, 0)
        Dim rowCount As Integer = columnData.FinalData.GetLength(0)
        Dim seriesCount As Integer = columnData.FinalData.GetLength(1) - firstValueColumn

        If rowCount < 2 Then
            errorText = "A kite chart requires at least two ordered positions containing usable data."
            Return Nothing
        End If
        If seriesCount < 1 Then
            errorText = "The selected range does not contain a numeric kite-chart series."
            Return Nothing
        End If

        Dim values(rowCount - 1, seriesCount - 1) As Double
        For rowIndex As Integer = 0 To rowCount - 1
            For seriesIndex As Integer = 0 To seriesCount - 1
                values(rowIndex, seriesIndex) = ToKiteDoubleOrNaN(
                    columnData.FinalData(rowIndex, firstValueColumn + seriesIndex))
            Next
        Next

        Dim seriesNames As String() = Nothing
        Dim categoryLabels As Object() = Nothing
        Dim categoryAxisTitle As String = "Position"

        If labelsSelected Then
            ReDim seriesNames(seriesCount - 1)
            For seriesIndex As Integer = 0 To seriesCount - 1
                Dim sourceColumn As Integer = firstValueColumn + seriesIndex
                If columnData.varNames IsNot Nothing AndAlso
                   sourceColumn < columnData.varNames.Length AndAlso
                   Not String.IsNullOrWhiteSpace(columnData.varNames(sourceColumn)) Then
                    seriesNames(seriesIndex) = columnData.varNames(sourceColumn).Trim()
                Else
                    seriesNames(seriesIndex) = "Series " & (seriesIndex + 1).ToString()
                End If
            Next

            ReDim categoryLabels(rowCount - 1)
            For rowIndex As Integer = 0 To rowCount - 1
                Dim labelValue As Object = columnData.FinalData(rowIndex, 0)
                If labelValue Is Nothing OrElse
                   String.IsNullOrWhiteSpace(Convert.ToString(labelValue)) Then
                    categoryLabels(rowIndex) = "Position " & (rowIndex + 1).ToString()
                Else
                    categoryLabels(rowIndex) = labelValue
                End If
            Next

            If columnData.varNames IsNot Nothing AndAlso
               columnData.varNames.Length > 0 AndAlso
               Not String.IsNullOrWhiteSpace(columnData.varNames(0)) Then
                categoryAxisTitle = columnData.varNames(0).Trim()
            End If
        End If

        Return New KiteChartInput With {
            .Values = values,
            .SeriesNames = seriesNames,
            .CategoryLabels = categoryLabels,
            .CategoryAxisTitle = categoryAxisTitle
        }
    End Function

    ''' <summary>
    ''' Computes the kite geometry and creates the embedded Excel chart at the selected
    ''' output range, on a new worksheet, or in a new workbook.
    ''' </summary>
    Private Sub RunKiteChart()
        Dim errorText As String = String.Empty
        Dim input As KiteChartInput = Me.GetKiteChartInput(errorText)
        If errorText <> String.Empty Then
            MsgBox(errorText, vbExclamation, AppGlobals.gsAPP_TITLE)
            Exit Sub
        End If

        Dim options As New KiteChartOptions With {
            .ScaleMode = KiteScaleMode.CommonMaximum,
            .ValueTransform = KiteValueTransform.Linear,
            .MissingValueMode = KiteMissingValueMode.Gap,
            .AddZeroEndpoints = True
        }

        Dim result As KiteChartResult = Global.BESHStatNG.Core.KiteChartCore.Compute(input.Values,
                                                          input.SeriesNames,
                                                          input.CategoryLabels,
                                                          options)

        Dim chartWorksheet As Worksheet = Nothing
        Dim chartAnchor As Range = Nothing
        inputContextCheck?.Invoke()
        Dim sourceWorksheet = DirectCast(Me.RefEdit1.ResolveInputRange().Worksheet, Worksheet)
        Me.ResolveKiteChartOutput(sourceWorksheet, chartWorksheet, chartAnchor)

        Dim appearance As New KiteChartAppearance With {
            .ChartTitle = "Kite chart",
            .XAxisTitle = input.CategoryAxisTitle,
            .ShowSeriesLabels = True,
            .ShowLegend = False,
            .ShowCenterLines = True,
            .ShowOutline = True
        }

        KiteChartExcel.AddChart(chartWorksheet,
                                result,
                                appearance,
                                CDbl(chartAnchor.Left),
                                CDbl(chartAnchor.Top),
                                KiteChartWidthPoints,
                                KiteChartHeightPoints)
    End Sub

    ''' <summary>
    ''' Resolves the chart destination using the form's existing output controls.
    ''' </summary>
    Private Sub ResolveKiteChartOutput(sourceWorksheet As Worksheet,
                                       ByRef chartWorksheet As Worksheet,
                                       ByRef chartAnchor As Range)
        If Me.optWorkbook.Checked Then
            Dim outputWorkbook As Workbook = AppGlobals.app.Workbooks.Add()
            chartWorksheet = DirectCast(outputWorkbook.ActiveSheet, Worksheet)
            chartAnchor = DirectCast(chartWorksheet.Cells(1, 1), Range)

        ElseIf Me.optWorksheet.Checked Then
            Dim sourceWorkbook As Workbook = DirectCast(sourceWorksheet.Parent, Workbook)
            sourceWorkbook.Activate()
            sourceWorkbook.Worksheets.Add()
            chartWorksheet = DirectCast(sourceWorkbook.ActiveSheet, Worksheet)
            chartAnchor = DirectCast(chartWorksheet.Cells(1, 1), Range)

        Else
            chartWorksheet = WorksheetFromRefAdress(Me.RefEditOutput.OutputAddress(),
                                                    Me.RefEditOutput.ExcelWorkBook)
            DirectCast(chartWorksheet.Parent, Workbook).Activate()
            chartWorksheet.Activate()
            Dim selectedOutput As Range = chartWorksheet.Range(Me.RefEditOutput.OutputAddress())
            chartAnchor = DirectCast(selectedOutput.Cells(1, 1), Range)
        End If
    End Sub

    ''' <summary>
    ''' Converts an imported numeric value while preserving permitted missing cells.
    ''' </summary>
    Private Shared Function ToKiteDoubleOrNaN(value As Object) As Double
        If value Is Nothing OrElse value Is DBNull.Value Then Return Double.NaN
        If Not IsNumeric(value) Then Return Double.NaN
        Return CDbl(value)
    End Function

    Private Sub RunICC()
        Dim errText As String = String.Empty
        Dim icc As New Global.BESHStatNG.Core.Agreement.IntraclassCorrelation
        Dim iccNum As ConfidenceIntervalResult = Nothing
        Dim repeatability As ConfidenceIntervalResult = Nothing
        Dim data1 As MultiGroupsUnpairedData = Nothing
        Dim data2 As MultiGroupsPairedData = Nothing

        If Me.optICC11.Checked Or Me.optICC1k.Checked Then
            data1 = getDataICC11(errText)
        Else
            data2 = Me.getDataMultipleGroups(errText)
        End If

        If errText <> String.Empty Then
            MsgBox(errText, vbExclamation)
            Exit Sub
        End If

        Dim intent As New IccRequestIntent(Me.optICC11.Checked, Me.optICC1k.Checked, Me.optICC21.Checked,
            Me.optICC2k.Checked, Me.optICC31.Checked, Me.optICC3k.Checked, CDbl(Me.spinBtnAlphaICC.Value), Me.ckRepeatabilityCoefficient.Checked)
        Dim axis As AgreementInputAxis = Nothing
        Dim prepared As PreparedAgreementIcc = Nothing
        If data1 IsNot Nothing Then
            iccSourceAxes.TryGetValue(data1, axis)
            If iccRaggedInputs.TryGetValue(data1, prepared) Then prepared.VerifyNative(data1.X)
        Else
            Dim evidence = WindowsPairedInputAdapter.GetBlockEvidence(data2)
            axis = If(evidence Is Nothing, New AgreementInputAxis(data2.X.GetLength(0), data2.varNames, Nothing), AgreementInputAxis.FromBlocks(evidence))
            If iccCompleteInputs.TryGetValue(data2, prepared) Then
                If Not prepared.Raters.SequenceEqual(data2.varNames, StringComparer.Ordinal) Then Throw New ArgumentException("The native ICC measurement labels changed after import.")
                prepared.VerifyNative(data2.X)
            ElseIf evidence IsNot Nothing Then
                prepared = AgreementIccPreparation.FromComplete(data2.X, data2.varNames, evidence)
            End If
        End If
        Dim strIccType As String = String.Empty
        Dim captured As AgreementPreparedReport = Nothing
        If prepared IsNot Nothing Then
            captured = AgreementExecution.Icc(prepared, intent)
        ElseIf intent.Choice = IccEstimatorChoice.OneOne Then
            iccNum = icc.ICC11(data1.X, intent.Alpha)
            If intent.Repeatability Then repeatability = icc.RepeatabilityCoefficient_OneWay(data1.X, False, intent.Alpha)
            strIccType = intent.Label(0)

        ElseIf intent.Choice = IccEstimatorChoice.OneAverage Then
            iccNum = icc.ICC1k(data1.X, intent.Alpha)
            If intent.Repeatability Then repeatability = icc.RepeatabilityCoefficient_OneWay(data1.X, True, intent.Alpha)
            strIccType = intent.Label(0)

        ElseIf intent.Choice = IccEstimatorChoice.TwoOne Then
            iccNum = icc.ICC21(data2.X, intent.Alpha)
            If intent.Repeatability Then repeatability = icc.RepeatabilityCoefficient_TwoWay(data2.X, True, False, intent.Alpha)
            strIccType = intent.Label(0)

        ElseIf intent.Choice = IccEstimatorChoice.TwoAverage Then
            iccNum = icc.ICC2k(data2.X, intent.Alpha)
            If intent.Repeatability Then repeatability = icc.RepeatabilityCoefficient_TwoWay(data2.X, True, True, intent.Alpha)
            strIccType = intent.Label(data2.X.GetLength(1))

        ElseIf intent.Choice = IccEstimatorChoice.ThreeOne Then
            iccNum = icc.ICC31(data2.X, intent.Alpha)
            If intent.Repeatability Then repeatability = icc.RepeatabilityCoefficient_TwoWay(data2.X, False, False, intent.Alpha)
            strIccType = intent.Label(0)

        ElseIf intent.Choice = IccEstimatorChoice.ThreeAverage Then
            iccNum = icc.ICC3k(data2.X, intent.Alpha)
            If intent.Repeatability Then repeatability = icc.RepeatabilityCoefficient_TwoWay(data2.X, False, True, intent.Alpha)
            strIccType = intent.Label(data2.X.GetLength(1))

        End If

        Dim presentation As New AgreementReportPlan(AgreementMethod.Icc, If(captured Is Nothing, icc.wrapResults(iccNum, strIccType), captured.TablesForWriter()), axis)
        Dim res = presentation.TablesForWriter()

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = presentation.NativeRowSpan(rr.TotRows) 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)
    End Sub

    Private Sub RunCA(data As DataObj)
        Dim TableData(,) As Integer = Nothing
        Dim countInput As MultivariateContingencyInput = Nothing
        Dim ca = WindowsMultivariateWorkflowAdapter.PrepareCa(data, Me.ckLabels.Checked, countInput, TableData)
        Dim projection = MultivariateComponentProjectionPolicy.SimpleCa(countInput, ca, TableData)
        Dim res = MultivariateComponentProjectionPolicy.CaReport(projection, TableData, ca.wrapResults()).LegacyTables()
        WindowsMultivariateWorkflowAdapter.AppendCorrespondenceChartWarnings(projection, ca, res)

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

        'Add Plots
        If Me.optWorkbook.Checked Then
            WindowsMultivariateWorkflowAdapter.RenderCaAvailable(projection, ca, workbook:=DirectCast(WriteRes.ws.Parent, Workbook))
        Else
            WindowsMultivariateWorkflowAdapter.RenderCaAvailable(projection, ca, WriteRes.ws)
        End If
    End Sub

    Friend Function GetSkillingsMackInput() As DataObj
        Dim data As New DataObj With {.bAllowMissing = True, .PreserveMissingGrid = True}
        Dim operation = PrepareTableInput()
        Dim table = operation.Acquire(0)
        Dim evidence = ExcelDnaDataImporter.GetPhysicalImportEvidence(table)
        If evidence IsNot Nothing Then
            table.FirstSourceColumn = evidence.Data.SourceAt(0, 0).WorksheetColumn
            table.SourceInfo.FirstSourceColumn = table.FirstSourceColumn
        End If
        Dim hasText = False, hasNumeric = False
        For column = 0 To table.ObjectMatrix.GetLength(1) - 1
            Dim value = table.ObjectMatrix(0, column)
            Dim number As Double
            hasText = hasText OrElse (TypeOf value Is String AndAlso Not String.IsNullOrWhiteSpace(CStr(value)))
            hasNumeric = hasNumeric OrElse CoreDataTable.TryConvertToDouble(value, number)
        Next
        data.LoadCoreDataTable(table, SkipRow:=If(hasText AndAlso Not hasNumeric, 1, 0), cloneTable:=False)
        If data.bZeroValid OrElse data.FinalData Is Nothing OrElse data.nRows = 0 Then Throw New ArgumentException("The selected block range contains no valid numeric observations.")
        Return data
    End Function

    Friend Function AcquireRxCReport() As ContingencyReportResult
        Dim imported As New DataObj
        Dim operation = PrepareTableInput()
        operation.ImportInto(0, imported)
        Return WindowsContingencyInputAdapter.AnalyzeRxC(imported, New RxCReportOptions With {
            .Alpha = CDbl(Me.spinBtnAlphaICC.Value), .Nominal = Me.ckNominalAssociation.Checked,
            .Exact = Me.ckFFH.Checked, .Ordinal = Me.ckOrdinal.Checked, .Trend = Me.ckCochranArmitage.Checked})
    End Function

    Private Sub RunSkillingsMack()
        Dim res = New List(Of ResultTable), t = New ResultTable, tdata = New ResultTable
        Dim columData = GetSkillingsMackInput()

        Dim outcome = Global.BESHStatNG.Core.nonparametric.SkillingsMackAnalysis.Compute(columData.DataDbl())
        If outcome.Status <> "available" Then
            Dim evidence = ExcelDnaDataImporter.GetPhysicalImportEvidence(columData.CoreTable)
            Dim columns = Enumerable.Range(0, columData.nCols).Select(
                Function(column) If(evidence Is Nothing, columData.SourceInfo.FirstSourceColumn + column,
                    evidence.Data.SourceAt(0, column).WorksheetColumn)).ToArray()
            MsgBox(outcome.Explain(columData.varNames, columns), vbExclamation)
            Return
        End If

        tdata.AddHeaderTopRow({"Analyzed table"}.Concat(columData.varNames).ToArray())
        tdata.AddHeaderLeftRow(columData.RowIds.Select(Function(row) row.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray())
        tdata.SetBody(columData.FinalData)

        Dim sm = outcome.Test
        t.AddHeaderTopRow({"Skillings-Mack", ""})
        t.SetBody({{"Test Statistic", sm.TestStatistics1}, {"Asymptotic p-value", sm.Pvalue}})
        t.AddPvalueCellToFormat(2, 2)
        res.Add(t)
        res.Add(tdata)

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

    End Sub

    Private Sub RunRxC()
        If Me.ckOrdinal.Checked Then
            RunOrdinalPlots()
            Return
        End If
        Dim report = AcquireRxCReport()
        If Not report.Success Then
            MsgBox(report.Validation.Issues.First(Function(i) i.Severity = Global.BESHStatNG.Excel.Common.SpreadsheetValidationSeverity.Error).Message, vbExclamation)
            Exit Sub
        End If
        For Each issue In report.Validation.Issues
            If issue.Severity = Global.BESHStatNG.Excel.Common.SpreadsheetValidationSeverity.Warning Then
                MsgBox(issue.Message, vbOKOnly, "Cochran-Armitage test")
            End If
        Next
        Dim res = report.ToLegacyTables()

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)
    End Sub

    Friend Function AcquireMantelHaenszelInput() As SpreadsheetTypedParseResult(Of MantelHaenszelInput)
        Dim imported As New DataObj
        Dim operation = PrepareTableInput()
        operation.ImportInto(0, imported)
        Return WindowsContingencyInputAdapter.PrepareMantelHaenszel(imported)
    End Function

    Private Sub RunMantelHaenszel()
        Dim parsed = AcquireMantelHaenszelInput()
        If Not parsed.Success Then
            MsgBox(parsed.Validation.Issues.First(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error).Message, vbOKOnly, AppGlobals.gsAPP_TITLE)
            Exit Sub
        End If
        Dim res = MantelHaenszelApplicationService.NativeTables(parsed.Data, CDbl(Me.spinBtnAlphaICC.Value))

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)
    End Sub

    Private Sub RunCochran(data As MultiGroupsPairedData)
        Dim strErr As String = Nothing
        Dim prcRes = New ResultTable
        Dim WriteRes = New ExcelDnaResultWriter
        Dim res = New List(Of ResultTable)

        'check if data1 are 1/0
        Dim NoColumns As Integer = UBound(data.X, 2) + 1
        Dim NoBlocks As Integer = UBound(data.X, 1) + 1
        Dim ar1Counts(NoColumns - 1) As Integer, ar1Per(NoColumns - 1, 0) As Object
        'check if we have binary data1
        For i = 0 To NoBlocks - 1
            For j = 0 To NoColumns - 1
                If Not (data.X(i, j) = 1 Or data.X(i, j) = 0) Then
                    strErr = "ThenInput data1 must be 1/0 but value =" & CStr(data.X(i, j)) & " was observed. Please select 1/0 data1 only."
                    Exit For
                End If
                If strErr <> String.Empty Then Exit For
                ar1Counts(j) += data.X(i, j)
            Next j
        Next i

        If strErr <> String.Empty Then
            MsgBox(strErr, vbExclamation, AppGlobals.gsAPP_TITLE)
            Exit Sub
        End If

        'compute cochran q
        Dim F = New Global.BESHStatNG.Core.nonparametric.Friedman(data.X, data.varNames)
        Dim tr = F.ComputeCochranQ()
        If Double.IsNaN(tr.TestStatistics1) OrElse Double.IsNaN(tr.Pvalue) Then
            MsgBox("Cochran's Q is undefined. Select complete blocks with both zero and one in at least one block.", vbExclamation)
            Return
        End If
        Dim t = New ResultTable
        t.SetBody({{"Q", tr.TestStatistics1},
                   {"Asymptotic p-value", tr.Pvalue}})
        t.AddPvalueCellToFormat(2, 2)
        t.AddHeaderTopRow({"Cochran's Q Test", ""})
        res.Add(t)

        'compute percentage of 1's
        For i = 0 To NoColumns - 1
            ar1Per(i, 0) = 100.0# * CDbl(ar1Counts(i)) / CDbl(NoBlocks)
        Next i
        prcRes.SetBody(ar1Per)
        prcRes.AddHeaderTopRow({"Sample", "Percent of 1's"})
        prcRes.AddHeaderLeftRow(data.varNames)
        res.Add(prcRes)

        'Dump outputs
        WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)
    End Sub

    Private Sub Run1WayRmANOVA(data As MultiGroupsPairedData)
        Dim prepared = WindowsAnovaWorkflowAdapter.Repeated(data,
            New Global.BESHStatNG.Excel.Common.RepeatedAnovaWorkflowOptions(alpha:=AppGlobals.DefaultAlpha,
                greenhouseGeisser:=Me.ckGreenhouse.Checked, huynhFeldt:=Me.ckHuyhn.Checked,
                tukey:=Me.ckTukey.Checked, mauchly:=Me.ckMauchly.Checked,
                descriptive:=Me.ckDescriptiveStatistics.Checked, boxSummary:=Me.ckBoxPlot.Checked))
        Dim res = prepared.Tables
        Dim box = prepared.Box

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

        If Me.ckBoxPlot.Checked Then
            box.SetWs = WriteRes.ws
            box.AddBoxPlot()
        End If
    End Sub

    ''' <summary>Managed report seam used by the actual GUI dispatch and recording tests.</summary>
    Friend Shared Function CreateFriedmanReports(data As MultiGroupsPairedData, alpha As Double) As List(Of ResultTable)
        Return Global.BESHStatNG.Excel.Common.FriedmanReportPolicy.CreateWithNemenyi(data.X, data.varNames, alpha)
    End Function

    Friend Shared Sub ConfigureFriedmanControls(cd As System.Windows.Forms.CheckBox, mean As System.Windows.Forms.CheckBox, enabled As Boolean)
        cd.Text = "Critical-difference diagram" : mean.Text = "Mean-rank plot"
        cd.SetBounds(15, 75, 300, 23) : mean.SetBounds(15, 102, 300, 23)
        cd.Checked = False : mean.Checked = False
        cd.Visible = enabled : mean.Visible = enabled
        cd.Enabled = enabled : mean.Enabled = enabled
    End Sub

    Friend Shared Function CreateFriedmanPreparation(data As MultiGroupsPairedData, alpha As Double, options As FriedmanPlotOptions) As FriedmanPreparation
        Dim input = BlockedSubjectInputAdapter.FromComplete(data.X, data.varNames, WindowsPairedInputAdapter.GetBlockEvidence(data))
        Return BlockedSubjectReportPolicy.Friedman(input, alpha, options).Report
    End Function

    Friend Shared Function PrepareFriedmanBox(data As MultiGroupsPairedData) As graphics.BoxPlot
        Dim box As New graphics.BoxPlot(data.X, data.varNames)
        box.Calculate()
        box.CalcForPlotting()
        Return box
    End Function

    Private Sub RunFriedman(data As MultiGroupsPairedData)
        Dim box As graphics.BoxPlot = Nothing

        'Compute test
        Dim runAlpha As Double = AppGlobals.DefaultAlpha
        Dim prepared = CreateFriedmanPreparation(data, runAlpha, New FriedmanPlotOptions(Me.ckFriedmanCD.Checked, Me.ckFriedmanMeanRank.Checked))
        Dim res As New List(Of ResultTable)(prepared.Tables)

        'Compute descriptive statistics
        If Me.ckDescriptiveStatistics.Checked Then res.Add(ComputeDescriptiveStatistics(data))

        'box plot if requested
        If Me.ckBoxPlot.Checked Then
            box = PrepareFriedmanBox(data)
            res.Add(box.wrapResults())
        End If

        'Dump outputs
        Dim WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)

        If prepared.Plots IsNot Nothing AndAlso prepared.Plots.NativeAvailable Then
            Dim origin As Range = CType(WriteRes.ws.Cells(WriteRes.RowID + 1, WriteRes.ColID), Range)
            Dim surface As New FriedmanExcelSurface(WriteRes.ws, box)
            FriedmanPlotRenderer.Render(prepared, CDbl(origin.Left), CDbl(origin.Top), surface, Me.ckBoxPlot.Checked,
                Function() CoreServices.Regression.IsCancellationRequested())
            Exit Sub
        End If

        If Me.ckBoxPlot.Checked Then
            box.SetWs = WriteRes.ws
            box.AddBoxPlot()
        End If
    End Sub

    Private Function ComputeDescriptiveStatistics(data As MultiGroupsPairedData) As ResultTable
        Dim descTable = New ResultTable
        Dim ds1 = New DescriptiveStat(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, 0))
        ds1.compute()
        Dim tableBody = ds1.wrapSelf(True)
        For i = 1 To UBound(data.X, 2)
            Dim ds2 = New DescriptiveStat(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, i))
            ds2.compute()
            tableBody = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.VerticalStackArrays(tableBody, ds2.wrapSelf(False))
        Next
        descTable.SetBody(tableBody)
        For rowIndex = 0 To tableBody.GetLength(0) - 1
            If String.Equals(CStr(tableBody(rowIndex, 0)), "Two-sided p-value", StringComparison.OrdinalIgnoreCase) Then
                For columnIndex = 1 To tableBody.GetLength(1) - 1
                    Dim probability = tableBody(rowIndex, columnIndex)
                    If TypeOf probability Is Double AndAlso CDbl(probability) >= 0.0R AndAlso CDbl(probability) <= 1.0R Then
                        descTable.AddPvalueCellToFormat(rowIndex + 1, columnIndex + 1)
                    End If
                Next
            End If
        Next
        descTable.AddTitle("Descriptive Statistics")
        descTable.AddHeaderTopRow(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.ConcatArrays({""}, data.varNames))
        Return descTable
    End Function

    Private Function GetResultWriter() As ExcelDnaResultWriter
        inputContextCheck?.Invoke()
        Return CreateRefEditResultWriter(Me.optWorkbook.Checked, Me.optWorksheet.Checked, Me.RefEditOutput, Me.RefEdit1.ExcelWorkBook)
    End Function

    Private Sub optOutputRange_Click(sender As Object, e As System.EventArgs) Handles optOutputRange.Click
        Me.RefEditOutput.Enabled = True
        Me.RefEditOutput.txtAddress.Select()
    End Sub

    Private Sub optWorksheet_Click(sender As Object, e As System.EventArgs) Handles optWorksheet.Click
        Me.RefEditOutput.Enabled = False
    End Sub

    Private Sub optWorkbook_Click(sender As Object, e As System.EventArgs) Handles optWorkbook.Click
        Me.RefEditOutput.Enabled = False
    End Sub
End Class
