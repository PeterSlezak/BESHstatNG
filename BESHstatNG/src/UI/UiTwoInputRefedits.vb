Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Matrix
Imports BESHStatNG.Core.assumptions
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Excel.Common
Imports System.Security.Cryptography
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Core.nonparametric, BESHStatNG.nonparametric
Imports Microsoft.Office.Interop.Excel


Public Class UiTwoInputRefedits
    Private inputContextCheck As System.Action
    Friend Property PairedRangeReader As IGroupedRangeReader
    Friend Property PairedOverwriteConfirmation As Func(Of Boolean)
    Friend Property PairedChartNotice As Action(Of Exception)
    Friend Property PairedChartOperationsFactory As Func(Of Object, String, Object, OptionalChartCaptureOperations)
    Friend Property InputOperationFactory As Func(Of String(), Boolean(), Boolean, WindowsImportOperation)
    Private pairedPlotRunning As Boolean
    Private ReadOnly agreementSourceRows As New System.Runtime.CompilerServices.ConditionalWeakTable(Of TwoGroupsPairedData, Integer())
    Private ReadOnly agreementCaptures As New System.Runtime.CompilerServices.ConditionalWeakTable(Of TwoGroupsPairedData, LegacyAgreementCapture)


    Sub New(analysis As String, tagn As Integer)
        ' This call is required by the designer.
        InitializeComponent()

        Me.RefEdit1.ExcelConnector = AppGlobals.app
        Me.RefEdit2.ExcelConnector = AppGlobals.app
        Me.RefEditOutput.ExcelConnector = AppGlobals.app
        Me.RefEditDemingSDx.ExcelConnector = AppGlobals.app
        Me.RefEditDemingSDy.ExcelConnector = AppGlobals.app
        Me.Text = analysis
        Me.Tag = tagn
        Me.spinBtnAlphaGlobal.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlphaGlobal.Minimum, Me.spinBtnAlphaGlobal.Maximum)
        Me.spinBtnAlphaDeming.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlphaDeming.Minimum, Me.spinBtnAlphaDeming.Maximum)
        Me.spinBtnAlphaHottelings.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlphaHottelings.Minimum, Me.spinBtnAlphaHottelings.Maximum)
        Me.spinBtnAlphaLinCCC.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlphaLinCCC.Minimum, Me.spinBtnAlphaLinCCC.Maximum)
        Me.spinBtnAlphaKappa.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlphaKappa.Minimum, Me.spinBtnAlphaKappa.Maximum)

        Me.TabPageOptionsHotteling.Parent = Nothing
        Me.TabPageOptions.Parent = Nothing
        Me.TabPageOptionsLinCCC.Parent = Nothing
        Me.TabPageOptionsKappa.Parent = Nothing
        Me.TabPageOptionsDeming.Parent = Nothing
        Me.ckFirstRow.Visible = False
        Me.SetDemingExtendedControlsVisible(False)
        Me.ckPairedDifferenceBoxPlot.Visible = False
        Me.ckPairedDifferenceBoxPlot.Enabled = False

        If Me.Tag = HelpTopic.HotellingSTSquaredTest Then
            Me.TabPageOptionsHotteling.Parent = Me.TabMultipage

        ElseIf Me.Tag = HelpTopic.DemingRegression Then
            Me.TabPageOptionsDeming.Parent = Me.TabMultipage
            Me.lblRefedit1.Text = "Reference method (X)"
            Me.lblRefedit2.Text = "Test method (Y)"
            Me.cmbDemingVarianceModel.Items.AddRange(New Object() {"Constant lambda", "Constant CV", "Known pointwise SD"})
            Me.cmbDemingVarianceModel.SelectedIndex = 0
            Me.SetDemingExtendedControlsVisible(True)
            Me.ApplyDemingControlState()

        ElseIf Me.Tag = HelpTopic.KendallSRankCorrelation Or Me.Tag = HelpTopic.SpearmanRankCorrelation Or
               Me.Tag = HelpTopic.TheilSenSimpleRegression Then
            Me.TabPageOptions.Parent = Me.TabMultipage
            Me.ckSignTest.Visible = False
            Me.lblAlphaGlobal.Visible = True
            Me.lblAlphaGlobal.Location = New System.Drawing.Point(19, 45)
            Me.spinBtnAlphaGlobal.Visible = True
            Me.spinBtnAlphaGlobal.Location = New System.Drawing.Point(67, 43)

        ElseIf Me.Tag = HelpTopic.WilcoxonSignedRankTest Then
            Me.TabPageOptions.Parent = Me.TabMultipage
            Me.ckSignTest.Visible = True

        ElseIf Me.Tag = HelpTopic.PairedSingleSampleTTests Then
            Me.ckPairedDifferenceBoxPlot.Visible = True
            Me.ckPairedDifferenceBoxPlot.Enabled = True
            Me.TabPageOptions.Parent = Me.TabMultipage
            Me.ckSignTest.Visible = False
            Me.lblAlphaGlobal.Visible = False
            Me.spinBtnAlphaGlobal.Visible = False

        ElseIf Me.Tag = HelpTopic.LinsCCC Then
            Me.TabPageOptionsLinCCC.Parent = Me.TabMultipage
            Me.lblRefedit1.Text = "Reference method (X)"
            Me.lblRefedit2.Text = "Test method (Y)"
            Me.ApplyLinCCCControlState()

        ElseIf Me.Tag = HelpTopic.CohensKappa Then
            Me.TabPageOptionsKappa.Parent = Me.TabMultipage
            Me.cmbWeightingSchemeKappa.Items.AddRange(New Object() {"Unweighted (Cohen's Kappa)", "Linear weights", "Quadratic weights", "Cicchetti-Allison", "Fleiss-Cohen"})
            Me.cmbWeightingSchemeKappa.SelectedIndex = 0
            Me.ckFirstRow.Visible = True
            ApplyKappaControlState()

        End If

        Me.RefEdit1.txtAddress.Select()
        Me.WireHelp(Me.btnHelp)
    End Sub

    Friend Function getData(ByRef strErr As String, Optional checkpoint As System.Action = Nothing,
                            Optional ByRef acquisition As WindowsImportOperation = Nothing) As TwoGroupsPairedData
        If Me.Tag = HelpTopic.PairedSingleSampleTTests OrElse Me.Tag = HelpTopic.WilcoxonSignedRankTest Then
            If PairedRangeReader IsNot Nothing Then Return WindowsPairedRangeReader.Acquire(Me.RefEdit1.InputAddress(), Me.RefEdit2.InputAddress(),
                PairedRangeReader.WorkbookName, PairedRangeReader, strErr)
            Return WindowsPairedRangeReader.Acquire(Me.RefEdit1.InputAddress(), Me.RefEdit2.InputAddress(),
                Me.RefEdit1.ExcelWorkBook, Me.RefEdit2.ExcelWorkBook, checkpoint, strErr)
        End If
        Dim out = New TwoGroupsPairedData
        Dim columData = New DataObj
        Dim selectedBook = SelectedInputWorkbookName()
        Dim joined = WindowsInputRanges.JoinAlignedInputs({Me.RefEdit1.InputAddress(), Me.RefEdit2.InputAddress()}, selectedBook)
        Dim references As New List(Of String) From {joined}
        If Me.Tag = HelpTopic.DemingRegression AndAlso Me.cmbDemingVarianceModel.SelectedIndex = 2 Then
            references.Add(Me.RefEditDemingSDx.InputAddress())
            references.Add(Me.RefEditDemingSDy.InputAddress())
            WindowsInputRanges.JoinAlignedInputs(references, selectedBook)
        End If
        acquisition = CreateInputOperation(references.ToArray(), references.Select(Function(a) True).ToArray(), True, checkpoint)
        acquisition.ImportInto(0, columData)

        'get unique group IDs
        out.X = columData.DataDbl
        out.name1 = columData.varNames(0)
        out.name2 = columData.varNames(1)

        If columData.RowIds IsNot Nothing Then
            agreementSourceRows.Add(out, CType(columData.RowIds.Clone(), Integer()))
        End If
        If out.X IsNot Nothing AndAlso (Me.Tag = HelpTopic.DemingRegression OrElse Me.Tag = HelpTopic.LinsCCC) Then
            agreementCaptures.Add(out, WindowsPairedInputAdapter.CaptureAgreement(columData, ArrayUtilities.Array2objArray(out.X), acquisition))
        End If
        Return out
    End Function

    Private Function BindNumericAgreement(data As TwoGroupsPairedData, first As Double(), second As Double()) As PreparedAgreementPairs
        Dim capture As LegacyAgreementCapture = Nothing
        If Not agreementCaptures.TryGetValue(data, capture) Then Return Nothing
        Return capture.Bind(ArrayUtilities.Array2objArray(data.X), {data.name1, data.name2}, New AgreementPairRoles(0, 1), True,
            first.Select(Function(value) CObj(value)).ToArray(), second.Select(Function(value) CObj(value)).ToArray())
    End Function

    Private Function SelectedInputWorkbookName() As String
        If Me.RefEdit1.ExcelWorkBook IsNot Nothing Then Return Me.RefEdit1.ExcelWorkBook.Name
        Dim owner = WindowsInputRanges.Areas(Me.RefEdit1.InputAddress())(0).WorkbookName
        If InputOperationFactory Is Nothing OrElse String.IsNullOrWhiteSpace(owner) Then Throw New ArgumentException("The selected input workbook is unavailable.")
        Return owner
    End Function

    Private Function CreateInputOperation(references As String(), physical As Boolean(), aligned As Boolean,
                                          Optional checkpoint As System.Action = Nothing) As WindowsImportOperation
        If InputOperationFactory IsNot Nothing Then Return InputOperationFactory(references, physical, aligned)
        Dim controls As New List(Of Excel2007RefEdit) From {Me.RefEdit1, Me.RefEdit2}
        If references.Length > 1 AndAlso Me.Tag = HelpTopic.DemingRegression Then controls.AddRange({Me.RefEditDemingSDx, Me.RefEditDemingSDy})
        Dim selectedInputCheck = WindowsInputRanges.CaptureInputContext(controls)
        Dim outerInputCheck = inputContextCheck
        Dim verify As System.Action = Sub()
            checkpoint?.Invoke()
            outerInputCheck?.Invoke()
            selectedInputCheck()
        End Sub
        Return ExcelDnaDataImporter.PrepareImports(references, physical, Me.RefEdit1.ExcelWorkBook, aligned, verify)
    End Function

    Friend Function getPairedCategoricalData(ByRef strErr As String, ByRef acquisition As WindowsImportOperation,
                                             Optional ByRef prepared As PreparedAgreementPairs = Nothing) As (x As Object(), y As Object(), name1 As String, name2 As String, axis As AgreementInputAxis)
        Dim columData = New DataObj
        Dim refFinal = WindowsInputRanges.JoinAlignedInputs({Me.RefEdit1.InputAddress(), Me.RefEdit2.InputAddress()}, SelectedInputWorkbookName())

        'Allow character values in both paired columns for categorical agreement analysis.
        Dim iStart As Integer = If(Me.ckFirstRow.Checked, 1, 0)
        acquisition = CreateInputOperation({refFinal}, {True}, True)
        acquisition.ImportInto(0, columData, 1, iStart)

        If columData.bZeroValid Then
            strErr = "No valid paired categorical observations in the input ranges."
            Return (Nothing, Nothing, Nothing, Nothing, Nothing)
        End If

        If Not Me.ckFirstRow.Checked Then
            columData.varNames(0) = "Group 1"
            columData.varNames(1) = "Group 2"
        End If

        Dim capture = WindowsPairedInputAdapter.CaptureMixedAgreement(columData, columData.FinalData, keyed:=False,
            categorical:=True, header:=iStart = 1, operation:=acquisition)
        Dim first = ArrayUtilities.GetColumn(columData.FinalData, 0), second = ArrayUtilities.GetColumn(columData.FinalData, 1)
        prepared = capture.Bind(columData.FinalData, columData.varNames, New AgreementPairRoles(0, 1), False, first, second)

        Return (Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(columData.FinalData, 0),
                Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(columData.FinalData, 1),
                columData.varNames(0),
                columData.varNames(1),
                New AgreementInputAxis(columData.FinalData.GetLength(0), columData.varNames, columData.RowIds,
                    categoricalFirst:=Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(columData.FinalData, 0),
                    categoricalSecond:=Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(columData.FinalData, 1), header:=Me.ckFirstRow.Checked))
    End Function

    Friend Function getDataHotteling(ByRef strErr As String, ByRef acquisition As WindowsImportOperation) As (DataObj, DataObj)
        Dim Gr1Data = New DataObj, Gr2Data = New DataObj
        Dim refGr1 As String, refGr2 As String

        refGr1 = Me.RefEdit1.InputAddress()
        refGr2 = Me.RefEdit2.InputAddress()
        WindowsInputRanges.JoinAlignedInputs({refGr1, refGr2}, SelectedInputWorkbookName())
        acquisition = CreateInputOperation({refGr1, refGr2}, {True, True}, Me.optPaired.Checked)
        acquisition.ImportInto(0, Gr1Data)
        If Gr1Data.bZeroValid Then
            strErr = "No valid data in the 1st input."
            Return (Nothing, Nothing)
        End If
        Dim x1(,) As Double = Gr1Data.DataDbl

        acquisition.ImportInto(1, Gr2Data)
        If Gr2Data.bZeroValid Then
            strErr = "No valid data in the 2nd input."
            Return (Nothing, Nothing)
        End If
        Dim x2(,) As Double = Gr2Data.DataDbl

        If UBound(x1, 2) <> UBound(x2, 2) Then
            strErr = $"Input data ranges must have the same number of columns. Group1 #columns= {x1.GetLength(1)} Group2 #columns={x2.GetLength(1)}."
            Return (Nothing, Nothing)
        End If

        If Me.optSingle.Checked Then 'only one row is expected
            If UBound(x2, 1) <> 0 Then
                strErr = "Input data range 2 should contain only one row."
                Return (Nothing, Nothing)
            End If
        End If

        If optPaired.Checked Then
            'get only common rows in both ranges. This is required only for the Paired versoin  of Hotelling's T2
            Dim firstBook = Me.RefEdit1.ExcelWorkBook, secondBook = Me.RefEdit2.ExcelWorkBook
            If (firstBook Is Nothing OrElse secondBook Is Nothing) AndAlso InputOperationFactory Is Nothing Then Throw New ArgumentException("The selected input workbook is unavailable.")
            Dim firstWorkbook = If(firstBook Is Nothing, WindowsInputRanges.Areas(refGr1)(0).WorkbookName, firstBook.FullName)
            Dim secondWorkbook = If(secondBook Is Nothing, WindowsInputRanges.Areas(refGr2)(0).WorkbookName, secondBook.FullName)
            Dim firstWorksheet = If(firstBook Is Nothing, WindowsInputRanges.Areas(refGr1)(0).WorksheetName, WorksheetNameFromRefAdress(refGr1, True, firstBook))
            Dim secondWorksheet = If(secondBook Is Nothing, WindowsInputRanges.Areas(refGr2)(0).WorksheetName, WorksheetNameFromRefAdress(refGr2, True, secondBook))
            Dim commonRows() As Integer = WindowsPairedInputAdapter.AlignHotelling(Gr1Data, Gr2Data,
                firstWorkbook, firstWorksheet, secondWorkbook, secondWorksheet, strErr)
            If commonRows Is Nothing Then Return (Nothing, Nothing)
            Gr1Data.SubsetByRowIdValues(Global.BESHStatNG.Core.DataManagement.RowArrayUtilities.FindCommonItems(Gr1Data.RowIds, commonRows))
            Gr2Data.SubsetByRowIdValues(Global.BESHStatNG.Core.DataManagement.RowArrayUtilities.FindCommonItems(Gr2Data.RowIds, commonRows))
        End If

        Return (Gr1Data, Gr2Data)
    End Function

    Private Sub btCompute_Click(sender As Object, e As System.EventArgs) Handles btCompute.Click
        If inputContextCheck IsNot Nothing Then Return
        Try
            Dim acquisition As WindowsImportOperation = Nothing
            Dim data As TwoGroupsPairedData = Nothing, errText As String = String.Empty
            Dim D1 As (DataObj, DataObj) = Nothing 'for Hoteling's T
            'Validate Inputs
            If Me.checkInputs() Then Exit Sub
            Dim activeInputs As New List(Of Excel2007RefEdit) From {Me.RefEdit1, Me.RefEdit2}
            If Me.Tag = HelpTopic.DemingRegression AndAlso Me.cmbDemingVarianceModel.SelectedIndex = 2 Then activeInputs.AddRange({Me.RefEditDemingSDx, Me.RefEditDemingSDy})
            inputContextCheck = WindowsInputRanges.CaptureInputContext(activeInputs)
            If Me.Tag = HelpTopic.WilcoxonSignedRankTest OrElse Me.Tag = HelpTopic.HotellingSTSquaredTest Then
                If Not WindowsPairedInputAdapter.Accept(Global.BESHStatNG.Excel.Common.PairedOptionPolicy.Validate(CDbl(Me.spinBtnAlphaGlobal.Value),
                    Global.BESHStatNG.Excel.Common.PairedAlternative.TwoSided, Global.BESHStatNG.Excel.Common.PairedDifferenceDirection.FirstMinusSecond), errText) Then
                    MsgBox(errText, vbExclamation)
                    Exit Sub
                End If
            End If

            If Me.Tag = HelpTopic.PairedSingleSampleTTests AndAlso Me.ckPairedDifferenceBoxPlot.Checked Then
                Me.RunPairedDifferencePlot()
                Return
            End If

            'Get Data
            If Me.Tag = HelpTopic.HotellingSTSquaredTest Then
                'We have two multicolumn inptus
                D1 = Me.getDataHotteling(errText, acquisition)
            ElseIf Me.Tag = HelpTopic.CohensKappa Then
                ' Kappa loads its own categorical data inside RunCohensKappa().
            Else
                data = Me.getData(errText, acquisition:=acquisition)
            End If

            If errText <> String.Empty Then
                MsgBox(errText, vbExclamation)
                Exit Sub
            End If

            If Me.Tag = HelpTopic.WilcoxonSignedRankTest Then
                Me.RunWilcoxon(data)
            ElseIf Me.Tag = HelpTopic.SpearmanRankCorrelation Then
                Me.RunSpearman(data)
            ElseIf Me.Tag = HelpTopic.KendallSRankCorrelation Then
                Me.RunKendall(data)
            ElseIf Me.Tag = HelpTopic.TheilSenSimpleRegression Then
                Me.RunTheilSen(data)
            ElseIf Me.Tag = HelpTopic.PairedSingleSampleTTests Then
                Me.RunPairedTtest(data)
            ElseIf Me.Tag = HelpTopic.HotellingSTSquaredTest Then
                Me.RunHotteling(D1.Item1, D1.Item2)
            ElseIf Me.Tag = HelpTopic.DemingRegression Then
                Me.RunDeming(data, acquisition)
            ElseIf Me.Tag = HelpTopic.LinsCCC Then
                Me.RunLinsCCC(data)
            ElseIf Me.Tag = HelpTopic.CohensKappa Then
                Me.RunCohensKappa()
            End If
        Catch ex As OperationCanceledException When Me.Tag = HelpTopic.WilcoxonSignedRankTest
            If Not Me.IsDisposed Then Me.progressBarExactCalc.Value = Me.progressBarExactCalc.Minimum
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True)
        Finally
            inputContextCheck = Nothing
        End Try
    End Sub

    Private Sub RunCohensKappa()
        Dim errText As String = String.Empty
        Dim acquisition As WindowsImportOperation = Nothing
        Dim prepared As PreparedAgreementPairs = Nothing
        Dim catData = Me.getPairedCategoricalData(errText, acquisition, prepared)
        If errText <> String.Empty Then
            MsgBox(errText, vbExclamation)
            Exit Sub
        End If

        Dim WriteRes As New ExcelDnaResultWriter
        Dim tt = New Global.BESHStatNG.Core.Agreement.WeightedKappaAgreement(catData.axis.FirstCategories(), catData.axis.SecondCategories(), catData.name1, catData.name2)

        Dim opts As New Global.BESHStatNG.Core.Agreement.KappaOptions With {
                .Alpha = CDbl(Me.spinBtnAlphaKappa.Value),
                .BootstrapReplicates = CInt(Me.spinBtnBootstrapReplicatesKappa.Value)
            }

        Dim selection As New KappaRequestSelection(opts, Me.cmbWeightingSchemeKappa.SelectedIndex,
            Me.optKappaAnalytical.Checked, Me.optKappaJackknife.Checked, Me.optKappaBootstrapPercentile.Checked, Me.optKappaBootstrapBCa.Checked)
        opts = selection.CreateOptions()

        Try
            tt.Options = opts

            Dim useResampling As Boolean = selection.UsesResampling
            Dim progress As IProgressReporter = Nothing
            If useResampling Then
                Me.progressBarExactCalc.Visible = True
                Me.progressBarExactCalc.Value = 0
                progress = New AppInfrastructure.WinFormsProgressReporter(Me.progressBarExactCalc)
            Else
                Me.progressBarExactCalc.Visible = False
            End If

            Dim captured = AgreementExecution.FitNativeKappa(prepared, tt, selection, progress)
            Dim presentation As New AgreementReportPlan(AgreementMethod.Kappa, captured.TablesForWriter(), catData.axis)
            Dim res = presentation.TablesForWriter()
            acquisition.Verify()
            WriteRes = GetResultWriter()
            Dim rr = New ProcessListofResultTables(res)
            Dim totrows As Integer = presentation.NativeRowSpan(rr.TotRows)
            Dim totcols As Integer = rr.TotCols

            If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
                If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                    Exit Sub
                End If
            End If

            rr.writeToSheet(WriteRes, True)
        Finally
            Me.progressBarExactCalc.Value = 0
            Me.progressBarExactCalc.Visible = False
        End Try
    End Sub

    Private Sub RunLinsCCC(data As TwoGroupsPairedData)
        Dim WriteRes As New ExcelDnaResultWriter

        Dim first = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, 0)
        Dim second = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, 1)
        Dim preparedInput = BindNumericAgreement(data, first, second)
        Dim physicalRows As Integer() = Nothing
        agreementSourceRows.TryGetValue(data, physicalRows)
        Dim axis As New AgreementInputAxis(first.Length, {data.name1, data.name2}, physicalRows, first, second)
        Dim tt = New Global.BESHStatNG.Core.Agreement.LinConcordanceCorrelation(axis.First(), axis.Second(), data.name1, data.name2)

        Dim opts As New Global.BESHStatNG.Core.Agreement.LinConcordanceOptions With {
            .Alpha = CDbl(Me.spinBtnAlphaLinCCC.Value),
            .BootstrapReplicates = CInt(Me.spinBtnBootstrapReplicatesLinCCC.Value),
            .NullConcordance = CDbl(Me.spinBtnNullConcordanceLinCCC.Value)
        }

        Dim selection As New LinRequestSelection(opts, Me.optLinCCCAnalytical.Checked, Me.optLinCCCBootstrapPercentile.Checked, Me.optLinCCCBootstrapBCa.Checked)
        opts = selection.CreateOptions()
        Dim useBootstrap As Boolean = selection.UsesBootstrap

        tt.Options = opts

        Try
            Dim progress As IProgressReporter = Nothing
            If useBootstrap Then
                Me.progressBarExactCalc.Visible = True
                Me.progressBarExactCalc.Value = 0
                progress = New AppInfrastructure.WinFormsProgressReporter(Me.progressBarExactCalc)
            Else
                Me.progressBarExactCalc.Visible = False
            End If

            Dim captured As AgreementPreparedReport = Nothing
            If preparedInput Is Nothing Then
                tt.Fit(progress)
            Else
                captured = AgreementExecution.FitNativeLin(preparedInput, tt, selection, progress)
            End If
            Dim presentation As New AgreementReportPlan(AgreementMethod.LinConcordance, If(captured Is Nothing, tt.wrapResults(), captured.TablesForWriter()), axis)
            Dim res = presentation.TablesForWriter()

            WriteRes = GetResultWriter()
            Dim rr = New ProcessListofResultTables(res)
            Dim totrows As Integer = presentation.NativeRowSpan(rr.TotRows)
            Dim totcols As Integer = rr.TotCols

            If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
                If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                    Exit Sub
                End If
            End If

            rr.writeToSheet(WriteRes, True)
            If presentation.PlotRequested Then AddPreparedPlot(If(captured Is Nothing, AgreementPlotPayload.FromFitted(tt), captured.Plot), WriteRes.ws)
        Finally
            Me.progressBarExactCalc.Value = 0
            Me.progressBarExactCalc.Visible = False
        End Try
    End Sub

    Private Sub RunDeming(data As TwoGroupsPairedData, acquisition As WindowsImportOperation)
        Dim WriteRes = New ExcelDnaResultWriter
        Dim first = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, 0)
        Dim second = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, 1)
        Dim preparedInput = BindNumericAgreement(data, first, second)
        Dim physicalRows As Integer() = Nothing
        agreementSourceRows.TryGetValue(data, physicalRows)
        Dim axis As New AgreementInputAxis(first.Length, {data.name1, data.name2}, physicalRows, first, second)
        Dim tt = New Global.BESHStatNG.Core.Agreement.WeightedDemingRegression(axis.First(), axis.Second(), data.name1, data.name2)

        Dim opts As New Global.BESHStatNG.Core.Agreement.DemingOptions With {
                .Alpha = CDbl(Me.spinBtnAlphaDeming.Value),
                .BootstrapReplicates = CInt(Me.spinBtnBootstrapReplicatesDeming.Value),
                .FitIntercept = Me.ckDemingFitIntercept.Checked
            }

        Select Case Me.cmbDemingVarianceModel.SelectedIndex
            Case 1
                opts.VarianceModel = DemingRequestSelection.VarianceForIndex(Me.cmbDemingVarianceModel.SelectedIndex)
                opts.CVx = CDbl(Me.spinBtnDemingCVx.Value)
                opts.CVy = CDbl(Me.spinBtnDemingCVy.Value)
            Case 2
                opts.VarianceModel = DemingRequestSelection.VarianceForIndex(Me.cmbDemingVarianceModel.SelectedIndex)
                Dim errText As String = String.Empty
                If preparedInput Is Nothing Then Throw New ArgumentException("Pointwise Deming requires the acquired native pair roles.")
                Dim referenceSd = GetDemingStandardDeviations(acquisition, preparedInput, True, errText)
                If errText <> String.Empty Then
                    MsgBox(errText, vbExclamation)
                    Me.TabMultipage.SelectedTab = Me.TabPageOptionsDeming
                    Exit Sub
                End If
                Dim testSd = GetDemingStandardDeviations(acquisition, preparedInput, False, errText)
                If errText <> String.Empty Then
                    MsgBox(errText, vbExclamation)
                    Me.TabMultipage.SelectedTab = Me.TabPageOptionsDeming
                    Exit Sub
                End If
                preparedInput = preparedInput.WithNativeStandardDeviations(referenceSd, testSd)
                opts.SDx = referenceSd.Values()
                opts.SDy = testSd.Values()
            Case Else
                opts.VarianceModel = DemingRequestSelection.VarianceForIndex(Me.cmbDemingVarianceModel.SelectedIndex)
                opts.Lambda = CDbl(Me.spinBtnErrorRatio.Value)
        End Select

        Dim selection As New DemingRequestSelection(opts, Me.optDemingBootstrapPercentile.Checked, Me.optDemingBootstrapBCa.Checked,
            Me.optAnalyticalClosedForm.Checked, Me.optAnalyticalLinnet.Checked)
        opts = selection.CreateOptions()
        tt.Options = opts
        Dim useBootstrap As Boolean = selection.Execution = DemingExecutionIntent.Bootstrap

        Try
            Dim progress As IProgressReporter = Nothing
            If useBootstrap Then
                Me.progressBarExactCalc.Visible = True
                Me.progressBarExactCalc.Value = 0
                progress = New AppInfrastructure.WinFormsProgressReporter(Me.progressBarExactCalc)
            Else
                If selection.Execution = DemingExecutionIntent.Fit Then Me.progressBarExactCalc.Visible = False
            End If

            Dim captured As AgreementPreparedReport = Nothing
            If preparedInput Is Nothing Then
                AgreementExecution.ExecuteDeming(tt, selection.Execution, progress:=progress)
            Else
                captured = AgreementExecution.FitNativeDeming(preparedInput, tt, selection, progress)
            End If
            If useBootstrap AndAlso Not String.IsNullOrWhiteSpace(tt.IntervalUnavailableReason) Then
                MsgBox(tt.IntervalUnavailableReason, vbExclamation)
                Exit Sub
            End If
            Dim presentation As New AgreementReportPlan(AgreementMethod.Deming, If(captured Is Nothing, tt.wrapResults(), captured.TablesForWriter()), axis)
            Dim res = presentation.TablesForWriter()

            'Dump outputs
            WriteRes = GetResultWriter() 'pass just table from the main test output
            Dim rr = New ProcessListofResultTables(res)
            Dim totrows As Integer = presentation.NativeRowSpan(rr.TotRows) 'one blank row as a separator
            Dim totcols As Integer = rr.TotCols
            If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
                If MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") = vbNo Then
                    Exit Sub
                End If
            End If

            rr.writeToSheet(WriteRes, True)
            If presentation.PlotRequested Then AddPreparedPlot(If(captured Is Nothing, AgreementPlotPayload.FromFitted(tt), captured.Plot), WriteRes.ws)
        Finally
            Me.progressBarExactCalc.Value = 0
            Me.progressBarExactCalc.Visible = False
        End Try
    End Sub

    Private Sub RunHotteling(D1 As DataObj, D2 As DataObj)
        Dim res As List(Of ResultTable) = Nothing

        If Me.optPaired.Checked Then
            Dim HT2 = New Global.BESHStatNG.Core.parametric.HotelingsT_paired(D1.DataDbl, D2.DataDbl, D1.varNames)
            HT2.calculate()
            HT2.CI(Me.spinBtnAlphaHottelings.Value)
            res = HT2.wrapResults()

        ElseIf Me.optSingle.Checked Then
            Dim HT2 = New Global.BESHStatNG.Core.parametric.HotelingsT_single(D1.DataDbl, Matrix.rowFromArray(D2.DataDbl, 0), D1.varNames)
            HT2.calculate()
            HT2.CI(Me.spinBtnAlphaHottelings.Value)
            res = HT2.wrapResults()

        ElseIf Me.optIndependent.Checked Then
            Dim HT2 = New Global.BESHStatNG.Core.parametric.HotelingsT_independent(D1.DataDbl, D2.DataDbl, D1.varNames)

            'Box M test for equality of covariance matrices
            Dim tmp1(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.SampleCovariance(D1.DataDbl)
            Dim tmp2(,) As Double = Global.BESHStatNG.Core.Matrix.MatrixStatisticsCore.SampleCovariance(D2.DataDbl)
            Dim p As Integer = UBound(tmp1, 1) + 1
            Dim CovMats(1, p - 1, p - 1) As Double
            For i = 0 To p - 1
                For j = 0 To p - 1
                    CovMats(0, i, j) = tmp1(i, j)
                    CovMats(1, i, j) = tmp2(i, j)
                Next
            Next

            Dim BoxStat As TestResult = Global.BESHStatNG.Core.assumptions.BoxM(CovMats, {D1.nRows, D2.nRows})
            Dim bEqCov As Boolean = If(BoxStat.Pvalue > AppGlobals.DefaultAlpha, True, False)
            HT2.calculate(True)
            HT2.CI(Me.spinBtnAlphaHottelings.Value)
            res = HT2.wrapResults()

            Dim t As New ResultTable
            t.AddHeaderTopRow({"Box 's test of Equality of Cov. Mat.", ""})
            t.AddHeaderLeftRow({"M", "Two-sided p-value"})
            t.SetBody({{BoxStat.TestStatistics1}, {BoxStat.Pvalue}})
            t.AddPvalueCellToFormat(2, 1)
            res.Add(t)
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
    End Sub


    Private Function PairedPlotStamp() As String
        Return String.Join("|", {CStr(Me.Tag), Me.RefEdit1.InputAddress(), Me.RefEdit2.InputAddress(), If(Me.optWorkbook.Checked OrElse Me.optWorksheet.Checked,"",Me.RefEditOutput.Address),
            Me.optWorkbook.Checked.ToString(), Me.optWorksheet.Checked.ToString(), Me.optOutputRange.Checked.ToString(),
            Me.ckDescriptiveStatistics.Checked.ToString(), Me.ckPairedDifferenceBoxPlot.Checked.ToString()})
    End Function

    Private Sub RunPairedDifferencePlot()
        If pairedPlotRunning Then Throw New InvalidOperationException("A paired difference plot request is already running.")
        pairedPlotRunning = True
        Try
            Dim outputKind = If(Me.optWorkbook.Checked, 2, If(Me.optWorksheet.Checked, 1, 0))
            Dim stamp = PairedPlotStamp(), firstContext = Me.RefEdit1.ExcelWorkBook, secondContext = Me.RefEdit2.ExcelWorkBook
            Dim outputContext = If(outputKind=0,Me.RefEditOutput.ExcelWorkBook,Nothing)
            Dim sourceSheet = WorksheetFromRefAdress(Me.RefEdit1.InputAddress(), firstContext)
            Dim current As Func(Of Boolean) = Function() Not Me.IsDisposed AndAlso pairedPlotRunning AndAlso stamp = PairedPlotStamp() AndAlso
                Object.ReferenceEquals(firstContext, Me.RefEdit1.ExcelWorkBook) AndAlso Object.ReferenceEquals(secondContext, Me.RefEdit2.ExcelWorkBook) AndAlso
                (outputKind<>0 OrElse Object.ReferenceEquals(outputContext, Me.RefEditOutput.ExcelWorkBook))
            Dim outputAddress = If(outputKind = 0, Me.RefEditOutput.OutputAddress(), "")
            Using session = If(PairedChartOperationsFactory Is Nothing,
                StatisticalOutputSession.Capture(sourceSheet, outputKind, outputAddress, outputContext, current),
                StatisticalOutputSession.Capture(outputKind, PairedChartOperationsFactory(sourceSheet, outputAddress, outputContext), current))
                Dim errorText As String = "", data = Me.getData(errorText, AddressOf session.EnsureCurrent)
                session.EnsureCurrent()
                If errorText <> "" Then
                    MsgBox(errorText, vbExclamation) : Return
                End If
                Dim prepared = WindowsPairedTtest.Prepare(data, True, PairedDescription())
                session.EnsureCurrent()
                WindowsPairedPlotOutput.Execute(session, prepared, PairedOverwriteConfirmation, PairedChartNotice)
            End Using
        Finally
            pairedPlotRunning = False
        End Try
    End Sub

    Private Sub RunPairedTtest(data As TwoGroupsPairedData)
        Dim WriteRes = New ExcelDnaResultWriter
        Dim res = WindowsPairedTtest.Prepare(data, False, PairedDescription()).Tables

        'Dump outputs
        WriteRes = GetResultWriter() 'pass just table from the main test output
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If Not If(PairedOverwriteConfirmation Is Nothing,
                      MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") <> vbNo,
                      PairedOverwriteConfirmation.Invoke()) Then
                Exit Sub
            End If
        End If

        rr.writeToSheet(WriteRes, True)
    End Sub

    Private Function PairedDescription() As Func(Of TwoGroupsPairedData, Double(), ResultTable)
        If Not Me.ckDescriptiveStatistics.Checked Then Return Nothing
        Return Function(input, differences) PairedTTestApplicationService.PrepareDescriptive(input.X, input.name1, input.name2, differences)
    End Function

    Private Sub RunTheilSen(data As TwoGroupsPairedData)
        Dim WriteRes = New ExcelDnaResultWriter
        Dim alphaValue As Double = CDbl(Me.spinBtnAlphaGlobal.Value)
        Dim ts = New Global.BESHStatNG.Core.nonparametric.TheilSen(data.X, {data.name1, data.name2})
        ts.compute(alphaValue)
        Dim res = ts.wrapResults()

        'Compute descriptive statistics
        If Me.ckDescriptiveStatistics.Checked Then res.Add(Me.ComputeDescriptiveStatistics(data))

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
        If ts.GetPlotData() IsNot Nothing Then ts.AddPlot(WriteRes.ws)
    End Sub

    Private Sub RunKendall(data As TwoGroupsPairedData)
        Dim WriteRes = New ExcelDnaResultWriter
        Dim alphaValue As Double = CDbl(Me.spinBtnAlphaGlobal.Value)
        Dim kendall = New Global.BESHStatNG.Core.nonparametric.KendallsTau(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, 0), Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, 1), data.name1, data.name2)
        kendall.compute(New AppInfrastructure.WinFormsProgressReporter(Me.progressBarExactCalc), alphaValue)
        Dim res = kendall.wrapResults()

        'Compute descriptive statistics
        If Me.ckDescriptiveStatistics.Checked Then res.Add(Me.ComputeDescriptiveStatistics(data))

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

    Private Sub RunSpearman(data As TwoGroupsPairedData)
        Dim alphaValue As Double = CDbl(Me.spinBtnAlphaGlobal.Value)
        Dim res = SpearmanCorrelationApplicationService.PrepareLegacy(data.X, data.name1, data.name2,
            alphaValue, Me.ckDescriptiveStatistics.Checked, New AppInfrastructure.WinFormsProgressReporter(Me.progressBarExactCalc))
        Dim WriteRes = GetResultWriter()
        WriteRes.PvalueHighlightAlphaOverride = alphaValue
        Dim rr = New ProcessListofResultTables(res)
        Dim totrows As Integer = rr.TotRows + res.Count - 1 'one blank row as a separator
        Dim totcols As Integer = rr.TotCols
        If AreaCheck(WriteRes.RowID, WriteRes.ColID, totrows, totcols, WriteRes.ws) Then
            If Not If(PairedOverwriteConfirmation Is Nothing,
                      MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") <> vbNo,
                      PairedOverwriteConfirmation.Invoke()) Then
                Exit Sub
            End If
            If Me.optOutputRange.Checked Then inputContextCheck?.Invoke()
        End If

        rr.writeToSheet(WriteRes, True)
    End Sub

    Private Sub RunWilcoxon(data As TwoGroupsPairedData)
        Dim options As New WilcoxonSignedRankAnalysisOptions(CDbl(Me.spinBtnAlphaGlobal.Value), Me.ckSignTest.Checked, Me.ckDescriptiveStatistics.Checked)
        Dim selectRange = Me.optOutputRange.Checked, newWorkbook = Me.optWorkbook.Checked
        Dim outputGeneration = Me.RefEditOutput.InputGeneration, outputWorkbookGeneration = Me.RefEditOutput.WorkbookGeneration
        Dim outputAddress = If(selectRange, Me.RefEditOutput.OutputAddress(), Nothing)
        Dim verify As System.Action = Sub()
                                          If Me.IsDisposed OrElse options.Alpha <> CDbl(Me.spinBtnAlphaGlobal.Value) OrElse
                                             options.IncludeSignTest <> Me.ckSignTest.Checked OrElse options.IncludeDescriptive <> Me.ckDescriptiveStatistics.Checked OrElse
                                             selectRange <> Me.optOutputRange.Checked OrElse newWorkbook <> Me.optWorkbook.Checked Then
                                              Throw New OperationCanceledException("The Wilcoxon options or output destination changed.")
                                          End If
                                          inputContextCheck?.Invoke()
                                          If selectRange AndAlso (Me.RefEditOutput.InputGeneration <> outputGeneration OrElse
                                             Me.RefEditOutput.WorkbookGeneration <> outputWorkbookGeneration OrElse
                                             Not String.Equals(outputAddress, Me.RefEditOutput.OutputAddress(), StringComparison.Ordinal)) Then
                                              Throw New ArgumentException("The selected Wilcoxon output range changed.")
                                          End If
                                      End Sub
        Dim progress As New WilcoxonFormProgress(New AppInfrastructure.WinFormsProgressReporter(Me.progressBarExactCalc), verify)
        Dim tables = WilcoxonSignedRankApplicationService.PrepareLegacy(WindowsPairedInputAdapter.GetPairEvidence(data), options, progress)
        Dim report As New ProcessListofResultTables(tables)
        Dim rows As Integer = report.TotRows + tables.Count - 1
        Dim columns As Integer = report.TotCols
        verify()
        Dim source = Me.RefEdit1.ExcelWorkBook
        If Me.optWorksheet.Checked AndAlso (source.ReadOnly OrElse source.ProtectStructure) Then
            Throw New InvalidOperationException("The selected workbook cannot accept a new worksheet.")
        End If
        Dim writer = GetResultWriter()
        writer.PvalueHighlightAlphaOverride = options.Alpha
        VerifyWilcoxonOutput(writer, rows, columns, selectRange)
        If AreaCheck(writer.RowID, writer.ColID, rows, columns, writer.ws) Then
            If Not If(PairedOverwriteConfirmation Is Nothing,
                      MsgBox("Output range not empty! Overwrite?", vbYesNo + vbExclamation, "Overwrite?") <> vbNo,
                      PairedOverwriteConfirmation.Invoke()) Then Return
            verify()
            VerifyWilcoxonOutput(writer, rows, columns, selectRange)
        End If
        report.writeToSheet(writer, True)
    End Sub

    Private Sub VerifyWilcoxonOutput(writer As ExcelDnaResultWriter, rows As Integer, columns As Integer, explicitRange As Boolean)
        Dim book = writer.wb, sheet = writer.ws
        If book.ReadOnly OrElse sheet.ProtectContents Then Throw New InvalidOperationException("The selected Wilcoxon destination is protected or read-only.")
        Dim lastRow As Integer = writer.RowID + rows - 1, lastColumn As Integer = writer.ColID + columns - 1
        If lastRow > sheet.Rows.Count OrElse lastColumn > sheet.Columns.Count Then
            Throw New ArgumentException("The Wilcoxon report does not fit in the output worksheet.")
        End If
        If Not explicitRange Then Return
        Dim resolved = Me.RefEditOutput.ResolveOutputRange()
        If Not Object.ReferenceEquals(resolved.Worksheet, sheet) OrElse resolved.Row <> writer.RowID OrElse resolved.Column <> writer.ColID Then
            Throw New ArgumentException("The selected Wilcoxon output range changed.")
        End If
        If Object.ReferenceEquals(book, Me.RefEdit1.ExcelWorkBook) Then
            Dim output As New OutputRectangle(writer.RowID, writer.ColID, lastRow, lastColumn)
            For Each reference In {Me.RefEdit1, Me.RefEdit2}
                Dim selected = WindowsInputRanges.Columns(reference.InputAddress()).Single()
                If String.Equals(selected.WorksheetName, sheet.Name, StringComparison.OrdinalIgnoreCase) AndAlso
                   output.Intersects(New OutputRectangle(selected.StartRow, selected.StartColumn, selected.EndRow, selected.EndColumn)) Then
                    Throw New ArgumentException("The Wilcoxon report overlaps a selected input range.")
                End If
            Next
        End If
        Dim merged As Object = sheet.Range(sheet.Cells(writer.RowID, writer.ColID), sheet.Cells(lastRow, lastColumn)).MergeCells
        If Not TypeOf merged Is Boolean OrElse CBool(merged) Then
            Throw New ArgumentException("The Wilcoxon report intersects merged output cells.")
        End If
    End Sub

    Private NotInheritable Class WilcoxonFormProgress
        Implements IProgressReporter

        Private ReadOnly reporter As IProgressReporter
        Private ReadOnly verify As System.Action

        Friend Sub New(reporter As IProgressReporter, verify As System.Action)
            Me.reporter = reporter
            Me.verify = verify
        End Sub

        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            verify()
            reporter.Report(percent, message)
            verify()
        End Sub
    End Class

    Private Function checkInputs() As Boolean
        Dim bOut As Boolean
        'check input data------------------------------
        If CheckRefEdit(Me.RefEdit1.InputAddress(), If(Me.Tag = HelpTopic.HotellingSTSquaredTest, False, True)) Then
            Me.TabMultipage.SelectedIndex = 0
            RefEditReset(Me.RefEdit1)
            bOut = True
        End If
        If CheckRefEdit(Me.RefEdit2.InputAddress(), If(Me.Tag = HelpTopic.HotellingSTSquaredTest, False, True)) Then
            Me.TabMultipage.SelectedIndex = 0
            RefEditReset(Me.RefEdit2)
            bOut = True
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

    Friend Function ComputeDescriptiveStatistics(data As TwoGroupsPairedData, Optional diffs() As Double = Nothing) As ResultTable
        Dim descTable = New ResultTable
        Dim ds1 = New DescriptiveStat(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, 0))
        Dim ds2 = New DescriptiveStat(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.X, 1))
        ds1.compute()
        ds2.compute()

        Dim tableBody(,) As Object
        If diffs IsNot Nothing Then
            Dim dsDiff = New DescriptiveStat(diffs)
            dsDiff.compute()
            tableBody = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.VerticalStackArrays(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.VerticalStackArrays(ds1.wrapSelf(True),
                                                                      ds2.wrapSelf(False)),
                                                  dsDiff.wrapSelf(False))
            descTable.AddHeaderTopRow({"", data.name1, data.name2, "Difference: " & data.name1 & " - " & data.name2})
        Else
            tableBody = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.VerticalStackArrays(ds1.wrapSelf(True), ds2.wrapSelf(False))
            descTable.AddHeaderTopRow({"", data.name1, data.name2})
        End If
        descTable.SetBody(tableBody)
        For rowIndex = 0 To tableBody.GetLength(0) - 1
            If String.Equals(CStr(tableBody(rowIndex, 0)), "Two-sided p-value", StringComparison.OrdinalIgnoreCase) Then
                For columnIndex = 1 To tableBody.GetLength(1) - 1
                    descTable.AddPvalueCellToFormat(rowIndex + 1, columnIndex + 1)
                Next
            End If
        Next
        descTable.AddTitle("Descriptive Statistics")

        Return descTable
    End Function

    Private Function GetResultWriter() As ExcelDnaResultWriter
        inputContextCheck?.Invoke()
        Return CreateRefEditResultWriter(Me.optWorkbook.Checked, Me.optWorksheet.Checked, Me.RefEditOutput, Me.RefEdit1.ExcelWorkBook)
    End Function

    Private Shared Function GetDemingStandardDeviations(acquisition As WindowsImportOperation, pairs As PreparedAgreementPairs,
                                                        isReference As Boolean, ByRef errText As String) As LegacyAgreementStandardDeviations
        errText = String.Empty
        Try
            Return WindowsPairedInputAdapter.CaptureAgreementAuxiliary(acquisition, isReference, pairs)
        Catch ex As Exception
            errText = $"Unable to import the {If(isReference, "SDx", "SDy")} range. {ex.Message}"
            Return Nothing
        End Try
    End Function

    Friend Shared Function SelectStandardDeviationRows(imported As DataObj, expectedRows As Integer(), label As String) As Double()
        Return WindowsPairedInputAdapter.SelectStandardDeviationRows(imported, expectedRows, label)
    End Function

    Private Sub SetDemingExtendedControlsVisible(isVisible As Boolean)
        Me.lblDemingVarianceModel.Visible = isVisible
        Me.cmbDemingVarianceModel.Visible = isVisible
        Me.ckDemingFitIntercept.Visible = isVisible
        Me.optDemingBootstrapPercentile.Visible = isVisible
        Me.optDemingBootstrapBCa.Visible = isVisible
        Me.lblBootstrapReplicatesDeming.Visible = isVisible
        Me.spinBtnBootstrapReplicatesDeming.Visible = isVisible
        Me.lblDemingCVx.Visible = isVisible
        Me.spinBtnDemingCVx.Visible = isVisible
        Me.lblDemingCVy.Visible = isVisible
        Me.spinBtnDemingCVy.Visible = isVisible
        Me.lblDemingSDx.Visible = isVisible
        Me.RefEditDemingSDx.Visible = isVisible
        Me.lblDemingSDy.Visible = isVisible
        Me.RefEditDemingSDy.Visible = isVisible
    End Sub

    Private Sub ApplyDemingControlState()
        If Me.Tag <> HelpTopic.DemingRegression Then Exit Sub

        Dim modelIndex As Integer = Me.cmbDemingVarianceModel.SelectedIndex
        If modelIndex < 0 Then modelIndex = 0

        Dim useBootstrap As Boolean = Me.optDemingBootstrapPercentile.Checked OrElse Me.optDemingBootstrapBCa.Checked
        Me.lblBootstrapReplicatesDeming.Enabled = useBootstrap
        Me.spinBtnBootstrapReplicatesDeming.Enabled = useBootstrap

        Dim allowAnalytical As Boolean = (modelIndex = 0 AndAlso Me.ckDemingFitIntercept.Checked)
        Me.optAnalyticalClosedForm.Enabled = allowAnalytical
        Me.optAnalyticalLinnet.Enabled = allowAnalytical
        If Not allowAnalytical AndAlso (Me.optAnalyticalClosedForm.Checked OrElse Me.optAnalyticalLinnet.Checked) Then
            Me.optJackknife.Checked = True
        End If

        Me.lblErrorRatio.Enabled = (modelIndex = 0)
        Me.spinBtnErrorRatio.Enabled = (modelIndex = 0)

        Dim showCV As Boolean = (modelIndex = 1)
        Me.lblDemingCVx.Enabled = showCV
        Me.spinBtnDemingCVx.Enabled = showCV
        Me.lblDemingCVy.Enabled = showCV
        Me.spinBtnDemingCVy.Enabled = showCV

        Dim showPointwise As Boolean = (modelIndex = 2)
        Me.lblDemingSDx.Enabled = showPointwise
        Me.RefEditDemingSDx.Enabled = showPointwise
        Me.lblDemingSDy.Enabled = showPointwise
        Me.RefEditDemingSDy.Enabled = showPointwise
    End Sub

    Private Sub DemingControlStateChanged(sender As Object, e As System.EventArgs) _
    Handles cmbDemingVarianceModel.SelectedIndexChanged,
            ckDemingFitIntercept.CheckedChanged,
            optJackknife.CheckedChanged,
            optAnalyticalLinnet.CheckedChanged,
            optAnalyticalClosedForm.CheckedChanged,
            optDemingBootstrapPercentile.CheckedChanged,
            optDemingBootstrapBCa.CheckedChanged
        Me.ApplyDemingControlState()
    End Sub

    Private Sub ApplyLinCCCControlState()
        Dim useBootstrap As Boolean = Me.optLinCCCBootstrapPercentile.Checked OrElse Me.optLinCCCBootstrapBCa.Checked
        Me.lblBootstrapReplicatesLinCCC.Enabled = useBootstrap
        Me.spinBtnBootstrapReplicatesLinCCC.Enabled = useBootstrap
    End Sub

    Private Sub optLinCCCAnalytical_CheckedChanged(sender As Object, e As System.EventArgs) _
    Handles optLinCCCAnalytical.CheckedChanged, optLinCCCBootstrapPercentile.CheckedChanged, optLinCCCBootstrapBCa.CheckedChanged

        Me.ApplyLinCCCControlState()
    End Sub

    Private Sub ApplyKappaControlState()
        Dim useBootstrap As Boolean = Me.optKappaBootstrapPercentile.Checked OrElse Me.optKappaBootstrapBCa.Checked
        Me.lblBootstrapReplicatesKappa.Enabled = useBootstrap
        Me.spinBtnBootstrapReplicatesKappa.Enabled = useBootstrap
    End Sub

    Private Sub optKappaAnalytical_CheckedChanged(sender As Object, e As System.EventArgs) _
        Handles optKappaAnalytical.CheckedChanged, optKappaJackknife.CheckedChanged, optKappaBootstrapPercentile.CheckedChanged, optKappaBootstrapBCa.CheckedChanged

        Me.ApplyKappaControlState()
    End Sub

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
