Option Explicit On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports System.Threading.Tasks

Public Class Ui18MMRM
    Private pWorksheet As Object
    Private pWorkbook As Object
    Private VariableColumnsInfo As Dictionary(Of String, VarColumnInfo) 'information of variable/column names inported into the input listbox
    Private TermSpecs As Dictionary(Of String, TermSpec)
    Private ReadOnly EffectsController As RegressionEffectsController
    Private pMmrmCalculationRunning As Boolean = False
    Private pMmrmCancelRequested As Boolean = False
    Private pMmrmInterruptRequested As Boolean = False
    Private pMmrmCloseAfterCancel As Boolean = False
    Private pMmrmProgressStopwatch As System.Diagnostics.Stopwatch = Nothing
    Private pMmrmProgressRefreshActive As Boolean = False
    Private pLastMmrmProgressRefreshTimestamp As Long = 0

    Private Const MMRM_PROGRESS_REFRESH_INTERVAL_MS As Double = 100.0
    Private Const MMRM_GROUP_AUTO As String = "(Auto)"
    Private Const MMRM_GROUP_NONE As String = "(None)"
    Private Const MMRM_BASELINE_SMALLEST As String = "(Smallest)"
    Private Const MMRM_CONTROL_FIRST As String = "(First)"
    Private Const MMRM_MODE_NONE As String = "None"
    Private Const MMRM_MODE_PAIRWISE As String = "Pairwise among group levels"
    Private Const MMRM_MODE_CONTROL As String = "Each group vs control"
    Private Const MMRM_MODE_SELECTED As String = "Selected comparison only"
    Private Const MMRM_DIR_HIGHER_MINUS_LOWER As String = "Higher level - lower level"
    Private Const MMRM_DIR_TREATMENT_MINUS_CONTROL As String = "Treatment - control"
    Private Const MMRM_DIR_CONTROL_MINUS_TREATMENT As String = "Control - treatment"
    Private Const MMRM_LSMEANS_OBSERVED_GRID As String = "Observed design grid"
    Private Const MMRM_LSMEANS_REFERENCE_GRID As String = "Reference grid"
    Private Const MMRM_RG_WEIGHT_EQUAL As String = "Equal class-cell weights"
    Private Const MMRM_RG_WEIGHT_OBSERVED As String = "Observed class-cell weights"
    Private Const MMRM_RG_COVARIATE_MEANS As String = "Continuous covariates at observed means"
    Private Const MMRM_RG_COVARIATE_ZERO As String = "Continuous covariates at 0"
    Private Const MMRM_MULT_NONE As String = "None"
    Private Const MMRM_MULT_BONFERRONI As String = "Bonferroni"
    Private Const MMRM_MULT_HOLM As String = "Holm"
    Private Const MMRM_MULT_SIDAK As String = "Sidak"
    Private Const MMRM_OPT_AI As String = "AI/Fisher scoring (default)"
    Private Const MMRM_OPT_BFGS_AUTO As String = "Projected BFGS (auto gradient)"
    Private Const MMRM_OPT_BFGS_ANALYTIC As String = "Projected BFGS (analytic gradient)"
    Private Const MMRM_OPT_BFGS_NUMERICAL As String = "Projected BFGS (finite-difference gradient)"
    Private Const MMRM_GRAD_AUTO As String = "Auto (analytic where available)"
    Private Const MMRM_GRAD_ANALYTIC As String = "Analytic score"
    Private Const MMRM_GRAD_VALIDATE As String = "Analytic score + finite-difference validation"
    Private Const MMRM_GRAD_NUMERICAL As String = "Numerical finite difference"

    Sub New(analysis As String, tagn As Integer)

        ' This call is required by the designer.
        InitializeComponent()
        Me.tbEps.Text = FormatUiDouble(0.000001)
        Me.Text = analysis
        Me.Tag = tagn
        Me.spinBtnAlpha.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlpha.Minimum, Me.spinBtnAlpha.Maximum)
        InitializeMMRMControls()
        Me.btInterrupt.Enabled = False

        Me.TabControl1.Anchor = Windows.Forms.AnchorStyles.Left Or
                                Windows.Forms.AnchorStyles.Bottom Or
                                Windows.Forms.AnchorStyles.Right Or
                                Windows.Forms.AnchorStyles.Top
        Me.btCalculate.Anchor = Windows.Forms.AnchorStyles.Bottom Or
                                Windows.Forms.AnchorStyles.Right
        Me.btnHelp.Anchor = Windows.Forms.AnchorStyles.Bottom Or
                                Windows.Forms.AnchorStyles.Right
        Me.btInterrupt.Anchor = Windows.Forms.AnchorStyles.Bottom Or
                                Windows.Forms.AnchorStyles.Right
        Me.lblProgress.Anchor = Windows.Forms.AnchorStyles.Left Or
                                Windows.Forms.AnchorStyles.Bottom
        Me.ProgressBar1.Anchor = Windows.Forms.AnchorStyles.Left Or
                                 Windows.Forms.AnchorStyles.Right Or
                                 Windows.Forms.AnchorStyles.Bottom
        Me.lbAllColumns.Anchor = Windows.Forms.AnchorStyles.Left Or
                                 Windows.Forms.AnchorStyles.Bottom Or
                                 Windows.Forms.AnchorStyles.Top
        Me.lbY.Anchor = Windows.Forms.AnchorStyles.Left Or
                        Windows.Forms.AnchorStyles.Right Or
                        Windows.Forms.AnchorStyles.Top
        Me.lbClusterID.Anchor = Windows.Forms.AnchorStyles.Left Or
                                Windows.Forms.AnchorStyles.Right Or
                                Windows.Forms.AnchorStyles.Top
        Me.lbTime.Anchor = Windows.Forms.AnchorStyles.Left Or
                           Windows.Forms.AnchorStyles.Right Or
                           Windows.Forms.AnchorStyles.Top
        Me.lbXs.Anchor = Windows.Forms.AnchorStyles.Left Or
                         Windows.Forms.AnchorStyles.Right Or
                         Windows.Forms.AnchorStyles.Top Or
                         Windows.Forms.AnchorStyles.Bottom

        Me.lblNote.Anchor = Windows.Forms.AnchorStyles.Top Or
                            Windows.Forms.AnchorStyles.Right Or
                            Windows.Forms.AnchorStyles.Bottom
        Me.cbSheetsList.Anchor = Windows.Forms.AnchorStyles.Top Or
                                 Windows.Forms.AnchorStyles.Right
        Me.btReload.Anchor = Windows.Forms.AnchorStyles.Top Or
                             Windows.Forms.AnchorStyles.Right

        Me.lbSelectedVariables.Anchor = Windows.Forms.AnchorStyles.Left Or
                                        Windows.Forms.AnchorStyles.Bottom Or
                                        Windows.Forms.AnchorStyles.Top
        Me.lbSelectedEffectsList.Anchor = Windows.Forms.AnchorStyles.Left Or
                                          Windows.Forms.AnchorStyles.Right Or
                                          Windows.Forms.AnchorStyles.Top Or
                                          Windows.Forms.AnchorStyles.Bottom
        Me.tbRemoveSelectedEffects.Anchor = Windows.Forms.AnchorStyles.Bottom Or
                                            Windows.Forms.AnchorStyles.Right
        Me.btClearAllSelectedEffects.Anchor = Windows.Forms.AnchorStyles.Bottom Or
                                            Windows.Forms.AnchorStyles.Right

        'Term specifications for selected effects.
        'This dictionary remains owned by Ui18MMRM and is passed into the shared controller
        'so both the form and the controller operate on the same backing state.
        Me.TermSpecs = New Dictionary(Of String, TermSpec)(StringComparer.Ordinal)

        'Shared effect-authoring controller for model construction.
        Me.EffectsController = New RegressionEffectsController(Me.lbSelectedVariables, Me.lbSelectedEffectsList, Me.TermSpecs)

        Me.WireHelp(Me.btnHelp)
    End Sub

    Sub Populate(ws As Object)
        Dim VarRng As Object, ws_temp As Object
        pWorksheet = ws
        pWorkbook = ws.parent
        Dim FinalCol = LastColumnInSheet(ws)
        Dim MaxRows = MaxRowsInSheet(ws)
        VarRng = ws.Range(ws.Cells(1, 1), ws.Cells(1, FinalCol)) 'Create range object to contain variable names
        Me.VariableColumnsInfo = VarNamesToLBox(VarRng, MaxRows, Me.lbAllColumns, bNumeric_only:=False) 'Cycle through the range and add all non-empty variable names to the listbox

        'We may call this method multiple times so populate sheet combo box only once
        Me.cbSheetsList.Items.Clear()
        For Each ws_temp In pWorkbook.worksheets
            Me.cbSheetsList.Items.Add(ws_temp.name)
        Next
        Me.cbSheetsList.SelectedIndex = Me.cbSheetsList.FindStringExact(Me.pWorkbook.activesheet.name)
    End Sub

    Private Sub ValidateInputs(ByRef bWait As Boolean, ByRef strWarning As String)

        bWait = False
        strWarning = String.Empty

        If Me.lbY.Items.Count <> 1 Then
            strWarning = "Please select exactly one continuous response variable."
            bWait = True
            Exit Sub
        End If

        If Me.lbClusterID.Items.Count <> 1 Then
            strWarning = "Please select a Subject ID variable."
            bWait = True
            Exit Sub
        End If

        If Me.lbTime.Items.Count <> 1 Then
            strWarning = "Please select a Visit / Time variable for MMRM."
            bWait = True
            Exit Sub
        End If

        If Not TryRequireNumericColumn(CStr(Me.lbY.Items(0)), "Response variable", strWarning) Then
            bWait = True
            Exit Sub
        End If

        If Not TryRequireNumericColumn(CStr(Me.lbTime.Items(0)), "Visit / Time variable", strWarning) Then
            bWait = True
            Exit Sub
        End If

        Dim rawFixedKeys As List(Of String) = RegressionDesignCore.GetRequiredRawVarKeys(Me.lbSelectedEffectsList.Items, Me.TermSpecs)
        For Each rawKey As String In rawFixedKeys
            If Not TryRequireNumericColumn(rawKey, "Fixed-effect variable", strWarning) Then
                bWait = True
                Exit Sub
            End If
        Next

        If MixedModelWorkflowPolicy.EmptyEffectSelection(Me.lbSelectedEffectsList.Items.Count, Me.cbIntercept.Checked) Then
            strWarning = "No fixed effects were specified and the intercept is disabled."
            bWait = True
            Exit Sub
        End If

        If Me.cbCovarStruct.SelectedItem Is Nothing Then
            strWarning = "Please select a residual covariance structure."
            bWait = True
            Exit Sub
        End If

        If Me.cbFitMethod.SelectedItem Is Nothing Then
            strWarning = "Please select ML or REML."
            bWait = True
            Exit Sub
        End If

        If Me.cbMMRMCovOptimizerMode IsNot Nothing AndAlso Me.cbMMRMCovOptimizerMode.SelectedItem Is Nothing Then
            strWarning = "Please select a covariance optimizer mode."
            bWait = True
            Exit Sub
        End If

        If Me.cbMMRMCovGradientMode IsNot Nothing AndAlso Me.cbMMRMCovGradientMode.SelectedItem Is Nothing Then
            strWarning = "Please select a covariance gradient mode."
            bWait = True
            Exit Sub
        End If

        Dim eps As Double = ParseUiDouble(Me.tbEps.Text, "Convergence epsilon")
        If MixedModelWorkflowPolicy.LegacyRejectEpsilon(eps) Then
            strWarning = "Convergence epsilon must be positive."
            bWait = True
            Exit Sub
        End If

        Dim maxIter As Integer = ParseUiInteger(Me.tbMaxIter.Text, "Maximum iterations")
        If MixedModelWorkflowPolicy.LegacyRejectIterations(maxIter) Then
            strWarning = "Maximum iterations must be positive."
            bWait = True
            Exit Sub
        End If

    End Sub

    Private Function TryRequireNumericColumn(variableKey As String, roleDescription As String, ByRef warning As String) As Boolean
        If IsAvailableColumnNumeric(variableKey) Then Return True

        warning = roleDescription & " must be numeric. The selected column '" &
                  If(variableKey, String.Empty) &
                  "' contains no numeric observations in the current worksheet scan. Character columns are allowed only for the Subject ID."
        Return False
    End Function

    Private Function IsAvailableColumnNumeric(variableKey As String) As Boolean
        If String.IsNullOrWhiteSpace(variableKey) Then Return False
        If Me.VariableColumnsInfo Is Nothing Then Return False

        Dim info As VarColumnInfo = Nothing
        If Not Me.VariableColumnsInfo.TryGetValue(variableKey, info) OrElse info Is Nothing Then Return False
        If Me.pWorksheet Is Nothing Then Return False

        Try
            Dim maxRows As Integer = MaxRowsInSheet(Me.pWorksheet)
            Dim r As Object = Me.pWorksheet.Range(Me.pWorksheet.Cells(1, info.ColumnNumber), Me.pWorksheet.Cells(maxRows, info.ColumnNumber))
            Return CountNonmissing(r, True) > 0
        Catch ex As System.Runtime.InteropServices.COMException
            Throw New ArgumentException("The selected numeric input worksheet is unavailable; reload its variables.", ex)
        End Try
    End Function

    Private Function GetData(Optional ByRef inputOperation As WindowsImportOperation = Nothing) As MmrmData
        If Not pMmrmCalculationRunning Then pMmrmCancelRequested = False
        Dim keys As New List(Of String)

        ' Subject first so character subject IDs can be imported with CharCols:=0.
        keys.Add(CStr(Me.lbClusterID.Items(0)))

        ' Response second.
        keys.Add(CStr(Me.lbY.Items(0)))

        ' Visit third.
        keys.Add(CStr(Me.lbTime.Items(0)))

        ' Required raw fixed-effect variables.
        Dim rawXKeys As List(Of String) =
        RegressionDesignCore.GetRequiredRawVarKeys(Me.lbSelectedEffectsList.Items, Me.TermSpecs)

        For Each xKey As String In rawXKeys
            If Not keys.Contains(xKey) Then keys.Add(xKey)
        Next

        Dim ref As String = BuildExcelRefList(pWorksheet, keys, Me.VariableColumnsInfo)

        Dim d As New DataObj()
        Dim inputs = ExcelDnaDataImporter.PrepareImports({ref}, {True},
            DirectCast(pWorkbook, Global.Microsoft.Office.Interop.Excel.Workbook),
            checkpoint:=Sub()
                            If Me.IsDisposed OrElse IsMMRMCancellationRequested() Then Throw New OperationCanceledException("Input acquisition cancelled.")
                        End Sub)
        inputOperation = inputs
        inputs.ImportInto(0, d, characterColumns:=0)

        Return New MmrmData With {
            .Raw = d,
            .SubjectKey = CStr(Me.lbClusterID.Items(0)),
            .ResponseKey = CStr(Me.lbY.Items(0)),
            .VisitKey = CStr(Me.lbTime.Items(0))
        }

    End Function

    Private Sub BuildExpandedFixedInputs(mmrmData As MmrmData,
                                     ByRef y() As Double,
                                     ByRef x(,) As Double,
                                     ByRef fixedNames() As String)

        If mmrmData Is Nothing OrElse mmrmData.Raw Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(mmrmData)))

        Dim raw As DataObj = mmrmData.Raw
        Dim nRows As Integer = raw.nRows

        If nRows <= 0 Then
            CoreServices.Errors.LogAndThrow(New ApplicationException("No valid observations are available for MMRM."))
        End If

        ' y is extracted explicitly because the MMRM import order is Subject, Response, Visit, predictors.
        Dim yCol As Integer = ResolveDataColumnIndex(raw, mmrmData.ResponseKey, "response")
        y = ExtractNumericColumnFromData(raw, yCol)

        ' Build expanded fixed-effect predictors from the authored effects list.
        Dim rawXKeys As List(Of String) = RegressionDesignCore.GetRequiredRawVarKeys(Me.lbSelectedEffectsList.Items, Me.TermSpecs)
        Dim expandedX(,) As Double = Nothing
        Dim expandedNames() As String = New String() {}

        If rawXKeys.Count > 0 Then
            Dim rawX(,) As Double = ExtractRawNumericMatrix(raw, rawXKeys)

            RegressionDesignCore.BuildExpandedPredictorMatrix(rawX:=rawX,
                                                          rawXKeys:=rawXKeys,
                                                          effectItems:=Me.lbSelectedEffectsList.Items,
                                                          termSpecs:=Me.TermSpecs,
                                                          omitCategoricalReference:=True,
                                                          outX:=expandedX,
                                                          outPredictorNames:=expandedNames)
        End If

        If expandedNames Is Nothing Then expandedNames = New String() {}

        If Me.cbIntercept.Checked Then
            x = Global.BESHStatNG.Excel.Common.UdfLmmInputPreparation.AddInterceptColumn(expandedX, nRows)
            fixedNames = CombineNamesWithIntercept(expandedNames)
        Else
            If expandedX Is Nothing OrElse expandedNames.Length = 0 Then
                CoreServices.Errors.LogAndThrow(New ApplicationException("MMRM fixed-effects design contains no columns. Add at least one fixed effect or enable the intercept."))
            End If

            x = expandedX
            fixedNames = DirectCast(expandedNames.Clone(), String())
        End If

    End Sub

    Private Async Sub btCalculate_Click(sender As Object, e As System.EventArgs) Handles btCalculate.Click
        Dim inputOperation As WindowsImportOperation = Nothing
        Try
            Dim bWait As Boolean, strWarning As String

            strWarning = String.Empty
            ValidateInputs(bWait, strWarning)
            If bWait Then
                If strWarning <> String.Empty Then MsgBox(strWarning)
                Exit Sub
            End If

            Dim MyData = GetData(inputOperation)
            If MyData.Raw.bZeroValid Then 'check for zero valid data
                MsgBox("No valid observations")
                Exit Sub
            End If

            If Me.Tag = HelpTopic.MixedModelsForRepeatedMeasuresMMRM Then
                Await Me.RunMMRMAsync(MyData, inputOperation)
            End If

        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True)
        Finally
            inputOperation = Nothing
        End Try
    End Sub

    Private Async Function RunMMRMAsync(mmrmGuiData As MmrmData, inputOperation As WindowsImportOperation) As Task

        Dim y() As Double = Nothing
        Dim x(,) As Double = Nothing
        Dim fixedNames() As String = Nothing

        BuildExpandedFixedInputs(mmrmGuiData, y, x, fixedNames)

        Dim raw As DataObj = mmrmGuiData.Raw
        Dim subjectCol As Integer = ResolveDataColumnIndex(raw, mmrmGuiData.SubjectKey, "subject")
        Dim visitCol As Integer = ResolveDataColumnIndex(raw, mmrmGuiData.VisitKey, "visit/time")

        Dim subjectId() As Object = regression.MixedModelFrontEndHelpers.ExtractObjectColumnFromData(raw, subjectCol)
        Dim visit() As Double = ExtractNumericColumnFromData(raw, visitCol)

        Dim blockData As Global.BESHStatNG.Core.regression.MixedModelBlockData =
            Global.BESHStatNG.Core.regression.MixedModelBlockData.FromArrays(y:=y,
                                                      x:=x,
                                                      subjectId:=subjectId,
                                                      z:=Nothing,
                                                      visit:=visit,
                                                      sortWithinSubjectByVisit:=True,
                                                      rowNumbers:=raw.RowIds)

        Dim rStruct As Global.BESHStatNG.Core.regression.MixedModelRStruct =
            Global.BESHStatNG.Excel.Common.MixedModelFittingOptions.CreateResidualStructure(CStr(Me.cbCovarStruct.SelectedItem))

        Dim selectedInferenceMethod As String = CStr(Me.cbInferenceMethod.SelectedItem)
        Dim selectedFitMethod As String = CStr(Me.cbFitMethod.SelectedItem)
        Dim fitDecision = MixedModelWorkflowPolicy.DecideFit(MixedModelWorkflowKind.MMRM, selectedFitMethod, selectedInferenceMethod)

        If fitDecision.CoerceToReml Then
            Try
                Me.cbFitMethod.SelectedItem = "REML"
            Catch
                ' Non-fatal: the request itself is still forced to REML.
            End Try

            MsgBox("Kenward-Roger inference requires REML. The MMRM fit method has been changed to REML for this analysis.",
                   MsgBoxStyle.Information,
                   "MMRM Kenward-Roger inference")
        End If

        Dim workflow = WindowsMixedModelWorkflowAdapter.CaptureMMRM(raw, blockData, subjectId,
            mmrmGuiData.ResponseKey, mmrmGuiData.SubjectKey, mmrmGuiData.VisitKey, fixedNames,
            RegressionEffectModel.FromProjection(Me.lbSelectedEffectsList.Items.Cast(Of String)(), Me.TermSpecs, Me.cbIntercept.Checked),
            BuildSelectedEffectsText(), New MixedModelWorkflowOptions With {
                .ResidualStructure = CStr(Me.cbCovarStruct.SelectedItem), .FitMethod = selectedFitMethod, .Inference = selectedInferenceMethod,
                .MaximumIterations = ParseUiInteger(Me.tbMaxIter.Text, "Maximum iterations"), .Epsilon = ParseUiDouble(Me.tbEps.Text, "Convergence epsilon"),
                .Optimizer = SelectedComboText(Me.cbMMRMCovOptimizerMode, MMRM_OPT_AI), .Gradient = SelectedComboText(Me.cbMMRMCovGradientMode, MMRM_GRAD_AUTO),
                .Trace = Me.ckTrace.Checked, .IterationDetails = Me.ckIterationsDetails.Checked, .FixedIntercept = Me.cbIntercept.Checked})
        Dim req As Global.BESHStatNG.Core.regression.MixedModelFitRequest = workflow.CreateAcquiredCoreRequest(rStruct)

        ResetMMRMProgress()
        pMmrmCancelRequested = False
        pMmrmInterruptRequested = False
        pMmrmCloseAfterCancel = False
        pMmrmCalculationRunning = True
        req.ProgressReporter = AddressOf ReportMMRMProgressFromAnyThread
        req.CancellationRequested = AddressOf IsMMRMCancellationRequested
        req.InterruptionRequested = AddressOf IsMMRMInterruptionRequested

        Dim model As Global.BESHStatNG.Core.regression.MMRM = Nothing
        Dim result As Global.BESHStatNG.Core.regression.MixedModelResult = Nothing

        Try
            model = New Global.BESHStatNG.Core.regression.MMRM(req)

            Try
                result = Await Task.Run(Function() model.Fit())
                FinishMMRMProgress(result, result IsNot Nothing AndAlso result.Converged)
                If result IsNot Nothing AndAlso result.Cancelled Then
                    Return
                End If
            Catch ex As System.OperationCanceledException
                pMmrmCancelRequested = True
                FinishMMRMProgress(result, False)
                Return
            Catch
                FinishMMRMProgress(result, False)
                Throw
            Finally
                CompleteMMRMRunOnUiThread()
            End Try

            InvokeMMRMUi(Sub()
                             AppendMMRMEstimatedMeanTables(result, x, fixedNames, visit, mmrmGuiData, workflow.Decision)
                             WriteMMRMResults(mmrmGuiData, result, y, x, fixedNames, subjectId, visit, inputOperation, workflow.Decision)
                         End Sub)
        Finally
            ReleaseMMRMLargeRunReferences(result, model, req)
            workflow = Nothing

            result = Nothing
            model = Nothing
            blockData = Nothing
            rStruct = Nothing
            raw = Nothing
            y = Nothing
            x = Nothing
            fixedNames = Nothing
            subjectId = Nothing
            visit = Nothing
            mmrmGuiData = Nothing

            RequestMMRMManagedCleanup()
        End Try
    End Function

    Private Sub TabControl1_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles TabControl1.SelectedIndexChanged

        If Me.lbSelectedVariables.Items.Count > 0 Then
            If Not IsEqualListBox(Me.lbXs, Me.lbSelectedVariables) Then
                Remove_Item(Me.lbSelectedVariables)

                For i As Integer = 0 To Me.lbXs.Items.Count - 1
                    Me.lbSelectedVariables.Items.Add(Me.lbXs.Items(i))
                Next

                If Not IsSubsetListBox(Me.lbSelectedVariables, Me.lbSelectedEffectsList, bOnlyMain:=True) Then
                    If MsgBox("There is a variable in selected effects list that was removed from the fixed-effect source variable(s) list." & vbNewLine & vbNewLine &
                          "Clear selected fixed-effects list?", vbYesNo + vbExclamation, "Clear selected effects list?") = vbYes Then
                        If Me.lbSelectedEffectsList.Items.Count > 0 Then Remove_Item(Me.lbSelectedEffectsList, "all", Me.TermSpecs)
                    End If
                End If
            End If
        Else
            For i As Integer = 0 To Me.lbXs.Items.Count - 1
                Me.lbSelectedVariables.Items.Add(Me.lbXs.Items(i))
            Next
        End If

        RefreshMMRMContrastControls()

        Try
            If TabControl1.SelectedTab Is Me.TabPageOptions Then
                TryRefreshMMRMContrastControlsFromCurrentSelections()
            End If
        Catch ex As Exception
            CoreServices.Logger.Debug("MMRM Options tab refresh skipped: " & ex.Message)
        End Try

    End Sub

    Private Sub btReload_Click(sender As Object, e As System.EventArgs) Handles btReload.Click
        Dim newSheet As Object
        Me.lbAllColumns.Items.Clear()

        If Me.cbSheetsList.SelectedIndex <> -1 Then
            If pWorksheet.Name <> Me.cbSheetsList.SelectedItem.ToString() Then
                Me.lbY.Items.Clear()
                Me.lbClusterID.Items.Clear()
                Me.lbTime.Items.Clear()
                Me.lbXs.Items.Clear()
                Me.lbSelectedVariables.Items.Clear()
                Remove_Item(Me.lbSelectedEffectsList, "all", Me.TermSpecs)
            End If

            newSheet = pWorkbook.Worksheets(Me.cbSheetsList.SelectedItem.ToString())
            Me.Populate(newSheet)
        Else
            Me.Populate(pWorksheet)
        End If

        RefreshMMRMContrastControls()
    End Sub

    Private Sub btRemoveY_Click(sender As Object, e As System.EventArgs) Handles btRemoveY.Click
        Remove_Item(Me.lbY)
    End Sub

    Private Sub btRemoveClusterID_Click(sender As Object, e As System.EventArgs) Handles btRemoveClusterID.Click
        Remove_Item(Me.lbClusterID)
    End Sub

    Private Sub btRemoveTime_Click(sender As Object, e As System.EventArgs) Handles btRemoveTime.Click
        Remove_Item(Me.lbTime)
        RefreshMMRMContrastControls()
    End Sub

    Private Sub btRemoveX_Click(sender As Object, e As System.EventArgs) Handles btRemoveX.Click
        Remove_Item(Me.lbXs, "selected")
        RefreshMMRMContrastControls()
    End Sub

    Private Sub btAddY_Click(sender As Object, e As System.EventArgs) Handles btAddY.Click
        AddItemToListbox(Me.lbY, Me.lbAllColumns, Me.lbXs, Me.lbClusterID, Me.lbTime)
    End Sub

    Private Sub btAddClusterID_Click(sender As Object, e As System.EventArgs) Handles btAddClusterID.Click
        AddItemToListbox(Me.lbClusterID, Me.lbAllColumns, Me.lbXs, Me.lbY, Me.lbTime)
    End Sub

    Private Sub btAddTime_Click(sender As Object, e As System.EventArgs) Handles btAddTime.Click
        ' Do not check lbXs here: visit/time is commonly also used as a fixed effect in MMRM.
        AddItemToListbox(Me.lbTime, Me.lbAllColumns, Me.lbY, Me.lbClusterID)
        RefreshMMRMContrastControls()
    End Sub

    Private Sub btAddX_Click(sender As Object, e As System.EventArgs) Handles btAddX.Click
        ' Do not check lbTime here: visit/time is commonly also used as a fixed effect in MMRM.
        AddItemsToListbox(Me.lbXs, Me.lbAllColumns, Me.lbY, Me.lbClusterID)
        RefreshMMRMContrastControls()
    End Sub

    Private Sub btAddEffect_Click(sender As Object, e As System.EventArgs) Handles btAddEffect.Click
        Me.EffectsController.AddMainEffectsFromSelectedVars()
    End Sub

    Private Sub btAddEffectCategoricalFactor_Click(sender As Object, e As System.EventArgs) Handles btAddEffectCategoricalFactor.Click
        Me.EffectsController.AddCategoricalEffectsFromSelectedVars()
    End Sub

    Private Sub btn2Interactions_Click(sender As Object, e As System.EventArgs) Handles btn2Interactions.Click
        Me.EffectsController.AddTwoWayInteractionsFromSelectedVars()
    End Sub

    Private Sub btnCustomInteraction_Click(sender As Object, e As System.EventArgs) Handles btnCustomInteraction.Click
        Me.EffectsController.AddCustomInteractionFromSelectedVars()
    End Sub

    Private Sub btnPoly_Click(sender As Object, e As System.EventArgs) Handles btnPoly.Click
        Me.EffectsController.AddPolynomialEffectsFromSelectedVars(CInt(Me.spinBtnPoly.Value))
    End Sub

    Private Sub tbRemoveSelectedEffects_Click(sender As Object, e As System.EventArgs) Handles tbRemoveSelectedEffects.Click
        Remove_Item(Me.lbSelectedEffectsList, "selected", Me.TermSpecs)
    End Sub

    Private Sub btClearAllSelectedEffects_Click(sender As Object, e As System.EventArgs) Handles btClearAllSelectedEffects.Click
        Remove_Item(Me.lbSelectedEffectsList, "all", Me.TermSpecs)
    End Sub

    Private Sub cbMMRMControlLevel_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles cbMMRMControlLevel.SelectedIndexChanged
        Try
            UpdateMMRMContrastControlEnabledState()
        Catch ex As Exception
            CoreServices.Logger.Warn("cbMMRMControlLevel_SelectedIndexChanged failed: " & ex.ToString())
        End Try
    End Sub

    Private Sub cbMMRMContrastMode_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles cbMMRMContrastMode.SelectedIndexChanged
        Try
            UpdateMMRMContrastControlEnabledState()
        Catch ex As Exception
            CoreServices.Logger.Warn("cbMMRMContrastMode_SelectedIndexChanged failed: " & ex.ToString())
        End Try
    End Sub

    Private Sub MMRMReferenceGridControlChanged(sender As Object, e As System.EventArgs) Handles cbMMRMLSMeansMode.SelectedIndexChanged,
        cbMMRMRefGridWeighting.SelectedIndexChanged,
        cbMMRMRefGridCovariates.SelectedIndexChanged

        Try
            UpdateMMRMContrastControlEnabledState()
        Catch ex As Exception
            CoreServices.Logger.Warn("MMRMReferenceGridControlChanged failed: " & ex.Message)
        End Try
    End Sub

    Private Sub MMRMContrastControl_CheckedOrSelectedChanged(sender As Object, e As System.EventArgs) Handles ckMMRMClassInfo.CheckedChanged,
        ckMMRMEstimatedMeans.CheckedChanged,
        ckMMRMDiffInChange.CheckedChanged,
        ckMMRMChangeFromBaseline.CheckedChanged,
        cbMMRMGroupingFactor.SelectedIndexChanged,
        cbMMRMContrastDirection.SelectedIndexChanged,
        cbMMRMComparisonLevel.SelectedIndexChanged,
        cbMMRMBaselineVisit.SelectedIndexChanged,
        cbMMRMContrastMode.SelectedIndexChanged,
        cbMMRMControlLevel.SelectedIndexChanged

        Try
            UpdateMMRMContrastControlEnabledState()

            ' When the grouping factor changes, observed group levels must be refreshed.
            ' For other controls this is harmless and keeps the UI current.
            If sender Is Me.cbMMRMGroupingFactor OrElse sender Is Me.cbMMRMContrastMode Then
                TryRefreshMMRMContrastControlsFromCurrentSelections()
            End If

        Catch ex As Exception
            CoreServices.Logger.Warn("MMRMContrastControl_CheckedOrSelectedChanged failed: " & ex.Message)
        End Try
    End Sub

    Private Sub btInterrupt_Click(sender As Object, e As System.EventArgs) Handles btInterrupt.Click
        If Not pMmrmCalculationRunning Then Exit Sub

        pMmrmInterruptRequested = True

        Try
            Me.lblProgress.Text = "Interrupting MMRM; latest accepted estimates will be returned..."
            Me.btInterrupt.Enabled = False
            Windows.Forms.Application.DoEvents()
        Catch
        End Try
    End Sub

    '--------------------------------------------------------------------------
    ' Helpers
    '--------------------------------------------------------------------------
    Private Sub WriteMMRMResults(mmrmGuiData As MmrmData,
                                 result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                 y() As Double,
                                 x(,) As Double,
                                 fixedNames() As String,
                                 subjectId() As Object,
                                 visit() As Double, inputOperation As WindowsImportOperation, Optional decision As MixedModelFitDecision = Nothing)

        If result Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(result)))
        If mmrmGuiData Is Nothing OrElse mmrmGuiData.Raw Is Nothing Then CoreServices.Errors.LogAndThrow(New ArgumentNullException(NameOf(mmrmGuiData)))

        inputOperation.Verify()
        Dim wb As Object = AppGlobals.app.Workbooks.Add()

        WriteMMRMDataSheet(wb, mmrmGuiData, result, y, x, fixedNames, subjectId, visit)
        WriteMMRMModelSheet(wb, result, decision)

        If MixedModelReportPolicy.ShouldWriteTrace(Me.ckTrace.Checked, Me.ckIterationsDetails.Checked, result.strTrace) Then
            WriteMMRMTraceSheet(wb, result.strTrace)
        End If

    End Sub

    Private Sub WriteMMRMDataSheet(wb As Object,
                                   mmrmGuiData As MmrmData,
                                   result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                   y() As Double,
                                   x(,) As Double,
                                   fixedNames() As String,
                                   subjectId() As Object,
                                   visit() As Double)

        Dim writeRes As New ExcelDnaResultWriter
        writeRes.wb = wb
        writeRes.ws = wb.ActiveSheet
        writeRes.ws.Name = "Data"

        writeRes.write({"Row ID"})
        writeRes.setRowPointer(2)
        writeRes.write(mmrmGuiData.Raw.RowIds, bTall:=True)
        writeRes.setRowPointer()
        writeRes.shiftColumnPointer(1)

        writeRes.write({RegressionDesignCore.GetCoefBaseName(mmrmGuiData.ResponseKey)})
        writeRes.setRowPointer(2)
        writeRes.write(y, bTall:=True)
        writeRes.setRowPointer()
        writeRes.shiftColumnPointer(1)

        If fixedNames IsNot Nothing AndAlso fixedNames.Length > 0 Then
            writeRes.write(fixedNames)
            writeRes.setRowPointer(2)
            writeRes.write(x)
            writeRes.setRowPointer()
            writeRes.shiftColumnPointer(fixedNames.Length)
        End If

        writeRes.write({RegressionDesignCore.GetCoefBaseName(mmrmGuiData.SubjectKey)})
        writeRes.setRowPointer(2)
        writeRes.write(subjectId, bTall:=True)
        writeRes.setRowPointer()
        writeRes.shiftColumnPointer(1)

        writeRes.write({RegressionDesignCore.GetCoefBaseName(mmrmGuiData.VisitKey)})
        writeRes.setRowPointer(2)
        writeRes.write(visit, bTall:=True)
        writeRes.setRowPointer()
        writeRes.shiftColumnPointer(1)

        If result.FittedMarginal IsNot Nothing AndAlso result.FittedMarginal.Length = y.Length Then
            writeRes.write({"Fitted marginal"})
            writeRes.setRowPointer(2)
            writeRes.write(result.FittedMarginal, bTall:=True)
            writeRes.setRowPointer()
            writeRes.shiftColumnPointer(1)
        End If

        If MixedModelReportPolicy.ShouldWriteResidual(Me.ckResiduals.Checked, result.ResidualRaw, y.Length) Then
            writeRes.write({"Residual"})
            writeRes.setRowPointer(2)
            writeRes.write(result.ResidualRaw, bTall:=True)
            writeRes.setRowPointer()
            writeRes.shiftColumnPointer(1)
        End If

    End Sub

    Private Sub WriteMMRMModelSheet(wb As Object, result As Global.BESHStatNG.Core.regression.MixedModelResult, Optional decision As MixedModelFitDecision = Nothing)
        Dim alphaValue As Double = CDbl(Me.spinBtnAlpha.Value)
        Dim report = MixedModelReportPolicy.Project(MixedModelWorkflowKind.MMRM, result,
            New MixedModelReportOptions With {.Alpha = alphaValue, .IterationDetails = Me.ckIterationsDetails.Checked, .Diagnostics = Me.cbDiagnostic.Checked}, decision)
        Dim tables As List(Of ResultTable) = report.LegacyTables()
        Dim writeRes As New ExcelDnaResultWriter
        wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wb.ActiveSheet.Name = "MMRM"
        writeRes.wb = wb
        writeRes.ws = wb.ActiveSheet

        Dim rr As New ProcessListofResultTables(tables)
        rr.writeToSheet(writeRes, True)
    End Sub

    Private Sub WriteMMRMTraceSheet(wb As Object, traceText As String)
        Dim writeRes As New ExcelDnaResultWriter
        wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wb.ActiveSheet.Name = "MMRM Trace"
        writeRes.wb = wb
        writeRes.ws = wb.ActiveSheet

        writeRes.write(regression.MixedModelFrontEndHelpers.TraceTextToMatrix(traceText))
    End Sub

    Private Function BuildSelectedEffectsText() As String
        Return regression.MixedModelFrontEndHelpers.BuildEffectsText(If(Me.lbSelectedEffectsList Is Nothing, Nothing, Me.lbSelectedEffectsList.Items),
                     Me.cbIntercept.Checked, "Intercept only")
    End Function

    Private Function ResolveDataColumnIndex(raw As DataObj, key As String, role As String) As Integer
        Return regression.MixedModelFrontEndHelpers.ResolveDataColumnIndex(raw, key, role, "MMRM")
    End Function

    Private Function ExtractNumericColumnFromData(raw As DataObj, columnIndex As Integer) As Double()
        Return regression.MixedModelFrontEndHelpers.ExtractNumericColumnFromData(raw, columnIndex, "MMRM")
    End Function

    Private Function ExtractRawNumericMatrix(raw As DataObj, rawXKeys As List(Of String)) As Double(,)
        Return regression.MixedModelFrontEndHelpers.ExtractRawNumericMatrix(raw, rawXKeys, "fixed-effect", "MMRM")
    End Function

    Private Function CombineNamesWithIntercept(expandedNames() As String) As String()
        Return Global.BESHStatNG.Excel.Common.UdfLmmInputPreparation.AddInterceptName(expandedNames)
    End Function

    ' Fresh post-fit snapshot, after the existing data-dependent level refresh.
    Private Function CaptureMMRMReportOptions() As MixedModelReportOptions
        Return New MixedModelReportOptions With {
            .Alpha = CDbl(Me.spinBtnAlpha.Value), .ClassInformation = Me.ckMMRMClassInfo.Checked,
            .EstimatedMeans = Me.ckMMRMEstimatedMeans.Checked, .ChangeFromBaseline = Me.ckMMRMChangeFromBaseline.Checked,
            .DifferenceInChange = Me.ckMMRMDiffInChange.Checked,
            .MeansMode = MixedModelReportPolicy.MeansMode(SelectedComboText(Me.cbMMRMLSMeansMode, MMRM_LSMEANS_OBSERVED_GRID)),
            .Contrast = MixedModelReportPolicy.Contrast(SelectedComboText(Me.cbMMRMContrastMode, MMRM_MODE_PAIRWISE)),
            .Direction = MixedModelReportPolicy.Direction(SelectedComboText(Me.cbMMRMContrastDirection, MMRM_DIR_HIGHER_MINUS_LOWER)),
            .Weighting = SelectedReferenceGridWeighting(), .Multiplicity = SelectedMultiplicityAdjustment(),
            .CovariateMode = MixedModelReportPolicy.CovariateMode(SelectedComboText(Me.cbMMRMRefGridCovariates, MMRM_RG_COVARIATE_MEANS)),
            .GroupSelection = SelectedComboText(Me.cbMMRMGroupingFactor, MMRM_GROUP_AUTO),
            .BaselineSelection = SelectedComboText(Me.cbMMRMBaselineVisit, MMRM_BASELINE_SMALLEST),
            .ControlSelection = SelectedComboText(Me.cbMMRMControlLevel, MMRM_CONTROL_FIRST),
            .ComparisonSelection = SelectedComboText(Me.cbMMRMComparisonLevel, MMRM_GROUP_AUTO),
            .RequestedContrastText = SelectedComboText(Me.cbMMRMContrastMode, MMRM_MODE_PAIRWISE),
            .RequestedDirectionText = SelectedComboText(Me.cbMMRMContrastDirection, MMRM_DIR_HIGHER_MINUS_LOWER)}
    End Function

    ''' <summary>
    ''' Adds first-pass MMRM estimated marginal mean and contrast tables to the fitted result.
    ''' </summary>
    ''' <remarks>
    ''' <para>
    ''' This method currently uses the observed fixed-effect design rows as the LS-means reference grid.
    ''' It therefore computes linear estimates from averages of fitted design rows.  This is intentional
    ''' for the first GUI release because it avoids adding a separate reference-grid editor while still
    ''' producing clinically useful visit, group, and change-from-baseline summaries.
    ''' </para>
    ''' <para>
    ''' If a simple numeric grouping variable is detected among the fixed-effect source variables, the
    ''' method also adds visit-by-group LS-means and pairwise group contrast tables.
    ''' </para>
    ''' </remarks>


    Private Sub AppendMMRMEstimatedMeanTables(result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                          x(,) As Double,
                                          fixedNames() As String,
                                          visit() As Double,
                                          mmrmData As MmrmData, Optional decision As MixedModelFitDecision = Nothing)
        Try
            If result Is Nothing Then Exit Sub
            If result.AdditionalResultTables Is Nothing Then result.AdditionalResultTables = New List(Of ResultTable)()

            CoreServices.Logger.Debug("AppendMMRMEstimatedMeanTables start. classInfo=" & Me.ckMMRMClassInfo.Checked.ToString() &
                                "; estimatedMeans=" & Me.ckMMRMEstimatedMeans.Checked.ToString() &
                                "; changeFromBaseline=" & Me.ckMMRMChangeFromBaseline.Checked.ToString() &
                                "; diffInChange=" & Me.ckMMRMDiffInChange.Checked.ToString() &
                                "; existingAdditionalTables=" & result.AdditionalResultTables.Count.ToString())

            If x Is Nothing Then
                CoreServices.Logger.Warn("AppendMMRMEstimatedMeanTables skipped: x design matrix is Nothing.")
                Exit Sub
            End If

            If visit Is Nothing Then
                CoreServices.Logger.Warn("AppendMMRMEstimatedMeanTables skipped: visit vector is Nothing.")
                Exit Sub
            End If

            If result.Beta Is Nothing OrElse result.Beta.Length = 0 Then
                CoreServices.Logger.Warn("AppendMMRMEstimatedMeanTables skipped: result.Beta is empty.")
                Exit Sub
            End If

            If result.VarBeta Is Nothing Then
                CoreServices.Logger.Warn("AppendMMRMEstimatedMeanTables skipped: result.VarBeta is Nothing.")
                Exit Sub
            End If

            If x.GetLength(0) <> visit.Length Then
                CoreServices.Logger.Warn("AppendMMRMEstimatedMeanTables skipped: row mismatch. x rows=" & x.GetLength(0).ToString() &
                                    "; visit length=" & visit.Length.ToString())
                Exit Sub
            End If

            Dim alphaValue As Double = CDbl(Me.spinBtnAlpha.Value)

            Dim groupKey As String = Nothing
            Dim groupValues() As Double = Nothing
            Dim hasGroup As Boolean = TryResolveMMRMGroupingVariableFromControls(mmrmData, groupKey, groupValues)

            CoreServices.Logger.Debug("AppendMMRMEstimatedMeanTables grouping resolved. hasGroup=" & hasGroup.ToString() &
                                "; groupKey='" & If(groupKey, String.Empty) & "'")

            ' Refresh data-dependent choices such as observed visit levels and group levels.
            ' This is safe even when no group is available.
            Try
                RefreshMMRMContrastControlsFromData(mmrmData, visit, If(hasGroup, groupValues, Nothing))
            Catch ex As Exception
                CoreServices.Logger.Warn("RefreshMMRMContrastControlsFromData failed inside AppendMMRMEstimatedMeanTables: " & ex.Message)
            End Try

            Dim reportOptions = CaptureMMRMReportOptions()
            reportOptions.Alpha = alphaValue
            Dim intent As New MixedModelPostEstimationIntent(MixedModelWorkflowKind.MMRM, fixedNames, If(mmrmData Is Nothing, Nothing, mmrmData.VisitKey),
                visit, hasGroup, groupKey, groupValues, reportOptions, If(mmrmData Is Nothing OrElse mmrmData.Raw Is Nothing, Nothing, mmrmData.Raw.RowIds), decision)
            Dim supplemental = MixedModelPostEstimationPolicy.ProjectMMRM(result, x, intent,
                Function() BuildMMRMClassLevelInformationTable(mmrmData, If(hasGroup, groupKey, Nothing)),
                Function() AppendMMRMReferenceGridTables(result, fixedNames, visit, mmrmData, hasGroup,
                    groupKey, groupValues, alphaValue, MixedModelPostEstimationPolicy.ContrastText(reportOptions),
                    If(hasGroup, MixedModelPostEstimationPolicy.ResolveLevel(groupValues, reportOptions.ControlSelection, MMRM_CONTROL_FIRST), Double.NaN),
                    MixedModelPostEstimationPolicy.DirectionText(reportOptions)),
                AddressOf WindowsMixedModelWorkflowAdapter.LogPostEstimation)
            WindowsMixedModelWorkflowAdapter.ApplySupplemental(result, supplemental)
            If Not reportOptions.EstimatedMeans OrElse reportOptions.MeansMode = MixedModelMeansMode.ReferenceGrid Then Exit Sub

            CoreServices.Logger.Debug("AppendMMRMEstimatedMeanTables complete. additionalTables=" & result.AdditionalResultTables.Count.ToString())

        Catch ex As Exception
            CoreServices.Logger.Warn("AppendMMRMEstimatedMeanTables failed: " & ex.ToString())
        End Try
    End Sub

    ''' <summary>
    ''' Chooses a simple numeric grouping variable for an optional visit-by-group mean table.
    ''' </summary>
    ''' <remarks>
    ''' The first implementation is conservative: among selected fixed-effect source variables,
    ''' exclude the visit/time variable and choose the variable with the smallest number of
    ''' at least two finite distinct numeric levels. This works well for examples such as
    ''' SexCode in the Orthodont data while avoiding continuous variables such as age when a
    ''' two-level grouping variable is present.
    ''' </remarks>
    Private Function TryChooseMMRMGroupingVariable(mmrmData As MmrmData,
                                               ByRef groupKey As String,
                                               ByRef groupValues() As Double) As Boolean
        groupKey = Nothing
        groupValues = Nothing

        If mmrmData Is Nothing OrElse mmrmData.Raw Is Nothing Then Return False

        Dim factorKeys As List(Of String) = GetMMRMCategoricalFactorBaseKeys()
        If factorKeys Is Nothing OrElse factorKeys.Count = 0 Then Return False

        Dim bestKey As String = Nothing
        Dim bestValues() As Double = Nothing
        Dim bestLevelCount As Integer = Integer.MaxValue

        For Each key As String In factorKeys
            Try
                Dim col As Integer = ResolveDataColumnIndex(mmrmData.Raw, key, "MMRM grouping factor")
                Dim values() As Double = ExtractNumericColumnFromData(mmrmData.Raw, col)
                Dim levels() As Double = Global.BESHStatNG.Core.regression.MixedModelPostEstimation.UniqueSortedFiniteValues(values)

                If levels IsNot Nothing Then
                    If MixedModelPostEstimationPolicy.BetterGroupingCandidate(levels.Length, bestLevelCount) Then
                        bestLevelCount = levels.Length
                        bestKey = key
                        bestValues = values
                    End If
                End If
            Catch ex As Exception
                CoreServices.Logger.Debug("MMRM auto grouping factor skipped '" & key & "': " & ex.Message)
            End Try
        Next

        If String.IsNullOrWhiteSpace(bestKey) OrElse bestValues Is Nothing Then Return False

        groupKey = bestKey
        groupValues = bestValues
        Return True
    End Function

    ''' <summary>
    ''' Builds a SAS-like Class Level Information table for the current MMRM output.
    ''' </summary>
    ''' <param name="mmrmData">Imported MMRM GUI data.</param>
    ''' <param name="groupKey">
    ''' Optional grouping factor used by LS-means/contrasts.  When supplied, that
    ''' variable is shown in addition to the subject identifier.
    ''' </param>
    ''' <returns>
    ''' Result table with columns Class, Levels, Values; or Nothing when no class
    ''' variables can be resolved.
    ''' </returns>
    Private Function BuildMMRMClassLevelInformationTable(mmrmData As MmrmData,
                                                     Optional groupKey As String = Nothing) As ResultTable
        If mmrmData Is Nothing OrElse mmrmData.Raw Is Nothing Then Return Nothing

        Dim rows As New List(Of MixedModelClassLevel)

        ' IMPORTANT: use HashSet, not List(comparer).  List(Of String) has no
        ' comparer constructor; passing StringComparer to List creates the runtime
        ' InvalidCastException seen in the log.
        Dim addedKeys As New System.Collections.Generic.HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

        AddClassLevelRow(rows, addedKeys, mmrmData.Raw, mmrmData.SubjectKey)

        If Not String.IsNullOrWhiteSpace(groupKey) Then
            AddClassLevelRow(rows, addedKeys, mmrmData.Raw, groupKey)
        End If

        Return MixedModelPostEstimationPolicy.ClassInformation(MixedModelWorkflowKind.MMRM, rows)
    End Function


    ''' <summary>
    ''' Adds one row to the Class Level Information table.
    ''' </summary>
    Private Sub AddClassLevelRow(rows As List(Of MixedModelClassLevel),
                             addedKeys As System.Collections.Generic.HashSet(Of String),
                             raw As DataObj,
                             key As String)
        If rows Is Nothing OrElse addedKeys Is Nothing OrElse raw Is Nothing Then Exit Sub
        If String.IsNullOrWhiteSpace(key) Then Exit Sub

        Dim baseName As String = RegressionDesignCore.GetCoefBaseName(key)
        If String.IsNullOrWhiteSpace(baseName) Then baseName = key.Trim()

        If addedKeys.Contains(baseName) Then Exit Sub

        Try
            Dim col As Integer = ResolveDataColumnIndex(raw, key, "class-level variable")
            Dim values() As Object = regression.MixedModelFrontEndHelpers.ExtractObjectColumnFromData(raw, col)
            Dim uniqueValues() As Object = regression.MixedModelFrontEndHelpers.UniqueSortedClassValues(values)

            If uniqueValues Is Nothing OrElse uniqueValues.Length = 0 Then Exit Sub

            rows.Add(New MixedModelClassLevel(baseName, uniqueValues.Length, regression.MixedModelFrontEndHelpers.JoinClassValues(uniqueValues)))
            addedKeys.Add(baseName)
        Catch ex As Exception
            CoreServices.Logger.Warn("Class-level row skipped for '" & key & "': " & ex.Message)
        End Try
    End Sub

    Private Function AppendMMRMReferenceGridTables(result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                          fixedNames() As String,
                                          visit() As Double,
                                          mmrmData As MmrmData,
                                          hasGroup As Boolean,
                                          groupKey As String,
                                          groupValues() As Double,
                                          alphaValue As Double,
                                          contrastMode As String,
                                          controlLevel As Double,
                                          contrastDirection As String) As MixedModelSupplementalReport
        If result Is Nothing OrElse fixedNames Is Nothing OrElse visit Is Nothing OrElse mmrmData Is Nothing Then Return MixedModelPostEstimationPolicy.EmptyReport()
        Dim spec = BuildMMRMReferenceGridSpec(result, fixedNames, visit, mmrmData, hasGroup, groupKey, groupValues, alphaValue)
        Dim options = CaptureMMRMReportOptions()
        options.MeansMode = MixedModelMeansMode.ReferenceGrid
        options.RequestedContrastText = contrastMode : options.RequestedDirectionText = contrastDirection
        options.Contrast = MixedModelReportPolicy.Contrast(contrastMode) : options.ControlLevel = controlLevel
        Dim intent As New MixedModelPostEstimationIntent(MixedModelWorkflowKind.MMRM, fixedNames, mmrmData.VisitKey, visit,
            hasGroup, groupKey, groupValues, options, mmrmData.Raw.RowIds)
        Return MixedModelPostEstimationPolicy.ProjectReference(result, spec, intent, AddressOf WindowsMixedModelWorkflowAdapter.LogPostEstimation)
    End Function

    ''' <summary>
    ''' Initializes MMRM-specific model, inference, and LS-means/contrast controls.
    ''' </summary>
    Private Sub InitializeMMRMControls()

        Me.cbFitMethod.Items.Clear()
        Me.cbFitMethod.Items.AddRange(New Object() {"ML", "REML"})
        Me.cbFitMethod.SelectedIndex = 1

        Me.cbInferenceMethod.Items.Clear()
        Me.cbInferenceMethod.Items.AddRange(New Object() {"Large-sample normal", "Residual DF", "Between-within DF", "Satterthwaite", "Kenward-Roger"})
        Me.cbInferenceMethod.SelectedIndex = 4

        Me.cbCovarStruct.Items.Clear()
        For Each s As String In Global.BESHStatNG.Core.regression.MixedModelRStruct.RStructsList
            Me.cbCovarStruct.Items.Add(s)
        Next
        Me.cbCovarStruct.SelectedItem = "Unstructured"
        If Me.cbCovarStruct.SelectedIndex < 0 AndAlso Me.cbCovarStruct.Items.Count > 0 Then Me.cbCovarStruct.SelectedIndex = 0

        Me.ckMMRMClassInfo.Checked = True
        Me.ckMMRMEstimatedMeans.Checked = True
        Me.ckMMRMChangeFromBaseline.Checked = True
        Me.ckMMRMDiffInChange.Checked = True

        Me.cbMMRMGroupingFactor.Items.Clear()
        Me.cbMMRMGroupingFactor.Items.Add(MMRM_GROUP_AUTO)
        Me.cbMMRMGroupingFactor.Items.Add(MMRM_GROUP_NONE)
        Me.cbMMRMGroupingFactor.SelectedIndex = 0

        Me.cbMMRMBaselineVisit.Items.Clear()
        Me.cbMMRMBaselineVisit.Items.Add(MMRM_BASELINE_SMALLEST)
        Me.cbMMRMBaselineVisit.SelectedIndex = 0

        Me.cbMMRMContrastMode.Items.Clear()
        Me.cbMMRMContrastMode.Items.AddRange(New Object() {MMRM_MODE_NONE, MMRM_MODE_PAIRWISE, MMRM_MODE_CONTROL, MMRM_MODE_SELECTED})
        Me.cbMMRMContrastMode.SelectedItem = MMRM_MODE_PAIRWISE

        Me.cbMMRMControlLevel.Items.Clear()
        Me.cbMMRMControlLevel.Items.Add(MMRM_CONTROL_FIRST)
        Me.cbMMRMControlLevel.SelectedIndex = 0

        Me.cbMMRMContrastDirection.Items.Clear()
        Me.cbMMRMContrastDirection.Items.AddRange(New Object() {MMRM_DIR_HIGHER_MINUS_LOWER, MMRM_DIR_TREATMENT_MINUS_CONTROL, MMRM_DIR_CONTROL_MINUS_TREATMENT})
        Me.cbMMRMContrastDirection.SelectedItem = MMRM_DIR_HIGHER_MINUS_LOWER

        Me.cbMMRMComparisonLevel.Items.Clear()
        Me.cbMMRMComparisonLevel.Items.AddRange(New Object() {MMRM_GROUP_AUTO})
        Me.cbMMRMComparisonLevel.SelectedIndex = 0

        Me.cbMMRMLSMeansMode.Items.Clear()
        Me.cbMMRMLSMeansMode.Items.AddRange(New Object() {MMRM_LSMEANS_OBSERVED_GRID, MMRM_LSMEANS_REFERENCE_GRID})
        Me.cbMMRMLSMeansMode.SelectedItem = MMRM_LSMEANS_OBSERVED_GRID

        Me.cbMMRMRefGridWeighting.Items.Clear()
        Me.cbMMRMRefGridWeighting.Items.AddRange(New Object() {MMRM_RG_WEIGHT_EQUAL, MMRM_RG_WEIGHT_OBSERVED})
        Me.cbMMRMRefGridWeighting.SelectedItem = MMRM_RG_WEIGHT_EQUAL

        Me.cbMMRMRefGridCovariates.Items.Clear()
        Me.cbMMRMRefGridCovariates.Items.AddRange(New Object() {MMRM_RG_COVARIATE_MEANS, MMRM_RG_COVARIATE_ZERO})
        Me.cbMMRMRefGridCovariates.SelectedItem = MMRM_RG_COVARIATE_MEANS

        Me.cbMMRMMultiplicity.Items.Clear()
        Me.cbMMRMMultiplicity.Items.AddRange(New Object() {MMRM_MULT_NONE, MMRM_MULT_BONFERRONI, MMRM_MULT_HOLM, MMRM_MULT_SIDAK})
        Me.cbMMRMMultiplicity.SelectedItem = MMRM_MULT_NONE

        If Me.cbMMRMCovOptimizerMode IsNot Nothing Then
            Me.cbMMRMCovOptimizerMode.Items.Clear()
            Me.cbMMRMCovOptimizerMode.Items.AddRange(New Object() {MMRM_OPT_AI, MMRM_OPT_BFGS_AUTO, MMRM_OPT_BFGS_ANALYTIC, MMRM_OPT_BFGS_NUMERICAL})
            Me.cbMMRMCovOptimizerMode.SelectedItem = MMRM_OPT_AI
        End If

        If Me.cbMMRMCovGradientMode IsNot Nothing Then
            Me.cbMMRMCovGradientMode.Items.Clear()
            Me.cbMMRMCovGradientMode.Items.AddRange(New Object() {MMRM_GRAD_AUTO, MMRM_GRAD_ANALYTIC, MMRM_GRAD_VALIDATE, MMRM_GRAD_NUMERICAL})
            Me.cbMMRMCovGradientMode.SelectedItem = MMRM_GRAD_AUTO
        End If

        Me.tbEps.Text = FormatUiDouble(0.000001)

        RefreshMMRMContrastControls()

    End Sub

    ''' <summary>
    ''' Refreshes LS-means/contrast combo-box candidates from currently selected variables.
    ''' This method performs a lightweight structural refresh first, then attempts a
    ''' quiet data-dependent refresh so observed visit and group levels are available
    ''' before Fit is clicked.
    ''' </summary>
    Private Sub RefreshMMRMContrastControls()
        Try
            RefreshMMRMGroupingFactorItems()
            RefreshMMRMBaselineVisitItems(Nothing)
            RefreshMMRMControlLevelItems(Nothing)
            RefreshMMRMComparisonLevelCombo(Nothing, Nothing)
            UpdateMMRMContrastControlEnabledState()

            ' Best-effort pre-fit refresh.  This populates baseline/control/comparison
            ' level lists from the current worksheet selections.  It should not display
            ' errors while the user is still building the dialog.
            TryRefreshMMRMContrastControlsFromCurrentSelections()

        Catch ex As Exception
            CoreServices.Logger.Warn("RefreshMMRMContrastControls failed: " & ex.Message)
        End Try
    End Sub

    ''' <summary>
    ''' Refreshes data-dependent baseline, control-level, and comparison-level combo
    ''' boxes after the data are imported.
    ''' </summary>
    Private Sub RefreshMMRMContrastControlsFromData(mmrmData As MmrmData, visit() As Double, groupValues() As Double)
        Try
            RefreshMMRMBaselineVisitItems(visit)
            RefreshMMRMControlLevelItems(groupValues)

            Dim controlLevel As Double = Double.NaN
            If groupValues IsNot Nothing Then
                controlLevel = ResolveSelectedControlLevel(groupValues)
            End If

            RefreshMMRMComparisonLevelCombo(groupValues, controlLevel)
            UpdateMMRMContrastControlEnabledState()

        Catch ex As Exception
            CoreServices.Logger.Warn("RefreshMMRMContrastControlsFromData failed: " & ex.Message)
        End Try
    End Sub

    Private Sub RefreshMMRMGroupingFactorItems()
        Dim oldSelection As String = If(Me.cbMMRMGroupingFactor.SelectedItem Is Nothing,
                                    MMRM_GROUP_AUTO,
                                    CStr(Me.cbMMRMGroupingFactor.SelectedItem))

        Me.cbMMRMGroupingFactor.Items.Clear()
        Me.cbMMRMGroupingFactor.Items.Add(MMRM_GROUP_AUTO)
        Me.cbMMRMGroupingFactor.Items.Add(MMRM_GROUP_NONE)

        Dim factorKeys As List(Of String) = GetMMRMCategoricalFactorBaseKeys()

        For Each key As String In factorKeys
            If Me.cbMMRMGroupingFactor.FindStringExact(key) < 0 Then
                Me.cbMMRMGroupingFactor.Items.Add(key)
            End If
        Next

        Dim idx As Integer = Me.cbMMRMGroupingFactor.FindStringExact(oldSelection)
        If idx >= 0 Then
            Me.cbMMRMGroupingFactor.SelectedIndex = idx
        Else
            Me.cbMMRMGroupingFactor.SelectedIndex = 0
        End If
    End Sub

    Private Sub RefreshMMRMBaselineVisitItems(visit() As Double)
        Dim oldSelection As String = If(Me.cbMMRMBaselineVisit.SelectedItem Is Nothing, MMRM_BASELINE_SMALLEST, CStr(Me.cbMMRMBaselineVisit.SelectedItem))

        Me.cbMMRMBaselineVisit.Items.Clear()
        Me.cbMMRMBaselineVisit.Items.Add(MMRM_BASELINE_SMALLEST)

        If visit IsNot Nothing Then
            Dim visits() As Double = Global.BESHStatNG.Core.regression.MixedModelPostEstimation.UniqueSortedFiniteValues(visit)
            If visits IsNot Nothing Then
                For Each v As Double In visits
                    Me.cbMMRMBaselineVisit.Items.Add(Global.BESHStatNG.Core.regression.MixedModelPostEstimation.FormatProfileValue(v))
                Next
            End If
        End If

        Dim idx As Integer = Me.cbMMRMBaselineVisit.FindStringExact(oldSelection)
        If idx >= 0 Then
            Me.cbMMRMBaselineVisit.SelectedIndex = idx
        Else
            Me.cbMMRMBaselineVisit.SelectedIndex = 0
        End If
    End Sub

    Private Sub RefreshMMRMControlLevelItems(groupValues() As Double)
        Dim oldSelection As String = If(Me.cbMMRMControlLevel.SelectedItem Is Nothing, MMRM_CONTROL_FIRST, CStr(Me.cbMMRMControlLevel.SelectedItem))

        Me.cbMMRMControlLevel.Items.Clear()
        Me.cbMMRMControlLevel.Items.Add(MMRM_CONTROL_FIRST)

        If groupValues IsNot Nothing Then
            Dim groups() As Double = Global.BESHStatNG.Core.regression.MixedModelPostEstimation.UniqueSortedFiniteValues(groupValues)
            If groups IsNot Nothing Then
                For Each g As Double In groups
                    Me.cbMMRMControlLevel.Items.Add(Global.BESHStatNG.Core.regression.MixedModelPostEstimation.FormatProfileValue(g))
                Next
            End If
        End If

        Dim idx As Integer = Me.cbMMRMControlLevel.FindStringExact(oldSelection)
        If idx >= 0 Then
            Me.cbMMRMControlLevel.SelectedIndex = idx
        Else
            Me.cbMMRMControlLevel.SelectedIndex = 0
        End If
    End Sub

    Private Sub UpdateMMRMContrastControlEnabledState()
        Dim meansOn As Boolean = Me.ckMMRMEstimatedMeans.Checked
        Dim classOn As Boolean = Me.ckMMRMClassInfo.Checked

        Dim groupSelection As String = If(Me.cbMMRMGroupingFactor.SelectedItem Is Nothing,
                                      MMRM_GROUP_AUTO,
                                      CStr(Me.cbMMRMGroupingFactor.SelectedItem))

        Dim groupPossible As Boolean =
        Not String.Equals(groupSelection, MMRM_GROUP_NONE, StringComparison.OrdinalIgnoreCase)

        Dim contrastMode As String = If(Me.cbMMRMContrastMode.SelectedItem Is Nothing,
                                    MMRM_MODE_NONE,
                                    CStr(Me.cbMMRMContrastMode.SelectedItem))

        Dim isNoneMode As Boolean =
        String.Equals(contrastMode, MMRM_MODE_NONE, StringComparison.OrdinalIgnoreCase)

        Dim isControlMode As Boolean =
        String.Equals(contrastMode, MMRM_MODE_CONTROL, StringComparison.OrdinalIgnoreCase)

        Dim isSelectedMode As Boolean =
        String.Equals(contrastMode, MMRM_MODE_SELECTED, StringComparison.OrdinalIgnoreCase)

        Dim needsControlLevel As Boolean = isControlMode OrElse isSelectedMode
        Dim needsComparisonLevel As Boolean = isSelectedMode
        Dim needsDirection As Boolean = (isControlMode OrElse isSelectedMode)

        Me.cbMMRMGroupingFactor.Enabled = classOn OrElse meansOn
        Me.cbMMRMBaselineVisit.Enabled = meansOn AndAlso Me.ckMMRMChangeFromBaseline.Checked
        Me.cbMMRMContrastMode.Enabled = meansOn AndAlso groupPossible
        Me.cbMMRMControlLevel.Enabled = meansOn AndAlso groupPossible AndAlso needsControlLevel
        Me.cbMMRMComparisonLevel.Enabled = meansOn AndAlso groupPossible AndAlso needsComparisonLevel
        Me.lblMMRMComparisonLevel.Enabled = Me.cbMMRMComparisonLevel.Enabled
        Me.cbMMRMContrastDirection.Enabled = meansOn AndAlso groupPossible AndAlso needsDirection

        Me.ckMMRMChangeFromBaseline.Enabled = meansOn
        Me.ckMMRMDiffInChange.Enabled = meansOn AndAlso Me.ckMMRMChangeFromBaseline.Checked AndAlso groupPossible AndAlso Not isNoneMode

        Dim referenceGridControlsOn As Boolean = meansOn AndAlso IsMMRMReferenceGridModeSelected()
        Me.cbMMRMLSMeansMode.Enabled = meansOn
        Me.lblMMRMLSMeansMode.Enabled = meansOn
        Me.cbMMRMRefGridWeighting.Enabled = referenceGridControlsOn
        Me.lblMMRMRefGridWeighting.Enabled = referenceGridControlsOn
        Me.cbMMRMRefGridCovariates.Enabled = referenceGridControlsOn
        Me.lblMMRMRefGridCovariates.Enabled = referenceGridControlsOn
        Me.cbMMRMMultiplicity.Enabled = meansOn AndAlso groupPossible AndAlso Not isNoneMode
        Me.lblMMRMMultiplicity.Enabled = meansOn AndAlso groupPossible AndAlso Not isNoneMode

    End Sub

    Private Sub ApplyMMRMCovarianceOptimizerSelections(ByRef ctl As Global.BESHStatNG.Core.regression.MixedModelControl)
        MixedModelWorkflowPolicy.ApplyOptimizer(MixedModelWorkflowKind.MMRM, ctl,
            SelectedComboText(Me.cbMMRMCovOptimizerMode, MMRM_OPT_AI),
            SelectedComboText(Me.cbMMRMCovGradientMode, MMRM_GRAD_AUTO))
    End Sub

    Private Function ParseMMRMCovarianceOptimizerMode(selection As String) As Global.BESHStatNG.Core.regression.MixedModelCovarianceOptimizerMode
        If String.IsNullOrWhiteSpace(selection) Then Return Global.BESHStatNG.Core.regression.MixedModelCovarianceOptimizerMode.AverageInformationReml
        Return Global.BESHStatNG.Excel.Common.MixedModelOptionPolicy.ParseCovarianceOptimizerMode(selection, Global.BESHStatNG.Core.regression.MixedModelCovarianceOptimizerMode.ProjectedBfgs)
    End Function

    Private Function ParseMMRMCovarianceGradientMode(selection As String) As Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode
        Return Global.BESHStatNG.Excel.Common.MixedModelOptionPolicy.ParseCovarianceGradientMode(selection, Global.BESHStatNG.Core.regression.MixedModelCovarianceGradientMode.Auto)
    End Function

    Private Function SelectedComboText(cb As Windows.Forms.ComboBox, fallback As String) As String
        If cb Is Nothing OrElse cb.SelectedItem Is Nothing Then Return fallback
        Dim s As String = CStr(cb.SelectedItem)
        If String.IsNullOrWhiteSpace(s) Then Return fallback
        Return s
    End Function

    Private Function IsMMRMReferenceGridModeSelected() As Boolean
        Return Me.cbMMRMLSMeansMode IsNot Nothing AndAlso MixedModelReportPolicy.MeansMode(SelectedComboText(Me.cbMMRMLSMeansMode, MMRM_LSMEANS_OBSERVED_GRID)) = MixedModelMeansMode.ReferenceGrid
    End Function

    ''' <summary>
    ''' Returns the base variable keys for selected fixed effects that are explicitly
    ''' authored as categorical main effects.
    ''' </summary>
    Private Function GetMMRMCategoricalFactorBaseKeys() As List(Of String)
        Dim excludeVisit As String = Nothing
        If Me.lbTime IsNot Nothing AndAlso Me.lbTime.Items.Count = 1 Then excludeVisit = RegressionDesignCore.GetCoefBaseName(CStr(Me.lbTime.Items(0)))
        Return MixedModelPostEstimationPolicy.MainEffectKeys(If(Me.lbSelectedEffectsList Is Nothing, Nothing, Me.lbSelectedEffectsList.Items.Cast(Of String)()),
            Me.TermSpecs, PredictorScale.Categorical, excludeVisit)
    End Function

    ''' <summary>
    ''' Resolves the grouping variable using the explicit combo-box selection.
    ''' </summary>
    Private Function TryResolveMMRMGroupingVariableFromControls(mmrmData As MmrmData,
                                                                ByRef groupKey As String,
                                                                ByRef groupValues() As Double) As Boolean
        groupKey = Nothing
        groupValues = Nothing

        If mmrmData Is Nothing OrElse mmrmData.Raw Is Nothing Then Return False

        Dim sel As String = SelectedComboText(Me.cbMMRMGroupingFactor, MMRM_GROUP_AUTO)

        If MixedModelPostEstimationPolicy.GroupingChoice(sel) = MixedModelGroupingChoice.None Then Return False

        If MixedModelPostEstimationPolicy.GroupingChoice(sel) = MixedModelGroupingChoice.Automatic Then
            Return TryChooseMMRMGroupingVariable(mmrmData, groupKey, groupValues)
        End If

        Try
            Dim col As Integer = ResolveDataColumnIndex(mmrmData.Raw, sel, "LS-means grouping variable")
            Dim values() As Double = ExtractNumericColumnFromData(mmrmData.Raw, col)
            Dim levels() As Double = Global.BESHStatNG.Core.regression.MixedModelPostEstimation.UniqueSortedFiniteValues(values)
            If levels Is Nothing OrElse Not MixedModelPostEstimationPolicy.HasGroupingLevels(levels.Length) Then Return False

            groupKey = sel
            groupValues = values
            Return True
        Catch ex As Exception
            CoreServices.Logger.Warn("Selected MMRM grouping factor could not be used: " & ex.Message)
            Return False
        End Try
    End Function

    Private Function ResolveSelectedBaselineVisit(visit() As Double) As Double
        Return MixedModelPostEstimationPolicy.ResolveLevel(visit, SelectedComboText(Me.cbMMRMBaselineVisit, MMRM_BASELINE_SMALLEST), MMRM_BASELINE_SMALLEST)
    End Function

    Private Function ResolveSelectedControlLevel(groupValues() As Double) As Double
        Return MixedModelPostEstimationPolicy.ResolveLevel(groupValues, SelectedComboText(Me.cbMMRMControlLevel, MMRM_CONTROL_FIRST), MMRM_CONTROL_FIRST)
    End Function

    Private Function BuildMMRMVisitGroupDifferencesTableControlled(result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                                               x(,) As Double,
                                                               visit() As Double,
                                                               groupValues() As Double,
                                                               groupName As String,
                                                               alpha As Double,
                                                               contrastMode As String,
                                                               controlLevel As Double,
                                                               direction As String) As ResultTable
        Dim options = CaptureMMRMReportOptions()
        options.Alpha = alpha : options.RequestedContrastText = contrastMode : options.RequestedDirectionText = direction
        Return MixedModelPostEstimationPolicy.BuildObservedContrast(result, x, visit, groupValues, groupName, Double.NaN, controlLevel, options, False)
    End Function

    Private Function BuildMMRMDifferenceInChangeFromBaselineTableControlled(result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                                                        x(,) As Double,
                                                                        visit() As Double,
                                                                        groupValues() As Double,
                                                                        groupName As String,
                                                                        baseline As Double,
                                                                        alpha As Double,
                                                                        contrastMode As String,
                                                                        controlLevel As Double,
                                                                        direction As String) As ResultTable
        Dim options = CaptureMMRMReportOptions()
        options.Alpha = alpha : options.RequestedContrastText = contrastMode : options.RequestedDirectionText = direction
        Return MixedModelPostEstimationPolicy.BuildObservedContrast(result, x, visit, groupValues, groupName, baseline, controlLevel, options, True)
    End Function

    Private Function BuildMMRMReferenceGridSpec(result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                            fixedNames() As String,
                                            visit() As Double,
                                            mmrmData As MmrmData,
                                            hasGroup As Boolean,
                                            groupKey As String,
                                            groupValues() As Double,
                                            alphaValue As Double) As Global.BESHStatNG.Core.regression.MixedModelReferenceGridSpec
        If result Is Nothing OrElse mmrmData Is Nothing OrElse mmrmData.Raw Is Nothing Then Return Nothing

        Dim referenceOptions As New MixedModelReportOptions With {.Alpha = alphaValue,
            .Weighting = SelectedReferenceGridWeighting(), .Multiplicity = SelectedMultiplicityAdjustment()}
        Dim reference As New MixedModelReferenceIntent(If(fixedNames Is Nothing, result.FixedEffectNames, fixedNames),
            mmrmData.VisitKey, visit, If(hasGroup, groupKey, Nothing), If(hasGroup, groupValues, Nothing), referenceOptions)
        Dim spec = reference.CreateCoreSpec()
        Dim visitProfileName As String = Global.BESHStatNG.Core.regression.MixedModelReferenceGridService.NormalizeProfileName(mmrmData.VisitKey)
        Dim groupProfileName As String = Nothing
        If hasGroup AndAlso Not String.IsNullOrWhiteSpace(groupKey) AndAlso groupValues IsNot Nothing Then
            groupProfileName = Global.BESHStatNG.Core.regression.MixedModelReferenceGridService.NormalizeProfileName(groupKey)
        End If

        AddReferenceGridMarginalFactors(spec, mmrmData, visitProfileName, groupProfileName)
        AddReferenceGridContinuousCovariates(spec, mmrmData, visitProfileName, groupProfileName)

        Return spec
    End Function

    Private Function UseObservedMeanReferenceCovariates() As Boolean
        Return MixedModelReportPolicy.CovariateMode(SelectedComboText(Me.cbMMRMRefGridCovariates, MMRM_RG_COVARIATE_MEANS)) = Global.BESHStatNG.Core.regression.MixedModelCovariateReferenceMode.ObservedMean
    End Function

    Private Function SelectedMultiplicityAdjustment() As Global.BESHStatNG.Core.regression.MixedModelMultiplicityAdjustment
        Return MixedModelReportPolicy.Multiplicity(SelectedComboText(Me.cbMMRMMultiplicity, MMRM_MULT_NONE))
    End Function

    Private Function SelectedReferenceGridWeighting() As Global.BESHStatNG.Core.regression.MixedModelReferenceGridWeighting
        Return MixedModelReportPolicy.Weighting(SelectedComboText(Me.cbMMRMRefGridWeighting, MMRM_RG_WEIGHT_EQUAL))
    End Function

    Private Sub AddReferenceGridMarginalFactors(spec As Global.BESHStatNG.Core.regression.MixedModelReferenceGridSpec,
                                            mmrmData As MmrmData,
                                            visitProfileName As String,
                                            groupProfileName As String)
        Dim factorKeys As List(Of String) = GetMMRMCategoricalFactorBaseKeys()
        If factorKeys Is Nothing Then Exit Sub

        For Each key As String In factorKeys
            Dim profileName As String = Global.BESHStatNG.Core.regression.MixedModelReferenceGridService.NormalizeProfileName(key)

            If Not MixedModelPostEstimationPolicy.ReferenceColumnIncluded(key, visitProfileName, groupProfileName) Then Continue For

            Try
                Dim col As Integer = ResolveDataColumnIndex(mmrmData.Raw, key, "reference-grid marginal factor")
                Dim values() As Double = ExtractNumericColumnFromData(mmrmData.Raw, col)
                MixedModelPostEstimationPolicy.AddReferenceColumn(spec,
                    New MixedModelReferenceColumn(key, MixedModelReferenceColumnRole.MarginalFactor, values), visitProfileName, groupProfileName, CaptureMMRMReportOptions())

            Catch ex As Exception
                CoreServices.Logger.Debug("Reference-grid marginal factor skipped '" & key & "': " & ex.Message)
            End Try
        Next
    End Sub


    Private Sub AddReferenceGridContinuousCovariates(spec As Global.BESHStatNG.Core.regression.MixedModelReferenceGridSpec,
                                                 mmrmData As MmrmData,
                                                 visitProfileName As String,
                                                 groupProfileName As String)
        Dim covariateKeys As List(Of String) = GetMMRMContinuousMainEffectBaseKeys()
        If covariateKeys Is Nothing Then Exit Sub

        For Each key As String In covariateKeys
            Dim profileName As String = Global.BESHStatNG.Core.regression.MixedModelReferenceGridService.NormalizeProfileName(key)

            If Not MixedModelPostEstimationPolicy.ReferenceColumnIncluded(key, visitProfileName, groupProfileName) Then Continue For

            Try
                Dim col As Integer = ResolveDataColumnIndex(mmrmData.Raw, key, "reference-grid continuous covariate")
                Dim values() As Double = ExtractNumericColumnFromData(mmrmData.Raw, col)
                MixedModelPostEstimationPolicy.AddReferenceColumn(spec,
                    New MixedModelReferenceColumn(key, MixedModelReferenceColumnRole.ContinuousCovariate, values), visitProfileName, groupProfileName, CaptureMMRMReportOptions())

            Catch ex As Exception
                CoreServices.Logger.Debug("Reference-grid continuous covariate skipped '" & key & "': " & ex.Message)
            End Try
        Next
    End Sub

    Private Function BuildMMRMReferenceGridGroupContrastsTable(result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                                          rows As List(Of Global.BESHStatNG.Core.regression.MixedModelReferenceGridRow),
                                                          spec As Global.BESHStatNG.Core.regression.MixedModelReferenceGridSpec,
                                                          groupKey As String,
                                                          contrastMode As String,
                                                          controlLevel As Double,
                                                          contrastDirection As String) As ResultTable
        Dim options = CaptureMMRMReportOptions()
        options.RequestedContrastText = contrastMode : options.RequestedDirectionText = contrastDirection : options.ControlLevel = controlLevel
        Return MixedModelPostEstimationPolicy.BuildReferenceContrasts(result, rows, spec, groupKey, options)
    End Function

    Private Function IsSameProfileGroupComparisonCandidate(candidate As Global.BESHStatNG.Core.regression.MixedModelReferenceGridRow,
                                                       rows As List(Of Global.BESHStatNG.Core.regression.MixedModelReferenceGridRow),
                                                       groupProfileName As String) As Boolean
        If candidate Is Nothing OrElse candidate.Profile Is Nothing Then Return False
        If Not candidate.Profile.ContainsKey(groupProfileName) Then Return False
        Return True
    End Function


    Private Function FindMatchingReferenceGridRow(rows As List(Of Global.BESHStatNG.Core.regression.MixedModelReferenceGridRow),
                                              profile As Dictionary(Of String, Double),
                                              groupProfileName As String,
                                              targetGroupLevel As Double) As Global.BESHStatNG.Core.regression.MixedModelReferenceGridRow
        For Each row As Global.BESHStatNG.Core.regression.MixedModelReferenceGridRow In rows
            If row Is Nothing OrElse row.Profile Is Nothing Then Continue For
            If Not row.Profile.ContainsKey(groupProfileName) Then Continue For
            If Not Global.BESHStatNG.Core.regression.MixedModelPostEstimation.NearlyEqual(row.Profile(groupProfileName), targetGroupLevel) Then Continue For

            Dim same As Boolean = True
            For Each kvp As KeyValuePair(Of String, Double) In profile
                If String.Equals(kvp.Key, groupProfileName, StringComparison.OrdinalIgnoreCase) Then Continue For
                If Not row.Profile.ContainsKey(kvp.Key) Then same = False : Exit For
                If Not Global.BESHStatNG.Core.regression.MixedModelPostEstimation.NearlyEqual(row.Profile(kvp.Key), kvp.Value) Then same = False : Exit For
            Next

            If same Then Return row
        Next

        Return Nothing
    End Function


    Private Function GetLevelsFromReferenceGridRows(rows As List(Of Global.BESHStatNG.Core.regression.MixedModelReferenceGridRow),
                                                factorName As String) As Double()
        Dim vals As New List(Of Double)()

        For Each row As Global.BESHStatNG.Core.regression.MixedModelReferenceGridRow In rows
            If row Is Nothing OrElse row.Profile Is Nothing Then Continue For
            If Not row.Profile.ContainsKey(factorName) Then Continue For

            Dim v As Double = row.Profile(factorName)
            Dim found As Boolean = False

            For Each existing As Double In vals
                If Global.BESHStatNG.Core.regression.MixedModelPostEstimation.NearlyEqual(existing, v) Then
                    found = True
                    Exit For
                End If
            Next

            If Not found Then vals.Add(v)
        Next

        vals.Sort()
        Return vals.ToArray()
    End Function


    Private Function ReferenceGridOtherProfileSuffix(profile As Dictionary(Of String, Double),
                                                 groupProfileName As String) As String
        If profile Is Nothing Then Return String.Empty

        Dim parts As New List(Of String)()

        For Each kvp As KeyValuePair(Of String, Double) In profile
            If String.Equals(kvp.Key, groupProfileName, StringComparison.OrdinalIgnoreCase) Then Continue For
            parts.Add(kvp.Key & "=" & Global.BESHStatNG.Core.regression.MixedModelPostEstimation.FormatProfileValue(kvp.Value))
        Next

        If parts.Count = 0 Then Return String.Empty
        Return " | " & String.Join(", ", parts)
    End Function

    Private Function GetMMRMContinuousMainEffectBaseKeys() As List(Of String)
        Dim excludeVisit As String = Nothing
        Return MixedModelPostEstimationPolicy.MainEffectKeys(If(Me.lbSelectedEffectsList Is Nothing, Nothing, Me.lbSelectedEffectsList.Items.Cast(Of String)()),
            Me.TermSpecs, PredictorScale.Continuous, excludeVisit)
    End Function

    ''' <summary>
    ''' Builds and appends one optional MMRM table.  Failures are logged but do not
    ''' stop the rest of the MMRM output pipeline.
    ''' </summary>
    Private Sub AddOptionalMMRMTable(result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                 tableFactory As Func(Of ResultTable),
                                 tableLabel As String)
        If result Is Nothing OrElse tableFactory Is Nothing Then Exit Sub
        If result.AdditionalResultTables Is Nothing Then result.AdditionalResultTables = New List(Of ResultTable)()

        Try
            Dim t As ResultTable = tableFactory.Invoke()
            If t Is Nothing Then
                CoreServices.Logger.Debug("MMRM optional table not created: " & tableLabel)
                Exit Sub
            End If

            result.AdditionalResultTables.Add(t)
            CoreServices.Logger.Debug("MMRM optional table added: " & tableLabel)

        Catch ex As Exception
            CoreServices.Logger.Warn("MMRM optional table failed: " & tableLabel & ": " & ex.ToString())
        End Try
    End Sub

    ''' <summary>
    ''' Populates comparison-level ComboBox from observed numeric group levels.
    ''' </summary>
    Private Sub RefreshMMRMComparisonLevelCombo(groupLevels As Double(),
                                           Optional selectedControlLevel As Nullable(Of Double) = Nothing)

        Dim oldSelection As String = If(Me.cbMMRMComparisonLevel.SelectedItem Is Nothing,
                                    MMRM_GROUP_AUTO,
                                    CStr(Me.cbMMRMComparisonLevel.SelectedItem))

        Me.cbMMRMComparisonLevel.Items.Clear()
        Me.cbMMRMComparisonLevel.Items.Add(MMRM_GROUP_AUTO)

        If groupLevels IsNot Nothing Then
            Dim groups() As Double = Global.BESHStatNG.Core.regression.MixedModelPostEstimation.UniqueSortedFiniteValues(groupLevels)
            If groups IsNot Nothing Then
                For Each g As Double In groups
                    If Double.IsNaN(g) OrElse Double.IsInfinity(g) Then Continue For
                    Me.cbMMRMComparisonLevel.Items.Add(Global.BESHStatNG.Core.regression.MixedModelPostEstimation.FormatProfileValue(g))
                Next
            End If
        End If

        Dim idx As Integer = Me.cbMMRMComparisonLevel.FindStringExact(oldSelection)
        If idx >= 0 Then
            Me.cbMMRMComparisonLevel.SelectedIndex = idx
        Else
            Me.cbMMRMComparisonLevel.SelectedIndex = 0
        End If

        UpdateMMRMContrastControlEnabledState()
    End Sub

    ''' <summary>
    ''' Resolves selected comparison/treatment level. If cbMMRMComparisonLevel is absent
    ''' or set to Auto, returns the first observed level different from controlLevel.
    ''' </summary>
    Private Function ResolveSelectedComparisonLevel(groupLevels As Double(),
                                                    controlLevel As Double,
                                                    ByRef comparisonLevel As Double) As Boolean

        Dim cb = Me.cbMMRMComparisonLevel
        Return MixedModelPostEstimationPolicy.ResolveComparison(groupLevels, controlLevel,
            If(cb Is Nothing OrElse cb.SelectedItem Is Nothing, Nothing, CStr(cb.SelectedItem)), comparisonLevel)
    End Function

    ''' <summary>
    ''' Resolves contrast direction into first-second levels.
    ''' </summary>
    Private Sub ResolveDirectedGroupPair(controlLevel As Double,
                                         comparisonLevel As Double,
                                         ByRef firstLevel As Double,
                                         ByRef secondLevel As Double)

        Dim direction As String = If(Me.cbMMRMContrastDirection Is Nothing OrElse
                                     Me.cbMMRMContrastDirection.SelectedItem Is Nothing,
                                     "Higher level - lower level",
                                     CStr(Me.cbMMRMContrastDirection.SelectedItem).Trim())

        Dim pair = MixedModelReportPolicy.DirectedPair(MixedModelReportPolicy.Direction(direction), controlLevel, comparisonLevel)
        firstLevel = pair(0)
        secondLevel = pair(1)
    End Sub

    ''' <summary>
    ''' Attempts to populate data-dependent LS-means/contrast controls from the current
    ''' worksheet selections before the model is fitted.
    ''' </summary>
    ''' <remarks>
    ''' This routine is intentionally non-throwing.  During dialog editing the user may
    ''' not yet have selected response, subject, visit, or fixed-effect variables.  In
    ''' that case the method leaves the placeholder values in place.
    ''' </remarks>
    Private Sub TryRefreshMMRMContrastControlsFromCurrentSelections()
        Try
            If Not HasEnoughMMRMSelectionsForLevelRefresh() Then
                UpdateMMRMContrastControlEnabledState()
                Exit Sub
            End If

            Dim mmrmData As MmrmData = GetData()
            If mmrmData Is Nothing OrElse mmrmData.Raw Is Nothing Then Exit Sub
            If mmrmData.Raw.bZeroValid Then Exit Sub

            Dim raw As DataObj = mmrmData.Raw

            Dim visitCol As Integer = ResolveDataColumnIndex(raw, mmrmData.VisitKey, "visit/time")
            Dim visitValues() As Double = ExtractNumericColumnFromData(raw, visitCol)

            Dim groupKey As String = Nothing
            Dim groupValues() As Double = Nothing
            Dim hasGroup As Boolean = TryResolveMMRMGroupingVariableFromControls(mmrmData, groupKey, groupValues)

            RefreshMMRMContrastControlsFromData(mmrmData, visitValues, If(hasGroup, groupValues, Nothing))

            CoreServices.Logger.Debug("MMRM contrast controls pre-fit refresh completed. hasGroup=" &
                                    hasGroup.ToString() & "; groupKey='" & If(groupKey, String.Empty) & "'.")

        Catch ex As Exception
            ' Non-fatal.  The same controls will be refreshed again after successful
            ' data import during Fit.
            CoreServices.Logger.Debug("MMRM contrast controls pre-fit refresh skipped: " & ex.Message)
            UpdateMMRMContrastControlEnabledState()
        End Try
    End Sub

    ''' <summary>
    ''' Returns True when the current dialog selections are sufficient to import the
    ''' small working data block needed to populate visit/group level controls.
    ''' </summary>
    Private Function HasEnoughMMRMSelectionsForLevelRefresh() As Boolean
        If Me.lbY Is Nothing OrElse Me.lbY.Items.Count <> 1 Then Return False
        If Me.lbClusterID Is Nothing OrElse Me.lbClusterID.Items.Count <> 1 Then Return False
        If Me.lbTime Is Nothing OrElse Me.lbTime.Items.Count <> 1 Then Return False
        If Me.lbSelectedEffectsList Is Nothing OrElse Me.lbSelectedEffectsList.Items.Count = 0 Then Return False
        If Me.VariableColumnsInfo Is Nothing OrElse Me.VariableColumnsInfo.Count = 0 Then Return False
        If Me.pWorksheet Is Nothing Then Return False
        Return True
    End Function

    Private Function IsMMRMCancellationRequested() As Boolean
        Return pMmrmCancelRequested
    End Function

    Private Function IsMMRMInterruptionRequested() As Boolean
        Return pMmrmInterruptRequested AndAlso Not pMmrmCancelRequested
    End Function

    Private Sub Ui18MMRM_FormClosing(sender As Object, e As Windows.Forms.FormClosingEventArgs) Handles Me.FormClosing
        If Not pMmrmCalculationRunning Then Exit Sub

        pMmrmCancelRequested = True
        pMmrmCloseAfterCancel = True
        e.Cancel = True

        Try
            Me.lblProgress.Text = "Cancelling MMRM..."
            Me.ProgressBar1.Style = Windows.Forms.ProgressBarStyle.Marquee
            Me.btCalculate.Enabled = False
            Me.btInterrupt.Enabled = False
            Windows.Forms.Application.DoEvents()
        Catch
        End Try
    End Sub

    Private Sub ResetMMRMProgress()
        Try
            Me.ProgressBar1.Minimum = 0
            Me.ProgressBar1.Maximum = 100
            Me.ProgressBar1.Style = Windows.Forms.ProgressBarStyle.Continuous
            Me.ProgressBar1.Value = 0
            pMmrmProgressStopwatch = System.Diagnostics.Stopwatch.StartNew()
            pLastMmrmProgressRefreshTimestamp = 0
            Me.lblProgress.Text = "Preparing MMRM..."
            Me.btCalculate.Enabled = False
            Me.btInterrupt.Enabled = True
            RefreshMMRMProgressControls(True)
        Catch
        End Try
    End Sub

    Private Sub ReportMMRMProgressFromAnyThread(info As Global.BESHStatNG.Core.regression.MixedModelProgressInfo)
        Try
            If Me.IsDisposed Then Exit Sub

            If Me.InvokeRequired Then
                Me.BeginInvoke(New Action(Of Global.BESHStatNG.Core.regression.MixedModelProgressInfo)(AddressOf UpdateMMRMProgress), info)
            Else
                UpdateMMRMProgress(info)
            End If
        Catch
            ' Progress reporting must never interrupt the background fit.
        End Try
    End Sub

    Private Sub UpdateMMRMProgress(info As Global.BESHStatNG.Core.regression.MixedModelProgressInfo)
        Try
            If info Is Nothing Then Exit Sub

            Dim value As Integer = Math.Max(Me.ProgressBar1.Minimum, Math.Min(Me.ProgressBar1.Maximum, info.Percent))
            Me.ProgressBar1.Value = value

            Dim msg As String = If(pMmrmCancelRequested, "Cancelling MMRM", If(pMmrmInterruptRequested, "Interrupting MMRM", info.Stage))
            Dim elapsedSecondsText As String = UIprocedures.FormatProgressElapsedSeconds(Me.pMmrmProgressStopwatch)
            If info.Iteration >= 0 AndAlso info.MaxIterations > 0 Then
                If elapsedSecondsText.Length > 0 Then msg &= " " & elapsedSecondsText
                msg &= " (" & info.Iteration.ToString() & "/" & info.MaxIterations.ToString() & ")"
            ElseIf elapsedSecondsText.Length > 0 Then
                msg &= " " & elapsedSecondsText
            End If

            Dim convergenceParts As New List(Of String)
            If IsFinite(info.Objective) Then convergenceParts.Add("f=" & Global.BESHStatNG.Excel.Common.NumberTextPolicy.FormatProgressDouble(info.Objective))
            If IsFinite(info.FunctionChange) Then convergenceParts.Add("Δf=" & Global.BESHStatNG.Excel.Common.NumberTextPolicy.FormatProgressDouble(info.FunctionChange))
            If IsFinite(info.GradNorm) Then convergenceParts.Add("|g|=" & Global.BESHStatNG.Excel.Common.NumberTextPolicy.FormatProgressDouble(info.GradNorm))

            If convergenceParts.Count > 0 Then
                msg &= " | " & String.Join("; ", convergenceParts.ToArray())
            End If

            If Not String.IsNullOrWhiteSpace(info.Message) Then
                msg &= " - " & info.Message
            End If

            Me.lblProgress.Text = msg
            RefreshMMRMProgressControls(False)
        Catch
        End Try
    End Sub

    Private Sub RefreshMMRMProgressControls(Optional force As Boolean = False)
        If pMmrmProgressRefreshActive Then Exit Sub

        Try
            Dim nowTicks As Long = System.Diagnostics.Stopwatch.GetTimestamp()

            If Not force AndAlso pLastMmrmProgressRefreshTimestamp <> 0 Then
                Dim elapsedMs As Double = (CDbl(nowTicks - pLastMmrmProgressRefreshTimestamp) * 1000.0) / CDbl(System.Diagnostics.Stopwatch.Frequency)
                If elapsedMs < MMRM_PROGRESS_REFRESH_INTERVAL_MS Then Exit Sub
            End If

            pLastMmrmProgressRefreshTimestamp = nowTicks
            pMmrmProgressRefreshActive = True

            If Me.lblProgress IsNot Nothing AndAlso Not Me.lblProgress.IsDisposed Then
                Me.lblProgress.Invalidate()
                Me.lblProgress.Update()
            End If

            If Me.ProgressBar1 IsNot Nothing AndAlso Not Me.ProgressBar1.IsDisposed Then
                Me.ProgressBar1.Invalidate()
                Me.ProgressBar1.Update()
            End If
        Catch
            ' Progress painting must not interrupt fitting.
        Finally
            pMmrmProgressRefreshActive = False
        End Try
    End Sub

    Private Sub InvokeMMRMUi(action As Action)
        If action Is Nothing Then Exit Sub

        If Me.IsDisposed Then Exit Sub

        If Me.InvokeRequired Then
            If Not Me.IsHandleCreated Then Exit Sub
            Me.Invoke(action)
        Else
            action()
        End If
    End Sub

    Private Sub CompleteMMRMRunOnUiThread()
        Try
            InvokeMMRMUi(Sub()
                             pMmrmCalculationRunning = False
                             pMmrmProgressStopwatch = Nothing
                             Me.btCalculate.Enabled = True
                             Me.btInterrupt.Enabled = False

                             If pMmrmCloseAfterCancel Then
                                 pMmrmCloseAfterCancel = False
                                 Me.Close()
                             End If
                         End Sub)
        Catch
            ' Cleanup must not mask the original fit/output exception.
        End Try
    End Sub

    Private Sub FinishMMRMProgress(result As Global.BESHStatNG.Core.regression.MixedModelResult, success As Boolean)
        Try
            InvokeMMRMUi(Sub()
                             Me.ProgressBar1.Style = Windows.Forms.ProgressBarStyle.Continuous
                             Me.ProgressBar1.Value = If(success, 100, Math.Min(Me.ProgressBar1.Value, 99))

                             If result IsNot Nothing AndAlso result.Cancelled Then
                                 Me.lblProgress.Text = "MMRM cancelled."
                             ElseIf result IsNot Nothing AndAlso result.Interrupted Then
                                 Me.lblProgress.Text = "MMRM interrupted; latest estimates returned."
                             ElseIf result IsNot Nothing AndAlso Not Double.IsNaN(result.ExecutionTimeMs) AndAlso Not Double.IsInfinity(result.ExecutionTimeMs) Then
                                 Me.lblProgress.Text = "Elapsed Time: " & (result.ExecutionTimeMs / 1000.0).ToString("0.000", Globalization.CultureInfo.InvariantCulture) & " s"
                             Else
                                 Me.lblProgress.Text = If(success, "Completed", "Failed")
                             End If

                             Me.btCalculate.Enabled = True
                             Me.btInterrupt.Enabled = False
                             pMmrmProgressStopwatch = Nothing
                             RefreshMMRMProgressControls(True)
                         End Sub)
        Catch
            Try
                InvokeMMRMUi(Sub()
                                 Me.btCalculate.Enabled = True
                                 Me.btInterrupt.Enabled = False
                                 pMmrmProgressStopwatch = Nothing
                             End Sub)
            Catch
            End Try
        End Try
    End Sub

    Private Shared Sub ReleaseMMRMLargeRunReferences(result As Global.BESHStatNG.Core.regression.MixedModelResult,
                                                    model As Global.BESHStatNG.Core.regression.MMRM,
                                                    req As Global.BESHStatNG.Core.regression.MixedModelFitRequest)
        Try
            If req IsNot Nothing Then
                req.ProgressReporter = Nothing
                req.CancellationRequested = Nothing
                req.InterruptionRequested = Nothing
                req.Data = Nothing
            End If

            If result IsNot Nothing Then
                result.ReleaseLargePostEstimationWorkspaces()
            End If

            If model IsNot Nothing Then
                model.ReleaseFitState(releaseResultWorkspaces:=True,
                                      clearRequestRuntimeReferences:=True)
            End If
        Catch
            ' Memory-release helpers must never affect an already completed analysis.
        End Try
    End Sub

    Private Sub Ui18MMRM_FormClosed(sender As Object, e As Windows.Forms.FormClosedEventArgs) Handles Me.FormClosed
        ClearMMRMDialogReferences()
        RequestMMRMManagedCleanup()
    End Sub

    Private Sub ClearMMRMDialogReferences()
        Try
            pWorksheet = Nothing
            pWorkbook = Nothing

            If VariableColumnsInfo IsNot Nothing Then VariableColumnsInfo.Clear()
            If TermSpecs IsNot Nothing Then TermSpecs.Clear()

            pMmrmProgressStopwatch = Nothing
            pMmrmProgressRefreshActive = False
            pLastMmrmProgressRefreshTimestamp = 0
        Catch
            ' Best-effort cleanup only.
        End Try
    End Sub

    Private Shared Sub RequestMMRMManagedCleanup()
        Try
            System.Runtime.GCSettings.LargeObjectHeapCompactionMode = System.Runtime.GCLargeObjectHeapCompactionMode.CompactOnce
            GC.Collect(GC.MaxGeneration, System.GCCollectionMode.Forced, blocking:=True, compacting:=True)
            GC.WaitForPendingFinalizers()
            GC.Collect(GC.MaxGeneration, System.GCCollectionMode.Forced, blocking:=True, compacting:=True)
        Catch
            Try
                GC.Collect()
            Catch
            End Try
        End Try
    End Sub
End Class
