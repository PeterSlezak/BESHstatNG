Imports BESHStatNG.Core
Imports BESHStatNG.Core.WorksheetCompatibility
Imports BESHStatNG.Core.regression
Imports System.Drawing
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common

Public Class Ui13GEE

    Private pWorksheet As Object
    Private pWorkbook As Object
    Private VariableColumnsInfo As Dictionary(Of String, VarColumnInfo) 'information of variable/column names inported into the input listbox
    'Ui13GEE owns the TermSpecs dictionary; the shared EffectsController mutates this same
    'instance by reference so add/remove/clear operations remain synchronized.
    Private TermSpecs As Dictionary(Of String, TermSpec)
    Private ReadOnly EffectsController As RegressionEffectsController

    Private pRegressionCalculationRunning As Boolean = False
    Private pRegressionCancelRequested As Boolean = False
    Private pRegressionInterruptRequested As Boolean = False
    Private pRegressionCloseAfterCancel As Boolean = False

    Sub New(analysis As String, tagn As Integer)

        ' This call is required by the designer.
        InitializeComponent()
        Me.btInterrupt.Enabled = False
        Me.tbEps.Text = FormatUiDouble(0.000001)
        Me.Text = analysis
        Me.Tag = tagn
        Me.spinBtnAlpha.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlpha.Minimum, Me.spinBtnAlpha.Maximum)

        ' Add any initialization after the InitializeComponent() call.

        For Each sFam In GeeWorkflowPolicy.FamilyNames()
            Me.cbFamily.Items.Add(sFam)
        Next
        For Each sCovStruct In GeeWorkflowPolicy.CorrelationNames()
            Me.cbCovarStruct.Items.Add(sCovStruct)
        Next
        For Each sSE In GeeWorkflowPolicy.StandardErrorNames()
            Me.cbStandardErr.Items.Add(sSE)
        Next
        Me.cbFamily.SelectedIndex = 0
        RefreshLinkOptionsForSelectedFamily(Global.BESHStatNG.Core.regression.GetCanonicalLinkFromDisplayName(Me.cbFamily.SelectedItem.ToString()))
        Me.cbCovarStruct.SelectedIndex = 0
        Me.cbStandardErr.SelectedIndex = 0
        UpdateClassificationOptionsState(False)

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
        Me.lbOffset.Anchor = Windows.Forms.AnchorStyles.Left Or
                             Windows.Forms.AnchorStyles.Right Or
                             Windows.Forms.AnchorStyles.Top
        Me.lbWeights.Anchor = Windows.Forms.AnchorStyles.Left Or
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
        Me.tbInitValues.Anchor = Windows.Forms.AnchorStyles.Left Or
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
        'This dictionary remains owned by Ui13GEE and is passed into the shared controller
        'so both the form and the controller operate on the same backing state.
        Me.TermSpecs = New Dictionary(Of String, TermSpec)(StringComparer.Ordinal)

        'Shared effect-authoring controller for GEE model construction.
        Me.EffectsController = New RegressionEffectsController(Me.lbSelectedVariables,
                                                               Me.lbSelectedEffectsList,
                                                               Me.TermSpecs)
        Me.WireHelp(Me.btnHelp)
    End Sub

    Sub Populate(ws As Object)
        Dim VarRng As Object, ws_temp As Object
        pWorksheet = ws
        pWorkbook = ws.parent
        Dim FinalCol = LastColumnInSheet(ws)
        Dim MaxRows = MaxRowsInSheet(ws)
        VarRng = ws.Range(ws.Cells(1, 1), ws.Cells(1, FinalCol)) 'Create range object to contain variable names
        Me.VariableColumnsInfo = VarNamesToLBox(VarRng, MaxRows, Me.lbAllColumns) 'Cycle through the range and add the variable names to the listbox

        'We may call this method multiple times so populate sheet combo box only once
        Me.cbSheetsList.Items.Clear()
        For Each ws_temp In pWorkbook.worksheets
            Me.cbSheetsList.Items.Add(ws_temp.name)
        Next
        Me.cbSheetsList.SelectedIndex = Me.cbSheetsList.FindStringExact(Me.pWorkbook.activesheet.name)
    End Sub

    Private Sub RefreshLinkOptionsForSelectedFamily(Optional preferredLink As String = Nothing)
        Dim selectedFamilyName As String = String.Empty
        If Me.cbFamily.SelectedItem IsNot Nothing Then
            selectedFamilyName = Me.cbFamily.SelectedItem.ToString()
        End If

        Dim linkToSelect As String = preferredLink
        If String.IsNullOrWhiteSpace(linkToSelect) AndAlso Me.cbLink.SelectedItem IsNot Nothing Then
            linkToSelect = Me.cbLink.SelectedItem.ToString()
        End If

        Dim familyCode As String = Global.BESHStatNG.Excel.Common.GeeWorkflowPolicy.FamilyCode(selectedFamilyName)

        Me.cbLink.BeginUpdate()
        Try
            Me.cbLink.Items.Clear()

            If String.IsNullOrWhiteSpace(familyCode) Then
                Me.cbLink.SelectedIndex = -1
                UpdatePowerLinkState()
                UpdateClassificationOptionsState()
                Return
            End If

            For Each sLink As String In GeeWorkflowPolicy.SupportedLinks(familyCode)
                Me.cbLink.Items.Add(sLink)
            Next

            If Not String.IsNullOrWhiteSpace(linkToSelect) Then
                Dim existingIndex As Integer = Me.cbLink.FindStringExact(linkToSelect)
                If existingIndex >= 0 Then
                    Me.cbLink.SelectedIndex = existingIndex
                End If
            End If

            If Me.cbLink.SelectedIndex = -1 AndAlso Me.cbLink.Items.Count > 0 Then
                Me.cbLink.SelectedIndex = 0
            End If

            UpdatePowerLinkState()
            UpdateClassificationOptionsState()

        Finally
            Me.cbLink.EndUpdate()
        End Try
    End Sub

    Private Sub UpdatePowerLinkState()
        Dim usePowerLink As Boolean =
            Me.cbLink.SelectedItem IsNot Nothing AndAlso
            Me.cbLink.SelectedItem.ToString() = "Power"

        Me.lblPower.Enabled = usePowerLink
        Me.tbPower.Enabled = usePowerLink
    End Sub

    Private Sub BeginRegressionComputation()
        pRegressionCancelRequested = False
        pRegressionInterruptRequested = False
        pRegressionCloseAfterCancel = False
        pRegressionCalculationRunning = True
        CoreServices.Regression.SetCallbacks(AddressOf IsRegressionCancellationRequested, AddressOf IsRegressionInterruptionRequested)

        Try
            Me.btCalculate.Enabled = False
            Me.btInterrupt.Enabled = True
            Me.lblProgress.Text = "Preparing calculation..."
            Windows.Forms.Application.DoEvents()
        Catch
        End Try
    End Sub

    Private Sub EndRegressionComputation()
        pRegressionCalculationRunning = False
        CoreServices.Regression.ClearCallbacks()

        Try
            If pRegressionInterruptRequested AndAlso Not pRegressionCancelRequested Then
                Me.lblProgress.Text = "Calculation interrupted; latest accepted estimates returned."
            End If
            Me.btCalculate.Enabled = True
            Me.btInterrupt.Enabled = False
            Windows.Forms.Application.DoEvents()
        Catch
        End Try

        If pRegressionCloseAfterCancel Then
            pRegressionCloseAfterCancel = False
            Try
                Me.Close()
            Catch
            End Try
        End If
    End Sub

    Private Function IsRegressionCancellationRequested() As Boolean
        Return pRegressionCancelRequested
    End Function

    Private Function IsRegressionInterruptionRequested() As Boolean
        Return pRegressionInterruptRequested AndAlso Not pRegressionCancelRequested
    End Function

    Private Sub FinishRegressionComputation(message As String)
        Try
            Me.ProgressBar1.Style = Windows.Forms.ProgressBarStyle.Continuous
            Me.lblProgress.Text = message
            Me.btCalculate.Enabled = True
            Me.btInterrupt.Enabled = False
            Windows.Forms.Application.DoEvents()
        Catch
        End Try
    End Sub

    Private Sub btInterrupt_Click(sender As Object, e As System.EventArgs) Handles btInterrupt.Click
        If Not pRegressionCalculationRunning Then Exit Sub

        pRegressionInterruptRequested = True

        Try
            Me.lblProgress.Text = "Interrupting; latest accepted estimates will be returned..."
            Me.btInterrupt.Enabled = False
            Windows.Forms.Application.DoEvents()
        Catch
        End Try
    End Sub

    Private Sub RegressionForm_FormClosing(sender As Object, e As Windows.Forms.FormClosingEventArgs) Handles Me.FormClosing
        If Not pRegressionCalculationRunning Then Exit Sub

        pRegressionCancelRequested = True
        pRegressionCloseAfterCancel = True
        e.Cancel = True

        Try
            Me.lblProgress.Text = "Cancelling calculation..."
            Me.ProgressBar1.Style = Windows.Forms.ProgressBarStyle.Marquee
            Me.btCalculate.Enabled = False
            Me.btInterrupt.Enabled = False
            Windows.Forms.Application.DoEvents()
        Catch
        End Try
    End Sub

    Private Sub btReload_Click(sender As Object, e As System.EventArgs) Handles btReload.Click
        Dim newSheet As Object
        Me.lbAllColumns.Items.Clear()

        If Me.cbSheetsList.SelectedIndex <> -1 Then
            If pWorksheet.name <> Me.cbSheetsList.SelectedItem.ToString() Then 'new sheet selected clear all listboxes
                Me.lbY.Items.Clear()
                Me.lbOffset.Items.Clear()
                Me.lbWeights.Items.Clear()
                Me.lbClusterID.Items.Clear()
                Me.lbTime.Items.Clear()
                Me.lbXs.Items.Clear()
                Me.lbSelectedVariables.Items.Clear()
                Remove_Item(Me.lbSelectedEffectsList, "all", Me.TermSpecs)
            End If
            newSheet = pWorkbook.worksheets(Me.cbSheetsList.SelectedItem.ToString())
            Me.Populate(newSheet)
        Else
            Me.Populate(pWorksheet)
        End If
    End Sub

    Private Sub tbInitValues_Leave(sender As Object, e As System.EventArgs) Handles tbInitValues.Leave
        Dim vals() As Double, bErr As Boolean, tiptext As String

        setTextBoxProperties(Me.tbInitValues, Color.White, String.Empty) 'give the text box its usual background
        vals = GetNumbersFromStrList(Me.tbInitValues.Text, bErr)
        If bErr Then 'Error while converting to array
            tiptext = "Cannot convert provided string to the array of double digits. Please provide space separated list of numbers without thousands separators."
            setTextBoxProperties(Me.tbInitValues, Color.Red, tiptext)
            Exit Sub
        End If

        'Do not validate the exact number of initial values here.
        'The exact parameter count depends on the expanded design matrix and is
        'validated after effect expansion inside RunGEE().
    End Sub

    Private Sub TabControl1_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles TabControl1.SelectedIndexChanged

        If Me.lbSelectedVariables.Items.Count > 0 Then
            If Not IsEqualListBox(Me.lbXs, Me.lbSelectedVariables) Then
                'values on 1st tab changed so refresh it with new values
                If Me.lbSelectedVariables.Items.Count > 0 Then Remove_Item(Me.lbSelectedVariables)
                For i = 0 To Me.lbXs.Items.Count - 1
                    Me.lbSelectedVariables.Items.Add(Me.lbXs.Items(i))
                Next
                If Not IsSubsetListBox(Me.lbSelectedVariables, Me.lbSelectedEffectsList, bOnlyMain:=True) Then
                    If MsgBox("There is a variable in selected effects list that was removed from the predictor variable(s) list." & vbNewLine & vbNewLine &
                              "Clear selected effects list?", vbYesNo + vbExclamation, "Clear selected effects list?") = vbYes Then
                        'Selected item was removed from X vars
                        If Me.lbSelectedEffectsList.Items.Count > 0 Then Remove_Item(Me.lbSelectedEffectsList, "all", Me.TermSpecs)
                    End If
                End If
            End If
        Else 'load actual Xvars list for the 1st time
            For i = 0 To Me.lbXs.Items.Count - 1
                Me.lbSelectedVariables.Items.Add(Me.lbXs.Items(i))
            Next
        End If
    End Sub

    Private Sub valiateInputs(ByRef bWait As Boolean, ByRef strErr As String)
        Dim vals() As Double, bErr As Boolean

        'Initial parameter values
        If Me.tbInitValues.Text <> String.Empty Then
            setTextBoxProperties(Me.tbInitValues, Color.White, String.Empty) 'give the text box its usual background
            vals = GetNumbersFromStrList(Me.tbInitValues.Text, bErr)
            If bErr Then 'Error while converting to array
                strErr = "Cannot convert provided string to the array of double digits. Please provide space separated list of numbers without thousands separators."
                setTextBoxProperties(Me.tbInitValues, Color.Red, strErr)
                bWait = True
                Exit Sub
            End If

            'Do not validate parameter count here.
            'The exact count depends on the expanded design matrix and is validated
            'after expansion inside RunGEE().
        End If

        'Input variables
        'Import data from listboxes
        If Me.lbY.Items.Count = 0 Then
            strErr = "Dependent variable is missing."
            bWait = True
            Exit Sub
        End If
        If Me.lbClusterID.Items.Count = 0 Then
            strErr = "Cluster ID variable is missing."
            bWait = True
            Exit Sub
        End If
        If Me.lbSelectedEffectsList.Items.Count = 0 And Not Me.cbIntercept.Checked Then
            strErr = "No Intercept and Effects were specified."
            bWait = True
            Exit Sub
        End If
        If Me.lbSelectedEffectsList.Items.Count = 0 And Me.cbIntercept.Checked Then
            If MsgBox("Do you want to fit intercept only model?", vbYesNo + vbExclamation, AppGlobals.gsAPP_TITLE) = vbNo Then
                bWait = True
                Exit Sub
            End If
        ElseIf Me.lbSelectedEffectsList.Items.Count = 0 Then
            strErr = "No Effects were specified."
            bWait = True
            Exit Sub
        End If

        If IsCurrentBinomialGeeFamily() Then
            setTextBoxProperties(Me.tbClassificationTreshold, Color.White, String.Empty)
            Try
                Dim threshold As Double = GetClassificationThresholdUiValue()
            Catch ex As Exception
                strErr = ex.Message
                setTextBoxProperties(Me.tbClassificationTreshold, Color.Red, strErr)
                bWait = True
                Exit Sub
            End Try
        End If
    End Sub

    Private Function GetData(ByRef inputOperation As WindowsImportOperation) As geeData
        Dim MyData As geeData = New geeData
        Dim keys As New List(Of String)

        'Response variable always first
        keys.Add(CStr(Me.lbY.Items(0)))

        'Only import required RAW predictors. The selected effects list may later
        'contain derived terms, but the raw import should remain stable.
        Dim rawXKeys As List(Of String) = RegressionDesignCore.GetRequiredRawVarKeys(Me.lbSelectedEffectsList.Items, Me.TermSpecs)
        For Each xKey As String In rawXKeys
            keys.Add(xKey)
        Next

        'Cluster ID
        If Me.lbClusterID.Items(0) <> String.Empty Then keys.Add(CStr(Me.lbClusterID.Items(0)))

        'Time / within-cluster ordering variable
        If Me.lbTime.Items.Count > 0 AndAlso Me.lbTime.Items(0) <> vbNullString Then
            MyData.bTime = True
            keys.Add(CStr(Me.lbTime.Items(0)))
        End If

        'Offset
        If Me.lbOffset.Items.Count > 0 AndAlso Me.lbOffset.Items(0) <> String.Empty Then
            MyData.bOffset = True
            keys.Add(CStr(Me.lbOffset.Items(0)))
        End If

        'Weights
        If Me.lbWeights.Items.Count > 0 AndAlso Me.lbWeights.Items(0) <> String.Empty Then
            MyData.bWeights = True
            keys.Add(CStr(Me.lbWeights.Items(0)))
        End If

        Dim ref As String = BuildExcelRefList(pWorksheet, keys, Me.VariableColumnsInfo)
        Dim inputs = ExcelDnaDataImporter.PrepareImports({ref}, {False},
            DirectCast(pWorkbook, Global.Microsoft.Office.Interop.Excel.Workbook),
            checkpoint:=Sub()
                            If Me.IsDisposed OrElse IsRegressionCancellationRequested() Then Throw New OperationCanceledException("Input acquisition cancelled.")
                        End Sub)
        inputOperation = inputs
        inputs.ImportInto(0, MyData)
        Return MyData
    End Function

    ''' <summary>
    ''' Builds the expanded regression matrix and aligned variable names for GEE.
    ''' </summary>
    ''' <param name="MyData">
    ''' Raw imported GEE data containing Y in column 0 and only required raw predictors thereafter.
    ''' Cluster id, time, offset, and weights are stored separately by <see cref="geeData"/>.
    ''' </param>
    ''' <param name="fitData">
    ''' Returns the expanded matrix in the form [Y | expanded X].
    ''' </param>
    ''' <param name="fitVarNames">
    ''' Returns variable names aligned to <paramref name="fitData"/>.
    ''' </param>
    Private Sub BuildExpandedRegressionInputs(MyData As geeData,
                                              ByRef fitData(,) As Double,
                                              ByRef fitVarNames() As String)

        'The actual intercept choice controls categorical reference coding.
        RegressionDesignCore.BuildExpandedRegressionDataMatrix(raw:=MyData,
                                                       yKey:=CStr(Me.lbY.Items(0)),
                                                       effectItems:=Me.lbSelectedEffectsList.Items,
                                                       termSpecs:=Me.TermSpecs,
                                                       omitCategoricalReference:=Me.cbIntercept.Checked,
                                                       outData:=fitData,
                                                       outVarNames:=fitVarNames)
    End Sub

    ''' <summary>
    ''' Validates the exact number of user-supplied initial values after effect expansion.
    ''' </summary>
    ''' <param name="expectedCount">
    ''' The exact number of mean-model parameters expected by the fitted GEE.
    ''' </param>
    ''' <returns>
    ''' <see langword="True"/> when the supplied initial values are valid; otherwise <see langword="False"/>.
    ''' </returns>
    Private Function ValidateExpandedInitialValuesCount(expectedCount As Integer) As Boolean
        If Me.tbInitValues.Text = String.Empty Then Return True

        setTextBoxProperties(Me.tbInitValues, Color.White, String.Empty)

        Dim bErr As Boolean = False
        Dim vals() As Double = GetNumbersFromStrList(Me.tbInitValues.Text, bErr)

        If bErr Then
            Dim msg As String = "Cannot convert provided string to the array of double digits. Please provide space separated list of numbers without thousands separators."
            setTextBoxProperties(Me.tbInitValues, Color.Red, msg)
            MsgBox(msg, vbExclamation, "Input Error!")
            Return False
        End If

        If vals.Length <> expectedCount Then
            Dim msg As String = $"Number of initial values does not match the number of estimated parameters for Generalized Estimating Equations." &
                                vbNewLine &
                                $"Expected {expectedCount}, received {vals.Length}." &
                                vbNewLine &
                                If(Me.cbIntercept.Checked, "Initial value for the intercept should be the first one in the list.", "Provide predictor starts in the displayed expanded-design order.")

            setTextBoxProperties(Me.tbInitValues, Color.Red, msg)
            MsgBox(msg, vbExclamation, "Input Error!")
            Return False
        End If

        Return True
    End Function

    ''' <summary>
    ''' Returns <c>True</c> when the currently selected GEE family is binomial.
    ''' </summary>
    Private Function IsCurrentBinomialGeeFamily() As Boolean
        If Me.Tag <> HelpTopic.GeneralizedEstimatingEquationsGEE Then Return False
        If Me.cbFamily.SelectedItem Is Nothing Then Return False
        Return String.Equals(Global.BESHStatNG.Excel.Common.GeeWorkflowPolicy.FamilyCode(Me.cbFamily.SelectedItem.ToString()), "Binomial", StringComparison.OrdinalIgnoreCase)
    End Function

    ''' <summary>
    ''' Reads and validates the classification threshold entered in the UI.
    ''' </summary>
    ''' <returns>
    ''' Threshold on the closed interval [0,1]. Defaults to 0.5 when the text box is blank.
    ''' </returns>
    Private Function GetClassificationThresholdUiValue() As Double
        Dim txt As String = Me.tbClassificationTreshold.Text.Trim()
        If txt = String.Empty Then
            Me.tbClassificationTreshold.Text = FormatUiDouble(0.5R)
            Return 0.5R
        End If

        Dim threshold As Double = ParseUiDouble(txt, "classification threshold")
        If threshold < 0.0R OrElse threshold > 1.0R Then
            Throw New FormatException("Classification threshold must be between 0 and 1.")
        End If
        Return threshold
    End Function

    ''' <summary>
    ''' Enables or disables the classification output group according to the currently
    ''' selected family. Classification reporting is available only for binomial GEE.
    ''' </summary>
    ''' <param name="bAlreadyInit">
    ''' When <c>True</c>, invalid highlight state on the threshold text box may be cleared
    ''' when the classification group is disabled.
    ''' </param>
    Private Sub UpdateClassificationOptionsState(Optional bAlreadyInit As Boolean = True)
        Dim enabledForFamily As Boolean = IsCurrentBinomialGeeFamily()

        Me.grpClassification.Enabled = enabledForFamily
        Me.cbPerformClasification.Enabled = enabledForFamily
        Me.lblCallibrationBinsN.Enabled = enabledForFamily AndAlso Me.cbOutputCalibrationTable.Checked
        Me.spinBtnCallibrationBinsN.Enabled = enabledForFamily AndAlso Me.cbOutputCalibrationTable.Checked

        If Not enabledForFamily Then
            If bAlreadyInit Then setTextBoxProperties(Me.tbClassificationTreshold, Color.White, String.Empty)
        ElseIf String.IsNullOrWhiteSpace(Me.tbClassificationTreshold.Text) Then
            Me.tbClassificationTreshold.Text = FormatUiDouble(0.5R)
        End If

        If Me.cbPerformClasification.Checked And enabledForFamily Then
            Me.grpClassification.Enabled = True
        ElseIf Not Me.cbPerformClasification.Checked And enabledForFamily Then
            Me.grpClassification.Enabled = False
        End If
    End Sub

    Private Sub btCalculate_Click(sender As Object, e As System.EventArgs) Handles btCalculate.Click
        Dim inputOperation As WindowsImportOperation = Nothing
        BeginRegressionComputation()

        Try
            Dim bWait As Boolean, strWarning As String

            strWarning = String.Empty
            valiateInputs(bWait, strWarning)
            If bWait Then
                If strWarning <> String.Empty Then MsgBox(strWarning)
                Exit Sub
            End If

            Dim MyData = GetData(inputOperation)
            If MyData.bZeroValid Then 'check for zero valid data
                MsgBox("No valid observations")
                Exit Sub
            End If

            'Initialization values
            Dim bInitialValues = False
            If Me.tbInitValues.Text <> String.Empty Then
                Dim bErr As Boolean = False
                Dim initVals = GetNumbersFromStrList(Me.tbInitValues.Text, bErr)
                If bErr Then
                    CoreServices.Log("Cannot extract initial parameter values. They will be ignored.")
                    MsgBox("Cannot extract initial parameter values. They will be ignored.")
                Else
                    bInitialValues = True
                End If
            End If

            If Me.Tag = HelpTopic.GeneralizedEstimatingEquationsGEE Then
                Me.RunGEE(MyData, bInitialValues, inputOperation)
            End If
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True)
        Finally
            inputOperation = Nothing
            EndRegressionComputation()
        End Try
    End Sub

    Private Sub RunGEE(MyData As geeData, bInitialValues As Boolean, inputOperation As WindowsImportOperation)
        Dim fitGEE As GEE
        Try
            Dim alphaValue As Double = Me.spinBtnAlpha.Value
            Dim fitData(,) As Double = Nothing
            Dim fitVarNames() As String = Nothing

            MyData.ExcludeZeroWeightRows()
            BuildExpandedRegressionInputs(MyData, fitData, fitVarNames)

            If bInitialValues Then
                'Validate starts against the actual expanded coefficient design.
                Dim expectedCount As Integer = GeeWorkflowPolicy.ExpandedParameterCount(fitData, Me.cbIntercept.Checked)

                If Not ValidateExpandedInitialValuesCount(expectedCount) Then
                    Exit Sub
                End If
            End If

            'Windows parses text; Common owns effective family/link/correlation/SE intent.
            Dim dispersion As Nullable(Of Double) = Nothing
            If Me.tbDispersionParameterNB2.Text <> String.Empty Then
                Try
                    Dim dispParam As Double = ParseUiDouble(Me.tbDispersionParameterNB2.Text, "Dispersion parameter")
                    dispersion = dispParam
                Catch
                End Try
            End If

            Dim options As New RegressionOptions With {
                .Family = CType([Enum].Parse(GetType(RegressionFamily), Global.BESHStatNG.Core.regression.Family.FamiliesCodes(Me.cbFamily.SelectedIndex)), RegressionFamily),
                .Link = CType([Enum].Parse(GetType(RegressionLink), Me.cbLink.SelectedItem.ToString()), RegressionLink),
                .Power = If(Me.cbLink.SelectedItem = "Power", CType(ParseUiDouble(Me.tbPower.Text, "Power link parameter"), Double?), Nothing),
                .Dispersion = dispersion, .Alpha = alphaValue,
                .Residuals = Me.ckResiduals.Checked, .IterationDetails = Me.ckIterationsDetails.Checked,
                .MaximumIterations = ParseUiInteger(Me.tbMaxIter.Text, "Maximum iterations"),
                .Epsilon = ParseUiDouble(Me.tbEps.Text, "Convergence epsilon"),
                .PValuePresentation = New OutputPValuePolicy(AppGlobals.PValuePresentation)}
            Dim geeOptions As New GeeWorkflowOptions With {
                .Correlation = GeeWorkflowPolicy.CorrelationNames()(Me.cbCovarStruct.SelectedIndex),
                .StandardError = CType(Me.cbStandardErr.SelectedIndex, GeeStandardError), .UseP = Me.ckUseP.Checked,
                .RequestedIntercept = Me.cbIntercept.Checked, .TraceRequested = Me.ckTrace.Checked}
            Dim intent = WindowsGeeWorkflowAdapter.Capture(CStr(Me.lbY.Items(0)), MyData, fitData, fitVarNames,
                RegressionEffectsController.Snapshot(Me.lbSelectedEffectsList, Me.TermSpecs), options, geeOptions,
                If(bInitialValues, GetNumbersFromStrList(Me.tbInitValues.Text, False), Nothing))
            If Not intent.Validation.IsValid Then Throw New ArgumentException(String.Join(Environment.NewLine, intent.Validation.Diagnostics.Where(Function(d) d.Blocking).Select(Function(d) d.Message)))
            fitGEE = intent.CreateCoreModel()

            fitGEE.Fit(bInitialValues, progress:=New AppInfrastructure.WinFormsProgressReporter(Me.ProgressBar1, Me.lblProgress))

            ''Dump results
            Dim WriteRes As ExcelDnaResultWriter = New ExcelDnaResultWriter
            inputOperation.Verify()
            WriteRes.wb = AppGlobals.app.Workbooks.Add()
            AppGlobals.app.ActiveWorkbook.ActiveSheet.name = "Data"
            WriteRes.ws = AppGlobals.app.ActiveWorkbook.ActiveSheet
            WriteRes.write({"Row ID"})
            WriteRes.setRowPointer(2)
            WriteRes.write(MyData.RowIds, bTall:=True)
            WriteRes.setRowPointer()
            WriteRes.setColumnPointer(2)
            WriteRes.write(fitVarNames)
            WriteRes.write(fitData)
            WriteRes.setRowPointer()
            WriteRes.shiftColumnPointer(fitVarNames.Length)

            'Offset
            If MyData.bOffset Then
                WriteRes.write({MyData.OffsetVarName})
                WriteRes.setRowPointer(2)
                WriteRes.write(MyData.OffsetData, bTall:=True)
                WriteRes.setRowPointer()
                WriteRes.shiftColumnPointer(1)
            End If

            'Weights
            If MyData.bWeights Then
                WriteRes.write({MyData.WeightVarName})
                WriteRes.setRowPointer(2)
                WriteRes.write(MyData.WeightData, bTall:=True)
                WriteRes.setRowPointer()
                WriteRes.shiftColumnPointer(1)
            End If

            'Time
            If MyData.bTime Then
                WriteRes.write({MyData.TimeVarName})
                WriteRes.setRowPointer(2)
                WriteRes.write(MyData.TimeData, bTall:=True)
                WriteRes.setRowPointer()
                WriteRes.shiftColumnPointer(1)
            End If

            'Cluster ID
            WriteRes.write({MyData.ClusterIdVarName})
            WriteRes.setRowPointer(2)
            WriteRes.write(MyData.ClusterIdData, bTall:=True)
            WriteRes.setRowPointer()
            WriteRes.shiftColumnPointer(1)

            'Prediction
            WriteRes.write({"Prediction"})
            WriteRes.setRowPointer(2)
            Dim corePredictions = fitGEE.PredictedResponses
            WriteRes.write(GeeReportPolicy.Predictions(intent, corePredictions), bTall:=True)
            WriteRes.setRowPointer()
            WriteRes.shiftColumnPointer(1)

            'Residuals
            Dim residualValues(,) As Object = Nothing
            If fitGEE.bComputeResiduals Then
                residualValues = GeeReportPolicy.Residuals(intent, fitGEE.AllResiduals())
                WriteRes.write(residualValues)
            End If

            'Create new worksheet in workbook. It will automaticaly be an activesheet
            'We need to start new writer to start writing on this new sheet
            Dim res = fitGEE.wrapResults()
            Dim report = Global.BESHStatNG.Excel.Common.GeeReportPolicy.ComposeFromCore(intent, fitGEE)
            res = report.LegacyTables()
            WriteRes = New ExcelDnaResultWriter
            AppGlobals.app.ActiveWorkbook.Worksheets.Add()
            AppGlobals.app.ActiveWorkbook.ActiveSheet.name = "GEE"
            WriteRes.ws = AppGlobals.app.ActiveWorkbook.ActiveSheet

            Dim rr = New ProcessListofResultTables(res)
            rr.writeToSheet(WriteRes, True)

            If IsCurrentBinomialGeeFamily() AndAlso Me.grpClassification.Enabled And cbPerformClasification.Checked Then
                Dim y() As Double = fitGEE.ObservedResponses()
                Dim p() As Double = fitGEE.PredictedResponses()
                Dim weights() As Double = fitGEE.ObservationWeights()
                Dim threshold As Double = GetClassificationThresholdUiValue()

                Global.BESHStatNG.Core.regression.BinaryClassificationCore.ValidateBinaryInputs(y, p, weights)

                'These controls are deliberately read after Fit and the GEE writer.
                Dim postFit As New RegressionOptions With {.Family = RegressionFamily.Binomial,
                    .Classification = True, .Threshold = threshold, .ThresholdTable = Me.cbOutputTresholdTable.Checked,
                    .Calibration = Me.cbOutputCalibrationTable.Checked,
                    .CalibrationBins = If(Me.cbOutputCalibrationTable.Checked, CInt(Me.spinBtnCallibrationBinsN.Value), 10),
                    .Brier = Me.cbBrierScore.Checked, .PValuePresentation = New OutputPValuePolicy(AppGlobals.PValuePresentation)}
                Dim eventRate As Double = Double.NaN
                If postFit.Brier Then
                    eventRate = Global.BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation.ComputeWeightedEventRate(y, weights)
                End If
                Dim calibrationRows As List(Of Global.BESHStatNG.Core.regression.CalibrationBinSummary)
                Dim clsRes As List(Of ResultTable)
                If intent.MeanRequest.Options.Family = RegressionFamily.Binomial Then
                    Dim classification = GeeReportPolicy.Classification(report, postFit, eventRate)
                    calibrationRows = classification.CalibrationRows
                    clsRes = classification.LegacyTables()
                Else
                    'C12-NATIVE-CLASSIFICATION-01: preserve the original selected-family mismatch
                    'until its exact native timing gate is resolved; never put this rule in Common.
                    Dim legacyClassification = WindowsGeeWorkflowAdapter.DeferredPostFitFamilyReport(report, postFit, eventRate)
                    calibrationRows = legacyClassification.CalibrationRows
                    clsRes = legacyClassification.LegacyTables()
                End If

                If clsRes IsNot Nothing AndAlso clsRes.Count > 0 Then
                    WriteRes = New ExcelDnaResultWriter
                    AppGlobals.app.ActiveWorkbook.Worksheets.Add(After:=AppGlobals.app.ActiveWorkbook.Worksheets(AppGlobals.app.ActiveWorkbook.Worksheets.Count))
                    AppGlobals.app.ActiveWorkbook.ActiveSheet.Name = "GEE Classification"
                    WriteRes.ws = AppGlobals.app.ActiveWorkbook.ActiveSheet

                    Dim rrClass As New ProcessListofResultTables(clsRes)
                    rrClass.writeToSheet(WriteRes, True)

                    regression.BinaryClassificationReporting.AddRocResultsAndPlotToClassificationSheet(WriteRes, y, p, CDbl(Me.spinBtnAlpha.Value))

                    If calibrationRows IsNot Nothing Then
                        Dim cp As New graphics.CalibrationPlot(calibrationRows)
                        Dim cht = cp.addCalibrationPlot(WriteRes.ws)
                    End If
                End If
            End If

        Catch ex As System.OperationCanceledException
            FinishRegressionComputation("Calculation cancelled.")
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True, "Failed to write GEE results to the workbook")
        Finally
            inputOperation = Nothing
        End Try
    End Sub

    Private Sub btRemoveY_Click(sender As Object, e As System.EventArgs) Handles btRemoveY.Click
        Remove_Item(Me.lbY)
    End Sub

    Private Sub btRemoveOffset_Click(sender As Object, e As System.EventArgs) Handles btRemoveOffset.Click
        Remove_Item(Me.lbOffset)
    End Sub

    Private Sub btRemoveWeights_Click(sender As Object, e As System.EventArgs) Handles btRemoveWeights.Click
        Remove_Item(Me.lbWeights)
    End Sub

    Private Sub btRemoveClusterID_Click(sender As Object, e As System.EventArgs) Handles btRemoveClusterID.Click
        Remove_Item(Me.lbClusterID)
    End Sub

    Private Sub btRemoveTime_Click(sender As Object, e As System.EventArgs) Handles btRemoveTime.Click
        Remove_Item(Me.lbTime)
    End Sub

    Private Sub btRemoveX_Click(sender As Object, e As System.EventArgs) Handles btRemoveX.Click
        Remove_Item(Me.lbXs, "selected")
    End Sub

    Private Sub btAddY_Click(sender As Object, e As System.EventArgs) Handles btAddY.Click
        AddItemToListbox(Me.lbY, Me.lbAllColumns, Me.lbXs, Me.lbOffset, Me.lbWeights, Me.lbClusterID, Me.lbTime)
    End Sub

    Private Sub btAddOffset_Click(sender As Object, e As System.EventArgs) Handles btAddOffset.Click
        AddItemToListbox(Me.lbOffset, Me.lbAllColumns, Me.lbXs, Me.lbY, Me.lbWeights, Me.lbClusterID, Me.lbTime)
    End Sub

    Private Sub btAddWeights_Click(sender As Object, e As System.EventArgs) Handles btAddWeights.Click
        AddItemToListbox(Me.lbWeights, Me.lbAllColumns, Me.lbXs, Me.lbY, Me.lbOffset, Me.lbClusterID, Me.lbTime)
    End Sub

    Private Sub btAddClusterID_Click(sender As Object, e As System.EventArgs) Handles btAddClusterID.Click
        AddItemToListbox(Me.lbClusterID, Me.lbAllColumns, Me.lbXs, Me.lbY, Me.lbOffset, Me.lbWeights, Me.lbTime) '
    End Sub

    Private Sub btAddTime_Click(sender As Object, e As System.EventArgs) Handles btAddTime.Click
        AddItemToListbox(Me.lbTime, Me.lbAllColumns, Me.lbY, Me.lbOffset, Me.lbWeights, Me.lbClusterID) ', Me.lbXs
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

    Private Sub tbRemoveSelectedEffects_Click(sender As Object, e As System.EventArgs) Handles tbRemoveSelectedEffects.Click
        Remove_Item(Me.lbSelectedEffectsList, "selected", Me.TermSpecs)
    End Sub

    Private Sub btClearAllSelectedEffects_Click(sender As Object, e As System.EventArgs) Handles btClearAllSelectedEffects.Click
        Remove_Item(Me.lbSelectedEffectsList, "all", Me.TermSpecs)
    End Sub

    Private Sub btAddX_Click(sender As Object, e As System.EventArgs) Handles btAddX.Click
        AddItemsToListbox(Me.lbXs, Me.lbAllColumns, Me.lbY, Me.lbOffset, Me.lbWeights, Me.lbClusterID)
    End Sub

    Private Sub btnPoly_Click(sender As Object, e As System.EventArgs) Handles btnPoly.Click
        Me.EffectsController.AddPolynomialEffectsFromSelectedVars(CInt(Me.spinBtnPoly.Value))
    End Sub

    Private Sub cbFamily_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles cbFamily.SelectedIndexChanged
        If Me.cbFamily.SelectedItem Is Nothing Then Return
        RefreshLinkOptionsForSelectedFamily(Global.BESHStatNG.Core.regression.GetCanonicalLinkFromDisplayName(Me.cbFamily.SelectedItem.ToString()))
    End Sub

    Private Sub cbLink_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles cbLink.SelectedIndexChanged
        UpdatePowerLinkState()
    End Sub

    Private Sub cbOutputCalibrationTable_CheckedChanged(sender As Object, e As System.EventArgs) Handles cbOutputCalibrationTable.CheckedChanged
        UpdateClassificationOptionsState()
    End Sub

    Private Sub cbPerformClasification_CheckedChanged(sender As Object, e As System.EventArgs) Handles cbPerformClasification.CheckedChanged
        If Me.cbPerformClasification.Checked And IsCurrentBinomialGeeFamily() Then
            Me.grpClassification.Enabled = True
        ElseIf Not Me.cbPerformClasification.Checked And IsCurrentBinomialGeeFamily() Then
            Me.grpClassification.Enabled = False
        End If
    End Sub
End Class
