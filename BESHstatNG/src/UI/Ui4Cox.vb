Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.survival
Imports System.Drawing
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports System.Globalization
Imports System.Threading
Imports System.Threading.Tasks
Imports InteropExcel = Microsoft.Office.Interop.Excel

Public Class Ui4Cox

    Private ReadOnly fittedWorkbook As New WorksheetReportSession()

    Private Sub RetireWorkbookReport(sender As Object, args As Global.System.EventArgs) Handles Me.Disposed
        fittedWorkbook.Dispose()
    End Sub
    Private NotInheritable Class OptionalRoleChoice
        Private ReadOnly caption As String
        Friend Sub New(caption As String)
            Me.caption = caption
        End Sub
        Public Overrides Function ToString() As String
            Return caption
        End Function
    End Class

    Private Shared ReadOnly PooledCensoring As New OptionalRoleChoice("Pooled (default)")
    Private Shared ReadOnly PooledObserved As New OptionalRoleChoice("Pooled observed cohort")
    Private ReadOnly isFineGray As Boolean
    Private fgCancellation As CancellationTokenSource
    Private fgFit As FineGrayFittedModel
    Private fgSource As SpreadsheetRangeSetData
    Private fgTrainingKey As String()
    Private fgCloseAfterCancel As Boolean
    Friend ReadOnly FineGrayStatusBinding As New CompetingRiskStatusBinding
    Friend Property CompetingRiskWorksheets As CompetingRiskWorksheetBridge
    Friend ReadOnly Property CompletedFineGrayFit As FineGrayFittedModel
        Get
            Return fgFit
        End Get
    End Property

    Private pWorksheet As Object
    Private pWorkbook As Object
    Private VariableColumnsInfo As Dictionary(Of String, VarColumnInfo) 'information of variable/column names inported into the input listbox
    'Ui4Cox owns the TermSpecs dictionary; the shared EffectsController mutates this same
    'instance by reference so add/remove/clear operations remain synchronized.
    Private TermSpecs As Dictionary(Of String, TermSpec)
    Private ReadOnly EffectsController As RegressionEffectsController

    Private pRegressionCalculationRunning As Boolean = False
    Private pRegressionCancelRequested As Boolean = False
    Private pRegressionInterruptRequested As Boolean = False
    Private pRegressionCloseAfterCancel As Boolean = False

    Sub New(tagn As Integer)
        isFineGray = tagn = HelpTopic.FineGray

        ' This call is required by the designer.
        InitializeComponent()
        Me.Tag = tagn
        Me.btInterrupt.Enabled = False
        Me.tbEps.Text = FormatUiDouble(0.000001)
        FgProfileRange.ExcelConnector = AppGlobals.app

        ' Add any initialization after the InitializeComponent() call.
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
        Me.ProgressBar1.Anchor = Windows.Forms.AnchorStyles.Bottom Or
                                Windows.Forms.AnchorStyles.Right Or
                                Windows.Forms.AnchorStyles.Left
        Me.lblProgress.Anchor = Windows.Forms.AnchorStyles.Left Or
                                Windows.Forms.AnchorStyles.Bottom

        Me.lbAllColumns.Anchor = Windows.Forms.AnchorStyles.Left Or
                                 Windows.Forms.AnchorStyles.Bottom Or
                                 Windows.Forms.AnchorStyles.Top

        Me.lbTime.Anchor = Windows.Forms.AnchorStyles.Left Or
                        Windows.Forms.AnchorStyles.Right Or
                        Windows.Forms.AnchorStyles.Top
        Me.lbCensoring.Anchor = Windows.Forms.AnchorStyles.Left Or
                             Windows.Forms.AnchorStyles.Right Or
                             Windows.Forms.AnchorStyles.Top
        Me.lbStrata.Anchor = Windows.Forms.AnchorStyles.Left Or
                              Windows.Forms.AnchorStyles.Right Or
                              Windows.Forms.AnchorStyles.Top
        Me.lbXs.Anchor = Windows.Forms.AnchorStyles.Left Or
                         Windows.Forms.AnchorStyles.Right Or
                         Windows.Forms.AnchorStyles.Top Or
                         Windows.Forms.AnchorStyles.Bottom

        Me.lblNote.Anchor = Windows.Forms.AnchorStyles.Right Or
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

        Me.spinBtnAlpha.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlpha.Minimum, Me.spinBtnAlpha.Maximum)

        'Term specifications for selected effects.
        'This dictionary remains owned by Ui4Cox and is passed into the shared controller
        'so both the form and the controller operate on the same backing state.
        Me.TermSpecs = New Dictionary(Of String, TermSpec)(StringComparer.Ordinal)

        'Shared effect-authoring controller for Cox regression effect construction.
        Me.EffectsController = New RegressionEffectsController(Me.lbSelectedVariables,
                                                               Me.lbSelectedEffectsList,
                                                               Me.TermSpecs)
        TabPageFineGray.Enabled = isFineGray
        If isFineGray Then
            Text = "Fine–Gray Regression"
            lblCensor.Text = "Event status *"
            lbStrata.Enabled = False
            btAddStrata.Enabled = False
            btRemoveStrata.Enabled = False
            tbInitValues.Enabled = False
            lblInitValues.Enabled = False
            btnPoly.Enabled = False
            spinBtnPoly.Enabled = False
            btn2Interactions.Enabled = False
            btnCustomInteraction.Enabled = False
            WindowsCompetingRiskWorkflow.SetCodeTypes(FgStatusType)
            FgSubject.Items.Add("(None)")
            FgSubject.SelectedIndex = 0
            FgCensorGroup.Items.Add(PooledCensoring)
            FgCensorGroup.SelectedItem = PooledCensoring
            FgComparisonGroup.Items.Add(PooledObserved)
            FgComparisonGroup.SelectedItem = PooledObserved
            FgConfidence.Value = Math.Min(FgConfidence.Maximum, Math.Max(FgConfidence.Minimum, (1D - spinBtnAlpha.Value) * 100D))
            Me.TabPage3_Options.Parent = Nothing
        Else
            Me.TabPageFineGray.Parent = Nothing
            Me.TabPageFineGrayResults.Parent = Nothing
        End If

        Me.WireHelp(Me.btnHelp)
    End Sub

    Private Sub btCalculate_Click(sender As Object, e As System.EventArgs) Handles btCalculate.Click
        Using WindowsWorksheetIo.BeginCommand()
        If isFineGray Then
            If fgCancellation Is Nothing Then WindowsCompetingRiskWorkflow.StartOnFormThread(Me, AddressOf RunFineGray)
            Return
        End If
        Dim inputOperation As WindowsImportOperation = Nothing
        BeginRegressionComputation()

        Try
            If fittedWorkbook.CanReplay() Then
                fittedWorkbook.PublishWorkbook(Me)
                Return
            End If
            fittedWorkbook.BeginWorkbook(Me, TryCast(pWorksheet, Global.Microsoft.Office.Interop.Excel.Worksheet),
                selectedSheet:=Function() TryCast(pWorksheet, Global.Microsoft.Office.Interop.Excel.Worksheet))
            Dim bWait As Boolean = False
            Dim strWarning As String = String.Empty
            Dim bInitialValues As Boolean = (Me.tbInitValues.Text <> String.Empty)
            Dim startVals() As Double = Nothing


            validateInputs(bWait, strWarning)
            If bWait Then
                If strWarning <> String.Empty Then MsgBox(strWarning)
                Exit Sub
            End If

            Dim MyData = GetData(inputOperation)
            If MyData.bZeroValid Then 'check for zero valid data
                MsgBox("No valid observations")
                Exit Sub
            End If

            Dim fitX(,) As Double = Nothing
            Dim fitVarNames() As String = Nothing
            Dim fitRecords As List(Of Global.BESHStatNG.Core.survival.SurvivalRecord) = Nothing

            Dim columnEffects As New List(Of String)
            BuildExpandedCoxInputs(MyData, fitX, fitVarNames, fitRecords, columnEffects)
            Dim authoredEffects = RegressionEffectModel.FromProjection(
                Me.lbSelectedEffectsList.Items.Cast(Of String)().ToArray(), Me.TermSpecs, includeIntercept:=False)

            If bInitialValues Then
                If Not ValidateExpandedInitialValuesCount(fitVarNames.Length) Then
                    Exit Sub
                End If

                startVals = GetNumbersFromStrList(Me.tbInitValues.Text, False)
            End If

            Dim m As TieMethod
            If Me.optBreslow.Checked Then
                m = TieMethod.Breslow
            ElseIf Me.optEfron.Checked Then
                m = TieMethod.Efron
            ElseIf Me.optExact.Checked Then
                m = TieMethod.Exact
            End If

            Dim alphaValue As Double = Me.spinBtnAlpha.Value
            Dim intent = WindowsCoxWorkflowAdapter.Capture(MyData, fitX, fitVarNames,
                authoredEffects,
                RegressionDesignCore.GetRequiredRawVarKeys(Me.lbSelectedEffectsList.Items, Me.TermSpecs).ToArray(),
                New CoxOptions With {.Ties = m, .Alpha = alphaValue, .MaximumIterations = CInt(Int(Me.spinBtnMaxIter.Value)),
                    .Epsilon = ParseUiDouble(Me.tbEps.Text, "Convergence epsilon"), .RobustVariance = Me.ckRobustVariance.Checked,
                    .ReturnCovariance = Me.ckCovarMatrix.Checked, .AllResiduals = Me.ckAllResiduals.Checked,
                    .PHScoreTest = Me.ckPHtest.Checked, .IterationDetails = Me.ckIterationsDetails.Checked, .Trace = Me.ckTrace.Checked}, startVals)
            intent.CapturePhTermAssignment(authoredEffects, columnEffects.ToArray())
            Dim cox = intent.CreateAcquiredModel(fitRecords)
            Dim resu = cox.Fit(m, New AppInfrastructure.WinFormsProgressReporter(Me.ProgressBar1, Me.lblProgress))
            Dim report = CoxReportPolicy.Compose(intent, cox.wrapResults(If(MyData.bStrata, MyData.StrataVarName, Nothing), alphaValue), resu)
            Dim res = report.Report.LegacyTables()

            Dim publication As New DeferredWorksheetWorkbook
            Dim WriteRes = publication.Add("Cox Regression")
            Dim rr = New ProcessListofResultTables(res)
            rr.writeToSheet(WriteRes, True)

            ' baseline hazard from fitted model (matches R's survfit(coxph, newdata=...))
            Dim bh = cox.ComputeBaseline(bZeroBetas:=False)
            Dim coefficientColumn = 4 + 3 * bh.Keys.Count, covariateColumn = coefficientColumn + 1
            Dim coefficientLetter = SpreadsheetRangeAddress.ColumnLetters(coefficientColumn)
            Dim covariateLetter = SpreadsheetRangeAddress.ColumnLetters(covariateColumn)
            Dim strExpString = String.Join("+", Enumerable.Range(2, fitVarNames.Length).
                Select(Function(row) $"${coefficientLetter}${row}*${covariateLetter}${row}"))

            Dim curves = publication.Add("Adjusted Curves")
            WriteRes = curves

            Dim j As Integer = 0
            Dim strCellAddress(,) As Object = Nothing, Strata1Times() As Double = Nothing, Strata1SurvProb() As Double = Nothing

            For Each strId In bh.Keys
                Dim curve = CoxReportPolicy.Curve(cox, CStr(strId), bh(strId))
                Dim x(,) As Object = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2objArray(curve.StepValues)
                Dim tit(,) As Object = {{$"Time_{strId}", $"Baseline Survival_{strId}", $"Baseline Cumulative Hazard_{strId}"}}
                WriteRes.write(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.HorizontalStackArrays(tit, x))
                WriteRes.setRowPointer(1)
                WriteRes.shiftColumnPointer(3)

                If j = 0 Then
                    ReDim strCellAddress(UBound(x, 1), 0), Strata1Times(UBound(x, 1)), Strata1SurvProb(UBound(x, 1))
                    For i = 0 To UBound(x, 1)
                        strCellAddress(i, 0) = $"=B{i + 2}^exp({strExpString})"

                        Strata1Times(i) = x(i, 0)
                        Strata1SurvProb(i) = x(i, 1)
                    Next
                End If

                j += 1
            Next

            'Adjusted curve
            WriteRes.shiftColumnPointer()
            Dim adjustedColumn = WriteRes.ColID
            Dim baselineBounds As New OutputRectangle(2, 1, 1 + Strata1Times.Length, 2)
            Dim coefficientBounds As New OutputRectangle(2, coefficientColumn, fitVarNames.Length + 1, covariateColumn)
            Dim adjustedBounds As New OutputRectangle(2, adjustedColumn, 1 + Strata1Times.Length, adjustedColumn)
            WriteRes.write({{"Adjusted Survival"}})
            WriteRes.WriteFormulas(strCellAddress, baselineBounds, coefficientBounds)
            WriteRes.setRowPointer(1)
            WriteRes.shiftColumnPointer(1)

            'model output
            Dim t = New ResultTable
            t.AddHeaderTopRow({"Variable", "b", "Covariate Value"})
            t.AddHeaderLeftRow(fitVarNames)

            Dim tt(resu.Coefficients.Length - 1, 1) As Object
            For i = 0 To resu.Coefficients.Length - 1
                tt(i, 0) = resu.Coefficients(i)
            Next
            t.SetBody(tt)
            WriteRes.write(t)

            curves.AfterValues = Sub(sheet)
                If Not curves.Covers(adjustedBounds) OrElse Not curves.Covers(coefficientBounds) Then Return
                Dim covariates = sheet.Range(sheet.Cells(2, covariateColumn), sheet.Cells(1 + fitVarNames.Length, covariateColumn))
                covariates.Interior.Color = RGB(255, 255, 0)
                Dim anchor = DirectCast(sheet.Cells(2, covariateColumn), InteropExcel.Range)
                If anchor.Comment IsNot Nothing Then Return
                Dim note = anchor.AddComment("Enter covariate values here to update the adjusted survival curve. " &
                    "The first stratum supplies the baseline. For another stratum, update the adjusted-survival formula and chart time axis.")
                note.Visible = False
                note.Shape.TextFrame.AutoSize = True
            End Sub
            curves.Drawings.Add(New NativeWorksheetDrawing("Cox survival curve",
                Sub(sheet, bounds, notice)
                    Dim area = sheet.Range(sheet.Cells(bounds.StartRow, bounds.StartColumn), sheet.Cells(bounds.EndRow, bounds.EndColumn))
                    Dim chart = graphics.CoxSurvivalPlotExcel.CreateCoxPlot(sheet, Strata1Times, Strata1SurvProb,
                        CLng(Math.Ceiling(area.Top)), CLng(Math.Ceiling(area.Left)), CDbl(area.Width) - 1, CDbl(area.Height) - 1)
                    If chart Is Nothing OrElse Not curves.Covers(adjustedBounds) Then Return
                    Dim owned = DirectCast(chart.Parent, InteropExcel.ChartObject)
                    Dim x = sheet.Range(sheet.Cells(2, 1), sheet.Cells(1 + Strata1Times.Length, 1)).Address
                    Dim y = sheet.Range(sheet.Cells(2, adjustedColumn), sheet.Cells(1 + Strata1Times.Length, adjustedColumn)).Address
                    graphics.CoxSurvivalPlotExcel.CompleteOwnedCoxPlot(
                        Sub()
                            Dim series = chart.SeriesCollection().NewSeries()
                            series.Name = "=""Adjusted"""
                            series.XValues = "='Adjusted Curves'!" & x
                            series.Values = "='Adjusted Curves'!" & y
                        End Sub,
                        Sub(value) owned.ShapeRange.AlternativeText = (value & " " & notice).Trim(),
                        Sub() owned.Delete())
                End Sub))

            'Residuals outputs
            WriteRes = publication.Add("Residuals")
            WriteRes.setRowPointer(1)
            WriteRes.setColumnPointer(1)

            Dim residuals = CoxReportPolicy.Residuals(intent, cox.wrapResiduals())
            Dim residualsList = residuals.LegacyBlocks()
            WriteRes.write({"", "Row ID"}, True)
            WriteRes.write(residuals.RowIds, True)
            WriteRes.setRowPointer(1)
            WriteRes.shiftColumnPointer(1)
            WriteRes.write({"Data", "Time"}, True)
            WriteRes.write(residuals.Time, True)
            WriteRes.setRowPointer(1)
            WriteRes.shiftColumnPointer(1)
            WriteRes.write({"", "Censorship"}, True)
            WriteRes.write(residuals.Status, True)
            WriteRes.setRowPointer(2)
            WriteRes.shiftColumnPointer(1)
            WriteRes.write(residuals.Names)
            WriteRes.write(residuals.Predictors)
            WriteRes.setRowPointer(1)
            WriteRes.shiftColumnPointer(fitVarNames.Length)

            For i = 0 To residualsList.Count - 1
                WriteRes.write(residualsList(i))
                WriteRes.setRowPointer(1)
                WriteRes.shiftColumnPointer(UBound(residualsList(i), 2) + 1)
            Next
            fittedWorkbook.CompleteWorkbook(publication, inputOperation)
            fittedWorkbook.PublishWorkbook(Me)

        Catch ex As System.OperationCanceledException
            FinishRegressionComputation("Calculation cancelled.")
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True)
        Finally
            inputOperation = Nothing
            EndRegressionComputation()
        End Try
        End Using
    End Sub

    Private Sub LimitCoxPages(sender As Object, e As Windows.Forms.TabControlCancelEventArgs) Handles TabControl1.Selecting
        If ((e.TabPage Is TabPageFineGray OrElse e.TabPage Is TabPageFineGrayResults) AndAlso Not isFineGray) OrElse
           (isFineGray AndAlso e.TabPage Is TabPage3_Options) Then
            e.Cancel = True
        End If
    End Sub

    Private Function FineGrayColumnNumber(key As String) As Integer
        Dim definition As VarColumnInfo = Nothing
        If key Is Nothing OrElse Not VariableColumnsInfo.TryGetValue(key, definition) Then Throw New ArgumentException("Select an available worksheet column.")
        Return definition.ColumnNumber
    End Function

    Private Shared Function FineGrayLastRow(sheet As InteropExcel.Worksheet, columns As IEnumerable(Of Integer)) As Integer
        Return columns.Select(Function(column) ExcelDnaDataImporter.LastOccupiedRow(FineGrayColumn(sheet, column, sheet.Rows.Count))).Max()
    End Function

    Private Shared Function FineGrayColumn(sheet As InteropExcel.Worksheet, column As Integer, lastRow As Integer) As InteropExcel.Range
        Return sheet.Range(sheet.Cells(1, column), sheet.Cells(lastRow, column))
    End Function

    Private Function ReadFineGrayColumns(columns As Integer(), statusArea As Integer, token As CancellationToken,
                                         Optional trainingCount As Integer = Integer.MaxValue, Optional input As WorksheetCellAllowance = Nothing,
                                         Optional metadataVerification As Boolean = False) As CompetingRiskCapture
        If CompetingRiskWorksheets IsNot Nothing Then Return CompetingRiskWorksheets.ReadColumns(columns, statusArea, token)
        Dim sheet = DirectCast(pWorksheet, InteropExcel.Worksheet)
        If Not String.Equals(TryCast(cbSheetsList.SelectedItem, String), sheet.Name, StringComparison.Ordinal) OrElse
            Not Object.ReferenceEquals(pWorkbook.Worksheets.Item(sheet.Name), sheet) Then
            Throw New ArgumentException("Reload the selected worksheet and confirm its roles.")
        End If
        Dim training = columns.Take(trainingCount).ToArray()
        Dim lastRow = FineGrayLastRow(sheet, training)
        Return WindowsCompetingRiskWorkflow.Capture(columns.Select(Function(column) FineGrayColumn(sheet, column, lastRow)).ToArray(),
            statusArea, token, Sub()
                                   If FineGrayLastRow(sheet, training) <> lastRow Then Throw New ArgumentException("Training rows changed. Fit again.")
                               End Sub, requiredAreas:=trainingCount, runInput:=If(input, WindowsWorksheetIo.Capture().Input),
            metadataVerification:=metadataVerification)
    End Function

    Private Sub DiscoverFineGray(sender As Object, e As Global.System.EventArgs) Handles FgDiscover.Click
        Try
            If (pWorksheet Is Nothing AndAlso CompetingRiskWorksheets Is Nothing) OrElse lbCensoring.Items.Count <> 1 Then
                Throw New ArgumentException("Select the Event status column first.")
            End If
            Dim column = FineGrayColumnNumber(CStr(lbCensoring.Items(0)))
            Dim input = WindowsWorksheetIo.Capture().Input
            Dim training As New List(Of Integer) From {column}
            If input.Maximum.HasValue Then
                If lbTime.Items.Count = 1 Then training.Add(FineGrayColumnNumber(CStr(lbTime.Items(0))))
                If FgSubject.SelectedIndex > 0 Then training.Add(FineGrayColumnNumber(CStr(FgSubject.SelectedItem)))
                If TypeOf FgCensorGroup.SelectedItem Is String Then training.Add(FineGrayColumnNumber(CStr(FgCensorGroup.SelectedItem)))
                For Each key As String In lbSelectedEffectsList.Items.Cast(Of String)()
                    Dim effect As TermSpec = Nothing
                    If TermSpecs.TryGetValue(key, effect) AndAlso effect.Kind = "MainEffect" AndAlso effect.BaseVarKeys.Count = 1 Then
                        training.Add(FineGrayColumnNumber(effect.BaseVarKeys(0)))
                    End If
                Next
            End If
            Dim captured = ReadFineGrayColumns(training.Distinct().ToArray(), 0, CancellationToken.None, input:=input)
            WindowsCompetingRiskWorkflow.Discover(FgStatusMap, FgStatusType, captured.Data.Ranges(0), 0, FgHeaders.Checked,
                FineGrayStatusBinding, captured.SheetIdentity, wholeColumn:=True)
            FgMessage.Text = (captured.InputWarning & " Confirm one censor code and one target cause.").Trim()
        Catch ex As Exception
            ForgetFineGrayStatus()
            FgMessage.Text = ex.Message
        End Try
    End Sub

    Private Sub FineGrayEncodingChanged(sender As Object, e As Global.System.EventArgs) Handles FgStatusType.SelectedIndexChanged
        If Not isFineGray OrElse FineGrayStatusBinding.SettingEncoding Then Return
        ForgetFineGrayStatus()
        FgMessage.Text = "Rediscover event status and confirm the roles."
    End Sub

    Private Async Sub RunFineGray()
        Using worksheetOperation = WindowsWorksheetIo.EnsureOperation()
        fgCancellation = New CancellationTokenSource()
        fgCloseAfterCancel = False
        Dim token = fgCancellation.Token
        btCalculate.Enabled = False
        btInterrupt.Enabled = True
        Try
            If (pWorksheet Is Nothing AndAlso CompetingRiskWorksheets Is Nothing) OrElse lbTime.Items.Count <> 1 OrElse lbCensoring.Items.Count <> 1 Then
                Throw New ArgumentException("Select a worksheet, follow-up time and Event status.")
            End If
            If FgSubject.SelectedIndex < 0 OrElse FgCensorGroup.SelectedIndex < 0 Then
                Throw New ArgumentException("Review the Subject ID and Censoring group choices after reloading.")
            End If
            Dim profileSelectionCheck As System.Action = Nothing
            FgStatusMap.EndEdit()
            FgReferences.EndEdit()
            If fittedWorkbook.CanReplay() Then
                FgMessage.Text = fittedWorkbook.PublishFineGrayWorkbook(AddressOf token.ThrowIfCancellationRequested)
                Return
            End If
            If CompetingRiskWorksheets Is Nothing Then
                Dim profileSheet As InteropExcel.Worksheet = Nothing
                If Not String.IsNullOrWhiteSpace(FgProfileRange.Address) Then
                    profileSelectionCheck = WindowsInputRanges.CaptureInputContext({FgProfileRange})
                    profileSheet = TryCast(FgProfileRange.ResolveInputRange().Worksheet, InteropExcel.Worksheet)
                End If
                fittedWorkbook.BeginWorkbook(Me, TryCast(pWorksheet, InteropExcel.Worksheet),
                    relatedSources:=If(profileSheet Is Nothing, Nothing, {profileSheet}),
                    selectedSheet:=Function() TryCast(pWorksheet, InteropExcel.Worksheet))
                fittedWorkbook.BindSourceCheck(profileSelectionCheck)
            Else
                Dim optionsAtEntry = WorksheetReportSession.ControlOptions(Me, Array.Empty(Of Windows.Forms.Control)()).ToArray()
                Dim profileAtEntry = FgProfileRange.Address
                Dim maximumInput = WindowsWorksheetIo.Capture().Input.Maximum
                fittedWorkbook.BeginDetachedWorkbook(Sub()
                    If IsDisposed OrElse Not Nullable.Equals(maximumInput, AppGlobals.GetCurrentSettings().WorksheetInputCells) OrElse
                       profileAtEntry <> FgProfileRange.Address OrElse
                       Not optionsAtEntry.SequenceEqual(WorksheetReportSession.ControlOptions(Me, Array.Empty(Of Windows.Forms.Control)())) Then
                        Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                    End If
                End Sub)
            End If
            Dim keys As New List(Of String) From {CStr(lbTime.Items(0)), CStr(lbCensoring.Items(0))}
            Dim id = -1, group = -1
            If FgSubject.SelectedIndex > 0 Then
                id = keys.Count
                keys.Add(CStr(FgSubject.SelectedItem))
            End If
            If Not Object.ReferenceEquals(FgCensorGroup.SelectedItem, PooledCensoring) Then
                Dim censoringKey = TryCast(FgCensorGroup.SelectedItem, String)
                If censoringKey Is Nothing OrElse Not VariableColumnsInfo.ContainsKey(censoringKey) Then
                    Throw New ArgumentException("Review the Censoring group choice.")
                End If
                group = keys.Count
                keys.Add(censoringKey)
            End If
            Dim predictors As New List(Of Integer), factors As New List(Of Integer)
            For Each key As String In lbSelectedEffectsList.Items.Cast(Of String)()
                Dim effect As TermSpec = Nothing
                If Not TermSpecs.TryGetValue(key, effect) OrElse effect.Kind <> "MainEffect" OrElse effect.BaseVarKeys.Count <> 1 OrElse
                    Not lbXs.Items.Contains(effect.BaseVarKeys(0)) Then Throw New ArgumentException("Use selected numeric or categorical main effects only.")
                predictors.Add(keys.Count)
                If effect.Scale = PredictorScale.Categorical Then factors.Add(keys.Count)
                keys.Add(effect.BaseVarKeys(0))
            Next
            If keys.Distinct(StringComparer.Ordinal).Count() <> keys.Count Then Throw New ArgumentException("Use distinct role and predictor columns.")
            Dim trainingCount = keys.Count
            Dim gray = FgGrayTest.Checked, observed = FgObservedPlot.Checked, predicted = FgPredictedPlot.Checked
            Dim comparisonIndex = -1
            Dim confidenceLevel = CDbl(FgConfidence.Value / 100D)
            If gray OrElse observed Then
                If FgComparisonGroup.SelectedIndex < 0 Then Throw New ArgumentException("Review the comparison group after reloading.")
                If Not Object.ReferenceEquals(FgComparisonGroup.SelectedItem, PooledObserved) Then
                    Dim key = TryCast(FgComparisonGroup.SelectedItem, String)
                    If key Is Nothing OrElse Not VariableColumnsInfo.ContainsKey(key) OrElse key = keys(0) OrElse
                       key = keys(1) OrElse (id >= 0 AndAlso key = keys(id)) Then
                        Throw New ArgumentException("Choose a comparison group column distinct from follow-up time, status and subject ID.")
                    End If
                    comparisonIndex = keys.IndexOf(key)
                    If comparisonIndex < 0 Then
                        comparisonIndex = keys.Count
                        keys.Add(key)
                    End If
                ElseIf gray Then
                    Throw New ArgumentException("Select a comparison group column for Gray's test.")
                End If
            End If
            Dim columns = keys.Select(AddressOf FineGrayColumnNumber).ToArray()
            Dim input = WindowsWorksheetIo.Capture().Input
            Dim watchedSource = fittedWorkbook.HasSourceEvents
            Dim captured = ReadFineGrayColumns(columns, 1, token, trainingCount, input, metadataVerification:=watchedSource)
            Dim source = captured.Data
            Dim training As New SpreadsheetRangeSetData With {.Ranges = source.Ranges.Take(trainingCount).ToList()}
            Dim comparison = If(comparisonIndex >= 0, New FineGrayComparisonColumn(source.Ranges(comparisonIndex), 0), Nothing)
            If FgHeaders.Checked Then
                For index = 0 To keys.Count - 1
                    If index >= trainingCount AndAlso source.Ranges(index).RowCount = 0 Then Continue For
                    Dim heading = source.Ranges(index).Rows(0)(0)
                    Dim expected = VariableColumnsInfo(keys(index))
                    If heading.Kind <> SpreadsheetCellKind.Text OrElse Not String.Equals(heading.TextValue, expected.HeaderText, StringComparison.Ordinal) Then
                        Throw New ArgumentException("The selected heading in column " & expected.ColumnLetter & " changed or is blank. Reload and verify the roles.")
                    End If
                Next
            End If
            FineGrayStatusBinding.RequireSource(FgStatusMap, source.Ranges(1), FgHeaders.Checked,
                captured.SheetIdentity, True, FgStatusType.SelectedIndex = 0)
            Dim selected As SpreadsheetCellValue() = Nothing
            Dim map = WindowsCompetingRiskWorkflow.ReadMap(FgStatusMap, FgStatusType.SelectedIndex = 0, True, selected)
            Dim references As New Dictionary(Of Integer, SpreadsheetCellValue)
            FgReferences.EndEdit()
            For Each row As Windows.Forms.DataGridViewRow In FgReferences.Rows
                If row.IsNewRow Then Continue For
                Dim letter = Convert.ToString(row.Cells(0).Value, CultureInfo.InvariantCulture).Trim().ToUpperInvariant()
                Dim index = factors.SingleOrDefault(Function(offset) VariableColumnsInfo(keys(offset)).ColumnLetter.Trim("$"c) = letter)
                If index = 0 OrElse references.ContainsKey(index) Then Throw New ArgumentException("Choose each factor reference column once.")
                Dim value = TryCast(row.Cells(1).Value, String)
                If Object.Equals(row.Cells(2).Value, True) Then
                    Dim number As Double
                    If Not Double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, number) OrElse
                        Double.IsNaN(number) OrElse Double.IsInfinity(number) Then Throw New ArgumentException("Enter a finite numeric reference.")
                    references.Add(index, SpreadsheetCellValue.NumberCell(number))
                Else
                    references.Add(index, SpreadsheetCellValue.TextCell(value))
                End If
            Next
            Dim first = WindowsCompetingRiskWorkflow.FirstEvent(map, 0, 1, id, group, FgHeaders.Checked, FgSkipMissing.Checked, FgTimeUnit.Text)
            Dim options As New FineGrayInputOptions(first, selected(0), predictors, factors, references)
            Dim identity = keys.Take(trainingCount).Concat({captured.SheetIdentity}).Concat(factors.Select(Function(i) CStr(i))).
                Concat({CStr(id), CStr(group), CStr(first.Header), CStr(first.Missing), first.TimeUnit}).
                Concat(references.OrderBy(Function(pair) pair.Key).SelectMany(Function(pair) {CStr(pair.Key), CellIdentity(pair.Value)})).
                Concat({map.Censor.Code.Key, map.Censor.Label}).
                Concat(map.Causes.SelectMany(Function(item) {item.Code.Key, item.Label})).
                Concat({CellIdentity(selected(0))}).ToArray()
            Dim prediction As FineGrayPredictionRequest = Nothing
            Dim profiles As CompetingRiskCapture = Nothing
            Dim profileAddress = FgProfileRange.Address, horizonText = FgHorizons.Text
            If Not String.IsNullOrWhiteSpace(profileAddress) Then
                Dim times As Double() = Nothing
                If Not String.IsNullOrWhiteSpace(horizonText) Then
                    times = horizonText.Split({" "c, ChrW(9), ChrW(10), ChrW(13)}, StringSplitOptions.RemoveEmptyEntries).
                        Select(Function(text) Double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture)).ToArray()
                End If
                profiles = If(CompetingRiskWorksheets Is Nothing,
                    WindowsCompetingRiskWorkflow.Capture({FgProfileRange.ResolveInputRange()}, 0, token,
                        allowEmpty:=True, runInput:=input, metadataVerification:=watchedSource),
                    CompetingRiskWorksheets.ReadRanges({FgProfileRange}, 0, token))
                If profiles.Data.Ranges.Count > 0 AndAlso profiles.Data.Ranges(0).RowCount >= 2 Then
                    prediction = CompetingRiskWorksheetWorkflow.Prediction(profiles.Data.Ranges(0), times)
                End If
            ElseIf Not String.IsNullOrWhiteSpace(horizonText) Then
                Throw New ArgumentException("Select a profile range before entering prediction times.")
            End If
            If predicted AndAlso prediction Is Nothing AndAlso profiles Is Nothing Then
                Throw New ArgumentException("Select a profile range on the Fine–Gray page for the predicted CIF chart.")
            End If
            Dim inputWarning = (captured.InputWarning & " " & profiles?.InputWarning).Trim()
            WindowsWorksheetIo.ConfirmInput(inputWarning)
            If profiles IsNot Nothing AndAlso prediction Is Nothing Then
                inputWarning &= " No complete prediction profile was retained. Profile predictions and the predicted CIF chart were omitted."
                predicted = False
            End If
            Dim comparisonChoice = FgComparisonGroup.SelectedItem
            Dim predictedRequested = FgPredictedPlot.Checked
            Dim current As Func(Of Boolean) = Function() Not IsDisposed AndAlso Not token.IsCancellationRequested AndAlso
                profileAddress = FgProfileRange.Address AndAlso horizonText = FgHorizons.Text AndAlso
                FgGrayTest.Checked = gray AndAlso FgObservedPlot.Checked = observed AndAlso FgPredictedPlot.Checked = predictedRequested AndAlso
                Object.Equals(comparisonChoice, FgComparisonGroup.SelectedItem) AndAlso CDbl(FgConfidence.Value / 100D) = confidenceLevel
            fittedWorkbook.BindSourceCheck(Sub()
                captured.CheckCurrent(watchedSource)
                profiles?.CheckCurrent(watchedSource)
            End Sub)
            Dim verifyFit As Action = Sub()
                token.ThrowIfCancellationRequested()
                If Not current() Then Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
                fittedWorkbook.EnsureCurrent()
            End Sub
            verifyFit()
            TabControl1.Enabled = False
            FgMessage.Text = inputWarning
            lblProgress.Text = "Computing Fine–Gray results…"
            Dim cached = If(fgFit IsNot Nothing AndAlso identity.SequenceEqual(fgTrainingKey, StringComparer.Ordinal) AndAlso
                WindowsCompetingRiskWorkflow.SameTraining(training, fgSource), fgFit, Nothing)
            Dim progress As New FineGrayProgress(New Progress(Of Integer)(
                Sub(percent)
                    If fgCancellation IsNot Nothing AndAlso fgCancellation.Token = token AndAlso Not IsDisposed Then
                        ProgressBar1.Value = percent
                    End If
                End Sub))
            If cached Is Nothing Then
                cached = Await Task.Run(Function() WindowsCompetingRiskWorkflow.FitFineGray(training, options, token, progress), token)
            End If
            token.ThrowIfCancellationRequested()
            verifyFit()
            If cached.Fit.Status = FineGrayFitStatus.Completed Then
                fgFit = cached
                fgTrainingKey = identity
                fgSource = training
            End If
            Dim completed = Await Task.Run(Function() FineGrayApplicationService.Project(cached, prediction, confidenceLevel,
                comparison, gray, observed, predicted, token, progress), token)
            token.ThrowIfCancellationRequested()
            verifyFit()
            If completed.Status <> AnalysisDocumentStatus.Succeeded Then
                FgMessage.Text = completed.Output.Artifacts.OfType(Of OutputDiagnosticArtifact)().Single().Message
                Return
            End If
            Dim comparisonName = If(comparisonIndex < 0, Nothing, VariableColumnsInfo(keys(comparisonIndex)).HeaderText)
            Dim cohort = WindowsFineGrayWorkbook.Prepare(completed, comparison, comparisonName, verifyFit)
            fittedWorkbook.CompleteFineGrayWorkbook(
                Function(checkpoint)
                    Dim host = If(CompetingRiskWorksheets Is Nothing,
                        DeferredWorksheetWorkbook.NativeDetachedHost(Me), CompetingRiskWorksheets.OpenFineGrayWorkbook.Invoke())
                    Return DeferredWorksheetWorkbook.PublishDetached(cohort, completed.Output, WindowsFineGrayWorkbook.ReportName,
                        completed.Plots, 1 - confidenceLevel, inputWarning, checkpoint, host)
                End Function)
            FgMessage.Text = fittedWorkbook.PublishFineGrayWorkbook(AddressOf token.ThrowIfCancellationRequested)
        Catch ex As OperationCanceledException
            fittedWorkbook.Dispose()
            FgMessage.Text = "Cancelled. No pending result was written."
        Catch ex As SpreadsheetInputValidationException
            FgMessage.Text = WindowsCompetingRiskWorkflow.ValidationMessage(ex.Report)
        Catch ex As Exception
            FgMessage.Text = ex.Message
        Finally
            fgCancellation.Dispose()
            fgCancellation = Nothing
            If Not IsDisposed Then
                TabControl1.Enabled = True
                btCalculate.Enabled = True
                btInterrupt.Enabled = False
                lblProgress.Text = FgMessage.Text
                If fgCloseAfterCancel Then Me.Close()
            End If
        End Try
        End Using
    End Sub

    Private NotInheritable Class FineGrayProgress
        Implements IProgressReporter
        Private ReadOnly destination As IProgress(Of Integer)
        Public Sub New(destination As IProgress(Of Integer))
            Me.destination = destination
        End Sub
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            destination.Report(percent)
        End Sub
    End Class

    Private Shared Function CellIdentity(cell As SpreadsheetCellValue) As String
        Return If(cell Is Nothing, "", CInt(cell.Kind).ToString(CultureInfo.InvariantCulture) & ":" &
            BitConverter.DoubleToInt64Bits(cell.NumberValue).ToString(CultureInfo.InvariantCulture) & ":" &
            cell.BooleanValue.ToString() & ":" & cell.TextValue)
    End Function

    Private Sub btReload_Click(sender As Object, e As System.EventArgs) Handles btReload.Click
        If pWorksheet Is Nothing Then Return
        Dim newSheet As Object
        Me.lbAllColumns.Items.Clear()

        If Me.cbSheetsList.SelectedIndex <> -1 Then
            If pWorksheet.name <> Me.cbSheetsList.SelectedItem.ToString() Then 'new sheet selected clear all listboxes
                Me.lbTime.Items.Clear()
                Me.lbCensoring.Items.Clear()
                Me.lbStrata.Items.Clear()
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

    Sub Populate(ws As Object)
        Dim VarRng As Object, ws_temp As Object
        pWorksheet = ws
        pWorkbook = ws.parent
        Dim MaxRows = MaxRowsInSheet(ws)
        Dim FinalCol As Integer
        If isFineGray Then
            Dim used = DirectCast(ws.UsedRange, InteropExcel.Range)
            FinalCol = used.Column + used.Columns.Count - 1
        Else
            FinalCol = LastColumnInSheet(ws)
        End If
        VarRng = ws.Range(ws.Cells(1, 1), ws.Cells(1, FinalCol)) 'Create range object to contain variable names
        PopulateVariableChoices(Function(list, numericOnly)
            Return VarNamesToLBox(VarRng, MaxRows, list, numericOnly,
                                  If(isFineGray, CType(FgHeaders.Checked, Boolean?), Nothing))
        End Function)

        'We may call this method multiple times so populate sheet combo box only once
        Me.cbSheetsList.Items.Clear()
        For Each ws_temp In pWorkbook.worksheets
            Me.cbSheetsList.Items.Add(ws_temp.name)
        Next
        Me.cbSheetsList.SelectedIndex = Me.cbSheetsList.FindStringExact(If(isFineGray, CStr(ws.Name), CStr(Me.pWorkbook.activesheet.name)))
    End Sub

    Friend Sub PopulateVariableChoices(read As Func(Of Windows.Forms.ListBox, Boolean, Dictionary(Of String, VarColumnInfo)))
        If Not isFineGray Then
            Me.VariableColumnsInfo = read(Me.lbAllColumns, True)
            Return
        End If
        If isFineGray Then
            lbAllColumns.Items.Clear()
            ForgetFineGrayStatus()
            lbTime.Items.Clear()
            lbCensoring.Items.Clear()
            lbXs.Items.Clear()
            lbSelectedVariables.Items.Clear()
            Remove_Item(lbSelectedEffectsList, "all", TermSpecs)
            FgReferences.Rows.Clear()
            Dim selectors = {FgSubject, FgCensorGroup, FgComparisonGroup}
            Dim defaults As Object() = {"(None)", PooledCensoring, PooledObserved}
            Dim requireChoice = selectors.Select(Function(selector) selector.Items.Count > 0 AndAlso selector.SelectedIndex <> 0).ToArray()
            For index = 0 To selectors.Length - 1
                selectors(index).Items.Clear()
                selectors(index).Items.Add(defaults(index))
            Next
            Try
                Me.VariableColumnsInfo = read(Me.lbAllColumns, False)
                For index = 0 To selectors.Length - 1
                    selectors(index).Items.AddRange(lbAllColumns.Items.Cast(Of Object)().ToArray())
                    selectors(index).SelectedIndex = If(requireChoice(index), -1, 0)
                Next
                FgMessage.Text = "Review the columns and choose the roles again. Rediscover event status before fitting."
            Catch ex As ArgumentException
                Me.VariableColumnsInfo = New Dictionary(Of String, VarColumnInfo)(StringComparer.Ordinal)
                FgMessage.Text = ex.Message
            End Try
        End If
    End Sub

    Private Sub FineGrayHeadersChanged(sender As Object, e As Global.System.EventArgs) Handles FgHeaders.CheckedChanged
        If isFineGray AndAlso pWorksheet IsNot Nothing Then btReload_Click(sender, e)
    End Sub

    Private Sub ForgetFineGrayStatus()
        FineGrayStatusBinding.Clear(FgStatusMap)
        InvalidateFineGrayFit()
    End Sub

    Private Sub FineGrayTrainingRoleChanged(sender As Object, e As Global.System.EventArgs) Handles FgSubject.SelectedIndexChanged, FgCensorGroup.SelectedIndexChanged
        If isFineGray Then InvalidateFineGrayFit()
    End Sub

    Private Sub UsePooledCensoring(sender As Object, e As Global.System.EventArgs) Handles FgUsePooled.Click
        FgCensorGroup.SelectedItem = PooledCensoring
    End Sub

    Private Sub InvalidateFineGrayFit()
        fgFit = Nothing
        fgSource = Nothing
        fgTrainingKey = Nothing
    End Sub

    Private Function GetData(ByRef inputOperation As WindowsImportOperation) As CoxPHData
        Dim MyData = New CoxPHData
        Dim keys As New List(Of String)

        keys.Add(CStr(Me.lbTime.Items(0))) 'Time
        keys.Add(CStr(Me.lbCensoring.Items(0))) 'Censoring

        'Stratum
        If Me.lbStrata.Items.Count > 0 AndAlso Me.lbStrata.Items(0) <> String.Empty Then
            MyData.bStrata = True
            keys.Add(CStr(Me.lbStrata.Items(0)))
        End If

        'Only import required RAW predictors. The selected effects list may later
        'contain derived terms, but the raw import should remain stable.
        Dim rawXKeys As List(Of String) = RegressionDesignCore.GetRequiredRawVarKeys(Me.lbSelectedEffectsList.Items, Me.TermSpecs)
        For Each xKey As String In rawXKeys
            keys.Add(xKey)
        Next

        Dim ref As String = BuildExcelRefList(pWorksheet, keys, Me.VariableColumnsInfo)
        Dim inputs = ExcelDnaDataImporter.PrepareImports({ref}, {False},
            DirectCast(pWorkbook, Global.Microsoft.Office.Interop.Excel.Workbook),
            checkpoint:=Sub()
                            If Me.IsDisposed OrElse IsRegressionCancellationRequested() Then Throw New OperationCanceledException("Input acquisition cancelled.")
                        End Sub)
        inputOperation = inputs
        inputs.ImportInto(0, MyData)
        If Not String.IsNullOrEmpty(inputs.InputWarning) Then
            lblProgress.Text = inputs.InputWarning
            If Windows.Forms.MessageBox.Show(inputs.InputWarning, "Input truncated", Windows.Forms.MessageBoxButtons.OKCancel,
                                             Windows.Forms.MessageBoxIcon.Warning) = Windows.Forms.DialogResult.Cancel Then
                Throw New OperationCanceledException()
            End If
        End If
        Return MyData
    End Function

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

    ''' <summary>
    ''' Builds the expanded predictor matrix, predictor names, and survival-record list
    ''' for the current Cox regression model.
    ''' </summary>
    ''' <param name="MyData">
    ''' Raw imported Cox data containing time, censoring, optional strata, and only
    ''' required raw predictors.
    ''' </param>
    ''' <param name="fitX">
    ''' Returns the expanded predictor matrix.
    ''' </param>
    ''' <param name="fitVarNames">
    ''' Returns the expanded predictor names aligned to <paramref name="fitX"/>.
    ''' </param>
    ''' <param name="fitRecords">
    ''' Returns the survival-record list rebuilt from the expanded predictors.
    ''' </param>
    Private Sub BuildExpandedCoxInputs(MyData As CoxPHData,
                                       ByRef fitX(,) As Double,
                                       ByRef fitVarNames() As String,
                                       ByRef fitRecords As List(Of Global.BESHStatNG.Core.survival.SurvivalRecord),
                                       Optional columnEffects As List(Of String) = Nothing)

        'Rebuild the raw predictor key list from the selected effects.
        'Do not use MyData.varNames here: after CoxPHData.DataImport() those names are
        'the imported/stripped covariate column names and may not match the UI raw keys
        'used by the selected-effects list (for example, "SEX | VarD").
        Dim rawXKeys As List(Of String) = RegressionDesignCore.GetRequiredRawVarKeys(Me.lbSelectedEffectsList.Items, Me.TermSpecs)

        'Even though the Cox model does not expose an intercept term, categorical
        'predictors should still use reference-level coding rather than all-k dummies.
        RegressionDesignCore.BuildExpandedPredictorMatrix(rawX:=MyData.DataDbl,
                                                  rawXKeys:=rawXKeys,
                                                  effectItems:=Me.lbSelectedEffectsList.Items,
                                                  termSpecs:=Me.TermSpecs,
                                                  omitCategoricalReference:=CoxWorkflowPolicy.OmitCategoricalReference,
                                                  outX:=fitX,
                                                  outPredictorNames:=fitVarNames,
                                                  polynomialColumns:=Nothing,
                                                  columnEffects:=columnEffects)

        fitRecords = BuildExpandedSurvivalRecords(MyData, fitX)
    End Sub

    ''' <summary>
    ''' Rebuilds the Cox survival-record list using an expanded predictor matrix.
    ''' </summary>
    ''' <param name="MyData">
    ''' The imported Cox data object containing time, censoring, row ids, and optional strata.
    ''' </param>
    ''' <param name="fitX">
    ''' The expanded predictor matrix aligned to the rows of <paramref name="MyData"/>.
    ''' </param>
    ''' <returns>
    ''' A new list of <see cref="Global.BESHStatNG.Core.survival.SurvivalRecord"/> objects whose covariates
    ''' correspond to the expanded predictor matrix.
    ''' </returns>
    Private Function BuildExpandedSurvivalRecords(MyData As CoxPHData,
                                                  fitX(,) As Double) As List(Of Global.BESHStatNG.Core.survival.SurvivalRecord)

        Return CoxWorkflowPolicy.BuildExpandedRecords(WindowsCoxWorkflowAdapter.Input(MyData), fitX)
    End Function

    ''' <summary>
    ''' Validates the exact number of user-supplied initial values after Cox predictor expansion.
    ''' </summary>
    ''' <param name="expectedCount">
    ''' The exact number of Cox regression coefficients expected by the fitted model.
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

        If Not CoxWorkflowPolicy.InitialValuesCountMatches(vals, expectedCount) Then
            Dim msg As String = $"Number of initial values does not match the number of estimated parameters for Cox regression." &
                                vbNewLine &
                                $"Expected {expectedCount}, received {vals.Length}."

            setTextBoxProperties(Me.tbInitValues, Color.Red, msg)
            MsgBox(msg, vbExclamation, "Input Error!")
            Return False
        End If

        Return True
    End Function

    Private Sub validateInputs(ByRef bWait As Boolean, ByRef strErr As String)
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

            'Exact initial-value length validation is performed after predictor expansion
            'inside btCalculate_Click(), because the final Cox parameter count depends on
            'the expanded design matrix.
        End If

        'Input variables
        If Me.lbTime.Items.Count = 0 Then
            strErr = "Time variable is not specified."
            bWait = True
            Exit Sub
        End If

        If Me.lbCensoring.Items.Count = 0 Then
            strErr = "Censoring variable is not specified."
            bWait = True
            Exit Sub
        End If

        If Me.lbSelectedEffectsList.Items.Count = 0 Then
            strErr = "No Effects were specified."
            bWait = True
            Exit Sub
        End If
    End Sub

    Private Sub btAddTime_Click(sender As Object, e As System.EventArgs) Handles btAddTime.Click
        AddItemToListbox(Me.lbTime, Me.lbAllColumns, Me.lbXs, Me.lbCensoring, Me.lbStrata)
    End Sub

    Private Sub btRemoveTime_Click(sender As Object, e As System.EventArgs) Handles btRemoveTime.Click
        Remove_Item(Me.lbTime)
    End Sub

    Private Sub btAddCensorting_Click(sender As Object, e As System.EventArgs) Handles btAddCensorting.Click
        Dim selected = lbCensoring.Items.Cast(Of Object)().ToArray()
        AddItemToListbox(Me.lbCensoring, Me.lbAllColumns, Me.lbXs, Me.lbTime, Me.lbStrata)
        If isFineGray AndAlso Not selected.SequenceEqual(lbCensoring.Items.Cast(Of Object)()) Then ForgetFineGrayStatus()
    End Sub

    Private Sub btRemoveCensoring_Click(sender As Object, e As System.EventArgs) Handles btRemoveCensoring.Click
        Remove_Item(Me.lbCensoring)
        If isFineGray Then ForgetFineGrayStatus()
    End Sub

    Private Sub btAddStrata_Click(sender As Object, e As System.EventArgs) Handles btAddStrata.Click
        AddItemToListbox(Me.lbStrata, Me.lbAllColumns, Me.lbXs, Me.lbTime, Me.lbCensoring)
    End Sub

    Private Sub btRemoveStrata_Click(sender As Object, e As System.EventArgs) Handles btRemoveStrata.Click
        Remove_Item(Me.lbStrata)
    End Sub

    Private Sub btAddX_Click(sender As Object, e As System.EventArgs) Handles btAddX.Click
        AddItemsToListbox(Me.lbXs, Me.lbAllColumns, Me.lbTime, Me.lbCensoring, Me.lbStrata)
    End Sub

    Private Sub btRemoveX_Click(sender As Object, e As System.EventArgs) Handles btRemoveX.Click
        Remove_Item(Me.lbXs, "selected")
        If isFineGray Then FgReferences.Rows.Clear()
    End Sub

    Private Sub btAddEffect_Click(sender As Object, e As System.EventArgs) Handles btAddEffect.Click
        Me.EffectsController.AddMainEffectsFromSelectedVars()
    End Sub

    Private Sub btAddEffectCategoricalFactor_Click(sender As Object, e As System.EventArgs) Handles btAddEffectCategoricalFactor.Click
        Me.EffectsController.AddCategoricalEffectsFromSelectedVars()
    End Sub

    Private Sub btnPoly_Click(sender As Object, e As System.EventArgs) Handles btnPoly.Click
        Me.EffectsController.AddPolynomialEffectsFromSelectedVars(CInt(Me.spinBtnPoly.Value))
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

    Private Sub tbInitValues_Leave(sender As Object, e As System.EventArgs) Handles tbInitValues.Leave
        If isFineGray Then Return
        Dim vals() As Double, bErr As Boolean, tiptext As String

        setTextBoxProperties(Me.tbInitValues, Color.White, String.Empty) 'give the text box its usual background
        vals = GetNumbersFromStrList(Me.tbInitValues.Text, bErr)
        If bErr Then 'Error while converting to array
            tiptext = "Cannot convert provided string to the array of double digits. Please provide space separated list of numbers without thousands separators."
            setTextBoxProperties(Me.tbInitValues, Color.Red, tiptext)
            Exit Sub
        End If

        'Exact initial-value length validation is performed after predictor expansion
        'during model fitting, because the final Cox parameter count depends on the
        'expanded design matrix.
    End Sub

    Private Sub TabControl1_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles TabControl1.SelectedIndexChanged
        If (TabControl1.SelectedTab Is Nothing AndAlso TabControl1.TabPages.Contains(TabPage1)) OrElse
            (TabControl1.SelectedTab Is TabPageFineGray AndAlso Not isFineGray) OrElse
            (Not isFineGray AndAlso TabControl1.SelectedTab Is TabPageFineGrayResults) OrElse
            (isFineGray AndAlso TabControl1.SelectedTab Is TabPage3_Options) Then
            TabControl1.SelectedTab = TabPage1
            Return
        End If
        If isFineGray Then
            If TabControl1.SelectedTab Is TabPage2 Then
                lbSelectedVariables.Items.Clear()
                lbSelectedVariables.Items.AddRange(lbXs.Items.Cast(Of Object)().ToArray())
                For itemIndex As Integer = lbSelectedEffectsList.Items.Count - 1 To 0 Step -1
                    Dim key = CStr(lbSelectedEffectsList.Items(itemIndex))
                    If Not TermSpecs(key).BaseVarKeys.All(Function(name) lbXs.Items.Contains(name)) Then
                        lbSelectedEffectsList.Items.RemoveAt(itemIndex)
                        TermSpecs.Remove(key)
                    End If
                Next
            End If
            Return
        End If
        Dim i As Integer

        If Me.lbSelectedVariables.Items.Count > 0 Then
            If Not IsEqualListBox(Me.lbXs, Me.lbSelectedVariables) Then
                'values on 1st tab changed so refresh it with new values
                If Me.lbSelectedVariables.Items.Count > 0 Then Remove_Item(Me.lbSelectedVariables)
                For i = 0 To Me.lbXs.Items.Count - 1
                    Me.lbSelectedVariables.Items.Add(Me.lbXs.Items(i))
                Next i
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
            Next i
        End If
    End Sub

    Private Sub btInterrupt_Click(sender As Object, e As System.EventArgs) Handles btInterrupt.Click
        If isFineGray Then
            fgCancellation?.Cancel()
            Return
        End If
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
        If isFineGray AndAlso fgCancellation IsNot Nothing Then
            fgCloseAfterCancel = True
            fgCancellation.Cancel()
            e.Cancel = True
            Return
        End If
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

End Class
