Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Windows.Forms
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common

Partial Public Class UiGLM
    Private ReadOnly selectionCriteria As New List(Of StepwiseCriterion)
    Private ReadOnly selectionExcludedPool As New HashSet(Of String)(StringComparer.Ordinal)
    Private selectionPoolKeys As String() = Array.Empty(Of String)()
    Private selectionScope As RegressionCandidateScope
    Private selectionPreviousGenerated As String() = Array.Empty(Of String)()
    Private selectionScopeError As String
    Private selectionSyncing As Boolean
    Private selectionPairsBeforeTriples As Boolean
    Private selectionChoicesRemoved As Boolean

    Private Sub RefreshSelectionPage(sender As Object, e As TabControlEventArgs) Handles TabControl1.Selected
        If e.TabPage Is TabPageSelection Then SynchronizeSelectionScope()
    End Sub

    Private Sub SynchronizeSelectionScope()
        If selectionSyncing OrElse TermSpecs Is Nothing Then Return
        selectionSyncing = True
        Try
            SynchronizeCandidateScope()
        Finally
            selectionSyncing = False
        End Try
        UpdateSelectionControls(Nothing, Global.System.EventArgs.Empty)
    End Sub

    Private Sub SynchronizeCandidateScope()
        gridSelection.EndEdit()
        Dim manual = RegressionEffectModel.FromProjection(lbSelectedEffectsList.Items.Cast(Of String)(), TermSpecs, ckIntercept.Checked)
        Dim mains = RegressionCandidateScope.MainEffects(manual)
        Dim currentKeys = mains.Select(Function(effect) effect.Spec.BaseVarKeys(0)).ToArray()
        If Not selectionPoolKeys.SequenceEqual(currentKeys, StringComparer.Ordinal) Then
            selectionPoolKeys = currentKeys
            listSelectionPool.Items.Clear()
            For Each effect In mains
                listSelectionPool.Items.Add(effect.Spec.DisplayNameForCoef, Not selectionExcludedPool.Contains(effect.Spec.BaseVarKeys(0)))
            Next
        End If
        selectionScope = Nothing
        selectionScopeError = Nothing
        Try
            Dim generation As RegressionGenerationOptions = Nothing
            If ckModelSelection.Checked Then
                generation = New RegressionGenerationOptions(ckSelectionPairs.Checked, ckSelectionTriples.Checked,
                    ckSelectionPowers.Checked, If(ckSelectionPowers.Checked, CInt(numSelectionDegree.Value), 2),
                    If(selectionExcludedPool.Count = 0, Nothing, currentKeys.Where(Function(key) Not selectionExcludedPool.Contains(key))),
                    selectionPreviousGenerated)
            End If
            selectionScope = RegressionCandidateScope.Create(manual, generation)
            selectionPreviousGenerated = selectionScope.Generated.Select(Function(effect) effect.Key).ToArray()
        Catch ex As ArgumentException
            selectionScopeError = ex.Message
            txtSelectionPreview.Text = If(mains.Count = 0,
                "Open Build Model and add the selected predictors as main effects.", selectionScopeError)
            Return
        End Try
        Dim scope = selectionScope.Model
        Dim effects = scope.Effects.Select(Function(effect) effect.Key).ToArray()
        If Not effects.SequenceEqual(gridSelection.Rows.Cast(Of DataGridViewRow)().Select(Function(row) CStr(row.Tag)), StringComparer.Ordinal) Then
            Dim oldRows = gridSelection.Rows.Cast(Of DataGridViewRow)().
                ToDictionary(Function(row) CStr(row.Tag), Function(row) {CheckedCell(row, 1), CheckedCell(row, 2)}, StringComparer.Ordinal)
            Dim validIds As New HashSet(Of String)(effects, StringComparer.Ordinal)
            selectionChoicesRemoved = oldRows.Any(Function(entry) Not validIds.Contains(entry.Key) AndAlso entry.Value.Any(Function(checked) checked))
            gridSelection.Rows.Clear()
            For Each effect In scope.Effects
                Dim flags As Boolean() = Nothing
                If Not oldRows.TryGetValue(effect.Key, flags) Then flags = {False, False}
                Dim index = gridSelection.Rows.Add(If(effect.Spec?.DisplayNameForCoef, effect.Key), flags(0), flags(1))
                gridSelection.Rows(index).Tag = effect.Key
            Next
        End If
        Dim estimated As Boolean
        Dim columns = selectionScope.CountColumns(Nothing, estimated)
        Dim free = columns + If(ckIntercept.Checked, 1D, 0D)
        Dim topic = CInt(Tag)
        Dim family = CStr(cbFamily.SelectedItem)
        If topic = HelpTopic.MultipleLinearRegressionLM OrElse topic = HelpTopic.NegativeBinomialRegressionNB2 OrElse
            family = "Gaussian" OrElse family = "Gamma" Then free += 1D
        If topic = HelpTopic.ZeroInflatedPoissonRegression Then
            Dim inflation = RegressionEffectModel.FromProjection(lbSelectedEffectsListLogistic.Items.Cast(Of String)(),
                TermSpecsLogistic, ckInterceptLogistic.Checked)
            Dim inflationEstimated As Boolean
            free += RegressionCandidateScope.Create(inflation, Nothing).CountColumns(Nothing, inflationEstimated) +
                If(inflation.IncludeIntercept, 1D, 0D)
            estimated = estimated OrElse inflationEstimated
        End If
        Dim dimensions = If(estimated, "Estimated (two levels per unknown factor) ", String.Empty) &
            If(topic = HelpTopic.ZeroInflatedPoissonRegression, "count design columns ", "coded columns ") & columns.ToString() &
            ", total fitted parameters at full rank " & free.ToString()
        Dim explanation = "Required lower-order terms stay while their child remains. For block entry, use Forward or a reduced custom start."
        txtSelectionPreview.Text = scope.Effects.Count & " effects, " & selectionScope.Generated.Count & " generated. " & dimensions &
            Environment.NewLine & explanation & If(selectionChoicesRemoved, Environment.NewLine & "Removed terms were cleared from Protect and Start.", String.Empty) &
            If(selectionScope.Generated.Count = 0, String.Empty, Environment.NewLine & "Generated: " &
                String.Join(" + ", selectionScope.Generated.Select(Function(effect) effect.Spec.DisplayNameForCoef)))
        Dim prior As StepwiseCriterion? = Nothing
        If cbSelectionCriterion.SelectedIndex >= 0 Then
            prior = If(selectionCriteria.Count = 0, StepwiseCriterion.Aic, selectionCriteria(cbSelectionCriterion.SelectedIndex))
        End If
        Dim applicable As New List(Of StepwiseCriterion) From {StepwiseCriterion.Aic, StepwiseCriterion.Bic, StepwiseCriterion.CustomPenalty}
        If CInt(Tag) = HelpTopic.MultipleLinearRegressionLM Then
            applicable.Add(StepwiseCriterion.Aicc)
            If ckIntercept.Checked Then applicable.Add(StepwiseCriterion.AdjustedRSquared)
            If cbLmSe.SelectedIndex = 0 Then applicable.Add(StepwiseCriterion.Threshold)
        ElseIf CInt(Tag) = HelpTopic.GeneralizedLinearModelsGLM AndAlso
            (IsCurrentBinomialGlmFamily() OrElse CStr(cbFamily.SelectedItem) = "Poisson" OrElse CStr(cbFamily.SelectedItem) = "Negative Binomial") Then
            applicable.Add(StepwiseCriterion.Threshold)
        End If
        If Not selectionCriteria.SequenceEqual(applicable) Then
            selectionCriteria.Clear()
            selectionCriteria.AddRange(applicable)
            Dim labels As String() = {"AIC", "BIC", "Custom penalty", "AICc", "Adjusted R²", "Significance thresholds"}
            cbSelectionCriterion.Items.Clear()
            For Each criterion In applicable
                cbSelectionCriterion.Items.Add(labels(CInt(criterion)))
            Next
            cbSelectionCriterion.SelectedIndex = If(prior.HasValue, selectionCriteria.IndexOf(prior.GetValueOrDefault()), -1)
        End If
    End Sub

    Private Sub ChangeCandidateOptions(sender As Object, e As Global.System.EventArgs) Handles ckSelectionPairs.CheckedChanged,
        ckSelectionTriples.CheckedChanged, ckSelectionPowers.CheckedChanged, numSelectionDegree.ValueChanged,
        ckSelectionBlock.CheckedChanged, cbSelectionDirection.SelectedIndexChanged, ckIntercept.CheckedChanged,
        ckModelSelection.CheckedChanged
        If selectionSyncing OrElse TermSpecs Is Nothing Then Return
        selectionSyncing = True
        Try
            If sender Is ckSelectionTriples Then
                If ckSelectionTriples.Checked Then selectionPairsBeforeTriples = ckSelectionPairs.Checked
                ckSelectionPairs.Checked = ckSelectionTriples.Checked OrElse selectionPairsBeforeTriples
            End If
            If sender Is ckModelSelection AndAlso Not ckModelSelection.Checked Then
                ckSelectionPairs.Checked = False
                ckSelectionTriples.Checked = False
                ckSelectionPowers.Checked = False
                ckSelectionBlock.Checked = False
                numSelectionDegree.Value = 2D
                selectionExcludedPool.Clear()
                selectionPoolKeys = Array.Empty(Of String)()
                selectionPreviousGenerated = Array.Empty(Of String)()
                selectionChoicesRemoved = False
                gridSelection.Rows.Clear()
            End If
        Finally
            selectionSyncing = False
        End Try
        SynchronizeSelectionScope()
    End Sub

    Private Sub ChangeSelectionPool(sender As Object, e As ItemCheckEventArgs) Handles listSelectionPool.ItemCheck
        If selectionSyncing OrElse e.Index >= selectionPoolKeys.Length Then Return
        Dim key = selectionPoolKeys(e.Index)
        If e.NewValue = CheckState.Checked Then
            selectionExcludedPool.Remove(key)
        Else
            selectionExcludedPool.Add(key)
        End If
        SynchronizeSelectionScope()
    End Sub

    Private Shared Function CheckedCell(row As DataGridViewRow, col As Integer) As Boolean
        Return row.Cells(col).Value IsNot Nothing AndAlso CBool(row.Cells(col).Value)
    End Function

    Private Sub UpdateSelectionControls(sender As Object, e As Global.System.EventArgs) Handles ckModelSelection.CheckedChanged,
        cbSelectionCriterion.SelectedIndexChanged, ckSelectionCustomStart.CheckedChanged
        If gridSelection Is Nothing OrElse gridSelection.Columns.Count < 3 Then Return
        Dim enabled = ckModelSelection.Checked
        cbSelectionDirection.Enabled = enabled
        cbSelectionCriterion.Enabled = enabled
        ckSelectionCustomStart.Enabled = enabled
        ckSelectionTrace.Enabled = enabled
        numSelectionSteps.Enabled = enabled
        numSelectionBudget.Enabled = enabled
        gridSelection.Enabled = enabled AndAlso selectionScopeError Is Nothing
        grpSelectionCandidates.Enabled = enabled
        ckSelectionPairs.Enabled = enabled AndAlso Not ckSelectionTriples.Checked
        ckSelectionBlock.Enabled = enabled AndAlso cbSelectionDirection.SelectedIndex <> CInt(StepwiseDirection.Backward)
        numSelectionDegree.Enabled = enabled AndAlso ckSelectionPowers.Checked
        listSelectionPool.Enabled = enabled AndAlso (ckSelectionPairs.Checked OrElse ckSelectionPowers.Checked)
        gridSelection.Columns(2).ReadOnly = Not ckSelectionCustomStart.Checked
        Dim caption = CStr(cbSelectionCriterion.SelectedItem)
        numSelectionPenalty.Enabled = enabled AndAlso caption = "Custom penalty"
        numSelectionEntry.Enabled = enabled AndAlso caption = "Significance thresholds"
        numSelectionRemoval.Enabled = numSelectionEntry.Enabled
    End Sub

    Private Function CaptureSelectionOptions() As StepwiseOptions
        If Not ckModelSelection.Checked Then Return Nothing
        SynchronizeSelectionScope()
        If selectionScopeError IsNot Nothing Then Throw New ArgumentException(selectionScopeError)
        If cbSelectionCriterion.SelectedIndex < 0 Then Throw New ArgumentException("Choose a criterion available for the current model settings.")
        Dim rows = gridSelection.Rows.Cast(Of DataGridViewRow)().ToArray()
        Dim forced = rows.Where(Function(row) CheckedCell(row, 1)).Select(Function(row) CStr(row.Tag)).ToArray()
        Dim starting = If(ckSelectionCustomStart.Checked, rows.Where(Function(row) CheckedCell(row, 2)).
            Select(Function(row) CStr(row.Tag)).Union(forced, StringComparer.Ordinal).ToArray(), Nothing)
        Dim direction = CType(cbSelectionDirection.SelectedIndex, StepwiseDirection)
        Return New StepwiseOptions(direction, direction <> StepwiseDirection.Backward AndAlso ckSelectionBlock.Checked,
            selectionCriteria(cbSelectionCriterion.SelectedIndex),
            forced, starting, CDbl(numSelectionPenalty.Value), CDbl(numSelectionEntry.Value), CDbl(numSelectionRemoval.Value),
            CInt(numSelectionSteps.Value), CInt(numSelectionBudget.Value), ckSelectionTrace.Checked)
    End Function

    Private Function SelectionStamp() As String
        Dim selection = CaptureSelectionOptions()
        If selection Is Nothing Then Return String.Empty
        Dim numbers = {CInt(selection.Direction), CInt(selection.Criterion), selection.Penalty, selection.Entry, selection.Removal,
            selection.MaximumSteps, selection.FitBudget, If(selection.FullTrace, 1, 0), If(selection.BlockEntry, 1, 0)}
        Dim generation = selectionScope.Generation
        Dim scopeStamp = If(generation Is Nothing, String.Empty,
            String.Join(",", generation.Pairs, generation.Triples, generation.Powers, generation.Degree) &
            "/" & EncodeSelectionIds(selectionScope.Pool.Select(Function(effect) effect.Key)) &
            "/" & EncodeSelectionIds(selectionScope.Generated.Select(Function(effect) effect.Key)))
        If generation IsNot Nothing OrElse selection.BlockEntry Then
            scopeStamp &= "/" & ModelScopeStamp(selectionScope.Model)
            If CInt(Tag) = HelpTopic.ZeroInflatedPoissonRegression Then
                scopeStamp &= "/" & ModelScopeStamp(RegressionEffectModel.FromProjection(
                    lbSelectedEffectsListLogistic.Items.Cast(Of String)(), TermSpecsLogistic, ckInterceptLogistic.Checked))
            End If
        End If
        Return String.Join(",", numbers.Select(Function(value) value.ToString("R", Globalization.CultureInfo.InvariantCulture))) &
            "/" & EncodeSelectionIds(selection.Forced) &
            "/" & If(selection.Start Is Nothing, "default", EncodeSelectionIds(selection.Start)) & "/" & scopeStamp
    End Function

    Private Shared Function EncodeSelectionIds(ids As IEnumerable(Of String)) As String
        Return String.Concat(ids.Select(Function(key) key.Length.ToString(Globalization.CultureInfo.InvariantCulture) & ":" & key))
    End Function

    Private Shared Function ModelScopeStamp(scope As RegressionEffectModel) As String
        Return If(scope.IncludeIntercept, "1", "0") & EncodeSelectionIds(scope.Effects.SelectMany(Function(effect)
            Dim spec = effect.Spec
            Return {effect.Key, spec.Kind, spec.Scale.ToString(), spec.Degree.ToString(Globalization.CultureInfo.InvariantCulture),
                If(spec.ReferenceValue.HasValue, spec.ReferenceValue.GetValueOrDefault().ToString("R", Globalization.CultureInfo.InvariantCulture), String.Empty)}
        End Function))
    End Function

    Private Shared Function SelectedRaw(raw As Double(,), upperKeys As IReadOnlyList(Of String),
                                        selected As IReadOnlyList(Of String), specs As Dictionary(Of String, TermSpec)) As glmData
        Dim keys = RegressionDesignCore.GetRequiredRawVarKeys(selected, specs)
        Dim indices = keys.Select(Function(key) Enumerable.Range(0, upperKeys.Count).First(Function(i) upperKeys(i) = key) + 1).ToArray()
        Dim data(raw.GetLength(0) - 1, indices.Length) As Object
        For row As Integer = 0 To raw.GetLength(0) - 1
            data(row, 0) = raw(row, 0)
            For col As Integer = 0 To indices.Length - 1
                data(row, col + 1) = raw(row, indices(col))
            Next
        Next
        Return New glmData With {.FinalData = data, .nRows = raw.GetLength(0), .nCols = indices.Length + 1}
    End Function

    Private Function SelectNativeModel(raw As glmData, kind As RegressionAnalysisKind, settings As RegressionOptions,
                                       ByRef reduced As glmData, Optional lmOptions As LinearModelAnalysisOptions = Nothing,
                                       Optional zero As Double(,) = Nothing, Optional zeroNames As String() = Nothing) As RegressionSelection
        reduced = raw
        Dim options = CaptureSelectionOptions()
        If options Is Nothing Then Return Nothing
        Dim linear = kind = RegressionAnalysisKind.LinearModel
        RegressionSelectionPolicy.RejectStartingCoefficients((Not linear AndAlso Not String.IsNullOrWhiteSpace(tbInitValues.Text)) OrElse
            (kind = RegressionAnalysisKind.ZeroInflatedPoisson AndAlso Not String.IsNullOrWhiteSpace(tbInitValuesLogistic.Text)))
        Dim scope = selectionScope
        Dim upper = scope.Model
        Dim specs = upper.ToTermSpecs()
        Dim keys = RegressionDesignCore.GetRequiredRawVarKeys(upper.Effects.Select(Function(term) term.Key), specs)
        Dim data = raw.DataDbl
        Dim weights = If(raw.bWeights, raw.WeightData.ToArray(), Nothing)
        Dim offsets = If(raw.bOffset, raw.OffsetData.ToArray(), Nothing)
        Dim rows = raw.RowIds.ToArray()
        Dim role = GlmResponseRole.FamilyResponse
        If settings.Family = RegressionFamily.Binomial Then role = If(Enumerable.Range(0, rows.Length).All(
            Function(row) data(row, 0) = 0.0R OrElse data(row, 0) = 1.0R), GlmResponseRole.BinaryEvent, GlmResponseRole.Proportion)
        Dim fault = RegressionSelectionPolicy.Eligibility(RegressionSelectionHost.Windows, kind, settings, role,
            upper.IncludeIntercept, options, linear OrElse (settings.Family = RegressionFamily.Gaussian).GetValueOrDefault(),
            weights IsNot Nothing AndAlso weights.Any(Function(weight) weight <> 1.0R),
            lmOptions IsNot Nothing AndAlso lmOptions.Weighting.Method >= LinearModelWeightMethod.AbsoluteResidualSd,
            If(lmOptions Is Nothing, LinearModelCovariance.ModelBased, lmOptions.CoefficientCovariance))
        If fault IsNot Nothing Then Throw New ArgumentException(fault)
        If options.Criterion = StepwiseCriterion.Threshold AndAlso Not upper.IncludeIntercept AndAlso
            upper.Effects.Any(Function(effect) effect.Spec IsNot Nothing AndAlso effect.Spec.Scale = PredictorScale.Categorical) Then
            Throw New ArgumentException("Add an intercept or choose an information criterion. Nested tests with changing full factor coding have not been qualified.")
        End If

        Dim zeroIntercept = ckInterceptLogistic.Checked
        Dim responseKey = CStr(lbY.Items(0))
        Dim zeroOffsetName = raw.OffsetVarName
        Dim result As RegressionSelection
        TabControl1.Enabled = False
        Try
            Dim progress As Action(Of Integer) = Sub(attempts)
                lblProgress.Text = "Candidate fits " & attempts & " / " & options.FitBudget
                ProgressBar1.Value = Math.Min(99, CInt(100.0R * attempts / options.FitBudget))
                Application.DoEvents()
                CoreServices.Regression.ThrowIfCancellationRequested()
            End Sub
            Dim evaluate As Func(Of IReadOnlyList(Of String), RegressionFitEvaluation) = Function(ids)
                CoreServices.Regression.ThrowIfCancellationRequested()
                Dim candidate = SelectedRaw(data, keys, ids, specs)
                Dim expanded As Double(,) = Nothing, names As String() = Nothing
                If linear Then
                    Dim groups As Dictionary(Of String, Integer()) = Nothing
                    Dim powers As New List(Of LinearModelPolynomialColumn)
                    RegressionDesignCore.BuildExpandedLmDataMatrix(candidate, responseKey, ids, specs, upper.IncludeIntercept,
                        expanded, names, groups, Nothing, powers)
                    Return RegressionSelectionPolicy.EvaluateLinear(expanded, names, rows, upper.IncludeIntercept, weights, powers)
                End If
                RegressionDesignCore.BuildExpandedRegressionDataMatrix(candidate, responseKey, ids, specs, upper.IncludeIntercept, expanded, names)
                If kind = RegressionAnalysisKind.ZeroInflatedPoisson Then
                    Return RegressionSelectionPolicy.EvaluateZip(expanded, names, upper.IncludeIntercept, zero, zeroNames, zeroIntercept,
                        rows, offsets, zeroOffsetName, settings)
                End If
                Return RegressionSelectionPolicy.EvaluateGlm(expanded, names, rows, upper.IncludeIntercept, offsets, weights, settings, kind)
            End Function
            Dim candidateEvaluator = evaluate
            If options.BlockEntry OrElse scope.Generation IsNot Nothing Then
                Dim matrixKeys = {String.Empty}.Concat(keys).ToArray()
                Dim fixedWidth = If(zero Is Nothing, 0, zero.GetLength(1) - 1 + If(zeroIntercept, 1, 0))
                candidateEvaluator = Function(ids) RegressionSelectionPolicy.EvaluateCandidate(data, matrixKeys, ids, specs,
                    upper.IncludeIntercept, kind, settings, fixedWidth, Function() evaluate(ids))
            End If
            result = RegressionSelectionPolicy.Run(upper, options, candidateEvaluator, cancellation:=Nothing,
                progress:=progress, fixedComponent:=If(kind = RegressionAnalysisKind.ZeroInflatedPoisson,
                RegressionEffectModel.FromProjection(lbSelectedEffectsListLogistic.Items.Cast(Of String)(), TermSpecsLogistic, zeroIntercept), Nothing),
                settings:=settings, candidateScope:=scope)
            CoreServices.Regression.ThrowIfCancellationRequested()
        Finally
            TabControl1.Enabled = True
        End Try
        reduced = SelectedRaw(data, keys, result.Result.Path.Last().Terms, specs)
        Return result
    End Function

    Private Shared Sub AppendSelectionReport(report As List(Of ResultTable), selection As RegressionSelection, raw As glmData)
        If selection IsNot Nothing Then report.InsertRange(0, RegressionSelectionReport.Tables(selection,
            If(raw.CoreTable Is Nothing, 0, Math.Max(0, raw.CoreTable.RowCount - 1 - raw.nRows))))
    End Sub

    Private Sub ExpandSelectedGlm(raw As glmData, selection As RegressionSelection, ByRef expanded As Double(,), ByRef names As String())
        If selection Is Nothing Then
            BuildExpandedRegressionInputs(raw, expanded, names)
        Else
            RegressionDesignCore.BuildExpandedRegressionDataMatrix(raw, CStr(lbY.Items(0)),
                selection.Result.Path.Last().Terms, selection.Selected.ToTermSpecs(), selection.Selected.IncludeIntercept, expanded, names)
        End If
    End Sub
End Class
