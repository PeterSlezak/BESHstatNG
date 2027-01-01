Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

''' <summary>Re-expands authored terms over the single compiled upper-scope sample.</summary>
Friend NotInheritable Class RegressionSelectionDesign
    Private ReadOnly model As SpreadsheetModelInput
    Private ReadOnly raw As Double(,)
    Private ReadOnly response As List(Of Double)
    Private ReadOnly keys As List(Of String)
    Private ReadOnly names As List(Of String)
    Private ReadOnly rows As Integer()
    Private ReadOnly upper As RegressionEffectModel
    Private ReadOnly config As SpreadsheetModelParseOptions
    Private ReadOnly settings As RegressionOptions
    Private ReadOnly kind As RegressionAnalysisKind
    Private ReadOnly weights As Double()
    Private ReadOnly cancellation As CancellationToken

    Friend Sub New(model As SpreadsheetModelInput, kind As RegressionAnalysisKind, settings As RegressionOptions,
                   cancellation As CancellationToken, Optional weights As Double() = Nothing)
        Me.model = model
        Me.kind = kind
        Me.settings = settings
        Me.cancellation = cancellation
        raw = model.RawPredictorMatrix
        response = model.Response.ToList()
        keys = model.StepwiseKeys.ToList()
        names = model.RawPredictorNames.ToList()
        rows = model.SourceRows.Select(AddressOf RegressionDiagnosticOutput.SourceRow).ToArray()
        upper = If(model.CandidateScope?.Model, If(model.LinearDesign?.Effects, model.CountDesign?.Effects))
        Me.weights = If(weights, model.CountDesign?.Weights)
        config = New SpreadsheetModelParseOptions With {.IncludeIntercept = model.IncludesIntercept, .SelectionScope = True,
            .MaximumExpandedColumns = model.SelectionColumnLimit.GetValueOrDefault(If(model.IncludesIntercept, Math.Max(1, model.DesignColumnCount), 2048)),
            .BinomialGlmDesign = (settings.Family = RegressionFamily.Binomial).GetValueOrDefault(),
            .GammaGlmDesign = (settings.Family = RegressionFamily.Gamma).GetValueOrDefault()}
    End Sub

    Friend Sub Validate(options As StepwiseOptions, Optional covariance As LinearModelCovariance = LinearModelCovariance.ModelBased,
                        Optional zero As SpreadsheetModelInput = Nothing)
        cancellation.ThrowIfCancellationRequested()
        Dim linear = kind = RegressionAnalysisKind.LinearModel
        Dim nonunit = weights IsNot Nothing AndAlso weights.Any(Function(weight) weight <> 1.0R)
        Dim role = If(settings.Family = RegressionFamily.Binomial, GlmResponseRole.BinaryEvent, GlmResponseRole.FamilyResponse)
        Dim fault = RegressionSelectionPolicy.Eligibility(RegressionSelectionHost.Office, kind, settings, role,
            model.IncludesIntercept, options, linear OrElse (settings.Family = RegressionFamily.Gaussian).GetValueOrDefault(), nonunit, covariance:=covariance)
        If fault IsNot Nothing Then Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report(
            "regression.selection.unsupported", fault, "options.selection"))
        If options.Criterion = StepwiseCriterion.Threshold AndAlso Not model.IncludesIntercept AndAlso model.CategoricalColumns.Count > 0 Then
            Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("regression.selection.nesting",
                "Add an intercept or choose an information criterion. Nested tests with changing full factor coding have not been qualified.",
                "options.selection"))
        End If
        If role = GlmResponseRole.BinaryEvent AndAlso response.Any(Function(value) value <> 0.0R AndAlso value <> 1.0R) Then
            Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("regression.selection.binary",
                "Stepwise selection requires individual binary observations coded 0 or 1.", "response"))
        End If
        If (linear OrElse settings.Family = RegressionFamily.Gaussian) AndAlso
            weights IsNot Nothing AndAlso weights.Any(Function(weight) Not NumericGuards.IsFinite(weight) OrElse weight <= 0.0R) Then
            Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report(
                "regression.selection.weights", "Supply positive finite fixed precision weights.", "weights"))
        End If
        Dim start = RegressionSelectionPolicy.InitialTerms(upper, options)
        If zero IsNot Nothing Then
            If Not model.IncludesIntercept OrElse Not zero.IncludesIntercept Then
                Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report(
                    "regression.selection.zip.intercept", "Include an intercept in both ZIP components.", "options.selection"))
            End If
            If Not rows.SequenceEqual(zero.SourceRows.Select(AddressOf RegressionDiagnosticOutput.SourceRow)) OrElse
                Not response.SequenceEqual(zero.Response) Then
                Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report(
                    "regression.selection.zip.rows", "Use identical ordered ZIP responses and source rows.", "response"))
            End If
        End If
        ValidateCandidateSize(start, zero)
    End Sub

    Private Sub ValidateCandidateSize(ids As IEnumerable(Of String), zero As SpreadsheetModelInput)
        If zero Is Nothing AndAlso kind <> RegressionAnalysisKind.NegativeBinomial2 AndAlso model.CandidateScope Is Nothing Then Return
        Dim spec = MakeSpec(ids)
        Dim width = RegressionDesignCore.CountGlmParameters(raw, keys, spec.EffectItems, spec.TermSpecs,
            model.IncludesIntercept, config.MaximumExpandedColumns)
        If model.CandidateScope IsNot Nothing Then RegressionSelectionPolicy.CheckExpandedCandidateSize(rows.Length, width)
        If zero IsNot Nothing Then
            ZeroInflatedPoissonApplicationService.RequireWorkspace(rows.Length, width, zero.DesignColumnCount,
                settings.MaximumIterations, settings.EmIterations)
        ElseIf kind = RegressionAnalysisKind.NegativeBinomial2 Then
            NegativeBinomial2ApplicationService.RequireDimensions(rows.Length, width, settings.MaximumIterations)
        End If
    End Sub

    Friend Function SelectModel(options As StepwiseOptions, Optional covariance As LinearModelCovariance = LinearModelCovariance.ModelBased,
                                Optional zero As SpreadsheetModelInput = Nothing,
                                Optional progress As Action(Of Integer) = Nothing) As SpreadsheetModelInput
        Validate(options, covariance, zero)
        Dim chosen As RegressionSelection
        Using scope = CoreServices.Regression.UseRequestCancellation(cancellation)
            chosen = RegressionSelectionPolicy.Run(upper, options, Function(ids) Evaluate(ids, zero), cancellation, progress,
                zero?.CountDesign.Effects, settings, model.CandidateScope)
        End Using
        Dim selected = chosen.Selected
        Dim selectedIds = selected.Effects.Select(Function(term) term.Key).ToArray()
        ValidateCandidateSize(selectedIds, zero)
        Dim lm As LinearModelDesign = Nothing, glm As GlmModelDesign = Nothing
        Dim built = Expand(selectedIds, lm, glm)
        Dim intercept = If(model.IncludesIntercept, 1, 0)
        Dim width = built.ExpandedPredictorNames.Length
        Dim matrix(response.Count - 1, width + intercept - 1) As Double
        For row As Integer = 0 To response.Count - 1
            If intercept = 1 Then matrix(row, 0) = 1.0R
            For col As Integer = 0 To width - 1
                matrix(row, col + intercept) = built.ExpandedPredictorMatrix(row, col)
            Next
        Next
        Dim formula = RegressionSelectionReport.Formula(selected)
        Dim predictors = If(model.IncludesIntercept, model.PredictorNames.Take(1).Concat(built.ExpandedPredictorNames), built.ExpandedPredictorNames)
        Dim finalModel As New SpreadsheetModelInput(model.ResponseName, response.ToArray(), raw, matrix, predictors, names,
            built.RequiredRawPredictorNames, model.SourceRows, model.CategoricalColumns.Where(
                Function(factor) built.RequiredRawPredictorNames.Contains(factor.ColumnName, StringComparer.Ordinal)),
            formula, formula, model.IncludesIntercept, width + intercept,
            model.WorkbookId, model.WorksheetId, model.SelectionRevision)
        finalModel.StepwiseSelection = chosen
        finalModel.StepwiseKeys = keys.ToArray()
        finalModel.LinearDesign = lm
        finalModel.CountDesign = glm
        finalModel.PredictionDesign = model.PredictionDesign.ForEffects(selected)
        Return finalModel
    End Function

    Private Function Evaluate(ids As IReadOnlyList(Of String), zero As SpreadsheetModelInput) As RegressionFitEvaluation
        Return RegressionSelectionPolicy.TryFit(rows.Length, Function()
            ValidateCandidateSize(ids, zero)
            Dim linear As LinearModelDesign = Nothing, glm As GlmModelDesign = Nothing
            Dim design = Expand(ids, linear, glm)
            Dim width = design.ExpandedPredictorNames.Length + If(model.IncludesIntercept, 1, 0)
            If kind = RegressionAnalysisKind.NegativeBinomial2 Then
                NegativeBinomial2ApplicationService.RequireDimensions(rows.Length, width, settings.MaximumIterations)
            End If
            Dim matrix = RegressionMatrix(response, design.ExpandedPredictorMatrix)
            Dim columns = {model.ResponseName}.Concat(design.ExpandedPredictorNames).ToArray()
            If linear IsNot Nothing Then
                Return RegressionSelectionPolicy.EvaluateLinear(matrix, columns, rows, model.IncludesIntercept, weights, linear.PolynomialColumns)
            End If
            If zero IsNot Nothing Then Return EvaluateZip(matrix, columns, zero)
            Return RegressionSelectionPolicy.EvaluateGlm(matrix, columns, rows, model.IncludesIntercept, glm.Offsets, weights, settings, kind)
        End Function)
    End Function

    Private Function Expand(ids As IEnumerable(Of String), ByRef linear As LinearModelDesign, ByRef glm As GlmModelDesign) As RegressionFormulaMatrixBuildResult
        cancellation.ThrowIfCancellationRequested()
        Dim spec = MakeSpec(ids)
        Dim levels = model.CategoricalColumns.Where(Function(level) spec.RequiredRawVarKeys.Contains(
            "V" & level.SelectedColumn.ToString(Globalization.CultureInfo.InvariantCulture))).ToList()
        If kind = RegressionAnalysisKind.LinearModel Then
            linear = LinearModelDesign.Expand(raw, keys, names, response, model.ResponseName, spec, config,
                levels, If(model.LinearDesign.Weights?.ToList(), New List(Of Double)), model.LinearDesign.Omissions.ToList())
            Return linear.Expanded
        End If
        Dim source = model.CountDesign
        glm = GlmModelDesign.Expand(raw, keys, names, spec, model.IncludesIntercept, levels, config, source.WeightName,
            If(source.Weights?.ToList(), New List(Of Double)), source.OffsetName, If(source.Offsets?.ToList(), New List(Of Double)), source.Omissions.ToList())
        Return glm.Expanded
    End Function

    Private Function MakeSpec(ids As IEnumerable(Of String)) As RegressionFormulaDesignSpec
        Dim spec As New RegressionFormulaDesignSpec With {.EffectItems = ids.ToList(), .TermSpecs = upper.ToTermSpecs()}
        For index = 0 To spec.EffectItems.Count - 1
            spec.TermSpecs(spec.EffectItems(index)).Order = index
        Next
        spec.RequiredRawVarKeys = RegressionDesignCore.GetRequiredRawVarKeys(spec.EffectItems, spec.TermSpecs)
        Return spec
    End Function

    Private Shared Function RegressionMatrix(values As IReadOnlyList(Of Double), predictors As Double(,)) As Double(,)
        Dim matrix(values.Count - 1, predictors.GetLength(1)) As Double
        For row As Integer = 0 To values.Count - 1
            matrix(row, 0) = values(row)
            For col As Integer = 0 To predictors.GetLength(1) - 1
                matrix(row, col + 1) = predictors(row, col)
            Next
        Next
        Return matrix
    End Function

    Private Function EvaluateZip(data As Double(,), columns As String(), zero As SpreadsheetModelInput) As RegressionFitEvaluation
        Dim zeroRows = zero.SourceRows.Select(AddressOf RegressionDiagnosticOutput.SourceRow)
        If Not rows.SequenceEqual(zeroRows) Then Return RegressionFitEvaluation.Unavailable(rows.Length, "ZIP component rows differ.")
        Dim zeroPredictors = zero.CountDesign.Expanded
        Return RegressionSelectionPolicy.EvaluateZip(data, columns, model.IncludesIntercept,
            RegressionMatrix(zero.Response, zeroPredictors.ExpandedPredictorMatrix),
            {zero.ResponseName}.Concat(zeroPredictors.ExpandedPredictorNames).ToArray(), zero.IncludesIntercept,
            rows, model.CountDesign.Offsets, model.CountDesign.OffsetName, settings)
    End Function
End Class
