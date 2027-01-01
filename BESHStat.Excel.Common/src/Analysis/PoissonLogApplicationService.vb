Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public NotInheritable Class PoissonLogAnalysisOptions
    Inherits RegressionSpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional maximumIterations As Integer = 50,
                   Optional epsilon As Double = 0.000001R, Optional residuals As Boolean = False,
                   Optional covariance As Boolean = False, Optional iterationDetails As Boolean = False,
                   Optional initialValues As IEnumerable(Of Double) = Nothing,
                   Optional family As RegressionFamily = RegressionFamily.Poisson, Optional link As RegressionLink = RegressionLink.Log)
        Me.Alpha = alpha
        Me.MaximumIterations = maximumIterations
        Me.Epsilon = epsilon
        Me.Residuals = residuals
        Me.Covariance = covariance
        Me.IterationDetails = iterationDetails
        Me.InitialValues = If(initialValues Is Nothing, Nothing, Array.AsReadOnly(initialValues.ToArray()))
        Me.Family = family
        Me.Link = link
    End Sub

    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property MaximumIterations As Integer
    Public ReadOnly Property Epsilon As Double
    Public ReadOnly Property Residuals As Boolean
    Public ReadOnly Property Covariance As Boolean
    Public ReadOnly Property IterationDetails As Boolean
    Public ReadOnly Property InitialValues As IReadOnlyList(Of Double)
    Public ReadOnly Property Family As RegressionFamily
    Public ReadOnly Property Link As RegressionLink
End Class

Public NotInheritable Class PreparedPoissonLogInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput, address As String)
        Me.Model = model
        Me.Address = address
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property Address As String
    Public ReadOnly Property Omissions As IReadOnlyList(Of LinearModelOmission)
        Get
            Return Model.CountDesign.Omissions
        End Get
    End Property
    Public ReadOnly Property ColumnEffects As IReadOnlyList(Of String)
        Get
            Return Model.CountDesign.ColumnEffects
        End Get
    End Property
    Public ReadOnly Property Weights As Double()
        Get
            Return If(Model.CountDesign.Weights Is Nothing, Nothing, DirectCast(Model.CountDesign.Weights.Clone(), Double()))
        End Get
    End Property
    Public ReadOnly Property Offsets As Double()
        Get
            Return If(Model.CountDesign.Offsets Is Nothing, Nothing, DirectCast(Model.CountDesign.Offsets.Clone(), Double()))
        End Get
    End Property
End Class

''' <summary>Completed, host-neutral model snapshot. Status is independent of worksheet write eligibility.</summary>
Public NotInheritable Class GeneralizedLinearModelResult
    Implements IRegressionDiagnosticResult
    Friend Const UnsafeWriteCode As String = "poisson-log.unsafe-write"

    Friend Sub New(input As PreparedPoissonLogInput, options As PoissonLogAnalysisOptions,
                   status As RegressionConvergence, coefficients As Double(), fitted As Double(), linearPredictor As Double(),
                   measures As Dictionary(Of String, Double), tables As List(Of OutputTableArtifact),
                   warnings As List(Of AnalysisWarning), writeBlockReason As String,
                   Optional plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing)
        Me.Input = input
        Me.Options = options
        Me.Status = status
        Me.Coefficients = Array.AsReadOnly(If(coefficients, Array.Empty(Of Double)()))
        Me.Fitted = Array.AsReadOnly(If(fitted, Array.Empty(Of Double)()))
        Me.LinearPredictor = Array.AsReadOnly(If(linearPredictor, Array.Empty(Of Double)()))
        Me.FitMeasures = New System.Collections.ObjectModel.ReadOnlyDictionary(Of String, Double)(measures)
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
        Me.WriteBlockReason = writeBlockReason
        DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
    End Sub

    Public ReadOnly Property Input As PreparedPoissonLogInput
    Public ReadOnly Property Options As PoissonLogAnalysisOptions
    Public ReadOnly Property Status As RegressionConvergence
    Public ReadOnly Property Coefficients As IReadOnlyList(Of Double)
    Public ReadOnly Property Fitted As IReadOnlyList(Of Double)
    Public ReadOnly Property LinearPredictor As IReadOnlyList(Of Double)
    Public ReadOnly Property FitMeasures As IReadOnlyDictionary(Of String, Double)
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
    Friend ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact) Implements IRegressionDiagnosticResult.DiagnosticPlots
    Public ReadOnly Property ObservationCount As Integer
        Get
            Return Input.Model.ObservationCount
        End Get
    End Property
    Public ReadOnly Property ResidualDegreesOfFreedom As Integer
        Get
            Return ObservationCount - Input.Model.DesignColumnCount
        End Get
    End Property
End Class

Public NotInheritable Class PoissonLogApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, model As SpreadsheetModelParseOptions,
                                   Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedPoissonLogInput)
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        cancellation.ThrowIfCancellationRequested()
        Dim predictors = model.PredictorColumnIndices
        If predictors Is Nothing AndAlso input IsNot Nothing Then
            predictors = Enumerable.Range(0, Math.Max(0, input.ColumnCount)).
                Where(Function(i) i <> model.ResponseColumnIndex AndAlso i <> weightColumn AndAlso i <> offsetColumn).ToArray()
        End If
        Dim config As New SpreadsheetModelParseOptions With {
            .Header = model.Header, .ResponseColumnIndex = model.ResponseColumnIndex, .PredictorColumnIndices = predictors,
            .CategoricalColumnIndices = model.CategoricalColumnIndices, .FormulaText = model.FormulaText,
            .IncludeIntercept = model.IncludeIntercept, .Missing = model.Missing, .IgnoreCategoryCase = model.IgnoreCategoryCase,
            .AllowRelativeColumnLetters = model.AllowRelativeColumnLetters, .AllowAbsoluteColumnLetters = model.AllowAbsoluteColumnLetters,
            .AllowQuotedVariableNames = model.AllowQuotedVariableNames, .MaximumExpandedColumns = Math.Min(128, model.MaximumExpandedColumns),
            .MinimumCompleteRows = Math.Max(2, model.MinimumCompleteRows), .RejectRankDeficiency = Not model.SelectionScope, .SelectionScope = model.SelectionScope,
            .SelectionPreparation = model.SelectionPreparation,
            .PoissonLogDesign = True, .WeightColumnIndex = weightColumn, .OffsetColumnIndex = offsetColumn,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
        Dim issues As New List(Of SpreadsheetValidationIssue)
        If config.FormulaText IsNot Nothing AndAlso config.FormulaText.Length > 2048 Then
            AddError(issues, "poisson-log.formula-length", "Use at most 2,048 characters in the model formula.", "options.formula")
            Return New SpreadsheetTypedParseResult(Of PreparedPoissonLogInput)(Nothing, New SpreadsheetValidationReport(issues))
        End If
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        cancellation.ThrowIfCancellationRequested()
        issues.AddRange(parsed.Validation.Issues)
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedPoissonLogInput)(Nothing, parsed.Validation)

        Dim fittedDesign = parsed.Data
        Dim design = fittedDesign.CountDesign
        Dim y = fittedDesign.Response
        Dim w = If(design.Weights, Enumerable.Repeat(1.0R, y.Length).ToArray())
        If Not model.SelectionScope AndAlso y.Length <= fittedDesign.DesignColumnCount Then
            AddError(issues, "poisson-log.residual-df", "Add complete observations or reduce the design. Core requires more rows than the expanded response and predictor columns.", "design")
        End If
        If Not LinearModelApplicationService.Finite(w.Sum()) OrElse Not LinearModelApplicationService.Finite(y.Zip(w, Function(response, weight) response * weight).Sum()) Then
            AddError(issues, "poisson-log.data-scale", "The response and weights exceed the available numeric scale.", "rows")
        ElseIf Not Enumerable.Range(0, y.Length).Any(Function(i) y(i) > 0.0R AndAlso w(i) > 0.0R) Then
            AddError(issues, "poisson-log.all-zero", "At least one positively weighted count must be greater than zero for this workflow.", "response")
        End If
        If design.Offsets IsNot Nothing AndAlso design.Offsets.Any(Function(o) Math.Exp(o) = 0 OrElse Double.IsInfinity(Math.Exp(o))) Then
            AddError(issues, "poisson-log.offset-scale", "The log offset is outside the numeric range supported by the native fit.", "offset")
        End If
        If Not model.SelectionScope AndAlso Not issues.Any(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error) Then
            Select Case GLM.QualifyLogCountDesign(fittedDesign.DesignMatrix, y, w, cancellation)
                Case LogCountFitStatus.Boundary
                    AddError(issues, "poisson-log.boundary", "A predictor direction affects only zero counts. Its finite Poisson estimate does not exist.", "design")
                Case LogCountFitStatus.Unresolved
                    AddError(issues, "poisson-log.unresolved", "The existence of a finite Poisson estimate could not be resolved. Check scale and predictors.", "design")
            End Select
        End If
        Dim report As New SpreadsheetValidationReport(issues)
        Return New SpreadsheetTypedParseResult(Of PreparedPoissonLogInput)(
            If(report.HasErrors, Nothing, New PreparedPoissonLogInput(fittedDesign, input.Address)), report)
    End Function

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As PoissonLogAnalysisOptions,
                                    cancellation As CancellationToken) As GeneralizedLinearModelResult
        options = If(options, New PoissonLogAnalysisOptions())
        RequirePoissonLog(options)
        Dim parsed = Prepare(input, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip, .SelectionScope = options.Selection IsNot Nothing},
                             cancellation:=cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedPoissonLogInput, options As PoissonLogAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As GeneralizedLinearModelResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        options = If(options, New PoissonLogAnalysisOptions())
        RequirePoissonLog(options)
        If options.MaximumIterations < 1 OrElse options.MaximumIterations > 10000 Then
            Throw New ArgumentException("Enter an iteration limit from 1 to 10,000.")
        End If
        cancellation.ThrowIfCancellationRequested()
        If options.Selection IsNot Nothing Then
            RegressionSelectionPolicy.RejectStartingCoefficients(options.InitialValues IsNot Nothing)
            Dim search As New RegressionSelectionDesign(input.Model, RegressionAnalysisKind.GeneralizedLinearModel,
                New RegressionOptions With {.Family = options.Family, .Link = options.Link, .Alpha = options.Alpha,
                .MaximumIterations = options.MaximumIterations, .Epsilon = options.Epsilon}, cancellation)
            input = New PreparedPoissonLogInput(search.SelectModel(options.Selection, progress:=options.SelectionProgress), input.Address)
        End If
        Dim model = input.Model, design = model?.CountDesign
        If design Is Nothing OrElse design.Effects Is Nothing OrElse design.Effects.IncludeIntercept <> model.IncludesIntercept Then
            Throw New ArgumentException("Prepare the Poisson/log design again before running the model.")
        End If
        Dim intercept As Integer = If(model.IncludesIntercept, 1, 0)
        Dim prediction = RegressionPredictionDesign.Prepare(model, options.Prediction, cancellation)
        Dim y = model.Response, x = model.DesignMatrix
        Dim data(y.Length - 1, model.DesignColumnCount - intercept) As Double
        For row As Integer = 0 To y.Length - 1
            data(row, 0) = y(row)
            For col As Integer = intercept To model.DesignColumnCount - 1
                data(row, col - intercept + 1) = x(row, col)
            Next
        Next
        Dim rowIds = model.SourceRows.Select(Function(row) If(row.WorksheetRow > 0, row.WorksheetRow, row.SelectedRow)).ToArray()
        Dim names = {model.ResponseName}.Concat(model.PredictorNames.Skip(intercept)).ToArray()
        Dim keys = design.Effects.Effects.SelectMany(Function(effect) effect.Spec.BaseVarKeys).Distinct(StringComparer.Ordinal).ToArray()
        Dim starts = options.InitialValues?.ToArray()
        Dim component As New RegressionComponent(data, names, rowIds, design.Effects, keys, starts)
        Dim offset = If(design.Offsets Is Nothing, Nothing, New RegressionVector(design.OffsetName, design.Offsets, rowIds))
        Dim weights = If(design.Weights Is Nothing, Nothing, New RegressionVector(design.WeightName, design.Weights, rowIds))
        Dim request As New RegressionRequest(RegressionAnalysisKind.GeneralizedLinearModel, model.ResponseName, component,
            New RegressionOptions With {.Family = options.Family, .Link = options.Link, .Alpha = options.Alpha,
                .MaximumIterations = options.MaximumIterations, .Epsilon = options.Epsilon, .Covariance = options.Covariance,
                .IterationDetails = options.IterationDetails, .Residuals = options.Residuals OrElse options.Diagnostics.Plots}, offset, weights)
        Dim binding = GlmFamilyRegistry.Bind(GlmFamilyRegistry.PoissonId, request)
        If binding.Fault IsNot Nothing Then Throw New ArgumentException(binding.Fault.Message)
        request = binding.Request

        Dim fit As New GLM(New Poisson(), New Log()) With {
            .bReturnCov = options.Covariance, .bComputeResiduals = options.Residuals OrElse options.Diagnostics.Plots,
            .bIterationDetails = options.IterationDetails, .bHosmerLemeshow = False}
        fit.data(data, rowIds, design.Offsets, design.Weights)
        fit.setVarNames(names)
        RegressionRequestPolicy.ConfigureUdfGlmFit(fit, request.Options)
        If starts IsNot Nothing Then fit.startParams = starts
        Try
            fit.Fit(intercept, starts IsNot Nothing, New GlmCancellationProgress(cancellation))
            cancellation.ThrowIfCancellationRequested()
            If input.Model.Selection IsNot Nothing Then RegressionSelectionPolicy.VerifyFinal(input.Model.Selection, fit.GetFitEvaluation())
            Return PoissonLogReport.Prepare(input, options, request, fit, prediction)
        Catch ex As OperationCanceledException
            Throw
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                                   TypeOf ex Is InvalidOperationException OrElse ex.GetType() Is GetType(ApplicationException)
            cancellation.ThrowIfCancellationRequested()
            Return PoissonLogReport.Unavailable(input, options,
                "The shared Poisson fit could not compute finite inference. Check scale, offsets and estimability.")
        End Try
    End Function

    Private Shared Sub RequirePoissonLog(options As PoissonLogAnalysisOptions)
        If options.Family <> RegressionFamily.Poisson OrElse
            GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.PoissonId, options.Link) IsNot Nothing Then
            Throw New ArgumentException("This workflow accepts only the Poisson family with a log link.")
        End If
    End Sub

    Private Shared Sub AddError(issues As List(Of SpreadsheetValidationIssue), code As String, message As String, field As String)
        issues.Add(New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, field))
    End Sub

End Class
