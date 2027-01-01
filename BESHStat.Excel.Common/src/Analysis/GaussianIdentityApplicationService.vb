Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public NotInheritable Class GaussianIdentityAnalysisOptions
    Inherits RegressionSpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional maximumIterations As Integer = 50,
                   Optional epsilon As Double = 0.000001R, Optional residuals As Boolean = False,
                   Optional covariance As Boolean = False, Optional iterationDetails As Boolean = False,
                   Optional initialValues As IEnumerable(Of Double) = Nothing,
                   Optional family As RegressionFamily = RegressionFamily.Gaussian,
                   Optional link As RegressionLink = RegressionLink.Identity)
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

Public NotInheritable Class PreparedGaussianIdentityInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput)
        Me.Model = model
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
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

Public NotInheritable Class GaussianIdentityApplicationService
    Private Const MaximumCells As Long = 1000000

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, model As SpreadsheetModelParseOptions,
                                   Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedGaussianIdentityInput)
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        cancellation.ThrowIfCancellationRequested()
        If input IsNot Nothing AndAlso CLng(input.RowCount) * input.ColumnCount > MaximumCells Then
            Return Rejected("gaussian-identity.input-budget", "selection", "Reduce the selected range to at most 1,000,000 cells.")
        End If
        If model.FormulaText IsNot Nothing AndAlso model.FormulaText.Length > 2048 Then
            Return Rejected("gaussian-identity.formula-length", "options.formula", "Use at most 2,048 characters in the model formula.")
        End If
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), model.Header) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetIncompleteObservationPolicy), model.Missing) Then
            Return Rejected("regression.payload.invalid", "options", "Choose a recognized header and incomplete-observation setting.")
        End If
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
            .AllowQuotedVariableNames = model.AllowQuotedVariableNames,
            .MaximumExpandedColumns = Math.Min(128, Math.Min(model.MaximumExpandedColumns,
                CInt(MaximumCells \ Math.Max(1, If(input?.RowCount, 1))))),
            .MinimumCompleteRows = Math.Max(2, model.MinimumCompleteRows), .RejectRankDeficiency = Not model.SelectionScope, .SelectionScope = model.SelectionScope,
            .SelectionPreparation = model.SelectionPreparation,
            .GaussianIdentityDesign = True, .WeightColumnIndex = weightColumn, .OffsetColumnIndex = offsetColumn,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        cancellation.ThrowIfCancellationRequested()
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedGaussianIdentityInput)(Nothing, parsed.Validation)
        Dim data = parsed.Data
        If Not model.SelectionScope AndAlso data.ObservationCount <= data.DesignColumnCount Then
            Return Rejected("gaussian-identity.residual-df", "design",
                "Add complete observations or reduce the predictor design. The Gaussian GLM needs more rows than the supplied response and predictor columns.")
        End If
        Dim adjusted = data.Response
        Dim offsets = data.CountDesign.Offsets
        Dim weights = data.CountDesign.Weights
        Dim total As Double = 0, objective As Double = 0
        For i As Integer = 0 To adjusted.Length - 1
            Dim weight = If(weights Is Nothing, 1.0R, weights(i))
            Dim value = adjusted(i) - If(offsets Is Nothing, 0.0R, offsets(i))
            total += weight
            If Not RegressionRequestPolicy.Finite(value) Then
                Return Rejected("gaussian-identity.data-scale", "offset", "Use a scale where the response minus the offset is finite.")
            End If
            If weight > 0.0R Then objective += weight * value * value
        Next
        If Not RegressionRequestPolicy.Finite(total) OrElse total <= 0.0R Then
            Return Rejected("gaussian-identity.weight-total", "weights", "Use finite prior weights with a positive total.")
        End If
        If Not RegressionRequestPolicy.Finite(objective) Then
            Return Rejected("gaussian-identity.data-scale", "rows", "Reduce the numeric scale of the adjusted response or prior weights.")
        End If
        Return New SpreadsheetTypedParseResult(Of PreparedGaussianIdentityInput)(New PreparedGaussianIdentityInput(data), parsed.Validation)
    End Function

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As GaussianIdentityAnalysisOptions,
                                    cancellation As CancellationToken) As GaussianIdentityResult
        options = If(options, New GaussianIdentityAnalysisOptions())
        RequireOptions(options)
        Dim parsed = Prepare(input, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip},
                             cancellation:=cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedGaussianIdentityInput, options As GaussianIdentityAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As GaussianIdentityResult
        options = If(options, New GaussianIdentityAnalysisOptions())
        RequireOptions(options)
        cancellation.ThrowIfCancellationRequested()
        If options.Selection IsNot Nothing Then
            RegressionSelectionPolicy.RejectStartingCoefficients(options.InitialValues IsNot Nothing)
            Dim search As New RegressionSelectionDesign(input.Model, RegressionAnalysisKind.GeneralizedLinearModel,
                New RegressionOptions With {.Family = options.Family, .Link = options.Link, .Alpha = options.Alpha,
                .MaximumIterations = options.MaximumIterations, .Epsilon = options.Epsilon}, cancellation)
            input = New PreparedGaussianIdentityInput(search.SelectModel(options.Selection, progress:=options.SelectionProgress))
        End If
        Dim model = input?.Model, design = model?.CountDesign
        If design Is Nothing OrElse design.Effects Is Nothing OrElse design.Effects.IncludeIntercept <> model.IncludesIntercept OrElse
           model.MatrixRank <> model.DesignColumnCount Then
            Throw Refusal("regression.payload.invalid", "design", "Validate the Gaussian design again before running it.")
        End If
        Dim intercept = If(model.IncludesIntercept, 1, 0)
        Dim prediction = RegressionPredictionDesign.Prepare(model, options.Prediction, cancellation)
        Dim y = model.Response, x = model.DesignMatrix
        Dim data(y.Length - 1, model.DesignColumnCount - intercept) As Double
        For row As Integer = 0 To y.Length - 1
            data(row, 0) = y(row)
            For col As Integer = intercept To model.DesignColumnCount - 1
                data(row, col - intercept + 1) = x(row, col)
            Next
        Next
        Dim ids = model.SourceRows.Select(Function(row) If(row.WorksheetRow > 0, row.WorksheetRow, row.SelectedRow)).ToArray()
        Dim names = {model.ResponseName}.Concat(model.PredictorNames.Skip(intercept)).ToArray()
        Dim keys = design.Effects.Effects.SelectMany(Function(effect) effect.Spec.BaseVarKeys).Distinct(StringComparer.Ordinal).ToArray()
        Dim starts = options.InitialValues?.ToArray()
        Dim component As New RegressionComponent(data, names, ids, design.Effects, keys, starts)
        Dim offset = If(design.Offsets Is Nothing, Nothing, New RegressionVector(design.OffsetName, design.Offsets, ids))
        Dim weights = If(design.Weights Is Nothing, Nothing, New RegressionVector(design.WeightName, design.Weights, ids))
        Dim request As New RegressionRequest(RegressionAnalysisKind.GeneralizedLinearModel, model.ResponseName, component,
            New RegressionOptions With {.Family = options.Family, .Link = options.Link, .Alpha = options.Alpha,
                .MaximumIterations = options.MaximumIterations, .Epsilon = options.Epsilon, .Covariance = options.Covariance,
                .IterationDetails = options.IterationDetails, .Residuals = options.Residuals OrElse options.Diagnostics.Requested}, offset, weights)
        Dim binding = GlmFamilyRegistry.Bind(GlmFamilyRegistry.GaussianId, request)
        If binding.Fault IsNot Nothing Then Throw Refusal(binding.Fault.Code, binding.Fault.FieldPath, GlmFamilyRegistry.FaultMessage(binding.Fault))

        Dim fit As New GLM(New Gaussian(), New Identity()) With {.bHosmerLemeshow = False}
        fit.data(data, ids, design.Offsets, design.Weights)
        fit.setVarNames(names)
        RegressionRequestPolicy.ConfigureUdfGlmFit(fit, binding.Request.Options)
        If starts IsNot Nothing Then fit.startParams = starts
        Try
            fit.Fit(intercept, starts IsNot Nothing, New GlmCancellationProgress(cancellation))
            cancellation.ThrowIfCancellationRequested()
            If input.Model.Selection IsNot Nothing Then RegressionSelectionPolicy.VerifyFinal(input.Model.Selection, fit.GetFitEvaluation())
            Return GaussianIdentityReport.Prepare(input, options, fit, ids, prediction)
        Catch ex As OperationCanceledException
            Throw
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                                   TypeOf ex Is InvalidOperationException OrElse ex.GetType() Is GetType(ApplicationException)
            cancellation.ThrowIfCancellationRequested()
            Return GaussianIdentityReport.Unavailable(input, options,
                "The Gaussian fit could not compute finite inference. Review the numeric scale and model design.")
        End Try
    End Function

    Private Shared Sub RequireOptions(options As GaussianIdentityAnalysisOptions)
        If Not [Enum].IsDefined(GetType(RegressionFamily), options.Family) Then
            Throw Refusal("regression.family.unknown", "options.family", "Choose a recognized Gaussian family.")
        End If
        If options.Family <> RegressionFamily.Gaussian Then
            Throw Refusal("regression.payload.invalid", "options.family", "This workflow requires the Gaussian family.")
        End If
        Dim issue = GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.GaussianId, options.Link)
        If issue IsNot Nothing Then Throw Refusal(issue.Code, issue.FieldPath, GlmFamilyRegistry.FaultMessage(issue))
        If options.MaximumIterations < 1 OrElse options.MaximumIterations > 10000 Then
            Throw Refusal("regression.value.domain", "options.maximumIterations", "Enter an iteration limit from 1 to 10,000.")
        End If
    End Sub

    Private Shared Function Rejected(code As String, path As String, message As String) As SpreadsheetTypedParseResult(Of PreparedGaussianIdentityInput)
        Return New SpreadsheetTypedParseResult(Of PreparedGaussianIdentityInput)(Nothing, FaultReport(code, path, message))
    End Function

    Private Shared Function Refusal(code As String, path As String, message As String) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(FaultReport(code, path, message))
    End Function

    Private Shared Function FaultReport(code As String, path As String, message As String) As SpreadsheetValidationReport
        Return New SpreadsheetValidationReport({New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.[Error], message, path)})
    End Function
End Class

Friend NotInheritable Class GlmCancellationProgress
    Implements IProgressReporter

    Private ReadOnly token As CancellationToken

    Friend Sub New(token As CancellationToken)
        Me.token = token
    End Sub

    Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
        token.ThrowIfCancellationRequested()
    End Sub
End Class
