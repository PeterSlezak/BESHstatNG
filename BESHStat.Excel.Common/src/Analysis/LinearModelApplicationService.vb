Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public Enum LinearModelSumOfSquares
    TypeI = 1
    TypeII = 2
    TypeIII = 3
End Enum

Public NotInheritable Class LinearModelAnalysisOptions
    Inherits RegressionSpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional sumsOfSquares As LinearModelSumOfSquares = LinearModelSumOfSquares.TypeIII,
                   Optional residuals As Boolean = True, Optional covariance As Boolean = False)
        Me.New(alpha, sumsOfSquares, residuals, covariance, New LinearModelWeightOptions(),
               LinearModelCovariance.ModelBased, False)
    End Sub

    Public Sub New(alpha As Double, sumsOfSquares As LinearModelSumOfSquares, residuals As Boolean, covariance As Boolean,
                   weighting As LinearModelWeightOptions, coefficientCovariance As LinearModelCovariance, outputObservationWeights As Boolean)
        Me.Weighting = If(weighting, New LinearModelWeightOptions())
        Me.CoefficientCovariance = coefficientCovariance
        Me.OutputObservationWeights = outputObservationWeights
        Me.Alpha = alpha
        Me.SumOfSquares = sumsOfSquares
        Me.Residuals = residuals
        Me.Covariance = covariance
    End Sub

    Public ReadOnly Property Weighting As LinearModelWeightOptions
    Public ReadOnly Property CoefficientCovariance As LinearModelCovariance
    Public ReadOnly Property OutputObservationWeights As Boolean
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property SumOfSquares As LinearModelSumOfSquares
    Public ReadOnly Property Residuals As Boolean
    Public ReadOnly Property Covariance As Boolean
End Class

Public NotInheritable Class PreparedLinearModelInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput, weightName As String, weighting As LinearModelWeightOptions)
        Me.Model = model
        Me.WeightName = weightName
        Me.Weighting = weighting
        Omissions = model.LinearDesign.Omissions
        TermNames = Array.AsReadOnly(model.LinearDesign.Groups.Keys.ToArray())
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property WeightName As String
    Friend ReadOnly Property Weighting As LinearModelWeightOptions
    Public ReadOnly Property Omissions As IReadOnlyList(Of LinearModelOmission)
    Public ReadOnly Property TermNames As IReadOnlyList(Of String)
    Public Function TermColumns(name As String) As Integer()
        Return DirectCast(Model.LinearDesign.Groups(name).Clone(), Integer())
    End Function
End Class

Public NotInheritable Class LinearModelAnalysisResult
    Implements IRegressionDiagnosticResult
    Friend Const UnsafeWriteCode As String = "linear-model.unsafe-write"

    Friend Sub New(input As PreparedLinearModelInput, options As LinearModelAnalysisOptions,
                   tables As List(Of AnalysisTableArtifact), warnings As List(Of AnalysisWarning), writeBlockReason As String,
                   Optional plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing,
                   Optional extraTables As IReadOnlyList(Of String) = Nothing,
                   Optional observationWeights As LinearModelObservationWeights = Nothing)
        Me.Input = input
        Me.Options = options
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
        Me.WriteBlockReason = writeBlockReason
        DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
        ExtraTableIds = If(extraTables, Array.Empty(Of String)())
        Me.ObservationWeights = observationWeights
    End Sub

    Public ReadOnly Property Input As PreparedLinearModelInput
    Public ReadOnly Property Options As LinearModelAnalysisOptions
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
    Public ReadOnly Property ObservationWeights As LinearModelObservationWeights
    Friend ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact) Implements IRegressionDiagnosticResult.DiagnosticPlots
    Private ReadOnly Property ExtraTableIds As IReadOnlyList(Of String)

    Friend Function TableKey(index As Integer) As String
        Dim keys As New List(Of String) From {"coefficients", "fit", "overall-anova", "term-anova", "vif"}
        If Options.Covariance Then keys.Add("covariance")
        If Options.Residuals Then keys.Add("residuals")
        If Input.Omissions.Count > 0 Then keys.Add("omissions")
        If index >= keys.Count Then Return ExtraTableIds(index - keys.Count)
        Return "table-linear-model-" & keys(index)
    End Function
End Class

Public NotInheritable Class LinearModelApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, model As SpreadsheetModelParseOptions,
                                   Optional weightColumn As Integer = -1,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedLinearModelInput)
        Return Prepare(input, model, weightColumn, New LinearModelWeightOptions(), cancellation)
    End Function

    Public Shared Function Prepare(input As SpreadsheetRangeData, model As SpreadsheetModelParseOptions,
                                   weightColumn As Integer, weighting As LinearModelWeightOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedLinearModelInput)
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        cancellation.ThrowIfCancellationRequested()
        weighting = If(weighting, New LinearModelWeightOptions())
        Dim weightingFault = weighting.ValidationMessage(weightColumn)
        If weightingFault IsNot Nothing Then
            Return New SpreadsheetTypedParseResult(Of PreparedLinearModelInput)(Nothing,
                New SpreadsheetValidationReport({New SpreadsheetValidationIssue("linear-model.weighting-options",
                    SpreadsheetValidationSeverity.Error, weightingFault, "options.weighting")}))
        End If
        If model.FormulaText IsNot Nothing AndAlso model.FormulaText.Length > 2048 Then
            Return New SpreadsheetTypedParseResult(Of PreparedLinearModelInput)(Nothing,
                New SpreadsheetValidationReport({New SpreadsheetValidationIssue("linear-model.formula-limit",
                    SpreadsheetValidationSeverity.Error, "Use at most 2,048 characters in the model formula.", "options.formula")}))
        End If
        Dim predictors = model.PredictorColumnIndices
        If predictors Is Nothing AndAlso LinearModel.RequiresWeightPredictors(weighting.Method) Then
            Return New SpreadsheetTypedParseResult(Of PreparedLinearModelInput)(Nothing,
                New SpreadsheetValidationReport({New SpreadsheetValidationIssue("linear-model.mean-roles",
                    SpreadsheetValidationSeverity.Error, "Select the mean predictors separately from the weighting equation.", "options.predictors")}))
        End If
        If predictors Is Nothing AndAlso input IsNot Nothing Then
            predictors = Enumerable.Range(0, Math.Max(0, input.ColumnCount)).
                Where(Function(index) index <> model.ResponseColumnIndex AndAlso index <> weightColumn).ToArray()
        End If
        Dim config As New SpreadsheetModelParseOptions With {
            .Header = model.Header, .ResponseColumnIndex = model.ResponseColumnIndex, .PredictorColumnIndices = predictors,
            .CategoricalColumnIndices = model.CategoricalColumnIndices, .FormulaText = model.FormulaText,
            .IncludeIntercept = model.IncludeIntercept, .Missing = model.Missing, .IgnoreCategoryCase = model.IgnoreCategoryCase,
            .AllowRelativeColumnLetters = model.AllowRelativeColumnLetters, .AllowAbsoluteColumnLetters = model.AllowAbsoluteColumnLetters,
            .AllowQuotedVariableNames = model.AllowQuotedVariableNames, .MaximumExpandedColumns = Math.Min(128, model.MaximumExpandedColumns),
            .MinimumCompleteRows = Math.Max(2, model.MinimumCompleteRows), .RejectRankDeficiency = Not model.SelectionScope, .SelectionScope = model.SelectionScope,
            .SelectionPreparation = model.SelectionPreparation,
            .UseLinearModelDesign = True, .WeightColumnIndex = weightColumn,
            .LinearWeightPredictors = weighting.Predictors.ToArray(), .Cancellation = cancellation,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        cancellation.ThrowIfCancellationRequested()
        Dim issues = parsed.Validation.Issues.ToList()
        If parsed.Success AndAlso Not model.SelectionScope AndAlso parsed.Data.ObservationCount <= parsed.Data.MatrixRank Then
            issues.Add(New SpreadsheetValidationIssue("linear-model.residual-df", SpreadsheetValidationSeverity.Error,
                "The model needs more complete observations than fitted columns. Reduce the design or add observations.", "design"))
        End If
        If parsed.Success AndAlso parsed.Data.ObservationCount <= weighting.Predictors.Count + If(weighting.IncludeAuxiliaryIntercept, 1, 0) AndAlso
            weighting.Predictors.Count > 0 Then
            issues.Add(New SpreadsheetValidationIssue("linear-model.auxiliary-df", SpreadsheetValidationSeverity.Error,
                "The auxiliary equation needs more complete observations than fitted columns.", "options.weightingPredictors"))
        End If
        Dim validation = New SpreadsheetValidationReport(issues)
        If validation.HasErrors Then Return New SpreadsheetTypedParseResult(Of PreparedLinearModelInput)(Nothing, validation)
        Dim weightName As String = Nothing
        If weightColumn >= 0 Then
            weightName = RectangularCategoricalParsers.ParseDataFrame(input, New SpreadsheetDataFrameParseOptions With {
                .Header = config.Header, .DisambiguateDuplicateNames = True}, cancellation).Data.Columns(weightColumn).Name
        End If
        Return New SpreadsheetTypedParseResult(Of PreparedLinearModelInput)(New PreparedLinearModelInput(parsed.Data, weightName, weighting), validation)
    End Function

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As LinearModelAnalysisOptions,
                                    cancellation As CancellationToken) As LinearModelAnalysisResult
        Dim parsed = Prepare(input, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip,
                             .SelectionScope = options?.Selection IsNot Nothing},
                             -1, If(options?.Weighting, New LinearModelWeightOptions()), cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedLinearModelInput, options As LinearModelAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As LinearModelAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        options = If(options, New LinearModelAnalysisOptions())
        If Not Finite(options.Alpha) OrElse options.Alpha <= 0 OrElse options.Alpha >= 1 OrElse
            Not [Enum].IsDefined(GetType(LinearModelSumOfSquares), options.SumOfSquares) OrElse
            Not [Enum].IsDefined(GetType(LinearModelCovariance), options.CoefficientCovariance) Then
            Throw New ArgumentException("Choose a valid alpha and ANOVA type.")
        End If
        cancellation.ThrowIfCancellationRequested()
        Dim chosen = options.Weighting
        Dim weightFault = chosen.ValidationMessage(If(input.WeightName Is Nothing, -1, 0))
        If weightFault IsNot Nothing Then Throw New ArgumentException(weightFault)
        If Not input.Weighting.Predictors.SequenceEqual(chosen.Predictors) Then
            Throw New ArgumentException("Weighting predictor roles changed after input validation.")
        End If
        If options.Selection IsNot Nothing Then
            If chosen.Method >= LinearModelWeightMethod.AbsoluteResidualSd Then
                Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("regression.selection.weighting",
                    "Export the feasible WLS weights, then select them as supplied fixed precision weights. Comparisons are conditional on those weights and ignore their estimation uncertainty.",
                    "options.weighting"))
            End If
            Dim applied = input.Model.LinearDesign.Weights
            Dim search As New RegressionSelectionDesign(input.Model, RegressionAnalysisKind.LinearModel, New RegressionOptions(), cancellation, applied)
            input = New PreparedLinearModelInput(search.SelectModel(options.Selection, options.CoefficientCovariance, progress:=options.SelectionProgress), input.WeightName, chosen)
        End If
        Dim model = input.Model
        Dim prediction = RegressionPredictionDesign.Prepare(model, options.Prediction, cancellation)
        Dim linear = model.LinearDesign
        Dim y = model.Response
        Dim design = model.DesignMatrix
        Dim offset = If(model.IncludesIntercept, 1, 0)
        Dim data(y.Length - 1, model.DesignColumnCount - offset) As Double
        For row As Integer = 0 To y.Length - 1
            data(row, 0) = y(row)
            For col As Integer = offset To model.DesignColumnCount - 1
                data(row, col - offset + 1) = design(row, col)
            Next
        Next
        Dim rowIds = model.SourceRows.Select(Function(row) If(row.WorksheetRow > 0, row.WorksheetRow, row.SelectedRow)).ToArray()
        Dim component As New RegressionComponent(data, {model.ResponseName}.Concat(model.PredictorNames.Skip(offset)).ToArray(),
            rowIds, linear.Effects, linear.SourceKeys)
        Dim weights = If(linear.Weights Is Nothing, Nothing, New RegressionVector(input.WeightName, linear.Weights, rowIds))
        Dim fitOptions As New RegressionOptions With {.Alpha = options.Alpha, .Covariance = options.Covariance, .Residuals = options.Residuals}
        Dim request As New RegressionRequest(RegressionAnalysisKind.LinearModel, model.ResponseName, component, fitOptions, weights:=weights)
        Dim nativeType = If(options.SumOfSquares = LinearModelSumOfSquares.TypeII, CType(0, TermSumOfSquaresType),
            CType(options.SumOfSquares, TermSumOfSquaresType))
        Dim intent = LinearBinomialRegressionPolicy.Project(request, nativeType, linear.Groups, linear.Notes, LinearFitAlphaMode.Requested)
        If Not intent.Validation.IsValid Then Throw New ArgumentException(intent.Validation.Diagnostics.First(Function(issue) issue.Blocking).Message)
        Dim fit As New LinearModel
        LinearBinomialRegressionPolicy.ConfigureUdfFit(fit, fitOptions)
        fit.bComputeResiduals = options.Residuals OrElse options.Diagnostics.Plots
        fit.CoefficientCovariance = options.CoefficientCovariance
        fit.EnableCancellationCheckpoints = True
        fit.SetPredictorCodingFootnotes(linear.Notes)
        Dim weightFit As LinearModelWeightFit = Nothing
        Using scope = CoreServices.Regression.UseRequestCancellation(cancellation)
            Dim applied = linear.Weights
            If chosen.Method <> LinearModelWeightMethod.FromSelection OrElse chosen.Scaling <> LinearModelWeightScaling.MethodDefault OrElse
                options.CoefficientCovariance <> LinearModelCovariance.ModelBased OrElse options.OutputObservationWeights OrElse
                (linear.Weights IsNot Nothing AndAlso options.Diagnostics.Plots) Then
                weightFit = LinearModel.PrepareWeights(data, component.Names, rowIds, intent.IncludeIntercept,
                    linear.PolynomialColumns, applied, chosen.Method, chosen.Scaling,
                    model.LinearAuxiliary, model.LinearAuxiliaryNames, chosen.IncludeAuxiliaryIntercept)
                applied = If(weightFit.Method = LinearModelWeightMethod.Ordinary, Nothing, weightFit.AppliedWeights.ToArray())
            End If
            fit.Data(data, component.Names, rowIds, applied, linear.PolynomialColumns)
            Try
                fit.Fit(intent.IncludeIntercept, intent.TermGroups, intent.SumOfSquares)
            Catch ex As InvalidOperationException When weightFit IsNot Nothing
                Throw New ArgumentException(LinearModel.WeightMethodLabel(weightFit.Method) & " final fit: " & ex.Message, ex)
            End Try
        End Using
        cancellation.ThrowIfCancellationRequested()
        RegressionSelectionPolicy.VerifyFinal(model.Selection, fit.FitEvaluation)
        Dim nativeTables = fit.wrapResults()
        If options.SumOfSquares = LinearModelSumOfSquares.TypeII Then
            nativeTables.Insert(3, fit.MarginalTermAnova(linear.ContainingColumns))
        End If
        Dim report = LinearBinomialRegressionPolicy.Compose(intent, nativeTables, fit.Fitted,
            If(options.Residuals OrElse options.Diagnostics.Plots, fit.AllResiduals_toPrint, Nothing), actualFitAlpha:=fit.Alpha)
        Return LinearModelReport.Prepare(input, options, report, fit, prediction, weightFit)
    End Function

    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
