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
        Me.Alpha = alpha
        Me.SumOfSquares = sumsOfSquares
        Me.Residuals = residuals
        Me.Covariance = covariance
    End Sub

    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property SumOfSquares As LinearModelSumOfSquares
    Public ReadOnly Property Residuals As Boolean
    Public ReadOnly Property Covariance As Boolean
End Class

Public NotInheritable Class PreparedLinearModelInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput, weightName As String)
        Me.Model = model
        Me.WeightName = weightName
        Omissions = model.LinearDesign.Omissions
        TermNames = Array.AsReadOnly(model.LinearDesign.Groups.Keys.ToArray())
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property WeightName As String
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
                   Optional extraTables As IReadOnlyList(Of String) = Nothing)
        Me.Input = input
        Me.Options = options
        Me.Tables = tables.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
        Me.WriteBlockReason = writeBlockReason
        DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
        ExtraTableIds = If(extraTables, Array.Empty(Of String)())
    End Sub

    Public ReadOnly Property Input As PreparedLinearModelInput
    Public ReadOnly Property Options As LinearModelAnalysisOptions
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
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
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        cancellation.ThrowIfCancellationRequested()
        If model.FormulaText IsNot Nothing AndAlso model.FormulaText.Length > 2048 Then
            Return New SpreadsheetTypedParseResult(Of PreparedLinearModelInput)(Nothing,
                New SpreadsheetValidationReport({New SpreadsheetValidationIssue("linear-model.formula-limit",
                    SpreadsheetValidationSeverity.Error, "Use at most 2,048 characters in the model formula.", "options.formula")}))
        End If
        Dim predictors = model.PredictorColumnIndices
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
            .MinimumCompleteRows = Math.Max(2, model.MinimumCompleteRows), .RejectRankDeficiency = True,
            .UseLinearModelDesign = True, .WeightColumnIndex = weightColumn,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        cancellation.ThrowIfCancellationRequested()
        Dim issues = parsed.Validation.Issues.ToList()
        If parsed.Success AndAlso parsed.Data.ObservationCount <= parsed.Data.MatrixRank Then
            issues.Add(New SpreadsheetValidationIssue("linear-model.residual-df", SpreadsheetValidationSeverity.Error,
                "The model needs more complete observations than fitted columns. Reduce the design or add observations.", "design"))
        End If
        Dim validation = New SpreadsheetValidationReport(issues)
        If validation.HasErrors Then Return New SpreadsheetTypedParseResult(Of PreparedLinearModelInput)(Nothing, validation)
        Dim weightName As String = Nothing
        If weightColumn >= 0 Then
            weightName = RectangularCategoricalParsers.ParseDataFrame(input, New SpreadsheetDataFrameParseOptions With {
                .Header = config.Header}).Data.Columns(weightColumn).Name
        End If
        Return New SpreadsheetTypedParseResult(Of PreparedLinearModelInput)(New PreparedLinearModelInput(parsed.Data, weightName), validation)
    End Function

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As LinearModelAnalysisOptions,
                                    cancellation As CancellationToken) As LinearModelAnalysisResult
        Dim parsed = Prepare(input, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip},
                             cancellation:=cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedLinearModelInput, options As LinearModelAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As LinearModelAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        options = If(options, New LinearModelAnalysisOptions())
        If Not Finite(options.Alpha) OrElse options.Alpha <= 0 OrElse options.Alpha >= 1 OrElse
            Not [Enum].IsDefined(GetType(LinearModelSumOfSquares), options.SumOfSquares) Then
            Throw New ArgumentException("Choose a valid alpha and ANOVA type.")
        End If
        cancellation.ThrowIfCancellationRequested()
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
        fit.Data(data, component.Names, rowIds, linear.Weights, linear.PolynomialColumns)
        fit.SetPredictorCodingFootnotes(linear.Notes)
        Using scope = CoreServices.Regression.UseRequestCancellation(cancellation)
            fit.Fit(intent.IncludeIntercept, intent.TermGroups, intent.SumOfSquares)
        End Using
        cancellation.ThrowIfCancellationRequested()
        Dim nativeTables = fit.wrapResults()
        If options.SumOfSquares = LinearModelSumOfSquares.TypeII Then
            nativeTables.Insert(3, fit.MarginalTermAnova(linear.ContainingColumns))
        End If
        Dim report = LinearBinomialRegressionPolicy.Compose(intent, nativeTables, fit.Fitted,
            If(options.Residuals OrElse options.Diagnostics.Plots, fit.AllResiduals_toPrint, Nothing), actualFitAlpha:=fit.Alpha)
        Return LinearModelReport.Prepare(input, options, report, fit, prediction)
    End Function

    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class
