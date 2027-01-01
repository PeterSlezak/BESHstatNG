Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public NotInheritable Class GammaGlmAnalysisOptions
    Inherits RegressionSpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional maximumIterations As Integer = 50,
                   Optional epsilon As Double = 0.000001R, Optional residuals As Boolean = False,
                   Optional covariance As Boolean = False, Optional iterationDetails As Boolean = False,
                   Optional initialValues As IEnumerable(Of Double) = Nothing,
                   Optional family As RegressionFamily = RegressionFamily.Gamma,
                   Optional link As RegressionLink = RegressionLink.Inverse)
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

Public NotInheritable Class GammaGlmFactor
    Friend Sub New(factor As SpreadsheetModelCategoricalColumn, referenceCode As Double?)
        ColumnName = factor.ColumnName
        Levels = Array.AsReadOnly(factor.Levels.OrderBy(Function(level) level.Code).ToArray())
        If referenceCode.HasValue Then Reference = Levels.Single(Function(level) level.Code = referenceCode.Value)
    End Sub

    Public ReadOnly Property ColumnName As String
    Public ReadOnly Property Levels As IReadOnlyList(Of SpreadsheetModelCategoryLevel)
    Public ReadOnly Property Reference As SpreadsheetModelCategoryLevel
End Class

Public NotInheritable Class PreparedGammaGlmInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput)
        Me.Model = model
        Factors = Array.AsReadOnly(model.CategoricalColumns.Select(
            Function(factor) New GammaGlmFactor(factor,
                model.CountDesign.GammaReferenceCodes(factor.SelectedColumn))).ToArray())
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property Factors As IReadOnlyList(Of GammaGlmFactor)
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

Public NotInheritable Class GammaGlmApplicationService
    Private Const MaximumCells As Long = 1000000

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, model As SpreadsheetModelParseOptions,
                                   Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedGammaGlmInput)
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        cancellation.ThrowIfCancellationRequested()
        If input IsNot Nothing AndAlso CLng(input.RowCount) * input.ColumnCount > MaximumCells Then
            Return Rejected("gamma-glm.input-budget", "selection", "Reduce the selected range to at most 1,000,000 cells.")
        End If
        If model.FormulaText IsNot Nothing AndAlso model.FormulaText.Length > 2048 Then
            Return Rejected("gamma-glm.formula-length", "options.formula", "Use at most 2,048 characters in the model formula.")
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
            .GammaGlmDesign = True, .WeightColumnIndex = weightColumn, .OffsetColumnIndex = offsetColumn,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        cancellation.ThrowIfCancellationRequested()
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedGammaGlmInput)(Nothing, parsed.Validation)
        Dim data = parsed.Data
        If Not model.SelectionScope AndAlso data.ObservationCount <= data.DesignColumnCount Then
            Return Rejected("gamma-glm.residual-df", "design",
                "Add complete observations or reduce the predictor design. The Gamma GLM needs more rows than the supplied response and predictor columns.")
        End If
        Dim weights = data.CountDesign.Weights
        Dim total As Double = If(weights Is Nothing, data.ObservationCount, weights.Sum())
        If Not RegressionRequestPolicy.Finite(total) OrElse total <= 0.0R Then
            Return Rejected("gamma-glm.weight-total", "weights", "Use finite prior weights with a positive total.")
        End If
        Return New SpreadsheetTypedParseResult(Of PreparedGammaGlmInput)(New PreparedGammaGlmInput(data), parsed.Validation)
    End Function

    Private Shared Function SelectionDesign(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions,
                                            cancellation As CancellationToken) As RegressionSelectionDesign
        RequireOptions(options)
        RegressionSelectionPolicy.RejectStartingCoefficients(options.InitialValues IsNot Nothing)
        If input?.Model?.CountDesign Is Nothing Then
            Throw Refusal("regression.payload.invalid", "design", "Prepare the upper-scope worksheet design before selecting terms.")
        End If
        Return New RegressionSelectionDesign(input.Model, RegressionAnalysisKind.GeneralizedLinearModel,
            New RegressionOptions With {.Family = options.Family, .Link = options.Link, .Alpha = options.Alpha,
                .MaximumIterations = options.MaximumIterations, .Epsilon = options.Epsilon}, cancellation)
    End Function

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As GammaGlmAnalysisOptions,
                                    cancellation As CancellationToken) As GammaGlmResult
        options = If(options, New GammaGlmAnalysisOptions())
        RequireOptions(options)
        Dim parsed = Prepare(input, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip, .SelectionScope = options.Selection IsNot Nothing},
                             cancellation:=cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As GammaGlmResult
        options = If(options, New GammaGlmAnalysisOptions())
        If options.Selection IsNot Nothing Then
            Dim search = SelectionDesign(input, options, cancellation)
            input = New PreparedGammaGlmInput(search.SelectModel(options.Selection, progress:=options.SelectionProgress))
        End If
        Dim link As Link = Nothing
        Dim request = Bind(input, options, cancellation, link)
        Dim prediction = RegressionPredictionDesign.Prepare(input.Model, options.Prediction, cancellation)
        Dim design = input.Model.CountDesign, starts = request.Primary.InitialValues
        Dim ids = request.Primary.RowIds
        Dim fit As New GLM(New Gamma(), link) With {.bHosmerLemeshow = False}
        fit.data(request.Primary.Data, ids, design.Offsets, design.Weights)
        fit.setVarNames(request.Primary.Names)
        RegressionRequestPolicy.ConfigureUdfGlmFit(fit, request.Options)
        If starts IsNot Nothing Then fit.startParams = starts
        Try
            fit.Fit(If(input.Model.IncludesIntercept, 1, 0), starts IsNot Nothing, New GlmCancellationProgress(cancellation))
            cancellation.ThrowIfCancellationRequested()
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                                   TypeOf ex Is InvalidOperationException OrElse ex.GetType() Is GetType(ApplicationException)
            cancellation.ThrowIfCancellationRequested()
            Return GammaGlmReport.Unavailable(input, options,
                "The Gamma fitter could not compute a finite model. Review the numeric scale, link and initial values.")
        End Try
        If input.Model.Selection IsNot Nothing Then RegressionSelectionPolicy.VerifyFinal(input.Model.Selection, fit.GetFitEvaluation())
        Return GammaGlmReport.Prepare(input, options, fit, link, ids, prediction)
    End Function

    Public Shared Function Validate(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Try
            options = If(options, New GammaGlmAnalysisOptions())
            If options.Selection IsNot Nothing Then
                Try
                    SelectionDesign(input, options, cancellation).Validate(options.Selection)
                Catch ex As ArgumentException When Not TypeOf ex Is SpreadsheetInputValidationException
                    Return RegressionPredictionDesign.Report("regression.selection.scope", ex.Message, "options.selection")
                End Try
                Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
            End If
            Dim link As Link = Nothing
            Bind(input, options, cancellation, link)
            RegressionPredictionDesign.Prepare(input.Model, options.Prediction, cancellation)
            Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Catch ex As SpreadsheetInputValidationException
            Return ex.Report
        End Try
    End Function

    Private Shared Function Bind(input As PreparedGammaGlmInput, options As GammaGlmAnalysisOptions,
                                 cancellation As CancellationToken, ByRef link As Link) As RegressionRequest
        RequireOptions(options)
        cancellation.ThrowIfCancellationRequested()
        Dim model = input?.Model, design = model?.CountDesign
        If design Is Nothing OrElse design.GammaReferenceCodes Is Nothing OrElse design.Effects.IncludeIntercept <> model.IncludesIntercept OrElse
           model.MatrixRank <> model.DesignColumnCount Then
            Throw Refusal("regression.payload.invalid", "design", "Validate the Gamma design again before running it.")
        End If
        Dim intercept = If(model.IncludesIntercept, 1, 0)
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
        Dim binding = GlmFamilyRegistry.Bind(GlmFamilyRegistry.GammaId, request)
        If binding.Fault IsNot Nothing Then
            Dim fault = binding.Fault
            Dim message = If(fault.Code = "regression.value.domain" AndAlso fault.FieldPath = "primary.response",
                GlmFamilyRegistry.GammaResponseDomainMessage(), GlmFamilyRegistry.FaultMessage(fault))
            Throw Refusal(fault.Code, fault.FieldPath, message)
        End If
        link = createLink(options.Link.ToString())
        If starts IsNot Nothing Then
            For row As Integer = 0 To y.Length - 1
                Dim eta = If(design.Offsets Is Nothing, 0.0R, design.Offsets(row))
                For col As Integer = 0 To starts.Length - 1
                    eta += x(row, col) * starts(col)
                Next
                Dim mean = LinkMean(link, eta)
                If Not RegressionRequestPolicy.Finite(mean) OrElse mean <= 0.0R Then
                    Dim source = model.SourceRows(row)
                    Dim denied As New SpreadsheetValidationIssue("gamma-glm.start-domain", SpreadsheetValidationSeverity.[Error],
                        "The starts and offset must produce a positive, finite Gamma mean within the fitter's numeric range.",
                        "options.initialValues", selectedRow:=source.SelectedRow, worksheetRow:=source.WorksheetRow)
                    Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({denied}))
                End If
            Next
        End If
        Return binding.Request
    End Function

    Friend Shared Function LinkMean(link As Link, eta As Double) As Double
        If Not RegressionRequestPolicy.Finite(eta) OrElse (TypeOf link Is Inverse AndAlso eta <= 0.0R) OrElse
           (TypeOf link Is Log AndAlso eta >= 700.0R) Then Return Double.NaN
        Dim mean = link.inverse(eta)
        Return If(RegressionRequestPolicy.Finite(mean) AndAlso mean > 0.0R, mean, Double.NaN)
    End Function

    Private Shared Sub RequireOptions(options As GammaGlmAnalysisOptions)
        If Not [Enum].IsDefined(GetType(RegressionFamily), options.Family) Then
            Throw Refusal("regression.family.unknown", "options.family", "Choose a recognized Gamma family.")
        End If
        If options.Family <> RegressionFamily.Gamma Then
            Throw Refusal("regression.payload.invalid", "options.family", "This workflow requires the Gamma family.")
        End If
        Dim issue = GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.GammaId, options.Link)
        If issue IsNot Nothing Then Throw Refusal(issue.Code, issue.FieldPath, GlmFamilyRegistry.FaultMessage(issue))
        If options.MaximumIterations < 1 OrElse options.MaximumIterations > 10000 Then
            Throw Refusal("regression.value.domain", "options.maximumIterations", "Enter an iteration limit from 1 to 10,000.")
        End If
        If Not RegressionRequestPolicy.Finite(options.Alpha) OrElse options.Alpha <= 0.0R OrElse options.Alpha >= 1.0R OrElse
           1.0R - options.Alpha / 2.0R = 1.0R Then
            Throw Refusal("regression.value.domain", "options.alpha", "Enter an alpha strictly between 0 and 1 that gives finite confidence limits.")
        End If
        If Not RegressionRequestPolicy.Finite(options.Epsilon) OrElse options.Epsilon <= 0.0R Then
            Throw Refusal("regression.value.domain", "options.epsilon", "Enter a finite positive convergence tolerance.")
        End If
    End Sub

    Private Shared Function Rejected(code As String, path As String, message As String) As SpreadsheetTypedParseResult(Of PreparedGammaGlmInput)
        Return New SpreadsheetTypedParseResult(Of PreparedGammaGlmInput)(Nothing, FaultReport(code, path, message))
    End Function

    Private Shared Function Refusal(code As String, path As String, message As String) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(FaultReport(code, path, message))
    End Function

    Private Shared Function FaultReport(code As String, path As String, message As String) As SpreadsheetValidationReport
        Return New SpreadsheetValidationReport({New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.[Error], message, path)})
    End Function
End Class
