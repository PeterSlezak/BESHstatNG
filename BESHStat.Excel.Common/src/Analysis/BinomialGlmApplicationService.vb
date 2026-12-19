Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression

Public NotInheritable Class BinomialGlmAnalysisOptions
    Inherits RegressionSpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional maximumIterations As Integer = 50,
                   Optional epsilon As Double = 0.000001R, Optional residuals As Boolean = False,
                   Optional covariance As Boolean = False, Optional iterationDetails As Boolean = False,
                   Optional initialValues As IEnumerable(Of Double) = Nothing,
                   Optional family As RegressionFamily = RegressionFamily.Binomial,
                   Optional link As RegressionLink = RegressionLink.Logit,
                   Optional classification As Boolean = False, Optional threshold As Double? = Nothing,
                   Optional thresholdTable As Boolean = False, Optional calibration As Boolean = False,
                   Optional calibrationBins As Integer? = Nothing, Optional brier As Boolean = False,
                   Optional hosmerLemeshow As Boolean = False)
        Me.Alpha = alpha
        Me.MaximumIterations = maximumIterations
        Me.Epsilon = epsilon
        Me.Residuals = residuals
        Me.Covariance = covariance
        Me.IterationDetails = iterationDetails
        Me.InitialValues = If(initialValues Is Nothing, Nothing, Array.AsReadOnly(initialValues.ToArray()))
        Me.Family = family
        Me.Link = link
        Me.Classification = classification
        Me.Threshold = threshold
        Me.ThresholdTable = thresholdTable
        Me.Calibration = calibration
        Me.CalibrationBins = calibrationBins
        Me.Brier = brier
        Me.HosmerLemeshow = hosmerLemeshow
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
    Public ReadOnly Property Classification As Boolean
    Public ReadOnly Property Threshold As Double?
    Public ReadOnly Property ThresholdTable As Boolean
    Public ReadOnly Property Calibration As Boolean
    Public ReadOnly Property CalibrationBins As Integer?
    Public ReadOnly Property Brier As Boolean
    Public ReadOnly Property HosmerLemeshow As Boolean

    Friend Function ToRegressionOptions() As RegressionOptions
        Dim result As New RegressionOptions With {
            .Family = Family, .Link = Link, .Alpha = Alpha, .MaximumIterations = MaximumIterations,
            .Epsilon = Epsilon, .Covariance = Covariance, .IterationDetails = IterationDetails,
            .Residuals = Residuals OrElse Diagnostics.Requested
        }
        If Classification Then
            result.Classification = True
            If Threshold.HasValue Then result.Threshold = Threshold.Value
            If ThresholdTable Then result.ThresholdTable = True
            If Calibration Then result.Calibration = True
            If CalibrationBins.HasValue Then result.CalibrationBins = CalibrationBins.Value
            If Brier Then result.Brier = True
        End If
        Return result
    End Function
End Class

Public NotInheritable Class BinomialGlmFactor
    Friend Sub New(factor As SpreadsheetModelCategoricalColumn, referenceCode As Double?)
        ColumnName = factor.ColumnName
        SelectedColumn = factor.SelectedColumn
        Levels = Array.AsReadOnly(factor.Levels.OrderBy(Function(level) level.Code).ToArray())
        If referenceCode.HasValue Then Reference = Levels.Single(Function(level) level.Code = referenceCode.Value)
    End Sub

    Public ReadOnly Property ColumnName As String
    Public ReadOnly Property SelectedColumn As Integer
    Public ReadOnly Property Levels As IReadOnlyList(Of SpreadsheetModelCategoryLevel)
    Public ReadOnly Property Reference As SpreadsheetModelCategoryLevel
End Class

Public NotInheritable Class PreparedBinomialGlmInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput)
        Me.Model = model
        Factors = Array.AsReadOnly(model.CategoricalColumns.Select(
            Function(factor) New BinomialGlmFactor(factor,
                model.CountDesign.BinomialReferenceCodes(factor.SelectedColumn))).ToArray())
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property Factors As IReadOnlyList(Of BinomialGlmFactor)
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

Public NotInheritable Class BinomialGlmApplicationService
    Private Const MaximumCells As Long = 1000000

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, model As SpreadsheetModelParseOptions,
                                   Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedBinomialGlmInput)
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        cancellation.ThrowIfCancellationRequested()
        If input IsNot Nothing AndAlso CLng(input.RowCount) * input.ColumnCount > MaximumCells Then
            Return Rejected("binomial-glm.input-budget", "selection", "Reduce the selected range to at most 1,000,000 cells.")
        End If
        If model.FormulaText IsNot Nothing AndAlso model.FormulaText.Length > 2048 Then
            Return Rejected("binomial-glm.formula-length", "options.formula", "Use at most 2,048 characters in the model formula.")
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
            .MinimumCompleteRows = Math.Max(2, model.MinimumCompleteRows), .RejectRankDeficiency = True,
            .BinomialGlmDesign = True, .WeightColumnIndex = weightColumn, .OffsetColumnIndex = offsetColumn,
            .Cancellation = cancellation,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        cancellation.ThrowIfCancellationRequested()
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedBinomialGlmInput)(Nothing, parsed.Validation)
        Dim data = parsed.Data, weights = data.CountDesign.Weights, y = data.Response
        If data.ObservationCount <= data.DesignColumnCount + If(data.IncludesIntercept, 0, 1) OrElse
           (weights IsNot Nothing AndAlso weights.Count(Function(w) w > 0) <= data.DesignColumnCount) Then
            Return Rejected("binomial-glm.residual-df", "design",
                "Add complete positive-weight observations or reduce the predictor design. The Binomial fitter needs enough rows beyond the expanded design.")
        End If
        Dim weightTotal = If(weights Is Nothing, CDbl(y.Length), weights.Sum())
        If Not Finite(weightTotal) OrElse weightTotal <= 0.0R Then
            Return Rejected("binomial-glm.weight-total", "weights", "Use finite prior weights with a positive total.")
        End If
        If SeparatesInOneColumn(y, data.DesignMatrix, weights, data.IncludesIntercept, cancellation) Then
            Return Rejected("binomial-glm.separation", "design",
                "A design column separates the weighted outcomes. Ordinary maximum-likelihood coefficients are unavailable for this design.")
        End If
        Return New SpreadsheetTypedParseResult(Of PreparedBinomialGlmInput)(New PreparedBinomialGlmInput(data), parsed.Validation)
    End Function

    Public Shared Function ValidateOptions(options As BinomialGlmAnalysisOptions,
                                           Optional input As PreparedBinomialGlmInput = Nothing) As SpreadsheetValidationReport
        options = If(options, New BinomialGlmAnalysisOptions())
        If Not [Enum].IsDefined(GetType(RegressionFamily), options.Family) Then
            Return FaultReport("regression.family.unknown", "options.family", "Choose a recognized family.")
        End If
        If options.Family <> RegressionFamily.Binomial Then
            Return FaultReport("regression.payload.invalid", "options.family", "This workflow requires the Binomial family.")
        End If
        Dim fault = GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.BinomialId, options.Link)
        If fault IsNot Nothing Then Return FaultReport(fault.Code, fault.FieldPath, GlmFamilyRegistry.FaultMessage(fault))
        If Not Finite(options.Alpha) OrElse options.Alpha <= 0 OrElse options.Alpha >= 1 OrElse 1.0R - options.Alpha / 2.0R = 1.0R Then
            Return FaultReport("regression.value.domain", "options.alpha", "Enter an alpha strictly between 0 and 1 that gives finite confidence limits.")
        End If
        If Not Finite(options.Epsilon) OrElse options.Epsilon <= 0 Then
            Return FaultReport("regression.value.domain", "options.epsilon", "Enter a finite positive convergence tolerance.")
        End If
        If options.MaximumIterations < 1 OrElse options.MaximumIterations > 10000 Then
            Return FaultReport("regression.value.domain", "options.maximumIterations", "Enter an iteration limit from 1 to 10,000.")
        End If
        If options.InitialValues IsNot Nothing AndAlso (options.InitialValues.Any(Function(value) Not Finite(value)) OrElse
                (input IsNot Nothing AndAlso options.InitialValues.Count <> input.Model.DesignColumnCount)) Then
            Return FaultReport("regression.value.domain", "options.initialValues", "Supply one finite starting value for each expanded coefficient.")
        End If
        If options.Threshold.HasValue AndAlso (Not Finite(options.Threshold.Value) OrElse options.Threshold.Value < 0 OrElse options.Threshold.Value > 1) Then
            Return FaultReport("regression.value.domain", "options.threshold", "Enter a classification threshold from 0 to 1.")
        End If
        If Not options.Classification AndAlso (options.Threshold.HasValue OrElse options.ThresholdTable OrElse
            options.Calibration OrElse options.Brier OrElse options.CalibrationBins.HasValue) Then
            Return FaultReport("regression.options.forbidden", "options.classification", "Enable classification before choosing classification reports.")
        End If
        If options.CalibrationBins.HasValue AndAlso (Not options.Calibration OrElse options.CalibrationBins.Value < 2 OrElse options.CalibrationBins.Value > 100) Then
            Return FaultReport("regression.value.domain", "options.calibrationBins", "Enable calibration and enter 2 to 100 bins.")
        End If
        Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
    End Function

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As BinomialGlmAnalysisOptions,
                                    cancellation As CancellationToken) As BinomialGlmResult
        options = If(options, New BinomialGlmAnalysisOptions())
        Require(ValidateOptions(options))
        Dim parsed = Prepare(input, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip},
                             cancellation:=cancellation)
        Require(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As BinomialGlmResult
        options = If(options, New BinomialGlmAnalysisOptions())
        Dim request = Bind(input, options, cancellation)
        Dim prediction = RegressionPredictionDesign.Prepare(input.Model, options.Prediction, cancellation)
        Dim design = input.Model.CountDesign
        Dim intercept = If(input.Model.IncludesIntercept, 1, 0)
        Dim starts = request.Primary.InitialValues
        Dim ids = request.Primary.RowIds
        Dim link = createLink(options.Link.ToString())
        Dim nonunit = design.Weights IsNot Nothing AndAlso design.Weights.Any(Function(w) w <> 1.0R)
        Dim fit As New GLM(New Binomial(), link) With {
            .bHosmerLemeshow = options.HosmerLemeshow AndAlso options.Link = RegressionLink.Logit AndAlso Not nonunit
        }
        fit.data(request.Primary.Data, ids, design.Offsets, design.Weights)
        fit.setVarNames(request.Primary.Names)
        RegressionRequestPolicy.ConfigureUdfGlmFit(fit, request.Options)
        If starts IsNot Nothing Then fit.startParams = starts
        Try
            fit.Fit(intercept, starts IsNot Nothing, New GlmCancellationProgress(cancellation))
            cancellation.ThrowIfCancellationRequested()
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                                   TypeOf ex Is InvalidOperationException OrElse ex.GetType() Is GetType(ApplicationException)
            cancellation.ThrowIfCancellationRequested()
            Return BinomialGlmReport.Unavailable(input, options,
                "The Binomial fit could not compute finite estimates. Review the numeric scale and model design.")
        End Try
        Return BinomialGlmReport.Prepare(input, options, fit, link, ids, prediction, request.Options)
    End Function

    Public Shared Function Validate(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Try
            options = If(options, New BinomialGlmAnalysisOptions())
            Bind(input, options, cancellation)
            RegressionPredictionDesign.Prepare(input.Model, options.Prediction, cancellation)
            Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Catch ex As SpreadsheetInputValidationException
            Return ex.Report
        End Try
    End Function

    Private Shared Function Bind(input As PreparedBinomialGlmInput, options As BinomialGlmAnalysisOptions,
                                 cancellation As CancellationToken) As RegressionRequest
        Require(ValidateOptions(options, input))
        cancellation.ThrowIfCancellationRequested()
        Dim model = input?.Model, design = model?.CountDesign
        If design Is Nothing OrElse design.BinomialReferenceCodes Is Nothing OrElse
           design.Effects.IncludeIntercept <> model.IncludesIntercept OrElse model.MatrixRank <> model.DesignColumnCount Then
            Require(FaultReport("regression.payload.invalid", "design", "Validate the Binomial design again before running it."))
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
        Dim ids = model.SourceRows.Select(AddressOf RegressionDiagnosticOutput.SourceRow).ToArray()
        Dim names = {model.ResponseName}.Concat(model.PredictorNames.Skip(intercept)).ToArray()
        Dim keys = design.Effects.Effects.SelectMany(Function(effect) effect.Spec.BaseVarKeys).Distinct(StringComparer.Ordinal).ToArray()
        Dim starts = options.InitialValues?.ToArray()
        Dim component As New RegressionComponent(data, names, ids, design.Effects, keys, starts)
        Dim offset = If(design.Offsets Is Nothing, Nothing, New RegressionVector(design.OffsetName, design.Offsets, ids))
        Dim weights = If(design.Weights Is Nothing, Nothing, New RegressionVector(design.WeightName, design.Weights, ids))
        Dim request As New RegressionRequest(RegressionAnalysisKind.GeneralizedLinearModel, model.ResponseName, component,
            options.ToRegressionOptions(), offset, weights)
        Dim binding = GlmFamilyRegistry.Bind(GlmFamilyRegistry.BinomialId, request, GlmResponseRole.BinaryEvent)
        If binding.Fault IsNot Nothing Then Require(FaultReport(binding.Fault.Code, binding.Fault.FieldPath, GlmFamilyRegistry.FaultMessage(binding.Fault)))

        Return binding.Request
    End Function

    ' An exact one-column direction is enough to prove the likelihood has no finite optimum.
    ' The bounded check deliberately makes no claim about arbitrary combinations of columns.
    Private Shared Function SeparatesInOneColumn(y As Double(), x As Double(,), weights As Double(), intercept As Boolean,
                                                 token As CancellationToken) As Boolean
        For column As Integer = 0 To x.GetLength(1) - 1
            token.ThrowIfCancellationRequested()
            Dim eventMin = Double.PositiveInfinity, eventMax = Double.NegativeInfinity
            Dim otherMin = Double.PositiveInfinity, otherMax = Double.NegativeInfinity
            For row As Integer = 0 To y.Length - 1
                If weights IsNot Nothing AndAlso weights(row) = 0.0R Then Continue For
                Dim value = x(row, column)
                If y(row) = 1.0R Then
                    eventMin = Math.Min(eventMin, value)
                    eventMax = Math.Max(eventMax, value)
                Else
                    otherMin = Math.Min(otherMin, value)
                    otherMax = Math.Max(otherMax, value)
                End If
            Next
            If intercept Then
                If Double.IsInfinity(eventMin) OrElse Double.IsInfinity(otherMin) Then Return True
                If eventMin >= otherMax AndAlso eventMax > otherMin Then Return True
                If otherMin >= eventMax AndAlso otherMax > eventMin Then Return True
            Else
                If eventMin >= 0.0R AndAlso otherMax <= 0.0R AndAlso (eventMax > 0.0R OrElse otherMin < 0.0R) Then Return True
                If otherMin >= 0.0R AndAlso eventMax <= 0.0R AndAlso (otherMax > 0.0R OrElse eventMin < 0.0R) Then Return True
            End If
        Next
        Return False
    End Function

    Private Shared Sub Require(validation As SpreadsheetValidationReport)
        If validation.HasErrors Then Throw New SpreadsheetInputValidationException(validation)
    End Sub

    Private Shared Function Rejected(code As String, path As String, message As String) As SpreadsheetTypedParseResult(Of PreparedBinomialGlmInput)
        Return New SpreadsheetTypedParseResult(Of PreparedBinomialGlmInput)(Nothing, FaultReport(code, path, message))
    End Function

    Private Shared Function FaultReport(code As String, path As String, message As String) As SpreadsheetValidationReport
        Return New SpreadsheetValidationReport({New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.[Error], message, path)})
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return RegressionRequestPolicy.Finite(value)
    End Function
End Class
