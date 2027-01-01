Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public NotInheritable Class NegativeBinomial2AnalysisOptions
    Inherits RegressionSpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R, Optional maximumIterations As Integer = 50,
                   Optional epsilon As Double = 0.000001R, Optional residuals As Boolean = False,
                   Optional covariance As Boolean = False, Optional iterationDetails As Boolean = False,
                   Optional initialValues As IEnumerable(Of Double) = Nothing,
                   Optional family As RegressionFamily = RegressionFamily.NegativeBinomial,
                   Optional link As RegressionLink = RegressionLink.Log)
        Me.Alpha = alpha
        Me.MaximumIterations = maximumIterations
        Me.Epsilon = epsilon
        Me.Residuals = residuals
        Me.Covariance = covariance
        Me.IterationDetails = iterationDetails
        Me.InitialValues = If(initialValues Is Nothing, Nothing, Array.AsReadOnly(initialValues.Take(17).ToArray()))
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

Public NotInheritable Class PreparedNegativeBinomial2Input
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

Public NotInheritable Class NegativeBinomial2ApplicationService
    Private Const MaximumCells As Long = 1000000
    Private Const MaximumIterationWorkspaceBytes As Long = 8L * 1024L * 1024L

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, model As SpreadsheetModelParseOptions,
                                   Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedNegativeBinomial2Input)
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        cancellation.ThrowIfCancellationRequested()
        If input IsNot Nothing AndAlso CLng(input.RowCount) * input.ColumnCount > MaximumCells Then
            Return Rejected("negative-binomial-2.input-budget", "selection", "Reduce the selected range to at most 1,000,000 cells.")
        End If
        If model.FormulaText IsNot Nothing AndAlso model.FormulaText.Length > 2048 Then
            Return Rejected("negative-binomial-2.formula-length", "options.formula", "Use at most 2,048 characters in the model formula.")
        End If
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), model.Header) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetIncompleteObservationPolicy), model.Missing) Then
            Return Rejected("regression.payload.invalid", "options", "Choose a recognized header and incomplete-observation setting.")
        End If
        Dim cellPolicy = model.CellPolicy
        If cellPolicy IsNot Nothing AndAlso
           (Not [Enum].IsDefined(GetType(SpreadsheetMissingTextPolicy), cellPolicy.MissingText) OrElse
            Not [Enum].IsDefined(GetType(SpreadsheetErrorPolicy), cellPolicy.Errors) OrElse
            Not [Enum].IsDefined(GetType(SpreadsheetNumericTextPolicy), cellPolicy.NumericText)) Then
            Return Rejected("regression.payload.invalid", "options.cellPolicy", "Choose recognized cell parsing settings.")
        End If
        If input IsNot Nothing AndAlso
           (Not [Enum].IsDefined(GetType(SpreadsheetDateSystem), input.DateSystem) OrElse
            Not [Enum].IsDefined(GetType(SpreadsheetAddressDialect), input.AddressDialect)) Then
            Return Rejected("regression.payload.invalid", "selection", "Use a range with recognized spreadsheet metadata.")
        End If
        Dim config As New SpreadsheetModelParseOptions With {
            .Header = model.Header, .ResponseColumnIndex = model.ResponseColumnIndex, .PredictorColumnIndices = model.PredictorColumnIndices,
            .CategoricalColumnIndices = model.CategoricalColumnIndices, .FormulaText = model.FormulaText,
            .IncludeIntercept = model.IncludeIntercept, .Missing = model.Missing, .IgnoreCategoryCase = model.IgnoreCategoryCase,
            .AllowRelativeColumnLetters = model.AllowRelativeColumnLetters, .AllowAbsoluteColumnLetters = model.AllowAbsoluteColumnLetters,
            .AllowQuotedVariableNames = model.AllowQuotedVariableNames,
            .MaximumExpandedColumns = Math.Min(16, model.MaximumExpandedColumns),
            .MinimumCompleteRows = Math.Max(2, model.MinimumCompleteRows), .RejectRankDeficiency = Not model.SelectionScope, .SelectionScope = model.SelectionScope,
            .SelectionPreparation = model.SelectionPreparation,
            .NegativeBinomial2Design = True, .WeightColumnIndex = weightColumn, .OffsetColumnIndex = offsetColumn,
            .Cancellation = cancellation,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        cancellation.ThrowIfCancellationRequested()
        If Not parsed.Success Then
            Dim issues = parsed.Validation.Issues.Select(Function(issue) WithInputRole(issue, config))
            Return New SpreadsheetTypedParseResult(Of PreparedNegativeBinomial2Input)(Nothing, New SpreadsheetValidationReport(issues))
        End If
        Dim prepared As New PreparedNegativeBinomial2Input(parsed.Data)
        If model.SelectionScope Then Return New SpreadsheetTypedParseResult(Of PreparedNegativeBinomial2Input)(prepared, parsed.Validation)
        Dim validation = Validate(prepared, New NegativeBinomial2AnalysisOptions(), cancellation)
        Return If(validation.IsValid,
            New SpreadsheetTypedParseResult(Of PreparedNegativeBinomial2Input)(prepared, parsed.Validation),
            New SpreadsheetTypedParseResult(Of PreparedNegativeBinomial2Input)(Nothing, validation))
    End Function

    Private Shared Function WithInputRole(issue As SpreadsheetValidationIssue, config As SpreadsheetModelParseOptions) As SpreadsheetValidationIssue
        If issue.Code <> "cell.invalid-value" OrElse issue.SelectedColumn = 0 Then Return issue
        Dim selectedColumn = issue.SelectedColumn - 1
        Dim path As String = Nothing
        If selectedColumn = config.ResponseColumnIndex Then
            path = "response"
        ElseIf selectedColumn = config.WeightColumnIndex Then
            path = "weights"
        ElseIf selectedColumn = config.OffsetColumnIndex Then
            path = "offset"
        End If
        If path Is Nothing Then Return issue
        Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, path, issue.SelectedRow,
            issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn)
    End Function

    Public Shared Function Validate(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Try
            options = If(options, New NegativeBinomial2AnalysisOptions())
            If options.Selection IsNot Nothing Then
                Try
                    SelectionDesign(input, options, cancellation).Validate(options.Selection)
                Catch ex As ArgumentException When Not TypeOf ex Is SpreadsheetInputValidationException
                    Return RegressionPredictionDesign.Report("regression.selection.scope", ex.Message, "options.selection")
                End Try
                Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
            End If
            Bind(input, options, cancellation)
            RegressionPredictionDesign.Prepare(input.Model, options.Prediction, cancellation)
            Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Catch ex As SpreadsheetInputValidationException
            Return ex.Report
        End Try
    End Function

    Private Shared Function SelectionDesign(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions,
                                            cancellation As CancellationToken) As RegressionSelectionDesign
        RequireOptions(options)
        RegressionSelectionPolicy.RejectStartingCoefficients(options.InitialValues IsNot Nothing)
        If input?.Model?.CountDesign Is Nothing Then
            Throw Refusal("regression.payload.invalid", "design", "Prepare the upper-scope worksheet design before selecting terms.")
        End If
        If Not input.Model.Response.Any(Function(value) value > 0.0R) Then
            Throw Refusal("negative-binomial-2.no-positive-count", "response", "Include at least one positive count.")
        End If
        Return New RegressionSelectionDesign(input.Model, RegressionAnalysisKind.NegativeBinomial2,
            New RegressionOptions With {.Family = options.Family, .Link = options.Link, .Alpha = options.Alpha,
                .MaximumIterations = options.MaximumIterations, .Epsilon = options.Epsilon}, cancellation)
    End Function

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As NegativeBinomial2AnalysisOptions,
                                    cancellation As CancellationToken) As NegativeBinomial2Result
        options = If(options, New NegativeBinomial2AnalysisOptions())
        RequireOptions(options)
        Dim parsed = Prepare(input, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip, .SelectionScope = options.Selection IsNot Nothing},
                             cancellation:=cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As NegativeBinomial2Result
        options = If(options, New NegativeBinomial2AnalysisOptions())
        If options.Selection IsNot Nothing Then
            Dim search = SelectionDesign(input, options, cancellation)
            input = New PreparedNegativeBinomial2Input(search.SelectModel(options.Selection, progress:=options.SelectionProgress))
        End If
        Dim request = Bind(input, options, cancellation)
        Dim prediction = RegressionPredictionDesign.Prepare(input.Model, options.Prediction, cancellation)
        Dim offset = request.Offset?.Values, weights = request.Weights?.Values, ids = request.Primary.RowIds
        Dim fit As New GLM_NB(New Log()) With {.bHosmerLemeshow = False}
        fit.data(request.Primary.Data, ids, offset, weights)
        fit.setVarNames(request.Primary.Names)
        RegressionRequestPolicy.ConfigureUdfGlmFit(fit, request.Options)
        Dim starts = request.Primary.InitialValues
        If starts IsNot Nothing Then fit.startParams = starts
        Dim progress As New NegativeBinomial2Progress(cancellation)
        Using CoreServices.Regression.UseRequestCancellation(cancellation)
            cancellation.ThrowIfCancellationRequested()
            CoreServices.Logger.Debug("NB2 Office fit started.")
            Try
                fit.Fit(If(input.Model.IncludesIntercept, 1, 0), starts IsNot Nothing, progress)
            Catch ex As OperationCanceledException
                Throw
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                                       TypeOf ex Is InvalidOperationException OrElse ex.GetType() Is GetType(ApplicationException)
                cancellation.ThrowIfCancellationRequested()
                Return NegativeBinomial2Report.Unavailable(input, options, fit.FitAvailabilityCandidate, progress.Evaluations)
            Finally
                CoreServices.Logger.Debug("NB2 Office fit finished.")
            End Try
            cancellation.ThrowIfCancellationRequested()
            If input.Model.Selection IsNot Nothing Then RegressionSelectionPolicy.VerifyFinal(input.Model.Selection, fit.GetSelectionEvaluation())
            Dim result = NegativeBinomial2Report.Prepare(input, options, fit, ids, prediction)
            cancellation.ThrowIfCancellationRequested()
            Return result
        End Using
    End Function

    Private Shared Function Bind(input As PreparedNegativeBinomial2Input, options As NegativeBinomial2AnalysisOptions,
                                 cancellation As CancellationToken) As RegressionRequest
        cancellation.ThrowIfCancellationRequested()
        RequireOptions(options)
        Dim model = input?.Model, design = model?.CountDesign
        If design Is Nothing OrElse design.Effects Is Nothing OrElse design.Effects.IncludeIntercept <> model.IncludesIntercept OrElse
           model.MatrixRank <> model.DesignColumnCount Then
            Throw Refusal("regression.payload.invalid", "design", "Validate the NB2 design again before running it.")
        End If
        Dim n = model.ObservationCount, p = model.DesignColumnCount
        RequireDimensions(n, p, options.MaximumIterations)
        If (design.Offsets IsNot Nothing AndAlso design.Offsets.Length <> n) OrElse
           (design.Weights IsNot Nothing AndAlso design.Weights.Length <> n) Then
            Throw Refusal("regression.payload.invalid", "design", "Match each offset and prior weight to its response row.")
        End If
        Dim intercept = If(model.IncludesIntercept, 1, 0)
        Dim y = model.Response, x = model.DesignMatrix
        Dim data(n - 1, p - intercept) As Double
        Dim positiveCount = False
        For row As Integer = 0 To n - 1
            cancellation.ThrowIfCancellationRequested()
            data(row, 0) = y(row)
            positiveCount = positiveCount OrElse (y(row) > 0.0R AndAlso (design.Weights Is Nothing OrElse design.Weights(row) > 0.0R))
            For col As Integer = intercept To p - 1
                data(row, col - intercept + 1) = x(row, col)
            Next
        Next
        Dim ids = model.SourceRows.Select(AddressOf RegressionDiagnosticOutput.SourceRow).ToArray()
        Dim names = {model.ResponseName}.Concat(model.PredictorNames.Skip(intercept)).ToArray()
        Dim keys = design.Effects.Effects.SelectMany(Function(effect) effect.Spec.BaseVarKeys).Distinct(StringComparer.Ordinal).ToArray()
        Dim component As New RegressionComponent(data, names, ids, design.Effects, keys, options.InitialValues?.ToArray())
        Dim offset = If(design.Offsets Is Nothing, Nothing, New RegressionVector(design.OffsetName, design.Offsets, ids))
        Dim weights = If(design.Weights Is Nothing, Nothing, New RegressionVector(design.WeightName, design.Weights, ids))
        Dim request As New RegressionRequest(RegressionAnalysisKind.NegativeBinomial2, model.ResponseName, component,
            New RegressionOptions With {.Family = options.Family, .Link = options.Link, .Alpha = options.Alpha,
                .MaximumIterations = options.MaximumIterations, .Epsilon = options.Epsilon, .Covariance = options.Covariance,
                .IterationDetails = options.IterationDetails, .Residuals = options.Residuals OrElse options.Diagnostics.Requested}, offset, weights)
        Dim binding = GlmFamilyRegistry.Bind(GlmFamilyRegistry.NegativeBinomial2Id, request)
        If binding.Fault IsNot Nothing Then
            Dim fault = binding.Fault
            Dim row = If(fault.SourceRowId.HasValue, model.SourceRows.FirstOrDefault(Function(r) RegressionDiagnosticOutput.SourceRow(r) = fault.SourceRowId.Value), Nothing)
            Throw Refusal(fault.Code, fault.FieldPath, GlmFamilyRegistry.FaultMessage(fault), row)
        End If
        If Not positiveCount Then
            Throw Refusal("negative-binomial-2.no-positive-count", "primary.response", "Include at least one positive count with positive prior weight.")
        End If
        GuardZeroCountDirection(model, x, y, design.Weights)
        Return binding.Request
    End Function

    ' Along a one-sided zero-count direction the NB2 objective is strictly increasing
    ' as the affected means tend to zero. This finite witness needs no fit or tolerance.
    Private Shared Sub GuardZeroCountDirection(model As SpreadsheetModelInput, x As Double(,), y As Double(), weights As Double())
        Dim admitted = Enumerable.Range(0, y.Length).Where(Function(i) weights Is Nothing OrElse weights(i) > 0.0R).ToArray()
        Dim firstPositive = admitted.First(Function(i) y(i) > 0.0R)
        For col As Integer = If(model.IncludesIntercept, 1, 0) To x.GetLength(1) - 1
            Dim baseline = If(model.IncludesIntercept, x(firstPositive, col), 0.0R)
            Dim lower As Integer = -1, upper As Integer = -1, witness As Integer = -1
            For Each row In admitted
                Dim value = x(row, col)
                If value = baseline Then Continue For
                If y(row) > 0.0R Then
                    witness = -1
                    Exit For
                End If
                witness = row
                If value < baseline Then
                    lower = row
                Else
                    upper = row
                End If
            Next
            If witness >= 0 AndAlso (lower = -1 OrElse upper = -1) Then
                Throw Refusal("negative-binomial-2.zero-count-direction", "design",
                    "The expanded coefficient " & model.PredictorNames(col) &
                    " can move positive-weight zero counts toward zero mean while all positive counts keep the same mean. A finite NB2 mean optimum is unavailable.",
                    model.SourceRows(witness))
            End If
        Next
    End Sub

    Friend Shared Sub RequireDimensions(n As Integer, p As Integer, maximumIterations As Integer)
        If n < 2 OrElse n > 1024 OrElse p < 1 OrElse p > 16 OrElse n <= p Then
            Throw Refusal("regression.dimensions", "primary.data", "Use 2 to 1,024 complete rows, 1 to 16 mean parameters and more rows than parameters for NB2.")
        End If
        ' The native conditional fit allocates its iteration matrix even with history display disabled.
        Dim iterationBytes As Long = (CLng(p) + 2L) * (CLng(maximumIterations) + 2L) * 8L
        If iterationBytes > MaximumIterationWorkspaceBytes Then
            Throw Refusal("negative-binomial-2.iteration-budget", "options.maximumIterations",
                "Reduce the iteration limit so the conditional fit workspace uses at most 8 MiB.")
        End If
    End Sub

    Private Shared Sub RequireOptions(options As NegativeBinomial2AnalysisOptions)
        If Not [Enum].IsDefined(GetType(RegressionFamily), options.Family) Then
            Throw Refusal("regression.family.unknown", "options.family", "Choose a recognized negative binomial family.")
        End If
        If options.Family <> RegressionFamily.NegativeBinomial Then
            Throw Refusal("regression.payload.invalid", "options.family", "The estimated-dispersion NB2 workflow requires the negative binomial family.")
        End If
        Dim issue = GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.NegativeBinomial2Id, options.Link)
        If issue IsNot Nothing Then Throw Refusal(issue.Code, issue.FieldPath, GlmFamilyRegistry.FaultMessage(issue))
        If Not RegressionRequestPolicy.Finite(options.Alpha) OrElse options.Alpha <= 0.0R OrElse options.Alpha >= 1.0R Then
            Throw Refusal("regression.value.domain", "options.alpha", "Use a finite significance level strictly between 0 and 1.")
        End If
        If Not RegressionRequestPolicy.Finite(options.Epsilon) OrElse options.Epsilon <= 0.0R Then
            Throw Refusal("regression.value.domain", "options.epsilon", "Use a finite positive convergence tolerance.")
        End If
        If options.MaximumIterations < 8 Then
            Throw Refusal("regression.value.domain", "options.maximumIterations", "Use at least eight iterations for NB2.")
        End If
    End Sub

    Private Shared Function Rejected(code As String, path As String, message As String) As SpreadsheetTypedParseResult(Of PreparedNegativeBinomial2Input)
        Return New SpreadsheetTypedParseResult(Of PreparedNegativeBinomial2Input)(Nothing, Refusal(code, path, message).Report)
    End Function

    Private Shared Function Refusal(code As String, path As String, message As String,
                                    Optional row As SpreadsheetModelSourceRow = Nothing) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.[Error], message, path,
                If(row?.SelectedRow, 0), worksheetRow:=If(row?.WorksheetRow, 0))}))
    End Function

    Private NotInheritable Class NegativeBinomial2Progress
        Implements IProgressReporter

        Private ReadOnly token As CancellationToken
        Private completedEvaluations As Integer

        Friend Sub New(token As CancellationToken)
            Me.token = token
        End Sub

        Friend ReadOnly Property Evaluations As Integer
            Get
                Return completedEvaluations
            End Get
        End Property

        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            token.ThrowIfCancellationRequested()
            If percent < 100 Then completedEvaluations += 1
        End Sub
    End Class
End Class
