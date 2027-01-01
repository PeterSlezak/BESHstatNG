Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public NotInheritable Class ZeroInflatedPoissonAnalysisOptions
    Inherits RegressionSpreadsheetAnalysisOptions

    Private _countDesign As SpreadsheetModelParseOptions
    Private _zeroDesign As SpreadsheetModelParseOptions
    Private _offsetColumn As Integer = -1

    Public Sub New(Optional alpha As Double = 0.05R, Optional maximumIterations As Integer = 50,
                   Optional emIterations As Integer = 500, Optional epsilon As Double = 0.000001R,
                   Optional residuals As Boolean = False, Optional covariance As Boolean = False,
                   Optional iterationDetails As Boolean = False,
                   Optional countInitialValues As IEnumerable(Of Double) = Nothing,
                   Optional zeroInitialValues As IEnumerable(Of Double) = Nothing)
        Me.Alpha = alpha
        Me.MaximumIterations = maximumIterations
        Me.EmIterations = emIterations
        Me.Epsilon = epsilon
        Me.Residuals = residuals
        Me.Covariance = covariance
        Me.IterationDetails = iterationDetails
        Me.CountInitialValues = CopyStarts(countInitialValues)
        Me.ZeroInitialValues = CopyStarts(zeroInitialValues)
    End Sub

    Private Shared Function CopyStarts(values As IEnumerable(Of Double)) As IReadOnlyList(Of Double)
        ' One excess entry is enough to report an invalid length for any supported design.
        Return If(values Is Nothing, Nothing, Array.AsReadOnly(values.Take(2049).ToArray()))
    End Function

    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property MaximumIterations As Integer
    Public ReadOnly Property EmIterations As Integer
    Public ReadOnly Property Epsilon As Double
    Public ReadOnly Property Residuals As Boolean
    Public ReadOnly Property Covariance As Boolean
    Public ReadOnly Property IterationDetails As Boolean
    Public ReadOnly Property CountInitialValues As IReadOnlyList(Of Double)
    Public ReadOnly Property ZeroInitialValues As IReadOnlyList(Of Double)

    Public Function WithDesigns(count As SpreadsheetModelParseOptions, zero As SpreadsheetModelParseOptions,
                                Optional offsetColumn As Integer = -1) As ZeroInflatedPoissonAnalysisOptions
        Dim copy = DirectCast(MemberwiseClone(), ZeroInflatedPoissonAnalysisOptions)
        copy._countDesign = ZeroInflatedPoissonApplicationService.CopyDesign(count)
        copy._zeroDesign = ZeroInflatedPoissonApplicationService.CopyDesign(zero)
        copy._offsetColumn = offsetColumn
        Return copy
    End Function

    Public ReadOnly Property CountDesign As SpreadsheetModelParseOptions
        Get
            Return ZeroInflatedPoissonApplicationService.CopyDesign(_countDesign)
        End Get
    End Property
    Public ReadOnly Property ZeroDesign As SpreadsheetModelParseOptions
        Get
            Return ZeroInflatedPoissonApplicationService.CopyDesign(_zeroDesign)
        End Get
    End Property
    Public ReadOnly Property OffsetColumn As Integer
        Get
            Return _offsetColumn
        End Get
    End Property
End Class

Public NotInheritable Class ZeroInflatedPoissonApplicationService
    ' Bounds for the portable host. The dominant native finalization allocations are
    ' three n-by-n Double matrices and a (2n)-by-(2n) Double matrix, even without covariance output.
    Private Const MaximumWorkspaceBytes As Long = 64L * 1024L * 1024L

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, countModel As SpreadsheetModelParseOptions,
                                   zeroModel As SpreadsheetModelParseOptions, Optional offsetColumn As Integer = -1,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedZeroInflatedPoissonInput)
        Try
            cancellation.ThrowIfCancellationRequested()
            If input Is Nothing OrElse input.RowCount < 1 OrElse input.ColumnCount < 1 OrElse
               Not InputSizeLimits.FitsOfficeSnapshot(input, cancellation) Then
                Throw Refusal("zero-inflated-poisson.selection", "selection",
                    "The selected rectangle is empty or exceeds the worksheet snapshot resource limit.")
            End If
            If Not [Enum].IsDefined(GetType(SpreadsheetDateSystem), input.DateSystem) OrElse
               Not [Enum].IsDefined(GetType(SpreadsheetAddressDialect), input.AddressDialect) Then
                Throw Refusal("zero-inflated-poisson.selection", "selection", "Use a range with recognized spreadsheet metadata.")
            End If
            Dim captured = SpreadsheetSelectionTransport.Capture(input)
            If Not captured.Success Then Return New SpreadsheetTypedParseResult(Of PreparedZeroInflatedPoissonInput)(Nothing, captured.Validation)
            input = captured.Data.Data
            If countModel Is Nothing Then Throw Refusal("zero-inflated-poisson.design", "count", "Specify the count component design.")
            Dim count = CopyDesign(countModel), zero = CopyDesign(If(zeroModel, countModel))
            If count.ResponseColumnIndex <> zero.ResponseColumnIndex OrElse count.Header <> zero.Header OrElse count.Missing <> zero.Missing Then
                Throw Refusal("zero-inflated-poisson.response-identity", "zero.response",
                    "Use the same response column, header choice, and observation omission policy for both components.")
            End If
            If offsetColumn < -1 OrElse offsetColumn >= input.ColumnCount OrElse
               (offsetColumn >= 0 AndAlso (offsetColumn = count.ResponseColumnIndex OrElse
                (count.PredictorColumnIndices IsNot Nothing AndAlso count.PredictorColumnIndices.Contains(offsetColumn)) OrElse
                (zero.PredictorColumnIndices IsNot Nothing AndAlso zero.PredictorColumnIndices.Contains(offsetColumn)))) Then
                Throw Refusal("zero-inflated-poisson.offset-role", "count.offset",
                    "Choose a separate log-scale offset column for the count component.")
            End If
            Configure(count, input.ColumnCount, offsetColumn, offsetColumn, cancellation)
            Configure(zero, input.ColumnCount, offsetColumn, -1, cancellation)
            Dim countOmissions As New List(Of LinearModelOmission)
            Dim zeroOmissions As New List(Of LinearModelOmission)
            Dim countScan = SpreadsheetModelInputCompiler.DiscoverZipOmissions(input, count, countOmissions)
            Dim zeroScan = SpreadsheetModelInputCompiler.DiscoverZipOmissions(input, zero, zeroOmissions)
            Dim issues = ComponentIssues(countScan, "count").Concat(ComponentIssues(zeroScan, "zero")).ToList()
            If Not countScan.IsValid OrElse Not zeroScan.IsValid Then Return Parsed(Nothing, issues)

            Dim omissions = countOmissions.Concat(zeroOmissions).GroupBy(Function(o) o.Row.SelectedRow).
                OrderBy(Function(items) items.Key).
                Select(Function(items) New LinearModelOmission(items.First().Row,
                    String.Join("; ", items.Select(Function(o) o.Reason).Distinct(StringComparer.Ordinal)))).ToArray()
            Dim excluded As New HashSet(Of Integer)(omissions.Select(Function(o) o.Row.SelectedRow))
            Dim rawRows = input.RowCount - If(count.Header = SpreadsheetHeaderMode.None, 0, 1)
            If 56L * (rawRows - excluded.Count) * (rawRows - excluded.Count) > MaximumWorkspaceBytes Then
                Throw Refusal("zero-inflated-poisson.workspace", "rows", "Reduce complete observations to fit the ZIP joint covariance workspace.")
            End If
            Dim countParsed = SpreadsheetModelInputCompiler.CompileZipComponent(input, count, excluded)
            Dim zeroParsed = SpreadsheetModelInputCompiler.CompileZipComponent(input, zero, excluded)
            issues.AddRange(ComponentIssues(countParsed.Validation, "count"))
            issues.AddRange(ComponentIssues(zeroParsed.Validation, "zero"))
            If Not countParsed.Success OrElse Not zeroParsed.Success Then Return Parsed(Nothing, issues)
            Dim prepared As New PreparedZeroInflatedPoissonInput(countParsed.Data, zeroParsed.Data,
                count.ResponseColumnIndex, offsetColumn, omissions)
            If Not count.SelectionScope Then Bind(prepared, New ZeroInflatedPoissonAnalysisOptions(), cancellation)
            Return Parsed(prepared, issues)
        Catch ex As SpreadsheetInputValidationException
            Return New SpreadsheetTypedParseResult(Of PreparedZeroInflatedPoissonInput)(Nothing, ex.Report)
        End Try
    End Function

    Public Shared Function Validate(input As PreparedZeroInflatedPoissonInput, options As ZeroInflatedPoissonAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        Try
            options = If(options, New ZeroInflatedPoissonAnalysisOptions())
            If options.Selection IsNot Nothing Then
                Try
                    SelectionDesign(input, options, cancellation).Validate(options.Selection, zero:=input.ZeroModel)
                Catch ex As ArgumentException When Not TypeOf ex Is SpreadsheetInputValidationException
                    Return RegressionPredictionDesign.Report("regression.selection.scope", ex.Message, "options.selection")
                End Try
                Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
            End If
            Bind(input, options, cancellation)
            ZipPredictionDesign.Prepare(input, options.Prediction, cancellation)
            Return New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Catch ex As SpreadsheetInputValidationException
            Return ex.Report
        End Try
    End Function

    Private Shared Function SelectionDesign(input As PreparedZeroInflatedPoissonInput, options As ZeroInflatedPoissonAnalysisOptions,
                                            cancellation As CancellationToken) As RegressionSelectionDesign
        ValidateCohort(input, options, cancellation)
        RegressionSelectionPolicy.RejectStartingCoefficients(options.CountInitialValues IsNot Nothing OrElse options.ZeroInitialValues IsNot Nothing)
        If input?.CountModel?.CountDesign Is Nothing Then
            Throw Refusal("regression.payload.invalid", "design", "Prepare the upper-scope worksheet design before selecting terms.")
        End If
        Return New RegressionSelectionDesign(input.CountModel, RegressionAnalysisKind.ZeroInflatedPoisson,
            New RegressionOptions With {.Alpha = options.Alpha, .MaximumIterations = options.MaximumIterations,
                    .EmIterations = options.EmIterations, .Epsilon = options.Epsilon}, cancellation)
    End Function

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As ZeroInflatedPoissonAnalysisOptions,
                                    cancellation As CancellationToken) As ZeroInflatedPoissonResult
        options = If(options, New ZeroInflatedPoissonAnalysisOptions())
        RequireOptions(options)
        Dim parsed = Prepare(input, If(options.CountDesign, New SpreadsheetModelParseOptions With {
            .Missing = SpreadsheetIncompleteObservationPolicy.Skip}), options.ZeroDesign, options.OffsetColumn, cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedZeroInflatedPoissonInput, options As ZeroInflatedPoissonAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As ZeroInflatedPoissonResult
        options = If(options, New ZeroInflatedPoissonAnalysisOptions())
        If options.Selection IsNot Nothing Then
            Dim search = SelectionDesign(input, options, cancellation)
            input = New PreparedZeroInflatedPoissonInput(search.SelectModel(options.Selection, zero:=input.ZeroModel, progress:=options.SelectionProgress),
                input.ZeroModel, input.ResponseColumn, input.OffsetColumn, input.Omissions)
        End If
        Dim request = Bind(input, options, cancellation)
        Dim prediction = ZipPredictionDesign.Prepare(input, options.Prediction, cancellation)
        Dim fit As New ZeroInflatedPoisson With {
            .bComputeResiduals = options.Residuals OrElse options.Diagnostics.Requested,
            .bReturnCov = options.Covariance, .bIterationDetails = options.IterationDetails,
            .ObserveComponentFits = True,
            .startParamsPois = request.Primary.InitialValues, .startParamsLog = request.Logistic.InitialValues}
        fit.dataInputs(request.Primary.Data, request.Logistic.Data, request.Primary.Names, request.Logistic.Names,
            request.Primary.RowIds, request.Offset?.Values, request.Offset?.Key)
        ExtendedRegressionFamilyPolicy.ApplyZipFitSettings(fit, request.Options)
        Dim failure As Exception = Nothing
        Using CoreServices.Regression.UseRequestCancellation(cancellation)
            cancellation.ThrowIfCancellationRequested()
            CoreServices.Logger.Debug("ZIP Office fit started.")
            Try
                fit.Fit(If(input.CountModel.IncludesIntercept, 1, 0), If(input.ZeroModel.IncludesIntercept, 1, 0),
                    fit.startParamsPois IsNot Nothing, fit.startParamsLog IsNot Nothing)
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                                      TypeOf ex Is InvalidOperationException OrElse ex.GetType() Is GetType(ApplicationException)
                failure = ex
            Finally
                CoreServices.Logger.Debug("ZIP Office fit finished.")
            End Try
            cancellation.ThrowIfCancellationRequested()
            If input.CountModel.Selection IsNot Nothing Then
                RegressionSelectionPolicy.VerifyFinal(input.CountModel.Selection, If(failure Is Nothing, fit.GetSelectionEvaluation(), Nothing))
            End If
            Return ZeroInflatedPoissonReport.Prepare(input, options, fit, prediction, failure)
        End Using
    End Function

    Private Shared Sub ValidateCohort(input As PreparedZeroInflatedPoissonInput, options As ZeroInflatedPoissonAnalysisOptions,
                                 cancellation As CancellationToken)
        cancellation.ThrowIfCancellationRequested()
        RequireOptions(options)
        Dim count = input?.CountModel, zero = input?.ZeroModel
        If count?.CountDesign Is Nothing OrElse zero?.CountDesign Is Nothing OrElse
           count.ResponseName <> zero.ResponseName OrElse count.WorkbookId <> zero.WorkbookId OrElse
           count.WorksheetId <> zero.WorksheetId OrElse count.SelectionRevision <> zero.SelectionRevision OrElse
           count.ObservationCount <> zero.ObservationCount OrElse input.ResponseColumn < 0 OrElse
           count.CountDesign.Weights IsNot Nothing OrElse zero.CountDesign.Weights IsNot Nothing OrElse
           zero.CountDesign.Offsets IsNot Nothing OrElse zero.CountDesign.OffsetName IsNot Nothing Then
            Throw Refusal("zero-inflated-poisson.design", "design",
                "Validate both designs against one response and source, using an offset only for the count component.")
        End If
        Dim n = count.ObservationCount
        Dim y = count.Response, z = zero.Response, offsets = input.Offsets
        If (input.OffsetColumn < -1) OrElse ((input.OffsetColumn < 0) <> (offsets Is Nothing)) OrElse
           ((offsets Is Nothing) <> (input.OffsetName Is Nothing)) OrElse
           (offsets IsNot Nothing AndAlso (offsets.Length <> n OrElse offsets.Any(Function(value) Not Finite(value)))) Then
            Throw Refusal("zero-inflated-poisson.offset-role", "count.offset", "Match each finite count offset to its response row.")
        End If
        Dim hasZero = False, hasPositive = False
        For row As Integer = 0 To n - 1
            cancellation.ThrowIfCancellationRequested()
            Dim a = count.SourceRows(row), b = zero.SourceRows(row)
            If a Is Nothing OrElse b Is Nothing OrElse a.SelectedRow <> b.SelectedRow OrElse a.WorksheetRow <> b.WorksheetRow OrElse
               y(row) <> z(row) OrElse (row > 0 AndAlso a.SelectedRow <= count.SourceRows(row - 1).SelectedRow) Then
                Throw Refusal("zero-inflated-poisson.response-identity", "zero.response",
                    "Both components require identical response values and source rows in the same order.", a)
            End If
            If Not Finite(y(row)) OrElse y(row) < 0 OrElse y(row) > Integer.MaxValue OrElse y(row) <> Math.Truncate(y(row)) Then
                Throw Refusal("zero-inflated-poisson.count", "response", "Enter a whole count from 0 to 2,147,483,647.", a)
            End If
            hasZero = hasZero OrElse y(row) = 0
            hasPositive = hasPositive OrElse y(row) > 0
        Next
        If Not hasZero OrElse Not hasPositive Then Throw Refusal("zero-inflated-poisson.response-support", "response",
            "ZIP requires both zero and positive counts among the retained observations.")
        If zero.DesignColumnCount < 1 OrElse zero.DesignColumnCount >= n OrElse zero.MatrixRank <> zero.DesignColumnCount Then
            Throw Refusal("zero-inflated-poisson.design", "zero.design", "Use an estimable fixed inflation design with positive residual degrees of freedom.")
        End If
    End Sub

    Friend Shared Sub RequireWorkspace(n As Integer, p As Integer, q As Integer, inner As Integer, outer As Integer)
        Dim joint = CDbl(p) + q
        Dim workspace = 56.0R * n * n + 32.0R * n * joint + 32.0R * joint * joint +
            8.0R * ((joint + 2.0R) * (outer + 1.0R) + (Math.Max(p, q) + 2.0R) * (inner + 2.0R))
        If workspace > MaximumWorkspaceBytes Then Throw Refusal("zero-inflated-poisson.workspace", "design",
            "Reduce the rows, expanded predictors or iteration limits to fit the 64 MiB ZIP workspace.")
    End Sub

    Private Shared Function Bind(input As PreparedZeroInflatedPoissonInput, options As ZeroInflatedPoissonAnalysisOptions,
                                 cancellation As CancellationToken) As RegressionRequest
        ValidateCohort(input, options, cancellation)
        Dim count = input.CountModel, zero = input.ZeroModel
        RequireWorkspace(count.ObservationCount, count.DesignColumnCount, zero.DesignColumnCount, options.MaximumIterations, options.EmIterations)
        Dim y = count.Response, z = zero.Response, offsets = input.Offsets
        Dim countComponent = Component(count, y, options.CountInitialValues, "count")
        Dim zeroComponent = Component(zero, z, options.ZeroInitialValues, "zero")
        Dim vector = If(offsets Is Nothing, Nothing, New RegressionVector(input.OffsetName, offsets, countComponent.RowIds))
        Dim request As New RegressionRequest(RegressionAnalysisKind.ZeroInflatedPoisson, count.ResponseName, countComponent,
            New RegressionOptions With {.Alpha = options.Alpha, .MaximumIterations = options.MaximumIterations,
                .EmIterations = options.EmIterations, .Epsilon = options.Epsilon, .Covariance = options.Covariance,
                .IterationDetails = options.IterationDetails, .Residuals = options.Residuals OrElse options.Diagnostics.Requested},
            vector, logistic:=zeroComponent)
        Dim binding = GlmFamilyRegistry.Bind(GlmFamilyRegistry.ZeroInflatedPoissonId, request)
        If binding.Fault IsNot Nothing Then
            Dim fault = binding.Fault
            Dim source = If(fault.SourceRowId.HasValue, count.SourceRows.FirstOrDefault(
                Function(row) RegressionDiagnosticOutput.SourceRow(row) = fault.SourceRowId.Value), Nothing)
            Throw Refusal(fault.Code, fault.FieldPath, GlmFamilyRegistry.FaultMessage(fault), source)
        End If
        Return binding.Request
    End Function

    Private Shared Function Component(model As SpreadsheetModelInput, y As Double(), starts As IReadOnlyList(Of Double),
                                      role As String) As RegressionComponent
        Dim p = model.DesignColumnCount, n = y.Length, x = model.DesignMatrix
        Dim effects = model.CountDesign.Effects
        Dim intercept = If(model.IncludesIntercept, 1, 0)
        If p < 1 OrElse p >= n OrElse model.MatrixRank <> p OrElse effects Is Nothing OrElse
           effects.IncludeIntercept <> model.IncludesIntercept OrElse model.CountDesign.ColumnEffects.Count <> p Then
            Throw Refusal("zero-inflated-poisson.design", role & ".design",
                "Use a full-rank component with at least one coefficient and more observations than coefficients.")
        End If
        If starts IsNot Nothing AndAlso (starts.Count <> p OrElse starts.Any(Function(value) Not Finite(value))) Then
            Throw Refusal("zero-inflated-poisson.starts", role & ".initialValues",
                $"Supply {p} finite starting values in expanded coefficient order, or leave them blank.")
        End If
        Dim data(n - 1, p - intercept) As Double
        For i As Integer = 0 To n - 1
            data(i, 0) = y(i)
            If model.IncludesIntercept AndAlso x(i, 0) <> 1.0R Then
                Throw Refusal("zero-inflated-poisson.design", role & ".intercept", "Validate the component intercept again.")
            End If
            For j As Integer = intercept To p - 1
                data(i, j - intercept + 1) = x(i, j)
            Next
        Next
        Dim ids = model.SourceRows.Select(AddressOf RegressionDiagnosticOutput.SourceRow).ToArray()
        Dim names = {model.ResponseName}.Concat(model.PredictorNames.Skip(intercept)).ToArray()
        Dim keys = effects.Effects.SelectMany(Function(effect) effect.Spec.BaseVarKeys).Distinct(StringComparer.Ordinal).ToArray()
        Return New RegressionComponent(data, names, ids, effects, keys, starts?.ToArray())
    End Function

    Private Shared Sub RequireOptions(options As ZeroInflatedPoissonAnalysisOptions)
        If Not Finite(options.Alpha) OrElse options.Alpha <= 0.0R OrElse options.Alpha >= 1.0R OrElse
           1.0R - options.Alpha / 2.0R = 1.0R Then
            Throw Refusal("zero-inflated-poisson.alpha", "options.alpha",
                "Use a significance level strictly between 0 and 1 that permits a finite normal quantile.")
        End If
        If Not Finite(options.Epsilon) OrElse options.Epsilon <= 0.0R Then
            Throw Refusal("zero-inflated-poisson.tolerance", "options.epsilon", "Use a finite positive convergence tolerance.")
        End If
        If options.MaximumIterations < 1 Then Throw Refusal("zero-inflated-poisson.irls", "options.maximumIterations",
            "Use a positive inner IRLS limit.")
        If options.EmIterations < 1 Then Throw Refusal("zero-inflated-poisson.em", "options.emIterations",
            "Use a positive outer EM limit.")
    End Sub

    Friend Shared Function CopyDesign(model As SpreadsheetModelParseOptions) As SpreadsheetModelParseOptions
        If model Is Nothing Then Return Nothing
        Return New SpreadsheetModelParseOptions With {
            .Header = model.Header, .ResponseColumnIndex = model.ResponseColumnIndex,
            .PredictorColumnIndices = model.PredictorColumnIndices?.ToArray(),
            .CategoricalColumnIndices = model.CategoricalColumnIndices?.ToArray(),
            .FormulaText = model.FormulaText, .IncludeIntercept = model.IncludeIntercept, .Missing = model.Missing, .SelectionScope = model.SelectionScope,
            .SelectionPreparation = model.SelectionPreparation,
            .IgnoreCategoryCase = model.IgnoreCategoryCase, .MinimumCompleteRows = model.MinimumCompleteRows,
            .MaximumExpandedColumns = model.MaximumExpandedColumns,
            .AllowRelativeColumnLetters = model.AllowRelativeColumnLetters,
            .AllowAbsoluteColumnLetters = model.AllowAbsoluteColumnLetters, .AllowQuotedVariableNames = model.AllowQuotedVariableNames,
            .CellPolicy = If(model.CellPolicy Is Nothing, Nothing, New SpreadsheetCellPolicyOptions With {
                .MissingText = model.CellPolicy.MissingText, .NumericText = model.CellPolicy.NumericText, .Errors = model.CellPolicy.Errors,
                .NumericCultureName = model.CellPolicy.NumericCultureName, .AllowBooleanNumbers = model.CellPolicy.AllowBooleanNumbers,
                .AllowDateSerialNumbers = model.CellPolicy.AllowDateSerialNumbers})}
    End Function

    Private Shared Sub Configure(config As SpreadsheetModelParseOptions, width As Integer, excludedOffset As Integer,
                                 appliedOffset As Integer, cancellation As CancellationToken)
        If config.FormulaText?.Length > 2048 Then Throw Refusal("zero-inflated-poisson.formula-length", "options.formula",
            "Use at most 2,048 characters in each component formula.")
        If config.CellPolicy Is Nothing OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetMissingTextPolicy), config.CellPolicy.MissingText) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetErrorPolicy), config.CellPolicy.Errors) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetNumericTextPolicy), config.CellPolicy.NumericText) Then
            Throw Refusal("zero-inflated-poisson.cell-policy", "options.cellPolicy", "Choose recognized cell parsing settings.")
        End If
        If config.PredictorColumnIndices Is Nothing Then config.PredictorColumnIndices =
            Enumerable.Range(0, width).Where(Function(i) i <> config.ResponseColumnIndex AndAlso i <> excludedOffset).ToArray()
        config.ZeroInflatedPoissonDesign = True
        config.OffsetColumnIndex = appliedOffset
        config.RejectRankDeficiency = Not config.SelectionScope
        config.MaximumExpandedColumns = Math.Min(2048, config.MaximumExpandedColumns)
        config.Cancellation = cancellation
    End Sub

    Private Shared Function ComponentIssues(report As SpreadsheetValidationReport, component As String) As IEnumerable(Of SpreadsheetValidationIssue)
        Return report.Issues.Select(Function(issue) New SpreadsheetValidationIssue(issue.Code, issue.Severity,
            issue.Message, component & "." & issue.FieldPath, issue.SelectedRow, issue.SelectedColumn,
            issue.WorksheetRow, issue.WorksheetColumn))
    End Function

    Private Shared Function Parsed(input As PreparedZeroInflatedPoissonInput,
                                   issues As IEnumerable(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of PreparedZeroInflatedPoissonInput)
        Return New SpreadsheetTypedParseResult(Of PreparedZeroInflatedPoissonInput)(input, New SpreadsheetValidationReport(issues))
    End Function

    Friend Shared Function Refusal(code As String, path As String, message As String,
                                   Optional row As SpreadsheetModelSourceRow = Nothing) As SpreadsheetInputValidationException
        Return New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
            New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, path,
                If(row?.SelectedRow, 0), 0, If(row?.WorksheetRow, 0), 0)}))
    End Function

    Private Shared Function Finite(value As Double) As Boolean
        Return RegressionRequestPolicy.Finite(value)
    End Function
End Class
