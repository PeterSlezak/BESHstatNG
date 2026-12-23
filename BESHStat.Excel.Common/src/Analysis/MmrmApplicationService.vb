Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public NotInheritable Class MmrmAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Private ReadOnly _model As SpreadsheetModelParseOptions
    Private ReadOnly _options As MixedModelWorkflowOptions
    Private ReadOnly _report As MixedModelReportOptions
    Private ReadOnly _postHoc As MmrmPostHocOptions

    Public Sub New(model As SpreadsheetModelParseOptions, subjectColumn As Integer, visitColumn As Integer,
                   options As MixedModelWorkflowOptions, Optional report As MixedModelReportOptions = Nothing)
        Me.New(model, subjectColumn, visitColumn, options, report, Nothing)
    End Sub

    Public Sub New(model As SpreadsheetModelParseOptions, subjectColumn As Integer, visitColumn As Integer,
                   options As MixedModelWorkflowOptions, report As MixedModelReportOptions, postHoc As MmrmPostHocOptions)
        _postHoc = postHoc?.Copy()
        _model = CopyModel(If(model, New SpreadsheetModelParseOptions()))
        _options = If(options, MixedModelWorkflowOptions.Defaults(MixedModelWorkflowKind.MMRM)).Copy()
        _options.FixedIntercept = _model.IncludeIntercept
        _report = If(report, New MixedModelReportOptions With {
            .ChangeFromBaseline = False, .DifferenceInChange = False,
            .Contrast = MixedModelContrastSelection.None}).Copy()
        Me.SubjectColumn = subjectColumn
        Me.VisitColumn = visitColumn
    End Sub

    Public Shared Function Defaults() As MmrmAnalysisOptions
        Return New MmrmAnalysisOptions(New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip},
            1, 2, MixedModelWorkflowOptions.Defaults(MixedModelWorkflowKind.MMRM))
    End Function

    Public ReadOnly Property Model As SpreadsheetModelParseOptions
        Get
            Return CopyModel(_model)
        End Get
    End Property
    Public ReadOnly Property Options As MixedModelWorkflowOptions
        Get
            Return _options.Copy()
        End Get
    End Property
    Public ReadOnly Property Report As MixedModelReportOptions
        Get
            Return _report.Copy()
        End Get
    End Property
    Public ReadOnly Property PostHoc As MmrmPostHocOptions
        Get
            Return _postHoc?.Copy()
        End Get
    End Property
    Public ReadOnly Property SubjectColumn As Integer
    Public ReadOnly Property VisitColumn As Integer

    Friend Function SameDesign(other As MmrmAnalysisOptions) As Boolean
        If other Is Nothing Then Return False
        Dim right = other._model
        Return SubjectColumn = other.SubjectColumn AndAlso VisitColumn = other.VisitColumn AndAlso
            _model.Header = right.Header AndAlso _model.Missing = right.Missing AndAlso
            _model.ResponseColumnIndex = right.ResponseColumnIndex AndAlso _model.IncludeIntercept = right.IncludeIntercept AndAlso
            _model.AllowAbsoluteColumnLetters = right.AllowAbsoluteColumnLetters AndAlso
            _model.AllowRelativeColumnLetters = right.AllowRelativeColumnLetters AndAlso
            _model.AllowQuotedVariableNames = right.AllowQuotedVariableNames AndAlso
            _model.MaximumExpandedColumns = right.MaximumExpandedColumns AndAlso _model.MinimumCompleteRows = right.MinimumCompleteRows AndAlso
            String.Equals(_model.FormulaText, right.FormulaText, StringComparison.Ordinal) AndAlso
            SameColumns(_model.PredictorColumnIndices, right.PredictorColumnIndices) AndAlso
            SameColumns(_model.CategoricalColumnIndices, right.CategoricalColumnIndices)
    End Function

    Friend Shared Function SameColumns(left As Integer(), right As Integer()) As Boolean
        Return If(left Is Nothing, right Is Nothing, right IsNot Nothing AndAlso left.SequenceEqual(right))
    End Function

    Friend Shared Function CopyModel(model As SpreadsheetModelParseOptions) As SpreadsheetModelParseOptions
        Return New SpreadsheetModelParseOptions With {
            .Header = model.Header, .Missing = model.Missing, .ResponseColumnIndex = model.ResponseColumnIndex,
            .PredictorColumnIndices = If(model.PredictorColumnIndices Is Nothing, Nothing, DirectCast(model.PredictorColumnIndices.Clone(), Integer())),
            .CategoricalColumnIndices = If(model.CategoricalColumnIndices Is Nothing, Nothing, DirectCast(model.CategoricalColumnIndices.Clone(), Integer())),
            .FormulaText = model.FormulaText, .IncludeIntercept = model.IncludeIntercept, .MaximumExpandedColumns = model.MaximumExpandedColumns,
            .MinimumCompleteRows = model.MinimumCompleteRows, .AllowRelativeColumnLetters = model.AllowRelativeColumnLetters,
            .AllowAbsoluteColumnLetters = model.AllowAbsoluteColumnLetters, .AllowQuotedVariableNames = model.AllowQuotedVariableNames,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
    End Function
End Class

Public NotInheritable Class PreparedMmrmInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput, options As MmrmAnalysisOptions, roles As MixedModelRangeRoles,
                   data As MixedModelWorkflowData, validation As SpreadsheetValidationReport)
        Me.Model = model
        Me.Options = options
        Me.Roles = roles
        Me.Data = data
        Me.Validation = validation
        VisitLevels = Array.AsReadOnly(roles.Visits.Distinct().OrderBy(Function(value) value).ToArray())
        ExcludedRowIds = Array.AsReadOnly(roles.Omissions.Select(Function(item) item.Row.WorksheetRow).ToArray())
        Dim references As New Dictionary(Of Integer, Double)
        For Each factor In model.CategoricalColumns
            Dim key = "V" & factor.SelectedColumn.ToString(CultureInfo.InvariantCulture)
            Dim term = roles.Spec.TermSpecs(RegressionDesignCore.MakeCategoricalEffectKey(key))
            references(factor.SelectedColumn) = If(term.ReferenceValue, factor.Levels.Min(Function(level) level.Code))
        Next
        ReferenceCodes = New ObjectModel.ReadOnlyDictionary(Of Integer, Double)(references)
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property VisitLevels As IReadOnlyList(Of Double)
    Public ReadOnly Property ExcludedRowIds As IReadOnlyList(Of Integer)
    Public ReadOnly Property ReferenceCodes As IReadOnlyDictionary(Of Integer, Double)
    Friend ReadOnly Property Options As MmrmAnalysisOptions
    Friend ReadOnly Property Roles As MixedModelRangeRoles
    Friend ReadOnly Property Data As MixedModelWorkflowData

    Friend Function Request(options As MmrmAnalysisOptions) As MixedModelWorkflowRequest
        Return New MixedModelWorkflowRequest(MixedModelWorkflowKind.MMRM, Data, Model.ResponseName, Roles.SubjectName, Roles.VisitName,
            Model.PredictorNames.ToArray(), Array.Empty(Of String)(),
            RegressionEffectModel.FromProjection(Roles.Spec.EffectItems, Roles.Spec.TermSpecs, Model.IncludesIntercept), Nothing,
            Model.NormalizedFormula, Nothing, options.Options)
    End Function
End Class

Public NotInheritable Class MmrmApplicationService
    Private Const MaximumWorkDoubles As Double = 128.0R * 1024 * 1024 / 8

    Private Sub New()
    End Sub

    Public Shared Function ValidateArtifactReceipt(input As PreparedMmrmInput, document As OutputDocument) As Boolean
        If input Is Nothing Then Return False
        Dim options = input.Options.Report
        Dim postHoc = input.Options.PostHoc
        Dim request = input.Request(input.Options)
        Return MixedModelArtifactReceipt.Matches(input.Model, input.Roles, request, options,
            input.ExcludedRowIds, document, If(postHoc Is Nothing, MmrmSupplementalTables.GetGroup(input, options), Nothing),
            advancedMmrm:=postHoc IsNot Nothing) AndAlso
            MmrmAdvancedReport.Matches(input, request, options, postHoc, document)
    End Function

    Public Shared Function Prepare(input As SpreadsheetRangeSetData, options As MmrmAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedMmrmInput)
        cancellation.ThrowIfCancellationRequested()
        If input?.Ranges Is Nothing OrElse input.Ranges.Count <> 1 Then
            Return Invalid("mmrm.selection", "Select one rectangular worksheet source for MMRM.", "ranges")
        End If
        Return Prepare(input.Ranges(0), options, cancellation)
    End Function

    Public Shared Function Prepare(input As SpreadsheetRangeData, options As MmrmAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedMmrmInput)
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse input.StartRow <= 0 OrElse input.StartColumn <= 0 OrElse
            Not InputSizeLimits.FitsOfficeSnapshot(input, cancellation) Then
            Return Invalid("mmrm.selection", "Select a worksheet range with physical coordinates within the worksheet snapshot resource limit.", "ranges")
        End If
        options = If(options, MmrmAnalysisOptions.Defaults())
        Dim config = options.Model
        If config.FormulaText IsNot Nothing AndAlso config.FormulaText.Length > 2048 Then
            Return Invalid("mmrm.formula-limit", "Use at most 2,048 characters in the fixed-effect formula.", "options.formula")
        End If
        If config.PredictorColumnIndices Is Nothing Then
            config.PredictorColumnIndices = Enumerable.Range(0, Math.Max(0, input.ColumnCount)).
                Where(Function(index) index <> config.ResponseColumnIndex AndAlso index <> options.SubjectColumn AndAlso index <> options.VisitColumn).ToArray()
        End If
        config.MaximumExpandedColumns = Math.Min(128, config.MaximumExpandedColumns)
        config.RejectRankDeficiency = True
        config.Cancellation = cancellation
        config.MixedModelRange = New MixedModelRangeRoles(options.SubjectColumn, options.VisitColumn)
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedMmrmInput)(Nothing, parsed.Validation)
        Dim model = parsed.Data
        Dim roles = config.MixedModelRange
        Dim data = MixedModelWorkflowData.FromArrays(MixedModelWorkflowKind.MMRM, model.Response, model.DesignMatrix,
            roles.Subjects, roles.Visits, model.SourceRows.Select(Function(row) row.WorksheetRow).ToArray())
        Dim prepared As New PreparedMmrmInput(model, options, roles, data, parsed.Validation)
        Dim validation = Validate(prepared, options, cancellation)
        Return New SpreadsheetTypedParseResult(Of PreparedMmrmInput)(If(validation.IsValid, prepared, Nothing), validation)
    End Function

    Public Shared Function Validate(input As PreparedMmrmInput, options As MmrmAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse Not input.Options.SameDesign(options) Then
            Return New SpreadsheetValidationReport({Issue("mmrm.design-changed", "Validate the current MMRM roles and fixed-effect design before running.", "design")})
        End If
        Dim request = input.Request(options)
        Dim issues = input.Validation.Issues.ToList()
        For Each diagnostic In request.Validation.Diagnostics
            Dim fallback = diagnostic.Code.EndsWith(".fallback", StringComparison.Ordinal)
            issues.Add(New SpreadsheetValidationIssue(diagnostic.Code, If(diagnostic.Blocking OrElse fallback,
                SpreadsheetValidationSeverity.Error, SpreadsheetValidationSeverity.Warning), diagnostic.Message, diagnostic.FieldPath))
        Next
        Dim reportOptions = options.Report
        If Not {"ML", "REML"}.Contains(options.Options.FitMethod, StringComparer.Ordinal) Then
            issues.Add(Issue("mmrm.fit-method", "Choose ML or REML for the covariance fit.", "options.fit"))
        End If
        If reportOptions.CovariateMode = MixedModelCovariateReferenceMode.UserSpecified AndAlso reportOptions.CovariateValue <> 0 Then
            issues.Add(Issue("mmrm.reference-covariate", "Choose observed covariate means or zero for the standard reference grid.", "options.means"))
        End If
        Dim postHoc = options.PostHoc
        If postHoc Is Nothing AndAlso (reportOptions.ChangeFromBaseline OrElse reportOptions.DifferenceInChange OrElse
            reportOptions.Contrast <> MixedModelContrastSelection.None) Then
            issues.Add(Issue("mmrm.advanced-contrasts", "This MMRM workflow reports standard estimated means. Separate contrast and change-from-baseline analyses are unavailable.", "options.means"))
        End If
        Dim group = If(postHoc Is Nothing, MmrmSupplementalTables.GetGroup(input, reportOptions), Nothing)
        Dim validationReport = reportOptions.Copy()
        If postHoc IsNot Nothing Then
            ' Advanced selections use exact typed levels instead of the native dialog text fields.
            validationReport.Contrast = MixedModelContrastSelection.None
            issues.AddRange(MmrmPostHocPlan.Validate(input, reportOptions, postHoc))
        End If
        issues.AddRange(MixedModelReportPolicy.Validate(validationReport, input.VisitLevels.ToArray(), group?.Values.Distinct().ToArray()).Diagnostics.
            Select(Function(diagnostic) Issue(diagnostic.Code, diagnostic.Message, diagnostic.FieldPath)))
        If reportOptions.Alpha > 0 AndAlso reportOptions.Alpha < 1 AndAlso 1 - reportOptions.Alpha / 2 >= 1 Then
            issues.Add(Issue("mmrm.alpha-precision", "Choose an alpha large enough for a representable confidence level.", "options.alpha"))
        End If
        If postHoc Is Nothing AndAlso reportOptions.EstimatedMeans AndAlso Not String.IsNullOrWhiteSpace(reportOptions.GroupSelection) AndAlso
            Not String.Equals(reportOptions.GroupSelection, "(None)", StringComparison.Ordinal) AndAlso
            Not String.Equals(reportOptions.GroupSelection, "(Auto)", StringComparison.Ordinal) AndAlso group Is Nothing Then
            issues.Add(Issue("mmrm.group", "Choose a retained categorical fixed predictor as the estimated-means grouping factor.", "options.group"))
        End If
        Dim blocks = request.Data.CoreData
        If blocks Is Nothing Then Return New SpreadsheetValidationReport(issues)
        If blocks.NoSubjects < 2 OrElse blocks.Nobs <= blocks.P Then
            issues.Add(Issue("mmrm.support", "Use at least two subjects and more retained observations than fixed coefficients.", "design"))
        End If
        For Each block In blocks.Blocks
            Dim visits = block.Visit
            If visits.Distinct().Count() <> visits.Length Then
                issues.Add(Issue("mmrm.duplicate-visit", "Use one observation per subject and visit. Duplicate visits cannot identify a unique repeated-measures row.", "visit"))
                Exit For
            End If
        Next
        ValidateCovarianceSupport(request, input.VisitLevels.Count, issues, cancellation)
        Return New SpreadsheetValidationReport(issues)
    End Function

    Private Shared Sub ValidateCovarianceSupport(request As MixedModelWorkflowRequest, visitCount As Integer,
                                                 issues As List(Of SpreadsheetValidationIssue), cancellation As CancellationToken)
        Dim blocks = request.Data.CoreData
        Dim dimensions = request.Fitting.Residual.ParameterCount(blocks)
        If Not dimensions.HasValue Then Return
        Dim covariance = request.Fitting.Residual.CreateResidualStructure()
        If TypeOf covariance Is IdentityR AndAlso request.Decision.EffectiveInference = MixedModelFixedInferenceMethod.KenwardRoger AndAlso
            (blocks.P > 8 OrElse blocks.Nobs > 10008 OrElse blocks.Nobs - blocks.P <= 4 OrElse blocks.Nobs - blocks.P > 10000) Then
            issues.Add(Issue("mmrm.identity-kr-support", "Identity covariance with Kenward–Roger requires at most eight fixed coefficients and residual degrees of freedom from 5 through 10,000.", "options.inference"))
            Return
        End If
        Dim moments = blocks.Blocks.Sum(Function(block) CDbl(block.Nobs) * block.Nobs)
        Dim derivativeCount As Double = dimensions.Value
        If request.Decision.EffectiveInference = MixedModelFixedInferenceMethod.KenwardRoger Then
            derivativeCount += derivativeCount * (derivativeCount + 1) / 2
        End If
        If Math.Max(CDbl(visitCount) * visitCount, moments * Math.Max(1, derivativeCount)) > MaximumWorkDoubles Then
            issues.Add(Issue("mmrm.workspace", "The visit covariance and requested inference workspace exceed the 128 MiB worksheet limit. Reduce the number of visits or choose a simpler covariance/inference option.", "options.covariance"))
            Return
        End If
        If TypeOf covariance Is IdentityR OrElse TypeOf covariance Is DiagonalHeterogeneousR Then Return
        Dim lags As New HashSet(Of Integer)
        Dim pairs As New HashSet(Of Long)
        For Each block In blocks.Blocks
            cancellation.ThrowIfCancellationRequested()
            Dim ids = block.VisitIndex
            For i = 0 To ids.Length - 1
                For j = 0 To i - 1
                    Dim lag = Math.Abs(ids(i) - ids(j))
                    If lag > 0 Then
                        lags.Add(lag)
                        If TypeOf covariance Is UnstructuredR Then pairs.Add(CLng(ids(j)) * visitCount + ids(i))
                    End If
                Next
            Next
        Next
        Dim available = lags.Count > 0
        If TypeOf covariance Is UnstructuredR Then available = pairs.Count = CLng(visitCount) * (visitCount - 1) \ 2
        If TypeOf covariance Is ToeplitzR OrElse TypeOf covariance Is HeterogeneousToeplitzR Then available = lags.Count = visitCount - 1
        If TypeOf covariance Is AR1R OrElse TypeOf covariance Is HeterogeneousAR1R Then available = lags.Any(Function(lag) lag Mod 2 = 1)
        If Not available Then issues.Add(Issue("mmrm.covariance-support", "The retained within-subject visit pairs cannot identify every parameter of the selected covariance structure.", "options.covariance"))
    End Sub

    Public Shared Function RunRangeSet(input As SpreadsheetRangeSetData, options As MmrmAnalysisOptions,
                                       Optional cancellation As CancellationToken = Nothing) As MmrmAnalysisResult
        Return RunPrepared(Prepare(input, options, cancellation), options, cancellation)
    End Function

    Public Shared Function RunRange(input As SpreadsheetRangeData, options As MmrmAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As MmrmAnalysisResult
        Return RunPrepared(Prepare(input, options, cancellation), options, cancellation)
    End Function

    Private Shared Function RunPrepared(parsed As SpreadsheetTypedParseResult(Of PreparedMmrmInput), options As MmrmAnalysisOptions,
                                        cancellation As CancellationToken) As MmrmAnalysisResult
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedMmrmInput, options As MmrmAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As MmrmAnalysisResult
        options = If(options, MmrmAnalysisOptions.Defaults())
        Dim validation = Validate(input, options, cancellation)
        If Not validation.IsValid Then Throw New SpreadsheetInputValidationException(validation)
        Dim request = input.Request(options)
        If input.Options IsNot options AndAlso (input.Options.PostHoc IsNot Nothing OrElse options.PostHoc IsNot Nothing) Then
            input = New PreparedMmrmInput(input.Model, options, input.Roles, input.Data, input.Validation)
        End If
        Dim coreRequest = request.CreateCoreRequest()
        coreRequest.CancellationRequested = Function() cancellation.IsCancellationRequested
        Dim fit As MixedModelResult
        Using scope = CoreServices.Regression.UseRequestCancellation(cancellation)
            Try
                fit = New MMRM(coreRequest).Fit()
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                                         TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is ApplicationException
                cancellation.ThrowIfCancellationRequested()
                Return MmrmAnalysisResult.Create(input, request, options.Report, Nothing, ex.Message, cancellation, options.PostHoc)
            End Try
            cancellation.ThrowIfCancellationRequested()
            If fit.Cancelled Then Throw New OperationCanceledException("MMRM calculation cancelled.", cancellation)
            Try
                Return MmrmAnalysisResult.Create(input, request, options.Report, fit, Nothing, cancellation, options.PostHoc)
            Finally
                fit.ReleaseLargePostEstimationWorkspaces()
            End Try
        End Using
    End Function

    Friend Shared Function Issue(code As String, message As String, field As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, field)
    End Function

    Private Shared Function Invalid(code As String, message As String, field As String) As SpreadsheetTypedParseResult(Of PreparedMmrmInput)
        Return New SpreadsheetTypedParseResult(Of PreparedMmrmInput)(Nothing, New SpreadsheetValidationReport({Issue(code, message, field)}))
    End Function
End Class
