Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public NotInheritable Class LmmAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Private ReadOnly _model As SpreadsheetModelParseOptions
    Private ReadOnly _options As MixedModelWorkflowOptions
    Private ReadOnly _report As MixedModelReportOptions

    Public Sub New(model As SpreadsheetModelParseOptions, subjectColumn As Integer, visitColumn As Nullable(Of Integer),
                   options As MixedModelWorkflowOptions, Optional report As MixedModelReportOptions = Nothing,
                   Optional randomTerms As IReadOnlyList(Of String) = Nothing)
        _model = MmrmAnalysisOptions.CopyModel(If(model, New SpreadsheetModelParseOptions()))
        _options = If(options, MixedModelWorkflowOptions.Defaults(MixedModelWorkflowKind.LMM)).Copy()
        _options.FixedIntercept = _model.IncludeIntercept
        _report = If(report, New MixedModelReportOptions With {
            .Residuals = True, .ResidualCovariance = False, .RandomEffects = False,
            .EstimatedMeans = False, .ChangeFromBaseline = False, .DifferenceInChange = False,
            .Contrast = MixedModelContrastSelection.None}).Copy()
        Me.SubjectColumn = subjectColumn
        Me.VisitColumn = visitColumn
        Me.RandomTerms = Array.AsReadOnly(If(randomTerms, Array.Empty(Of String)()).ToArray())
    End Sub

    Public Shared Function Defaults() As LmmAnalysisOptions
        Return New LmmAnalysisOptions(New SpreadsheetModelParseOptions With {
            .ResponseColumnIndex = 0, .PredictorColumnIndices = Array.Empty(Of Integer)(),
            .Missing = SpreadsheetIncompleteObservationPolicy.Skip},
            1, Nothing, MixedModelWorkflowOptions.Defaults(MixedModelWorkflowKind.LMM))
    End Function

    Public ReadOnly Property Model As SpreadsheetModelParseOptions
        Get
            Dim snapshot = MmrmAnalysisOptions.CopyModel(_model)
            snapshot.CellPolicy.Errors = If(snapshot.Missing = SpreadsheetIncompleteObservationPolicy.Skip,
                SpreadsheetErrorPolicy.TreatAsMissing, SpreadsheetErrorPolicy.Reject)
            Return snapshot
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
    Public ReadOnly Property SubjectColumn As Integer
    Public ReadOnly Property VisitColumn As Nullable(Of Integer)
    Public ReadOnly Property RandomTerms As IReadOnlyList(Of String)

    Friend Function SameDesign(other As LmmAnalysisOptions) As Boolean
        If other Is Nothing Then Return False
        Dim right = other._model
        Return SubjectColumn = other.SubjectColumn AndAlso Nullable.Equals(VisitColumn, other.VisitColumn) AndAlso
            _model.Header = right.Header AndAlso _model.Missing = right.Missing AndAlso
            _model.ResponseColumnIndex = right.ResponseColumnIndex AndAlso _model.IncludeIntercept = right.IncludeIntercept AndAlso
            _model.AllowAbsoluteColumnLetters = right.AllowAbsoluteColumnLetters AndAlso
            _model.AllowRelativeColumnLetters = right.AllowRelativeColumnLetters AndAlso
            _model.AllowQuotedVariableNames = right.AllowQuotedVariableNames AndAlso
            _model.MaximumExpandedColumns = right.MaximumExpandedColumns AndAlso _model.MinimumCompleteRows = right.MinimumCompleteRows AndAlso
            String.Equals(_model.FormulaText, right.FormulaText, StringComparison.Ordinal) AndAlso
            MmrmAnalysisOptions.SameColumns(_model.PredictorColumnIndices, right.PredictorColumnIndices) AndAlso
            MmrmAnalysisOptions.SameColumns(_model.CategoricalColumnIndices, right.CategoricalColumnIndices)
    End Function
End Class

Public NotInheritable Class PreparedLmmInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput, options As LmmAnalysisOptions, roles As MixedModelRangeRoles,
                   data As MixedModelWorkflowData, validation As SpreadsheetValidationReport, startColumn As Integer)
        Me.Model = model
        Me.Options = options
        Me.Roles = roles
        Me.Data = data
        Me.Validation = validation
        ResponseWorksheetColumn = startColumn + options.Model.ResponseColumnIndex
        SubjectWorksheetColumn = startColumn + options.SubjectColumn
        If options.VisitColumn.HasValue Then VisitWorksheetColumn = startColumn + options.VisitColumn.Value
        VisitLevels = Array.AsReadOnly(roles.Visits.Distinct().OrderBy(Function(value) value).ToArray())
        Subjects = Array.AsReadOnly(roles.Subjects.Distinct().ToArray())
        ExcludedRowIds = Array.AsReadOnly(roles.Omissions.Select(Function(item) item.Row.WorksheetRow).ToArray())

        Dim references As New Dictionary(Of Integer, Double)
        For Each factor In model.CategoricalColumns
            Dim key = "V" & factor.SelectedColumn.ToString(CultureInfo.InvariantCulture)
            Dim term = roles.Spec.TermSpecs(RegressionDesignCore.MakeCategoricalEffectKey(key))
            references(factor.SelectedColumn) = If(term.ReferenceValue, factor.Levels.Min(Function(level) level.Code))
        Next
        ReferenceCodes = New ObjectModel.ReadOnlyDictionary(Of Integer, Double)(references)
        Dim decision = Request(options).Decision
        EffectiveFitMethod = decision.EffectiveMethod
        EffectiveInference = decision.EffectiveInference
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property VisitLevels As IReadOnlyList(Of Double)
    Public ReadOnly Property Subjects As IReadOnlyList(Of Object)
    Public ReadOnly Property SubjectCount As Integer
        Get
            Return Subjects.Count
        End Get
    End Property
    Public ReadOnly Property ResponseWorksheetColumn As Integer
    Public ReadOnly Property SubjectWorksheetColumn As Integer
    Public ReadOnly Property VisitWorksheetColumn As Nullable(Of Integer)
    Public ReadOnly Property ExcludedRowIds As IReadOnlyList(Of Integer)
    Public ReadOnly Property ReferenceCodes As IReadOnlyDictionary(Of Integer, Double)
    Public ReadOnly Property EffectiveFitMethod As MixedModelFitMethod
    Public ReadOnly Property EffectiveInference As MixedModelFixedInferenceMethod
    Friend ReadOnly Property Options As LmmAnalysisOptions
    Friend ReadOnly Property Roles As MixedModelRangeRoles
    Friend ReadOnly Property Data As MixedModelWorkflowData

    Friend Function Request(options As LmmAnalysisOptions) As MixedModelWorkflowRequest
        Return New MixedModelWorkflowRequest(MixedModelWorkflowKind.LMM, Data, Model.ResponseName, Roles.SubjectName, Roles.VisitName,
            Model.PredictorNames.ToArray(), {"(Intercept)"},
            RegressionEffectModel.FromProjection(Roles.Spec.EffectItems, Roles.Spec.TermSpecs, Model.IncludesIntercept),
            RegressionEffectModel.FromProjection(Array.Empty(Of String)(), New Dictionary(Of String, TermSpec)(StringComparer.Ordinal), True),
            Model.NormalizedFormula, "Random intercept only", options.Options)
    End Function
End Class

Public NotInheritable Class LmmApplicationService
    Private Const MaximumWorkDoubles As Double = 128.0R * 1024 * 1024 / 8

    Private Sub New()
    End Sub

    Public Shared Function ValidateArtifactReceipt(input As PreparedLmmInput, document As OutputDocument) As Boolean
        If input Is Nothing Then Return False
        Return MixedModelArtifactReceipt.Matches(input.Model, input.Roles, input.Request(input.Options), input.Options.Report,
            input.ExcludedRowIds, document)
    End Function

    Public Shared Function Prepare(input As SpreadsheetRangeSetData, options As LmmAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedLmmInput)
        cancellation.ThrowIfCancellationRequested()
        If input?.Ranges Is Nothing OrElse input.Ranges.Count <> 1 Then
            Return Invalid("lmm.selection", "Select one rectangular worksheet source for LMM.", "ranges")
        End If
        Return Prepare(input.Ranges(0), options, cancellation)
    End Function

    Public Shared Function Prepare(input As SpreadsheetRangeData, options As LmmAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedLmmInput)
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse input.StartRow <= 0 OrElse input.StartColumn <= 0 OrElse
            CLng(input.StartRow) + input.RowCount - 1 > SpreadsheetRangeAddress.ExcelMaxRows OrElse
            CLng(input.StartColumn) + input.ColumnCount - 1 > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
            CLng(input.RowCount) * input.ColumnCount > New InputSizeLimits().MaxRangeCells Then
            Return Invalid("lmm.selection", "Select a worksheet range with physical coordinates within the input limit.", "ranges")
        End If
        options = If(options, LmmAnalysisOptions.Defaults())
        Dim selectionIssues As New List(Of SpreadsheetValidationIssue)
        ValidateSelections(options, selectionIssues)
        If selectionIssues.Count > 0 Then Return New SpreadsheetTypedParseResult(Of PreparedLmmInput)(Nothing, New SpreadsheetValidationReport(selectionIssues))

        Dim config = options.Model
        If config.FormulaText IsNot Nothing AndAlso config.FormulaText.Length > 2048 Then
            Return Invalid("lmm.formula-limit", "Use at most 2,048 characters in the fixed-effect formula.", "options.formula")
        End If
        If options.VisitColumn.HasValue AndAlso options.VisitColumn.Value < 0 Then
            Return Invalid("lmm.roles", "Choose a visit column in the selected range or leave the visit role empty.", "visit")
        End If
        Dim visit = options.VisitColumn.GetValueOrDefault(-1)
        If config.PredictorColumnIndices Is Nothing Then
            config.PredictorColumnIndices = Enumerable.Range(0, Math.Max(0, input.ColumnCount)).
                Where(Function(index) index <> config.ResponseColumnIndex AndAlso index <> options.SubjectColumn AndAlso index <> visit).ToArray()
        End If
        config.MaximumExpandedColumns = Math.Min(128, config.MaximumExpandedColumns)
        config.RejectRankDeficiency = True
        config.Cancellation = cancellation
        config.MixedModelRange = New MixedModelRangeRoles(options.SubjectColumn, visit, isLmm:=True)
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedLmmInput)(Nothing, parsed.Validation)

        Dim model = parsed.Data
        Dim roles = config.MixedModelRange
        Dim randomDesign(model.ObservationCount - 1, 0) As Double
        For row = 0 To model.ObservationCount - 1
            randomDesign(row, 0) = 1.0R
        Next
        Dim data = MixedModelWorkflowData.FromArrays(MixedModelWorkflowKind.LMM, model.Response, model.DesignMatrix,
            roles.Subjects, If(visit < 0, Nothing, roles.Visits), model.SourceRows.Select(Function(row) row.WorksheetRow).ToArray(), randomDesign)
        Dim prepared As New PreparedLmmInput(model, options, roles, data, parsed.Validation, input.StartColumn)
        Dim validation = Validate(prepared, options, cancellation)
        Return New SpreadsheetTypedParseResult(Of PreparedLmmInput)(If(validation.IsValid, prepared, Nothing), validation)
    End Function

    Public Shared Function Validate(input As PreparedLmmInput, options As LmmAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse Not input.Options.SameDesign(options) Then
            Return New SpreadsheetValidationReport({Issue("lmm.design-changed", "Validate the current LMM roles and fixed-effect design before running.", "design")})
        End If

        Dim issues = input.Validation.Issues.ToList()
        ValidateSelections(options, issues)
        Dim request = input.Request(options)
        For Each diagnostic In request.Validation.Diagnostics
            If diagnostic.Code = "mixed.fit.reml" Then
                issues.Add(New SpreadsheetValidationIssue("lmm.fit-reml", SpreadsheetValidationSeverity.Warning,
                    "Kenward–Roger inference uses REML. Your requested ML fit will run as REML.", "options.fit"))
            ElseIf diagnostic.Blocking Then
                issues.Add(Issue(diagnostic.Code, diagnostic.Message, diagnostic.FieldPath))
            End If
        Next

        Dim data = request.Data.CoreData
        If data Is Nothing Then Return New SpreadsheetValidationReport(issues)
        Dim response = input.Model.Response
        If data.NoSubjects < 2 OrElse data.Nobs <= data.P Then
            issues.Add(Issue("lmm.support", "Use at least two subjects and more retained observations than fixed coefficients.", "design"))
        ElseIf data.MaxClusterSize() < 2 Then
            issues.Add(Issue("lmm.repeated-support", "At least one subject must have repeated observations to distinguish random-intercept and residual variances.", "subject"))
        ElseIf input.Model.IncludesIntercept AndAlso response.All(Function(value) value = response(0)) Then
            issues.Add(Issue("lmm.constant-response", "A constant response with a fixed intercept cannot identify positive residual variation.", "response"))
        ElseIf request.Decision.EffectiveMethod = MixedModelFitMethod.REML AndAlso Not RemlHasRandomInformation(data, cancellation) Then
            issues.Add(Issue("lmm.covariance-information", "REML needs at least two residual directions and a subject-constant direction outside the fixed design to distinguish both variances.", "design"))
        End If

        ' The engine forms dense subject blocks and a representative R matrix.
        ' KR additionally builds two first- and three second-derivative blocks.
        Dim derivativeCount = If(request.Decision.EffectiveInference = MixedModelFixedInferenceMethod.KenwardRoger, 5, 1)
        Dim covarianceSize = Math.Max(data.MaxClusterSize(), input.VisitLevels.Count)
        Dim blockElements = data.Blocks.Sum(Function(block) CDbl(block.Nobs) * block.Nobs)
        If Math.Max(CDbl(covarianceSize) * covarianceSize, blockElements * derivativeCount) > MaximumWorkDoubles Then
            issues.Add(Issue("lmm.workspace", "The requested covariance and inference workspace exceed the 128 MiB worksheet limit. Reduce the size of the subject blocks or choose simpler inference.", "options.covariance"))
        End If
        Return New SpreadsheetValidationReport(issues)
    End Function

    Private Shared Function RemlHasRandomInformation(data As MixedModelBlockData, cancellation As CancellationToken) As Boolean
        If data.Nobs - data.P < 2 Then Return False
        If data.P < data.NoSubjects Then Return True

        ' Within-subject contrasts annihilate every random-intercept column.
        ' If their rank on X leaves a full subject-count null space, X already
        ' contains all subject indicators and REML cannot identify G.
        Dim within(data.Nobs - data.NoSubjects - 1, data.P - 1) As Double
        Dim row = 0
        For Each block In data.Blocks
            cancellation.ThrowIfCancellationRequested()
            Dim x = block.X
            For i = 1 To block.Nobs - 1
                For j = 0 To data.P - 1
                    within(row, j) = x(i, j) - x(0, j)
                Next
                row += 1
            Next
        Next
        Return data.P - SpreadsheetModelInputCompiler.EstimateRank(within, True) < data.NoSubjects
    End Function

    Private Shared Sub ValidateSelections(options As LmmAnalysisOptions, issues As List(Of SpreadsheetValidationIssue))
        Dim fitting = options.Options
        If fitting.FitMethod <> "ML" AndAlso fitting.FitMethod <> "REML" Then
            issues.Add(Issue("lmm.fit-method", "Choose ML or REML for the covariance fit.", "options.fit"))
        End If
        Select Case fitting.Inference
            Case "Large-sample normal", "Residual DF", "Kenward-Roger"
            Case Else
                issues.Add(Issue("lmm.inference", "Choose large-sample normal, residual DF, or Kenward–Roger. Satterthwaite and between-within are unavailable for Office LMM.", "options.inference"))
        End Select
        If Not fitting.RandomIntercept Then
            issues.Add(Issue("lmm.random-intercept", "Enable the random intercept for this LMM workflow.", "options.randomIntercept"))
        End If
        If options.RandomTerms.Count > 0 Then
            issues.Add(Issue("lmm.random-terms", "Office LMM supports a single random intercept. Remove random slopes and other random terms.", "options.randomTerms"))
        End If
        If fitting.RandomStructure <> "Random Intercept" Then
            issues.Add(Issue("lmm.random-covariance", "Choose Random Intercept for the G covariance structure.", "options.randomStructure"))
        End If
        If fitting.ResidualStructure <> "Identity" Then
            issues.Add(Issue("lmm.residual-covariance", "Choose Identity for R. Office LMM fits only this identifiable random-intercept combination. A free compound symmetry or unstructured R may duplicate the random-intercept covariance.", "options.covariance"))
        End If
        Select Case fitting.Optimizer
            Case "AI/Fisher scoring (default)", "Projected BFGS (auto gradient)", "Projected BFGS (analytic gradient)", "Projected BFGS (finite-difference gradient)"
            Case Else
                issues.Add(Issue("lmm.optimizer", "Choose a supported covariance optimizer.", "options.optimizer"))
        End Select
        Select Case fitting.Gradient
            Case "Auto (analytic where available)", "Analytic score", "Analytic score + finite-difference validation", "Numerical finite difference"
            Case Else
                issues.Add(Issue("lmm.gradient", "Choose a supported covariance gradient.", "options.gradient"))
        End Select
        Dim reportOptions = options.Report
        For Each diagnostic In MixedModelReportPolicy.Validate(reportOptions).Diagnostics
            issues.Add(Issue(diagnostic.Code, diagnostic.Message, If(diagnostic.Code = "mixed.report.alpha", "options.alpha", diagnostic.FieldPath)))
        Next
        Dim alpha = reportOptions.Alpha
        If alpha > 0 AndAlso alpha < 1 AndAlso 1 - alpha / 2 >= 1 Then
            issues.Add(Issue("lmm.alpha-precision", "Choose an alpha large enough for a representable confidence level.", "options.alpha"))
        End If
    End Sub

    Public Shared Function RunRangeSet(input As SpreadsheetRangeSetData, options As LmmAnalysisOptions,
                                       Optional cancellation As CancellationToken = Nothing) As LmmAnalysisResult
        Return RunPrepared(Prepare(input, options, cancellation), options, cancellation)
    End Function

    Public Shared Function RunRange(input As SpreadsheetRangeData, options As LmmAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As LmmAnalysisResult
        Return RunPrepared(Prepare(input, options, cancellation), options, cancellation)
    End Function

    Private Shared Function RunPrepared(parsed As SpreadsheetTypedParseResult(Of PreparedLmmInput), options As LmmAnalysisOptions,
                                        cancellation As CancellationToken) As LmmAnalysisResult
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedLmmInput, options As LmmAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As LmmAnalysisResult
        options = If(options, LmmAnalysisOptions.Defaults())
        Dim validation = Validate(input, options, cancellation)
        If Not validation.IsValid Then Throw New SpreadsheetInputValidationException(validation)
        Dim request = input.Request(options)
        Dim coreRequest = request.CreateCoreRequest()
        coreRequest.CancellationRequested = Function() cancellation.IsCancellationRequested

        Using scope = CoreServices.Regression.UseRequestCancellation(cancellation)
            Dim fit As MixedModelResult
            Try
                fit = New LMM(coreRequest).Fit()
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                                         TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is ApplicationException
                cancellation.ThrowIfCancellationRequested()
                Return LmmAnalysisResult.Create(input, request, options.Report, Nothing, ex.Message, cancellation)
            End Try
            Try
                cancellation.ThrowIfCancellationRequested()
                If fit.Cancelled Then Throw New OperationCanceledException("LMM calculation cancelled.", cancellation)
                Return LmmAnalysisResult.Create(input, request, options.Report, fit, Nothing, cancellation)
            Finally
                fit.ReleaseLargePostEstimationWorkspaces()
            End Try
        End Using
    End Function

    Private Shared Function Issue(code As String, message As String, field As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, field)
    End Function

    Private Shared Function Invalid(code As String, message As String, field As String) As SpreadsheetTypedParseResult(Of PreparedLmmInput)
        Return New SpreadsheetTypedParseResult(Of PreparedLmmInput)(Nothing, New SpreadsheetValidationReport({Issue(code, message, field)}))
    End Function
End Class
