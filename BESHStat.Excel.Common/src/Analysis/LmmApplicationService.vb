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

    Friend Function SameRandomDesign(other As LmmAnalysisOptions) As Boolean
        Return other IsNot Nothing AndAlso _options.RandomIntercept = other._options.RandomIntercept AndAlso
            String.Equals(_options.RandomStructure, other._options.RandomStructure, StringComparison.Ordinal) AndAlso
            RandomTerms.SequenceEqual(other.RandomTerms, StringComparer.Ordinal)
    End Function
End Class

Public NotInheritable Class PreparedLmmInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput, options As LmmAnalysisOptions, roles As MixedModelRangeRoles,
                   data As MixedModelWorkflowData, validation As SpreadsheetValidationReport, source As SpreadsheetRangeData,
                   randomModel As SpreadsheetModelInput, randomRoles As MixedModelRangeRoles)
        Me.Model = model
        Me.Options = options
        Me.Roles = roles
        Me.Data = data
        Me.Validation = validation
        SourceStartRow = source.StartRow
        SourceStartColumn = source.StartColumn
        SourceRowCount = source.RowCount
        SourceColumnCount = source.ColumnCount
        ResponseWorksheetColumn = source.StartColumn + options.Model.ResponseColumnIndex
        SubjectWorksheetColumn = source.StartColumn + options.SubjectColumn
        If options.VisitColumn.HasValue Then VisitWorksheetColumn = source.StartColumn + options.VisitColumn.Value
        VisitLevels = Array.AsReadOnly(roles.Visits.Distinct().OrderBy(Function(value) value).ToArray())
        Subjects = Array.AsReadOnly(roles.Subjects.Distinct().ToArray())
        ExcludedRowIds = Array.AsReadOnly(roles.Omissions.Select(Function(item) item.Row.WorksheetRow).ToArray())

        ReferenceCodes = References(model, roles)
        RandomReferenceCodes = References(randomModel, randomRoles)
        Me.RandomModel = randomModel
        RandomNames = If(randomModel Is Nothing, Array.AsReadOnly({"(Intercept)"}), randomModel.PredictorNames)
        RandomEffects = If(randomRoles Is Nothing,
            RegressionEffectModel.FromProjection(Array.Empty(Of String)(), New Dictionary(Of String, TermSpec)(StringComparer.Ordinal), True),
            RegressionEffectModel.FromProjection(randomRoles.Spec.EffectItems, randomRoles.Spec.TermSpecs, options.Options.RandomIntercept))
        Dim authored As IEnumerable(Of String) = If(options.Options.RandomIntercept, {"1"}.Concat(options.RandomTerms), options.RandomTerms)
        RandomFormula = "(" & String.Join(" + ", authored) & " | " & roles.SubjectName & ")"
        Dim requestWithDesign = Request(options)
        EffectiveRandomStructure = requestWithDesign.Fitting.Random.EffectiveName
        Dim decision = requestWithDesign.Decision
        EffectiveFitMethod = decision.EffectiveMethod
        EffectiveInference = decision.EffectiveInference
    End Sub

    Private Shared Function References(model As SpreadsheetModelInput, roles As MixedModelRangeRoles) As IReadOnlyDictionary(Of Integer, Double)
        Dim codes As New Dictionary(Of Integer, Double)
        If model Is Nothing Then Return New ObjectModel.ReadOnlyDictionary(Of Integer, Double)(codes)
        For Each factor In model.CategoricalColumns
            Dim key = "V" & factor.SelectedColumn.ToString(CultureInfo.InvariantCulture)
            Dim term = roles.Spec.TermSpecs(RegressionDesignCore.MakeCategoricalEffectKey(key))
            codes(factor.SelectedColumn) = If(term.ReferenceValue, factor.Levels.Min(Function(level) level.Code))
        Next
        Return New ObjectModel.ReadOnlyDictionary(Of Integer, Double)(codes)
    End Function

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
    Public ReadOnly Property RandomReferenceCodes As IReadOnlyDictionary(Of Integer, Double)
    Public ReadOnly Property RandomNames As IReadOnlyList(Of String)
    Public ReadOnly Property RandomFormula As String
    Public ReadOnly Property EffectiveRandomStructure As String
    Public ReadOnly Property EffectiveFitMethod As MixedModelFitMethod
    Public ReadOnly Property EffectiveInference As MixedModelFixedInferenceMethod
    Public ReadOnly Property KenwardRogerQualified As Boolean
        Get
            Return Options.RandomTerms.Count = 0 AndAlso Options.Options.RandomStructure = "Random Intercept"
        End Get
    End Property
    Friend ReadOnly Property Options As LmmAnalysisOptions
    Friend ReadOnly Property Roles As MixedModelRangeRoles
    Friend ReadOnly Property Data As MixedModelWorkflowData
    Friend ReadOnly Property RandomModel As SpreadsheetModelInput
    Friend ReadOnly Property RandomEffects As RegressionEffectModel
    Friend ReadOnly Property SourceStartRow As Integer
    Friend ReadOnly Property SourceStartColumn As Integer
    Friend ReadOnly Property SourceRowCount As Integer
    Friend ReadOnly Property SourceColumnCount As Integer

    Friend Function Request(options As LmmAnalysisOptions) As MixedModelWorkflowRequest
        Return New MixedModelWorkflowRequest(MixedModelWorkflowKind.LMM, Data, Model.ResponseName, Roles.SubjectName, Roles.VisitName,
            Model.PredictorNames.ToArray(), RandomNames.ToArray(),
            RegressionEffectModel.FromProjection(Roles.Spec.EffectItems, Roles.Spec.TermSpecs, Model.IncludesIntercept),
            RandomEffects, Model.NormalizedFormula, RandomFormula, options.Options)
    End Function
End Class

Public NotInheritable Class LmmApplicationService
    Private Const MaximumWorkDoubles As Double = 128.0R * 1024 * 1024 / 8
    Private Const MaximumRandomColumns As Integer = 12
    Friend Const ExpandedKenwardRogerHold As String =
        "Kenward–Roger denominators for expanded random designs are not qualified against matching references. Ordinary estimates and covariance are available. Choose Wald normal or residual degrees of freedom and run again for worksheet output."

    Private Sub New()
    End Sub

    Public Shared Function RandomCovarianceChoices() As IReadOnlyList(Of String)
        Return Array.AsReadOnly(MixedModelFittingOptions.RandomChoices().Where(Function(choice) choice <> "None").ToArray())
    End Function

    Public Shared Function ValidateArtifactReceipt(input As PreparedLmmInput, document As OutputDocument) As Boolean
        If input Is Nothing Then Return False
        Return MixedModelArtifactReceipt.Matches(input.Model, input.Roles, input.Request(input.Options), input.Options.Report,
            input.ExcludedRowIds, document, lmmRandomDesign:=input.RandomModel?.DesignMatrix)
    End Function

    ''' <param name="pinnedSourceIdentity">A host-verified source lease identity for captures whose workbook ID is unavailable.</param>
    Public Shared Function CaptureComparisonSummary(input As PreparedLmmInput, document As OutputDocument,
                                                     Optional pinnedSourceIdentity As String = Nothing) As LmmComparisonSummary
        If Not ValidateArtifactReceipt(input, document) Then Return Nothing
        Return New LmmComparisonSummary(input, document, pinnedSourceIdentity)
    End Function

    Public Shared Function Compare(current As LmmComparisonSummary, comparator As LmmComparisonSummary) As LmmModelComparison
        Return LmmModelComparison.Compare(current, comparator)
    End Function

    Public Shared Function Compare(currentInput As PreparedLmmInput, currentDocument As OutputDocument,
                                   comparatorInput As PreparedLmmInput, comparatorDocument As OutputDocument) As LmmModelComparison
        Return Compare(CaptureComparisonSummary(currentInput, currentDocument), CaptureComparisonSummary(comparatorInput, comparatorDocument))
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
            Not InputSizeLimits.FitsOfficeSnapshot(input, cancellation) Then
            Return Invalid("lmm.selection", "Select a worksheet range with physical coordinates within the worksheet snapshot resource limit.", "ranges")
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
        Dim randomModel As SpreadsheetModelInput = Nothing
        Dim randomRoles As MixedModelRangeRoles = Nothing
        Dim parsed As SpreadsheetTypedParseResult(Of SpreadsheetModelInput)
        If options.RandomTerms.Count = 0 Then
            parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        Else
            Dim randomConfig = options.Model
            randomConfig.PredictorColumnIndices = Enumerable.Range(0, input.ColumnCount).
                Where(Function(index) index <> config.ResponseColumnIndex AndAlso index <> options.SubjectColumn).ToArray()
            randomConfig.CategoricalColumnIndices = Nothing
            randomConfig.FormulaText = String.Join(" + ", options.RandomTerms)
            randomConfig.IncludeIntercept = options.Options.RandomIntercept
            randomConfig.MaximumExpandedColumns = Math.Min(MaximumRandomColumns, config.MaximumExpandedColumns)
            randomConfig.RejectRankDeficiency = True
            randomConfig.Cancellation = cancellation
            randomRoles = New MixedModelRangeRoles(options.SubjectColumn, visit, isLmm:=True)
            randomConfig.MixedModelRange = randomRoles

            Dim omissions As New List(Of LinearModelOmission)
            Dim fixedAdmission = SpreadsheetModelInputCompiler.DiscoverLmmOmissions(input, config, omissions)
            Dim randomAdmission = SpreadsheetModelInputCompiler.DiscoverLmmOmissions(input, randomConfig, omissions)
            Dim issues = fixedAdmission.Issues.Concat(randomAdmission.Issues).
                GroupBy(Function(item) New With {Key item.Code, Key item.Severity, Key item.FieldPath,
                    Key item.SelectedRow, Key item.SelectedColumn, Key item.Message}).
                Select(Function(group) group.First()).ToList()
            If Not fixedAdmission.IsValid OrElse Not randomAdmission.IsValid Then
                Return New SpreadsheetTypedParseResult(Of PreparedLmmInput)(Nothing, New SpreadsheetValidationReport(issues))
            End If
            Dim joint = omissions.GroupBy(Function(item) item.Row.SelectedRow).OrderBy(Function(rows) rows.Key).
                Select(Function(rows) New LinearModelOmission(rows.First().Row, String.Join("; ", rows.Select(Function(row) row.Reason).Distinct()))).ToArray()
            Dim excluded As New HashSet(Of Integer)(joint.Select(Function(item) item.Row.SelectedRow))
            Dim randomParsed = SpreadsheetModelInputCompiler.CompileLmmDesign(input, randomConfig, excluded)
            parsed = SpreadsheetModelInputCompiler.CompileLmmDesign(input, config, excluded)
            issues.AddRange(randomParsed.Validation.Issues)
            issues.AddRange(parsed.Validation.Issues)
            Dim jointValidation As New SpreadsheetValidationReport(issues)
            If Not parsed.Success OrElse Not randomParsed.Success Then
                Return New SpreadsheetTypedParseResult(Of PreparedLmmInput)(Nothing, jointValidation)
            End If
            randomModel = randomParsed.Data
            If Not parsed.Data.SourceRows.Select(Function(row) row.WorksheetRow).
                SequenceEqual(randomModel.SourceRows.Select(Function(row) row.WorksheetRow)) Then
                Return Invalid("lmm.random-axis", "Fixed and random designs require the same retained worksheet rows.", "options.randomTerms")
            End If
            If randomRoles.Spec.EffectItems.Count <> options.RandomTerms.Count Then
                Return Invalid("lmm.random-terms", "Each selected random term must resolve to one authored effect.", "options.randomTerms")
            End If
            config.MixedModelRange.SetOmissions(joint)
            parsed = New SpreadsheetTypedParseResult(Of SpreadsheetModelInput)(parsed.Data, jointValidation)
        End If
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedLmmInput)(Nothing, parsed.Validation)

        Dim model = parsed.Data
        Dim roles = config.MixedModelRange
        Dim randomDesign = If(randomModel Is Nothing, UdfLmmInputPreparation.AddInterceptColumn(Nothing, model.ObservationCount),
                              randomModel.DesignMatrix)
        Dim data = MixedModelWorkflowData.FromArrays(MixedModelWorkflowKind.LMM, model.Response, model.DesignMatrix,
            roles.Subjects, If(visit < 0, Nothing, roles.Visits), model.SourceRows.Select(Function(row) row.WorksheetRow).ToArray(), randomDesign)
        Dim prepared As New PreparedLmmInput(model, options, roles, data, parsed.Validation, input, randomModel, randomRoles)
        Dim validation = Validate(prepared, options, cancellation)
        Return New SpreadsheetTypedParseResult(Of PreparedLmmInput)(If(validation.IsValid, prepared, Nothing), validation)
    End Function

    Public Shared Function Validate(input As PreparedLmmInput, options As LmmAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse Not input.Options.SameDesign(options) Then
            Return New SpreadsheetValidationReport({Issue("lmm.design-changed", "Validate the current LMM roles and fixed-effect design before running.", "design")})
        End If
        If Not input.Options.SameRandomDesign(options) Then
            Return New SpreadsheetValidationReport({Issue("lmm.random-terms", "Validate the current random terms, intercept and covariance before running.", "options.randomTerms")})
        End If

        Dim issues = input.Validation.Issues.ToList()
        ValidateSelections(options, issues)
        Dim request = input.Request(options)
        Dim promoted = MixedModelWorkflowPolicy.PromotedRandomStructure(options.Options.RandomStructure, input.RandomEffects, False)
        If promoted <> options.Options.RandomStructure Then
            issues.Add(Issue("lmm.random-covariance", "The authored random terms require " & promoted & " in place of the selected simple G structure.", "options.randomStructure"))
        End If
        If options.Options.RandomStructure = "Random Intercept + Slope" AndAlso
            request.Decision.EffectiveMethod = MixedModelFitMethod.REML AndAlso options.Options.Optimizer = "AI/Fisher scoring (default)" Then
            issues.Add(Issue("lmm.optimizer-slope-reml",
                "Choose a Projected BFGS optimizer for the simple correlated intercept and slope under REML. AI/Fisher scoring missed the independently verified optimum for this combination.",
                "options.optimizer"))
        End If
        For Each diagnostic In request.Validation.Diagnostics
            If diagnostic.Code = "mixed.fit.reml" Then
                issues.Add(New SpreadsheetValidationIssue("lmm.fit-reml", SpreadsheetValidationSeverity.Warning,
                    "Kenward–Roger inference uses REML. Your requested ML fit will run as REML.", "options.fit"))
            ElseIf diagnostic.Blocking Then
                issues.Add(Issue(diagnostic.Code, diagnostic.Message, diagnostic.FieldPath))
            End If
        Next
        If request.Decision.EffectiveInference = MixedModelFixedInferenceMethod.KenwardRoger AndAlso Not input.KenwardRogerQualified Then
            issues.Add(New SpreadsheetValidationIssue("lmm.kr-qualification", SpreadsheetValidationSeverity.Warning,
                ExpandedKenwardRogerHold, "options.inference"))
        End If

        Dim data = request.Data.CoreData
        If data Is Nothing Then Return New SpreadsheetValidationReport(issues)
        Dim response = input.Model.Response
        If data.NoSubjects < 2 OrElse data.Nobs <= data.P Then
            issues.Add(Issue("lmm.support", "Use at least two subjects and more retained observations than fixed coefficients.", "design"))
        ElseIf data.MaxClusterSize() < 2 Then
            issues.Add(Issue("lmm.repeated-support", "At least one subject must have repeated observations to distinguish random and residual variation in the supported workflow.", "subject"))
        ElseIf input.Model.IncludesIntercept AndAlso response.All(Function(value) value = response(0)) Then
            issues.Add(Issue("lmm.constant-response", "A constant response with a fixed intercept cannot identify positive residual variation.", "response"))
        ElseIf data.Q = 1 AndAlso options.RandomTerms.Count = 0 AndAlso
            request.Decision.EffectiveMethod = MixedModelFitMethod.REML AndAlso Not RemlHasRandomInformation(data, cancellation) Then
            issues.Add(Issue("lmm.covariance-information", "REML needs at least two residual directions and a subject-constant direction outside the fixed design to distinguish both variances.", "design"))
        End If

        ' The engine forms dense subject blocks and a representative R matrix.
        ' KR also stores first and second covariance derivatives by subject.
        Dim parameters = request.Fitting.Random.ParameterCount(data).GetValueOrDefault() +
            request.Fitting.Residual.ParameterCount(data).GetValueOrDefault()
        Dim derivativeCount = If(request.Decision.EffectiveInference = MixedModelFixedInferenceMethod.KenwardRoger AndAlso input.KenwardRogerQualified,
            parameters + (parameters * (parameters + 1)) \ 2, Math.Max(1, parameters))
        Dim covarianceSize = Math.Max(data.MaxClusterSize(), input.VisitLevels.Count)
        Dim blockElements = data.Blocks.Sum(Function(block) CDbl(block.Nobs) * block.Nobs)
        If Math.Max(CDbl(covarianceSize) * covarianceSize, blockElements * derivativeCount) > MaximumWorkDoubles Then
            issues.Add(Issue("lmm.workspace", "The requested covariance and inference workspace exceed the 128 MiB worksheet limit. Reduce the size of the subject blocks or choose simpler inference.", "options.covariance"))
        End If
        If CDbl(data.Nobs) * (data.P + data.Q + 8) > MaximumWorkDoubles Then
            issues.Add(Issue("lmm.output-workspace", "The requested observation table exceeds the worksheet output limit. Reduce the number of rows or terms.", "ranges"))
        End If
        If data.Q > 1 AndAlso Not issues.Any(Function(issue) issue.Severity = SpreadsheetValidationSeverity.Error) Then
            ValidateRandomSupport(data, request.Options.RandomStructure, issues, cancellation)
        End If
        Return New SpreadsheetValidationReport(issues)
    End Function

    Private Shared Sub ValidateRandomSupport(data As MixedModelBlockData, covariance As String,
                                             issues As List(Of SpreadsheetValidationIssue), cancellation As CancellationToken)
        Dim separateVariances = covariance <> "Identity" AndAlso covariance <> "Compound Symmetry (CS)" AndAlso
            covariance <> "Autoregressive (AR1)" AndAlso covariance <> "Toeplitz (TOEP)"
        Dim aliases(data.Q - 1, data.Q - 1) As Boolean
        For i = 1 To data.Q - 1
            For j = 0 To i - 1
                aliases(i, j) = separateVariances
            Next
        Next
        Dim hasFullRepeatedBlock = False
        For Each block In data.Blocks
            cancellation.ThrowIfCancellationRequested()
            Dim z = block.Z
            If Not hasFullRepeatedBlock AndAlso block.Nobs > data.Q Then
                hasFullRepeatedBlock = SpreadsheetModelInputCompiler.EstimateRank(z, True) = data.Q
            End If
            If Not separateVariances Then Continue For
            For i = 1 To data.Q - 1
                For j = 0 To i - 1
                    If aliases(i, j) Then aliases(i, j) = SameOuterProduct(z, i, j)
                Next
            Next
        Next
        For i = 1 To data.Q - 1
            For j = 0 To i - 1
                If Not aliases(i, j) Then Continue For
                issues.Add(Issue("lmm.random-variance-alias", "Two random columns have the same outer product within every subject, so their separate variance components cannot be identified.", "options.randomTerms"))
                Return
            Next
        Next
        If Not hasFullRepeatedBlock Then
            issues.Add(New SpreadsheetValidationIssue("lmm.random-support", SpreadsheetValidationSeverity.Warning,
                "No subject has more observations than random coefficients and a full-rank random design. Individual variance components may be weakly supported.", "options.randomTerms"))
        End If
    End Sub

    Private Shared Function SameOuterProduct(z As Double(,), left As Integer, right As Integer) As Boolean
        ' Two real column vectors have the same outer product exactly when
        ' they agree up to a common sign within this subject.
        Dim same = True, opposite = True
        For row = 0 To z.GetLength(0) - 1
            same = same AndAlso z(row, left) = z(row, right)
            opposite = opposite AndAlso z(row, left) = -z(row, right)
            If Not same AndAlso Not opposite Then Return False
        Next
        Return True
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
        If Not fitting.RandomIntercept AndAlso options.RandomTerms.Count = 0 Then
            issues.Add(Issue("lmm.random-intercept", "Select a random term or enable the random intercept.", "options.randomIntercept"))
        End If
        If options.RandomTerms.Count > MaximumRandomColumns OrElse
            options.RandomTerms.Any(Function(term) String.IsNullOrWhiteSpace(term)) OrElse
            options.RandomTerms.Sum(Function(term) CLng(If(term, String.Empty).Length) + 3L) > 2048 Then
            issues.Add(Issue("lmm.random-terms", "Select at most 12 nonempty random terms with a combined formula of at most 2,048 characters.", "options.randomTerms"))
        End If
        If Not RandomCovarianceChoices().Contains(fitting.RandomStructure, StringComparer.Ordinal) Then
            issues.Add(Issue("lmm.random-covariance", "Choose a supported G covariance structure.", "options.randomStructure"))
        End If
        If fitting.ResidualStructure <> "Identity" Then
            issues.Add(Issue("lmm.residual-covariance", "Choose Identity for the Office R structure. Other R structures require separate review for covariance aliasing with chosen Z and G.", "options.covariance"))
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
        If request.Decision.EffectiveInference = MixedModelFixedInferenceMethod.KenwardRoger AndAlso Not input.KenwardRogerQualified Then
            ' Fit on the disclosed effective REML likelihood and retain descriptive output
            ' without constructing an inference workspace that this workflow will withhold.
            coreRequest.KenwardRogerOptions = Nothing
            coreRequest.UseKenwardRoger = False
            coreRequest.BuildKenwardRogerWorkspace = False
            coreRequest.BuildKenwardRogerSecondDerivatives = False
            coreRequest.FixedInferenceMethod = MixedModelFixedInferenceMethod.WaldNormal
        End If
        coreRequest.CancellationRequested = Function() cancellation.IsCancellationRequested

        Using scope = CoreServices.Regression.UseRequestCancellation(cancellation)
            Dim fit As MixedModelResult
            Try
                fit = New LMM(coreRequest).Fit()
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                                         TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is ApplicationException
                cancellation.ThrowIfCancellationRequested()
                Return LmmAnalysisResult.Create(input, request, options.Report, Nothing, ex.Message, validation, cancellation)
            End Try
            Try
                cancellation.ThrowIfCancellationRequested()
                If fit.Cancelled Then Throw New OperationCanceledException("LMM calculation cancelled.", cancellation)
                Return LmmAnalysisResult.Create(input, request, options.Report, fit, Nothing, validation, cancellation)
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
