Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.survival

Public NotInheritable Class CoxAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Private ReadOnly _model As SpreadsheetModelParseOptions
    Private ReadOnly _options As CoxOptions
    Private ReadOnly _starts As Double()

    Public Sub New(model As SpreadsheetModelParseOptions, statusColumn As Integer, stratumColumn As Integer,
                   options As CoxOptions, Optional starts As Double() = Nothing)
        Me.New(model, statusColumn, stratumColumn, options, starts, Nothing)
    End Sub

    Private Sub New(model As SpreadsheetModelParseOptions, statusColumn As Integer, stratumColumn As Integer,
                    options As CoxOptions, starts As Double(), prediction As CoxPredictionRequest)
        _model = CopyModel(If(model, New SpreadsheetModelParseOptions With {.IncludeIntercept = False}))
        Me.StatusColumn = statusColumn
        Me.StratumColumn = stratumColumn
        _options = If(options, New CoxOptions()).Copy()
        _starts = If(starts Is Nothing, Nothing, DirectCast(starts.Clone(), Double()))
        Me.Prediction = prediction
    End Sub

    Public Shared Function Defaults() As CoxAnalysisOptions
        Return New CoxAnalysisOptions(New SpreadsheetModelParseOptions With {
            .IncludeIntercept = False, .Missing = SpreadsheetIncompleteObservationPolicy.Skip,
            .MinimumCompleteRows = 1}, 1, -1, New CoxOptions())
    End Function

    Public ReadOnly Property Model As SpreadsheetModelParseOptions
        Get
            Return CopyModel(_model)
        End Get
    End Property
    Public ReadOnly Property StatusColumn As Integer
    Public ReadOnly Property StratumColumn As Integer
    Public ReadOnly Property Options As CoxOptions
        Get
            Return _options.Copy()
        End Get
    End Property
    Public ReadOnly Property Starts As Double()
        Get
            Return If(_starts Is Nothing, Nothing, DirectCast(_starts.Clone(), Double()))
        End Get
    End Property
    Public ReadOnly Property Prediction As CoxPredictionRequest

    Public Function WithPrediction(request As CoxPredictionRequest) As CoxAnalysisOptions
        Return New CoxAnalysisOptions(_model, StatusColumn, StratumColumn, _options, _starts, request)
    End Function

    Friend Function SameDesign(other As CoxAnalysisOptions) As Boolean
        If other Is Nothing Then Return False
        Dim right = other._model
        Return StatusColumn = other.StatusColumn AndAlso StratumColumn = other.StratumColumn AndAlso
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

    Private Shared Function SameColumns(left As Integer(), right As Integer()) As Boolean
        Return If(left Is Nothing, right Is Nothing, right IsNot Nothing AndAlso left.SequenceEqual(right))
    End Function

    Private Shared Function CopyModel(model As SpreadsheetModelParseOptions) As SpreadsheetModelParseOptions
        Return New SpreadsheetModelParseOptions With {
            .Header = model.Header, .Missing = model.Missing, .ResponseColumnIndex = model.ResponseColumnIndex,
            .PredictorColumnIndices = If(model.PredictorColumnIndices Is Nothing, Nothing, DirectCast(model.PredictorColumnIndices.Clone(), Integer())),
            .CategoricalColumnIndices = If(model.CategoricalColumnIndices Is Nothing, Nothing, DirectCast(model.CategoricalColumnIndices.Clone(), Integer())),
            .FormulaText = model.FormulaText, .IncludeIntercept = model.IncludeIntercept,
            .AllowAbsoluteColumnLetters = model.AllowAbsoluteColumnLetters, .AllowRelativeColumnLetters = model.AllowRelativeColumnLetters,
            .AllowQuotedVariableNames = model.AllowQuotedVariableNames, .MaximumExpandedColumns = model.MaximumExpandedColumns,
            .MinimumCompleteRows = model.MinimumCompleteRows,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
    End Function
End Class

Friend NotInheritable Class CoxRangeRoles
    Friend Sub New(status As Integer, stratum As Integer)
        Me.Status = status
        Me.Stratum = stratum
    End Sub

    Friend ReadOnly Property Status As Integer
    Friend ReadOnly Property Stratum As Integer
    Friend Property Input As SurvivalInput
    Friend Property Effects As RegressionEffectModel
    Friend Property ColumnEffects As String()
    Friend Property Keys As String()
    Friend Property Omissions As IReadOnlyList(Of LinearModelOmission)
    Friend Property ReferenceCodes As IReadOnlyDictionary(Of Integer, Double)

    Friend Function CheckColumns(width As Integer, time As Integer, predictors As List(Of Integer),
                                 issues As List(Of SpreadsheetValidationIssue)) As Boolean
        If Status >= 0 AndAlso Status < width AndAlso Stratum >= -1 AndAlso Stratum < width AndAlso
            Status <> time AndAlso Stratum <> time AndAlso Status <> Stratum AndAlso
            Not predictors.Contains(Status) AndAlso Not predictors.Contains(Stratum) Then Return True
        issues.Add(CoxApplicationService.Issue("cox.roles", "Select distinct time, status, predictor and optional stratum columns.", "design"))
        Return False
    End Function

    Friend Sub Capture(model As SpreadsheetModelInput, statusName As String, stratumName As String,
                       statusValues As List(Of Double), strata As List(Of SpreadsheetCategoryValue),
                       omitted As List(Of LinearModelOmission), spec As RegressionFormulaDesignSpec, keys As List(Of String))
        Dim rows = model.SourceRows.Select(Function(row) row.WorksheetRow).ToArray()
        Input = New SurvivalInput(New RegressionVector(model.ResponseName, model.Response, rows),
            New RegressionVector(statusName, statusValues.ToArray(), rows),
            strata:=If(Stratum < 0, Nothing, New SurvivalLabels(stratumName, SurvivalApplicationService.CategoryLabels(strata), rows)))
        Effects = RegressionEffectModel.FromProjection(spec.EffectItems, spec.TermSpecs, False)
        model.PredictionDesign = New RegressionPredictionDesign(Effects, keys, Nothing, True, False, False)
        Me.Keys = keys.ToArray()
        Omissions = omitted.AsReadOnly()
        Dim references As New Dictionary(Of Integer, Double)
        For Each factor In model.CategoricalColumns
            Dim key = "V" & factor.SelectedColumn.ToString(Globalization.CultureInfo.InvariantCulture)
            Dim term = spec.TermSpecs(RegressionDesignCore.MakeCategoricalEffectKey(key))
            references(factor.SelectedColumn) = If(term.ReferenceValue, factor.Levels.Min(Function(level) level.Code))
        Next
        ReferenceCodes = references
    End Sub
End Class

Public NotInheritable Class PreparedCoxInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput, design As CoxAnalysisOptions, roles As CoxRangeRoles,
                   validation As SpreadsheetValidationReport)
        Me.Model = model
        Me.Design = design
        Me.Roles = roles
        Me.Validation = validation
        ExcludedRowIds = Array.AsReadOnly(roles.Omissions.Select(Function(item) item.Row.WorksheetRow).OrderBy(Function(row) row).ToArray())
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property ExcludedRowIds As IReadOnlyList(Of Integer)
    Friend ReadOnly Property Design As CoxAnalysisOptions
    Friend ReadOnly Property Roles As CoxRangeRoles
End Class

Public Enum CoxFitStatus
    Converged
    NoEvents
    NoInformation
    SingularInformation
    NonEstimable
    Overflow
    MonotoneLikelihood
    IterationLimit
    InvalidStart
End Enum

Public NotInheritable Class CoxApplicationService
    ' The exact DP's largest allocation is (d+1)*(p*p+p+1) doubles per tie.
    ' Limit a single recurrence workspace and the iterations matrix to 64 MiB apiece.
    Private Const MaximumWorkspaceDoubles As Long = 64L * 1024 * 1024 \ 8

    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeSetData, options As CoxAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedCoxInput)
        cancellation.ThrowIfCancellationRequested()
        If input?.Ranges Is Nothing OrElse input.Ranges.Count <> 1 Then
            Return Invalid("cox.selection", "Select one rectangular Cox source range.", "ranges")
        End If
        Return Prepare(input.Ranges(0), options, cancellation)
    End Function

    Public Shared Function Prepare(input As SpreadsheetRangeData, options As CoxAnalysisOptions,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedCoxInput)
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse input.StartRow <= 0 OrElse input.StartColumn <= 0 Then
            Return Invalid("cox.selection", "Select a worksheet range with physical row and column coordinates.", "ranges")
        End If
        If Not InputSizeLimits.FitsOfficeSnapshot(input, cancellation) Then
            Return Invalid("cox.selection", "The selected rectangle exceeds the worksheet snapshot resource limit.", "ranges")
        End If
        options = If(options, CoxAnalysisOptions.Defaults())
        Dim config = options.Model
        If config.IncludeIntercept Then Return Invalid("cox.intercept", "The Cox model has no fitted intercept.", "options.formula")
        If config.FormulaText IsNot Nothing AndAlso config.FormulaText.Length > 2048 Then
            Return Invalid("cox.formula-limit", "Use at most 2,048 characters in the model formula.", "options.formula")
        End If
        If config.PredictorColumnIndices Is Nothing Then
            config.PredictorColumnIndices = Enumerable.Range(0, Math.Max(0, input.ColumnCount)).
                Where(Function(index) index <> config.ResponseColumnIndex AndAlso index <> options.StatusColumn AndAlso index <> options.StratumColumn).ToArray()
        End If
        config.MinimumCompleteRows = Math.Max(1, config.MinimumCompleteRows)
        config.MaximumExpandedColumns = Math.Min(128, config.MaximumExpandedColumns)
        config.Cancellation = cancellation
        config.CoxRange = New CoxRangeRoles(options.StatusColumn, options.StratumColumn)
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedCoxInput)(Nothing, parsed.Validation)
        Dim prepared As New PreparedCoxInput(parsed.Data, options, config.CoxRange, parsed.Validation)
        Dim validation = Validate(prepared, options, cancellation)
        Return New SpreadsheetTypedParseResult(Of PreparedCoxInput)(If(validation.IsValid, prepared, Nothing), validation)
    End Function

    Public Shared Function Validate(input As PreparedCoxInput, options As CoxAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetValidationReport
        cancellation.ThrowIfCancellationRequested()
        If input Is Nothing OrElse Not input.Design.SameDesign(options) Then
            Return New SpreadsheetValidationReport({Issue("cox.design-changed", "Validate the current Cox roles and design before running.", "design")})
        End If
        Dim fit = options.Options
        Dim intent = CreateIntent(input, options)
        Dim issues = input.Validation.Issues.ToList()
        issues.AddRange(intent.Validation.Diagnostics.Where(Function(item) item.Blocking).
            Select(Function(item) Issue(item.Code, item.Message, item.FieldPath)))
        If fit.Alpha > 0 AndAlso fit.Alpha < 1 AndAlso 1 - fit.Alpha / 2 >= 1 Then
            issues.Add(Issue("cox.alpha-precision", "Choose an alpha large enough for a representable two-sided confidence limit.", "options.alpha"))
        End If
        If fit.Ties = TieMethod.Exact AndAlso (fit.RobustVariance OrElse fit.AllResiduals) Then
            issues.Add(Issue("cox.exact-diagnostics", "Exact ties support model-based inference and covariance. Robust inference and residual tables are unavailable for Exact.", "options.ties"))
        End If
        If CLng(input.Model.DesignColumnCount + 2) * fit.MaximumIterations > MaximumWorkspaceDoubles Then
            issues.Add(Issue("cox.iteration-workspace", "Reduce maximum iterations or expanded predictors. The Cox iteration workspace exceeds 64 MiB.", "options.iterations"))
        End If
        If fit.Ties = TieMethod.Exact Then
            Dim p As Long = input.Model.DesignColumnCount
            Dim times = input.Roles.Input.Time.Values
            Dim labels = If(input.Roles.Input.Strata?.Values, Enumerable.Repeat("", times.Length).ToArray())
            Dim statuses = input.Roles.Input.Status.Values
            Dim maxTies = Enumerable.Range(0, times.Length).Where(Function(i) statuses(i) = 1).
                GroupBy(Function(i) New With {Key .Stratum = labels(i), Key .Time = times(i)}).
                Select(Function(group) CLng(group.Count())).DefaultIfEmpty(0L).Max()
            If maxTies > 1 AndAlso (maxTies + 1L) * (p * p + p + 1L) > MaximumWorkspaceDoubles Then
                issues.Add(Issue("cox.exact-workspace", "The largest exact tied event set and expanded design require over 64 MiB for the subset recurrence. Reduce the design or choose a different tie method.", "options.ties"))
            End If
        End If
        Return New SpreadsheetValidationReport(issues)
    End Function

    ''' <summary>Checks a captured Cox document against the originating fitted design and profile request.</summary>
    Public Shared Function ValidateArtifactReceipt(input As PreparedCoxInput, request As CoxPredictionRequest, document As OutputDocument,
                                                   Optional cancellation As CancellationToken = Nothing) As Boolean
        Return CoxArtifactReceipt.Validate(input, request, document, cancellation)
    End Function

    Public Shared Function RunRangeSet(input As SpreadsheetRangeSetData, options As CoxAnalysisOptions,
                                       Optional cancellation As CancellationToken = Nothing) As CoxAnalysisResult
        Return RunPrepared(Prepare(input, options, cancellation), options, cancellation)
    End Function

    Public Shared Function RunRange(input As SpreadsheetRangeData, options As CoxAnalysisOptions,
                                    Optional cancellation As CancellationToken = Nothing) As CoxAnalysisResult
        Return RunPrepared(Prepare(input, options, cancellation), options, cancellation)
    End Function

    Private Shared Function RunPrepared(parsed As SpreadsheetTypedParseResult(Of PreparedCoxInput), options As CoxAnalysisOptions,
                                        cancellation As CancellationToken) As CoxAnalysisResult
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, options, cancellation)
    End Function

    Public Shared Function Run(input As PreparedCoxInput, options As CoxAnalysisOptions,
                               Optional cancellation As CancellationToken = Nothing) As CoxAnalysisResult
        options = If(options, CoxAnalysisOptions.Defaults())
        Dim validation = Validate(input, options, cancellation)
        If Not validation.IsValid Then Throw New SpreadsheetInputValidationException(validation)
        Dim intent = CreateIntent(input, options)
        Dim fitOptions = intent.Options
        Dim records = CoxWorkflowPolicy.BuildExpandedRecords(intent.Input, intent.Expanded.Data)
        Dim assessment = CoxFitAvailability.AssessDesign(records, input.Model.MatrixRank, fitOptions.Ties, cancellation)
        If assessment <> CoxFitStatus.Converged Then
            Return CoxAnalysisResult.Create(input, fitOptions, records, assessment, Nothing, Nothing, cancellation, options.Prediction)
        End If

        Dim model = intent.CreateAcquiredModel(records)
        ' Collect keyed diagnostics after the fit so diagnostic failures cannot discard valid coefficients.
        model.bComputeAllResiduals = False
        model.bComputePHScoreTest = False
        Dim fit As CoxResult = Nothing
        Dim status As CoxFitStatus
        Using scope = CoreServices.Regression.UseRequestCancellation(cancellation)
            Try
                fit = model.Fit(fitOptions.Ties)
                status = CoxFitAvailability.AssessFit(fit, fitOptions)
                If status = CoxFitStatus.Converged AndAlso
                    CoxFitAvailability.ProvesMonotoneAlongFit(records, fit.Coefficients, fitOptions.Ties, cancellation) Then
                    status = CoxFitStatus.MonotoneLikelihood
                End If
            Catch ex As OverflowException
                status = CoxFitStatus.Overflow
            Catch ex As ArgumentException When ex.Message.StartsWith("Provided starting values", StringComparison.Ordinal)
                status = CoxFitStatus.InvalidStart
            Catch ex As ApplicationException When ex.Message = "MatrixType not positive definite"
                status = CoxFitStatus.SingularInformation
            End Try
            cancellation.ThrowIfCancellationRequested()
            Return CoxAnalysisResult.Create(input, fitOptions, records, status, fit, model, cancellation, options.Prediction)
        End Using
    End Function

    Private Shared Function CreateIntent(input As PreparedCoxInput, options As CoxAnalysisOptions) As CoxWorkflowIntent
        Dim roles = input.Roles
        Dim component As New RegressionComponent(input.Model.DesignMatrix, input.Model.PredictorNames.ToArray(),
            roles.Input.Time.RowIds, roles.Effects, roles.Keys, options.Starts)
        Dim intent As New CoxWorkflowIntent(roles.Input, component, options.Options)
        intent.CapturePhTermAssignment(roles.Effects, roles.ColumnEffects)
        Return intent
    End Function

    Friend Shared Function Issue(code As String, message As String, field As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, field)
    End Function

    Private Shared Function Invalid(code As String, message As String, field As String) As SpreadsheetTypedParseResult(Of PreparedCoxInput)
        Return New SpreadsheetTypedParseResult(Of PreparedCoxInput)(Nothing, New SpreadsheetValidationReport({Issue(code, message, field)}))
    End Function
End Class
