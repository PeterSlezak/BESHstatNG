Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.regression

Public Enum GeeWorkingCorrelation
    Independence
    Exchangeable
    Autoregressive
    Toeplitz
    Unstructured
End Enum

''' <summary>Immutable Office options. Column indices are relative to the selected rectangle.</summary>
Public NotInheritable Class GeeAnalysisOptions
    Inherits RegressionSpreadsheetAnalysisOptions

    Public Sub New(Optional family As RegressionFamily = RegressionFamily.Binomial,
                   Optional link As RegressionLink? = Nothing,
                   Optional correlation As GeeWorkingCorrelation = GeeWorkingCorrelation.Independence,
                   Optional standardError As GeeStandardError = GeeStandardError.Robust,
                   Optional alpha As Double = 0.05R, Optional maximumIterations As Integer = 50,
                   Optional epsilon As Double = 0.000001R, Optional useP As Boolean = False,
                   Optional includeIntercept As Boolean = True, Optional power As Double? = Nothing,
                   Optional dispersion As Double? = Nothing, Optional scalingFactor As Double = 1.0R,
                   Optional residuals As Boolean = False, Optional iterationDetails As Boolean = False,
                   Optional initialValues As IEnumerable(Of Double) = Nothing,
                   Optional clusterColumn As Integer = -1, Optional visitColumn As Integer = -1,
                   Optional weightColumn As Integer = -1, Optional offsetColumn As Integer = -1)
        Me.Family = family
        Me.Link = link
        Me.Correlation = correlation
        Me.StandardError = standardError
        Me.Alpha = alpha
        Me.MaximumIterations = maximumIterations
        Me.Epsilon = epsilon
        Me.UseP = useP
        Me.IncludeIntercept = includeIntercept
        Me.Power = power
        Me.Dispersion = dispersion
        Me.ScalingFactor = scalingFactor
        Me.Residuals = residuals
        Me.IterationDetails = iterationDetails
        Me.InitialValues = If(initialValues Is Nothing, Nothing, Array.AsReadOnly(initialValues.Take(129).ToArray()))
        Me.ClusterColumn = clusterColumn
        Me.VisitColumn = visitColumn
        Me.WeightColumn = weightColumn
        Me.OffsetColumn = offsetColumn
    End Sub

    Public ReadOnly Property Family As RegressionFamily
    Public ReadOnly Property Link As RegressionLink?
    Public ReadOnly Property Correlation As GeeWorkingCorrelation
    Public ReadOnly Property StandardError As GeeStandardError
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property MaximumIterations As Integer
    Public ReadOnly Property Epsilon As Double
    Public ReadOnly Property UseP As Boolean
    Public ReadOnly Property IncludeIntercept As Boolean
    Public ReadOnly Property Power As Double?
    Public ReadOnly Property Dispersion As Double?
    Public ReadOnly Property ScalingFactor As Double
    Public ReadOnly Property Residuals As Boolean
    Public ReadOnly Property IterationDetails As Boolean
    Public ReadOnly Property InitialValues As IReadOnlyList(Of Double)
    Public ReadOnly Property ClusterColumn As Integer
    Public ReadOnly Property VisitColumn As Integer
    Public ReadOnly Property WeightColumn As Integer
    Public ReadOnly Property OffsetColumn As Integer

    Public Shared Function FamilySpecification(family As RegressionFamily) As GlmFamilySpecification
        Select Case family
            Case RegressionFamily.Binomial : Return GlmFamilyRegistry.Find(GlmFamilyRegistry.BinomialId)
            Case RegressionFamily.Poisson : Return GlmFamilyRegistry.Find(GlmFamilyRegistry.PoissonId)
            Case RegressionFamily.Gaussian : Return GlmFamilyRegistry.Find(GlmFamilyRegistry.GaussianId)
            Case RegressionFamily.NegativeBinomial : Return GlmFamilyRegistry.Find(GlmFamilyRegistry.FixedNegativeBinomialId)
            Case RegressionFamily.Gamma : Return GlmFamilyRegistry.Find(GlmFamilyRegistry.GammaId)
            Case Else : Return Nothing
        End Select
    End Function

    Friend Function Matches(other As GeeAnalysisOptions) As Boolean
        Return other IsNot Nothing AndAlso Family = other.Family AndAlso Nullable.Equals(Link, other.Link) AndAlso
            Correlation = other.Correlation AndAlso StandardError = other.StandardError AndAlso Alpha = other.Alpha AndAlso
            MaximumIterations = other.MaximumIterations AndAlso Epsilon = other.Epsilon AndAlso UseP = other.UseP AndAlso
            IncludeIntercept = other.IncludeIntercept AndAlso Nullable.Equals(Power, other.Power) AndAlso
            Nullable.Equals(Dispersion, other.Dispersion) AndAlso ScalingFactor = other.ScalingFactor AndAlso
            Residuals = other.Residuals AndAlso IterationDetails = other.IterationDetails AndAlso Diagnostics.Matches(other.Diagnostics) AndAlso
            ClusterColumn = other.ClusterColumn AndAlso VisitColumn = other.VisitColumn AndAlso
            WeightColumn = other.WeightColumn AndAlso OffsetColumn = other.OffsetColumn AndAlso
            If(InitialValues Is Nothing, other.InitialValues Is Nothing,
                other.InitialValues IsNot Nothing AndAlso InitialValues.SequenceEqual(other.InitialValues))
    End Function
End Class

Public NotInheritable Class PreparedGeeInput
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(model As SpreadsheetModelInput, intent As GeeWorkflowIntent, options As GeeAnalysisOptions)
        Me.Model = model
        Me.Intent = intent
        Me.Options = options
    End Sub

    Public ReadOnly Property Model As SpreadsheetModelInput
    Public ReadOnly Property Intent As GeeWorkflowIntent
    Public ReadOnly Property Options As GeeAnalysisOptions
    Public ReadOnly Property Omissions As IReadOnlyList(Of LinearModelOmission)
        Get
            Return Model.GeeDesign.Omissions
        End Get
    End Property
End Class

Public NotInheritable Class GeeAnalysisResult
    Implements IRegressionDiagnosticResult
    Friend Const UnsafeWriteCode As String = "gee.unsafe-write"

    Friend Sub New(input As PreparedGeeInput, report As GeeReport, tables As IEnumerable(Of OutputTableArtifact),
                   warnings As IEnumerable(Of AnalysisWarning), writeBlockReason As String, converged As Boolean,
                   Optional plots As IReadOnlyList(Of OutputPlotArtifact) = Nothing)
        Me.Input = input
        Me.Report = report
        Me.Tables = Array.AsReadOnly(tables.ToArray())
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Me.WriteBlockReason = writeBlockReason
        DiagnosticPlots = If(plots, Array.Empty(Of OutputPlotArtifact)())
        Me.Converged = converged
    End Sub

    Public ReadOnly Property Input As PreparedGeeInput
    Public ReadOnly Property Report As GeeReport
    Public ReadOnly Property Tables As IReadOnlyList(Of OutputTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
    Friend ReadOnly Property DiagnosticPlots As IReadOnlyList(Of OutputPlotArtifact) Implements IRegressionDiagnosticResult.DiagnosticPlots
    Public ReadOnly Property Converged As Boolean
End Class

Public NotInheritable Class GeeApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Prepare(input As SpreadsheetRangeData, model As SpreadsheetModelParseOptions,
                                   Optional options As GeeAnalysisOptions = Nothing,
                                   Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedGeeInput)
        cancellation.ThrowIfCancellationRequested()
        Dim o = If(options, New GeeAnalysisOptions())
        Dim fault = OptionsFault(o)
        If fault IsNot Nothing Then Return Invalid(fault)
        If input Is Nothing OrElse model Is Nothing Then Return Invalid(Issue("gee.input.required", "input", "Select a data range and its model roles."))
        If model.IncludeIntercept <> o.IncludeIntercept Then Return Invalid(StaleIssue())
        If Not InputSizeLimits.FitsOfficeSnapshot(input, cancellation) Then
            Return Invalid(Issue("gee.input.budget", "input", "The GEE input is not rectangular or exceeds the supported worksheet snapshot size."))
        End If
        Dim cluster = If(o.ClusterColumn = -1, input.ColumnCount - 1, o.ClusterColumn)
        Dim predictors = If(model.PredictorColumnIndices, Enumerable.Range(0, Math.Max(0, input.ColumnCount)).
            Where(Function(i) i <> model.ResponseColumnIndex AndAlso i <> cluster AndAlso i <> o.VisitColumn AndAlso
                i <> o.OffsetColumn AndAlso i <> o.WeightColumn).ToArray())
        Dim config As New SpreadsheetModelParseOptions With {
            .Header = model.Header, .ResponseColumnIndex = model.ResponseColumnIndex, .PredictorColumnIndices = predictors,
            .CategoricalColumnIndices = model.CategoricalColumnIndices, .FormulaText = model.FormulaText,
            .IncludeIntercept = model.IncludeIntercept, .Missing = model.Missing, .IgnoreCategoryCase = model.IgnoreCategoryCase,
            .AllowRelativeColumnLetters = model.AllowRelativeColumnLetters, .AllowAbsoluteColumnLetters = model.AllowAbsoluteColumnLetters,
            .AllowQuotedVariableNames = model.AllowQuotedVariableNames, .MaximumExpandedColumns = Math.Min(128, model.MaximumExpandedColumns),
            .MinimumCompleteRows = Math.Max(2, model.MinimumCompleteRows), .RejectRankDeficiency = True,
            .GeeRoles = New GeeRangeRoles(cluster, o.VisitColumn), .WeightColumnIndex = o.WeightColumn, .OffsetColumnIndex = o.OffsetColumn,
            .Cancellation = cancellation,
            .CellPolicy = New SpreadsheetCellPolicyOptions With {
                .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .NumericText = SpreadsheetNumericTextPolicy.Invariant}
        }
        If config.FormulaText IsNot Nothing AndAlso config.FormulaText.Length > 2048 Then
            Return Invalid(Issue("gee.formula.length", "options.formula", "Use at most 2,048 characters in the model formula."))
        End If
        Dim parsed = SpreadsheetModelInputCompiler.Compile(input, config)
        cancellation.ThrowIfCancellationRequested()
        If Not parsed.Success Then Return New SpreadsheetTypedParseResult(Of PreparedGeeInput)(Nothing, parsed.Validation)
        Dim issues As New List(Of SpreadsheetValidationIssue)(parsed.Validation.Issues)
        Dim data = parsed.Data, design = data.GeeDesign, x = data.DesignMatrix, y = data.Response
        Dim skip = If(data.IncludesIntercept, 1, 0), expanded(y.Length - 1, data.DesignColumnCount - skip) As Double
        For row As Integer = 0 To y.Length - 1
            expanded(row, 0) = y(row)
            For col As Integer = skip To data.DesignColumnCount - 1
                expanded(row, col - skip + 1) = x(row, col)
            Next
        Next
        Dim ids = design.Cluster.RowIds, names = {data.ResponseName}.Concat(data.PredictorNames.Skip(skip)).ToArray()
        Dim keys = design.Effects.Effects.SelectMany(Function(effect) effect.Spec.BaseVarKeys).Distinct(StringComparer.Ordinal).ToArray()
        Dim meanOptions As New RegressionOptions With {
            .Family = o.Family, .Link = If(o.Link, GeeAnalysisOptions.FamilySpecification(o.Family).DefaultLink.Value),
            .Alpha = o.Alpha, .MaximumIterations = o.MaximumIterations, .Epsilon = o.Epsilon,
            .Power = o.Power, .Dispersion = o.Dispersion, .Residuals = o.Residuals OrElse o.Diagnostics.Plots, .IterationDetails = o.IterationDetails}
        Dim component As New RegressionComponent(expanded, names, ids, design.Effects, keys, o.InitialValues?.ToArray())
        Dim mean As New RegressionRequest(RegressionAnalysisKind.GeneralizedLinearModel, data.ResponseName, component,
                                          meanOptions, design.Offsets, design.Weights)
        Dim intent = GeeWorkflowPolicy.ProjectWithAdmission(mean, design.Cluster, design.Visit, New GeeWorkflowOptions With {
            .Correlation = CorrelationName(o.Correlation), .StandardError = o.StandardError, .UseP = o.UseP,
            .RequestedIntercept = o.IncludeIntercept}, design.Admitted, design.Excluded)
        For Each diagnostic In intent.Validation.Diagnostics
            If Not diagnostic.Blocking Then Continue For
            Dim source = If(diagnostic.SourceRowId.HasValue, data.SourceRows.FirstOrDefault(Function(row) row.WorksheetRow = diagnostic.SourceRowId.Value), Nothing)
            issues.Add(New SpreadsheetValidationIssue(diagnostic.Code, SpreadsheetValidationSeverity.Error, diagnostic.Message,
                diagnostic.FieldPath, If(source?.SelectedRow, 0), worksheetRow:=If(source?.WorksheetRow, 0)))
        Next
        If intent.Validation.IsValid Then AddDesignIssues(issues, intent, o)
        Dim report As New SpreadsheetValidationReport(issues)
        Return New SpreadsheetTypedParseResult(Of PreparedGeeInput)(If(report.HasErrors, Nothing, New PreparedGeeInput(data, intent, o)), report)
    End Function

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As GeeAnalysisOptions,
                                    cancellation As CancellationToken) As GeeAnalysisResult
        Dim o = If(options, New GeeAnalysisOptions())
        Dim parsed = Prepare(input, New SpreadsheetModelParseOptions With {.Missing = SpreadsheetIncompleteObservationPolicy.Skip,
            .IncludeIntercept = o.IncludeIntercept}, o, cancellation)
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(parsed.Data, o, cancellation)
    End Function

    Public Shared Function Run(input As PreparedGeeInput, Optional options As GeeAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As GeeAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        Dim o = If(options, input?.Options)
        If input Is Nothing OrElse input.Model?.GeeDesign Is Nothing OrElse input.Intent Is Nothing OrElse o Is Nothing Then ThrowValidation(StaleIssue())
        Dim fault = OptionsFault(o)
        If fault IsNot Nothing Then ThrowValidation(fault)
        If Not input.Options.Matches(o) OrElse Not input.Intent.Validation.IsValid Then ThrowValidation(StaleIssue())
        Dim prediction = RegressionPredictionDesign.Prepare(input.Model, o.Prediction, cancellation)
        Using CoreServices.Regression.UseRequestCancellation(cancellation)
            Try
                Dim fit = input.Intent.CreateCoreModel()
                fit.Fit(o.InitialValues IsNot Nothing, o.ScalingFactor)
                cancellation.ThrowIfCancellationRequested()
                Return GeeOfficeReport.Prepare(input, fit, prediction)
            Catch ex As OperationCanceledException
                Throw
            Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse
                    TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is NotSupportedException OrElse ex.GetType() Is GetType(ApplicationException)
                cancellation.ThrowIfCancellationRequested()
                Dim reference = o.InitialValues Is Nothing AndAlso o.Family = RegressionFamily.Binomial AndAlso
                    input.Intent.MeanRequest.Options.Link.GetValueOrDefault() = RegressionLink.Identity AndAlso
                    ex.Message.StartsWith("Weighted GEE automatic initialization", StringComparison.Ordinal)
                Return GeeOfficeReport.Unavailable(input, reference)
            End Try
        End Using
    End Function

    Private Shared Sub AddDesignIssues(issues As List(Of SpreadsheetValidationIssue), intent As GeeWorkflowIntent, o As GeeAnalysisOptions)
        Dim groups = intent.Cluster.Values.Select(Function(id, i) New With {.Id = id, .Index = i}).
            GroupBy(Function(item) item.Id).Select(Function(group) group.Select(Function(item) item.Index).ToArray()).ToArray()
        Dim sizes = groups.Select(Function(group) group.Length).ToArray()
        Dim weighted = intent.AdmissionSummary.HasNonUnitEffectiveWeights
        If groups.Length < 2 Then
            issues.Add(Issue("gee.cluster.count", "cluster", "Select at least two effective clusters for Office GEE."))
        End If
        If intent.MeanRequest.Weights IsNot Nothing Then
            Dim weights = intent.MeanRequest.Weights.Values
            If Not Positive(weights.Sum()) OrElse (weighted AndAlso weights.Min() / weights.Max() = 0) Then
                issues.Add(Issue("gee.weights.scale", "weights", "Choose positive weights with a finite total and a representable relative range."))
            End If
        End If
        If weighted AndAlso o.StandardError = GeeStandardError.BiasReduced AndAlso sizes.Max() > 1024 Then
            issues.Add(Issue("gee.covariance.cluster-bound", "options.standardError", "Weighted bias reduction requires at most 1,024 observations per cluster."))
        End If
        Dim labels = intent.Order.DistinctVisitLabels, p = intent.ExpectedParameterCount
        Dim ar = o.Correlation = GeeWorkingCorrelation.Autoregressive
        Dim toe = o.Correlation = GeeWorkingCorrelation.Toeplitz
        Dim unstructured = o.Correlation = GeeWorkingCorrelation.Unstructured
        If weighted AndAlso o.Correlation = GeeWorkingCorrelation.Exchangeable AndAlso o.UseP AndAlso sizes.Max() > 1 AndAlso
            sizes.Sum(Function(size) CLng(size) * (size - 1) \ 2) <= p Then
            issues.Add(Issue("gee.correlation.pairs", "visit", "Weighted Exchangeable with UseP requires more effective within-cluster pairs than coefficients."))
        End If
        If Not weighted OrElse Not (ar OrElse toe OrElse unstructured) Then Return
        Dim n = intent.AdmissionSummary.EffectiveObservationCount
        Dim pointCost As Long = 8L * n * p * p + n
        If ar Then
            If sizes.Max() > 1 AndAlso (p >= 128 OrElse (o.UseP AndAlso sizes.Sum() - sizes.Length <= p)) Then
                issues.Add(Issue("gee.correlation.pairs", "visit", "Weighted AR(1) requires a bounded joint design and positive corrected adjacent-pair degrees of freedom when UseP is selected."))
            End If
            pointCost += sizes.Max()
        Else
            Dim slots = labels.Length
            If slots > 128 OrElse sizes.Max() > 128 Then
                issues.Add(Issue("gee.correlation.slots", "visit", "Weighted Toeplitz and Unstructured require at most 128 effective global visit slots and rows per cluster."))
                Return
            End If
            Dim association = If(toe, slots - 1, slots * (slots - 1) \ 2)
            Dim pairs = sizes.Sum(Function(size) CLng(size) * (size - 1) \ 2)
            If association + p > 128 OrElse pairs > 1048576L Then
                issues.Add(Issue("gee.correlation.dimension", "visit", "Reduce the design to at most 128 mean and association parameters and 1,048,576 within-cluster pairs."))
                Return
            End If
            pointCost += 8L * pairs + 2L * sizes.Sum(Function(size) CLng(size) * size * size)
            Dim times = If(intent.Time?.Values, intent.Order.WithinClusterPositions.Select(Function(i) CDbl(i)).ToArray())
            Dim slotByLabel = labels.Select(Function(label, i) New With {.Label = label, .Index = i}).ToDictionary(Function(v) v.Label, Function(v) v.Index)
            Dim uses(slots - 1, slots - 1) As Integer
            For Each group As Integer() In groups
                Dim groupSlots = group.Select(Function(i) slotByLabel(times(i))).OrderBy(Function(i) i).ToArray()
                If groupSlots.Distinct().Count() <> groupSlots.Length Then
                    issues.Add(Issue("gee.visit.duplicate", "visit", "Use unique effective visit labels within each cluster for this weighted structure."))
                    Return
                End If
                For first As Integer = 0 To groupSlots.Length - 2
                    For second As Integer = first + 1 To groupSlots.Length - 1
                        uses(groupSlots(first), groupSlots(second)) += 1
                    Next
                Next
            Next
            Dim usableLags(slots - 2) As Boolean
            For first As Integer = 0 To slots - 2
                For second As Integer = first + 1 To slots - 1
                    Dim count = uses(first, second)
                    If count > 0 AndAlso (Not o.UseP OrElse count <> p) Then
                        usableLags(second - first - 1) = True
                    ElseIf unstructured Then
                        issues.Add(Issue("gee.visit.pair-support", "visit", "Weighted Unstructured requires usable support for every effective visit pair."))
                        Return
                    End If
                Next
            Next
            If toe AndAlso usableLags.Any(Function(usable) Not usable) Then
                issues.Add(Issue("gee.visit.lag-support", "visit", "Weighted Toeplitz requires usable support for every effective slot lag."))
            End If
        End If
        If pointCost > 10000000000L Then issues.Add(Issue("gee.correlation.work", "input", "Reduce the design or cluster sizes to fit the weighted correlation work budget."))
    End Sub

    Private Shared Function OptionsFault(o As GeeAnalysisOptions) As SpreadsheetValidationIssue
        Dim family = GeeAnalysisOptions.FamilySpecification(o.Family)
        If family Is Nothing Then Return Issue("gee.family.unknown", "options.family", "Select a supported GEE family.")
        If o.Link.HasValue AndAlso Not family.SupportedLinks.Contains(o.Link.Value) Then
            Return Issue("gee.link.incompatible", "options.link", "Select a link supported by the selected family.")
        End If
        If Not [Enum].IsDefined(GetType(GeeWorkingCorrelation), o.Correlation) Then Return Issue("gee.correlation.unknown", "options.correlation", "Select a supported working correlation.")
        If Not [Enum].IsDefined(GetType(GeeStandardError), o.StandardError) Then Return Issue("gee.covariance.unknown", "options.standardError", "Select a supported covariance estimator.")
        If Not RegressionRequestPolicy.Finite(o.Alpha) OrElse o.Alpha <= 0 OrElse o.Alpha >= 1 Then Return Issue("gee.alpha.invalid", "options.alpha", "Enter alpha strictly between zero and one.")
        If o.MaximumIterations < 1 OrElse o.MaximumIterations > 10000 Then Return Issue("gee.iterations.invalid", "options.maximumIterations", "Enter an iteration limit from 1 to 10,000.")
        If Not Positive(o.Epsilon) Then Return Issue("gee.epsilon.invalid", "options.epsilon", "Enter a finite positive tolerance.")
        If Not Positive(o.ScalingFactor) Then Return Issue("gee.scale.invalid", "options.scalingFactor", "Enter a finite positive covariance scaling factor.")
        If o.Link = RegressionLink.Power Then
            If Not o.Power.HasValue OrElse Not RegressionRequestPolicy.Finite(o.Power.Value) OrElse o.Power.Value = 0 Then
                Return Issue("gee.power.invalid", "options.power", "Enter a finite nonzero Power exponent.")
            End If
        ElseIf o.Power.HasValue Then
            Return Issue("gee.power.forbidden", "options.power", "Clear the exponent or choose the Power link.")
        End If
        If o.Dispersion.HasValue AndAlso (o.Family <> RegressionFamily.NegativeBinomial OrElse Not Positive(o.Dispersion.Value)) Then
            Return Issue("gee.dispersion.invalid", "options.dispersion", "Use a finite positive fixed dispersion for the negative-binomial family only.")
        End If
        If o.InitialValues IsNot Nothing AndAlso (o.InitialValues.Count = 0 OrElse o.InitialValues.Count > 128 OrElse
            o.InitialValues.Any(Function(v) Not RegressionRequestPolicy.Finite(v))) Then
            Return Issue("gee.starts.invalid", "options.starts", "Enter one finite starting value for each expanded coefficient.")
        End If
        Return Nothing
    End Function

    Private Shared Function Positive(value As Double) As Boolean
        Return RegressionRequestPolicy.Finite(value) AndAlso value > 0
    End Function

    Private Shared Function CorrelationName(value As GeeWorkingCorrelation) As String
        Return If(value = GeeWorkingCorrelation.Exchangeable, "Exchangable", value.ToString())
    End Function

    Private Shared Function StaleIssue() As SpreadsheetValidationIssue
        Return Issue("gee.input.stale", "input", "Validate the current range and GEE options again before running.")
    End Function

    Private Shared Function Issue(code As String, path As String, message As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, path)
    End Function

    Private Shared Function Invalid(fault As SpreadsheetValidationIssue) As SpreadsheetTypedParseResult(Of PreparedGeeInput)
        Return New SpreadsheetTypedParseResult(Of PreparedGeeInput)(Nothing, New SpreadsheetValidationReport({fault}))
    End Function

    Private Shared Sub ThrowValidation(fault As SpreadsheetValidationIssue)
        Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({fault}))
    End Sub
End Class
