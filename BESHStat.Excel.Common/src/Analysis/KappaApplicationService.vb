Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.AppInfrastructure

Public NotInheritable Class KappaAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional weighting As KappaWeightingScheme = KappaWeightingScheme.Unweighted,
                   Optional ciMethod As AgreementCiMethod = AgreementCiMethod.Analytical,
                   Optional alpha As Double = 0.05R, Optional bootstrapReplicates As Integer = 2000)
        If weighting < KappaWeightingScheme.Unweighted OrElse weighting > KappaWeightingScheme.FleissCohen Then
            Throw New ArgumentOutOfRangeException(NameOf(weighting), "Choose one of the five native weighting schemes.")
        End If
        If Not [Enum].IsDefined(GetType(AgreementCiMethod), ciMethod) Then Throw New ArgumentOutOfRangeException(NameOf(ciMethod))
        If Not (alpha >= 0.001R AndAlso alpha <= 0.999R) Then Throw New ArgumentOutOfRangeException(NameOf(alpha), "Alpha must be between 0.001 and 0.999.")
        If UsesBootstrap(ciMethod) AndAlso (bootstrapReplicates < 200 OrElse bootstrapReplicates > 10000000) Then
            Throw New ArgumentOutOfRangeException(NameOf(bootstrapReplicates), "Enter between 200 and 10,000,000 bootstrap replicates.")
        End If
        Me.Weighting = weighting
        Me.CiMethod = ciMethod
        Me.Alpha = alpha
        Me.BootstrapReplicates = If(UsesBootstrap(ciMethod), bootstrapReplicates, 2000)
    End Sub

    Public ReadOnly Property Weighting As KappaWeightingScheme
    Public ReadOnly Property CiMethod As AgreementCiMethod
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property BootstrapReplicates As Integer

    Private Shared Function UsesBootstrap(method As AgreementCiMethod) As Boolean
        Return method = AgreementCiMethod.BootstrapPercentile OrElse method = AgreementCiMethod.BootstrapBCa
    End Function

    Friend Function CoreOptions() As KappaOptions
        Return New KappaOptions With {.Weighting = Weighting, .CiMethod = CiMethod,
            .Alpha = Alpha, .BootstrapReplicates = BootstrapReplicates}
    End Function
End Class

Public NotInheritable Class KappaAnalysisResult
    Friend Sub New(fit As AgreementPreparedReport, options As KappaAnalysisOptions, tables As IEnumerable(Of AnalysisTableArtifact),
                   warnings As IEnumerable(Of AnalysisWarning), writeBlockReason As String)
        Me.Fit = fit
        Me.Options = options
        Me.Tables = Array.AsReadOnly(tables.ToArray())
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Me.WriteBlockReason = writeBlockReason
    End Sub

    Public ReadOnly Property Fit As AgreementPreparedReport
    Public ReadOnly Property Options As KappaAnalysisOptions
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property WriteBlockReason As String
End Class

Public NotInheritable Class KappaApplicationService
    Private Sub New()
    End Sub

    Public Shared Function RunRange(input As SpreadsheetRangeData, options As KappaAnalysisOptions,
                                    cancellation As CancellationToken) As KappaAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        Dim capture = SpreadsheetSelectionTransport.Capture(input)
        If Not capture.Success Then Throw New SpreadsheetInputValidationException(capture.Validation)
        If capture.Data.Data.ColumnCount <> 2 Then Throw New ArgumentException("Select exactly two rating columns in rater order.", NameOf(input))
        Dim pairs = PrepareRatings(capture.Data, New AgreementPairRoles(0, 1), SpreadsheetHeaderMode.None, cancellation)
        If Not pairs.Success Then Throw New SpreadsheetInputValidationException(pairs.Validation)
        Return Run(pairs.Data, options, cancellation)
    End Function

    Public Shared Function PrepareRatings(frame As SpreadsheetTransportFrame, roles As AgreementPairRoles,
                                          header As SpreadsheetHeaderMode, cancellation As CancellationToken) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        Dim policy As New SpreadsheetCellPolicyOptions With {
            .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText, .Errors = SpreadsheetErrorPolicy.TreatAsMissing}
        Return AgreementPairPreparation.PrepareRaters(frame, roles, header,
            SpreadsheetIncompleteObservationPolicy.Skip, policy, cancellation)
    End Function

    Public Shared Function Run(input As PreparedAgreementPairs, options As KappaAnalysisOptions,
                               cancellation As CancellationToken) As KappaAnalysisResult
        Return RunWithSeed(input, options, Nothing, cancellation)
    End Function

    Friend Shared Function RunWithSeed(input As PreparedAgreementPairs, options As KappaAnalysisOptions,
                                       seed As Integer?, cancellation As CancellationToken) As KappaAnalysisResult
        Dim selected = If(options, New KappaAnalysisOptions())
        ValidateDesign(input, selected, cancellation)
        Dim fit As AgreementPreparedReport
        Try
            fit = AgreementExecution.Kappa(input, selected.CoreOptions(), seed, New CancelProgress(cancellation), cancellation)
        Catch ex As InvalidOperationException
            Throw New ArgumentException("Kappa could not complete for this design. " & ex.Message, NameOf(input), ex)
        End Try
        Dim warnings = AgreementOfficeProjection.Warnings(fit)
        If fit.IntervalUnavailableReason IsNot Nothing Then
            warnings.Add(New AnalysisWarning("agreement.kappa.interval-unavailable", fit.IntervalUnavailableReason, "options.ciMethod"))
        End If
        If fit.Kappa.NormalizedCollisions.Count > 0 Then
            warnings.Add(New AnalysisWarning("agreement.kappa.trimmed-labels", "Text ratings that differ only by surrounding whitespace share a category.", "ratings"))
        End If
        Dim tables = PrepareTables(fit, selected)
        Return New KappaAnalysisResult(fit, selected, tables, warnings, Nothing)
    End Function

    Public Shared Sub ValidateDesign(input As PreparedAgreementPairs, options As KappaAnalysisOptions,
                                     Optional cancellation As CancellationToken = Nothing)
        cancellation.ThrowIfCancellationRequested()
        If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
        If input Is Nothing OrElse input.IsNumeric Then Throw New ArgumentException("Select categorical ratings in two matched columns.", NameOf(input))
        If input.Validation.HasErrors Then Throw New SpreadsheetInputValidationException(input.Validation)
        If input.Pairs.Count < 2 Then Throw New ArgumentException("At least two complete rating pairs are required.", NameOf(input))
        Dim levels = input.Pairs.SelectMany(Function(pair) {pair.Reference, pair.Test}).
            GroupBy(Function(cell) NormalizedKey(cell.Value), StringComparer.Ordinal).ToArray()
        If CLng(levels.Length) * levels.Length > 10000 Then
            Throw New ArgumentException("The joint category square exceeds 10,000 cells. Use at most 100 distinct categories.", NameOf(input))
        End If
        Dim issues As New List(Of SpreadsheetValidationIssue)
        For Each level In levels
            cancellation.ThrowIfCancellationRequested()
            If level.Select(Function(cell) cell.Value.GetType()).Distinct().Count() <= 1 Then Continue For
            For Each cell In level
                Dim origin = cell.Origin
                issues.Add(New SpreadsheetValidationIssue("agreement.kappa.category-key-collision", SpreadsheetValidationSeverity.Error,
                    "Ratings with different cell types resolve to the same Kappa category code. Use distinct codes or a consistent cell type.",
                    "ratings", If(origin?.SelectedRow, 0), If(origin?.SelectedColumn, 0), If(origin?.WorksheetRow, 0), If(origin?.WorksheetColumn, 0)))
            Next
        Next
        If issues.Count > 0 Then Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport(issues))
        If levels.Length < 2 Then Throw New ArgumentException("Kappa requires at least two distinct categories across both raters.", NameOf(input))
    End Sub

    Private Shared Function PrepareTables(fit As AgreementPreparedReport, options As KappaAnalysisOptions) As IReadOnlyList(Of AnalysisTableArtifact)
        Dim input = fit.PairInput
        Dim summaryCells As Object(,) = {{"Weighted Kappa Agreement", Nothing},
            {"Source 1", input.ReferenceName}, {"Source 2", input.TestName}, {"Number of categories", fit.Kappa.Categories.Count},
            {"Number of observations", input.Pairs.Count}, {"Dropped missing pairs", input.Records.Count - input.Pairs.Count},
            {"Weighting scheme", options.Weighting.ToString()}, {"Requested confidence interval", options.CiMethod.ToString()}, {"Alpha", options.Alpha}}
        Dim tables As New List(Of AnalysisTableArtifact) From {
            New AnalysisTableArtifact(0, New ResultTableOutputModel(summaryCells, headerLeftColumns:=1, titleRows:=1)),
            Summary(fit), Hypothesis(fit),
            Square(3, "Confusion Matrix", fit, fit.Kappa.CopyCounts())}
        If fit.Kappa.Categories.Count <= 10 Then tables.Add(Square(tables.Count, "Weight Matrix", fit, fit.Kappa.CopyWeights()))
        For Each table In fit.Tables
            Dim model = table.Model
            If String.Equals(TryCast(model.Values(0, 0), String), "Notes", StringComparison.Ordinal) Then
                tables.Add(New AnalysisTableArtifact(tables.Count, model))
            End If
        Next
        Return tables.AsReadOnly()
    End Function

    Private Shared Function Summary(fit As AgreementPreparedReport) As AnalysisTableArtifact
        Dim body(6, 6) As Object
        body(0, 0) = "Kappa Summary"
        AgreementOfficeProjection.IntervalHeaders(body, "Statistic")
        Dim coefficient = fit.Intervals.Single()
        AgreementOfficeProjection.IntervalRow(body, 2, "Kappa", coefficient, "Chance-corrected agreement at the selected weights.")
        body(2, 4) = coefficient.StandardError
        If fit.IntervalUnavailableReason IsNot Nothing Then body(2, 6) = fit.IntervalUnavailableReason
        Dim agreement = fit.Metrics.Where(Function(metric) metric.Role <> AnalysisMetricRole.PValue).ToArray()
        For index = 0 To agreement.Length - 1
            body(index + 3, 0) = agreement(index).Name
            body(index + 3, 1) = AgreementInterval.Finite(agreement(index).Value)
        Next
        Return New AnalysisTableArtifact(1, New ResultTableOutputModel(body, headerTopRows:=1, headerLeftColumns:=1, titleRows:=1))
    End Function

    Private Shared Function Hypothesis(fit As AgreementPreparedReport) As AnalysisTableArtifact
        Dim published = AgreementOfficeProjection.WithoutNonfinite(fit.Tables(2)).Model.Values
        Dim statistic = If(TypeOf published(2, 0) Is Double, CType(CDbl(published(2, 0)), Double?), Nothing)
        Dim probability = fit.Metrics.Where(Function(metric) metric.Role = AnalysisMetricRole.PValue AndAlso
            metric.Value >= 0.0R AndAlso metric.Value <= 1.0R).Select(Function(metric) CType(metric.Value, Double?)).SingleOrDefault()
        Dim meaning = "Approximate two-sided test of zero kappa."
        If Not statistic.HasValue OrElse Not probability.HasValue Then
            meaning = "The test is unavailable for the estimated standard error."
        ElseIf probability.Value = 0.0R Then
            meaning = "The two-sided probability is smaller than the representable range."
        End If
        Dim body As Object(,) = {{"Hypothesis Test", Nothing, Nothing},
            {"z statistic", "Two-sided p-value", "Meaning"}, {statistic, probability, meaning}}
        Return New AnalysisTableArtifact(2, New ResultTableOutputModel(body, headerTopRows:=1, titleRows:=1,
            pvalueColumns:=If(probability.HasValue, {2}, Nothing)))
    End Function

    Private Shared Function Square(index As Integer, title As String, fit As AgreementPreparedReport, values As Double(,)) As AnalysisTableArtifact
        Dim labels = fit.Kappa.Categories.Select(AddressOf NormalizedKey).ToArray()
        Dim body(labels.Length + 1, labels.Length) As Object
        body(0, 0) = title
        body(1, 0) = fit.PairInput.ReferenceName & " / " & fit.PairInput.TestName
        For row = 0 To labels.Length - 1
            body(row + 2, 0) = labels(row)
            body(1, row + 1) = labels(row)
            For column = 0 To labels.Length - 1
                body(row + 2, column + 1) = values(row, column)
            Next
        Next
        Return New AnalysisTableArtifact(index, New ResultTableOutputModel(body, headerTopRows:=1, headerLeftColumns:=1, titleRows:=1))
    End Function

    Private Shared Function NormalizedKey(value As Object) As String
        Return WeightedKappaAgreement.CategoryKey(WeightedKappaAgreement.NormalizeCategoryValue(value))
    End Function

    Private NotInheritable Class CancelProgress
        Implements IProgressReporter

        Private ReadOnly cancellation As CancellationToken

        Public Sub New(cancellation As CancellationToken)
            Me.cancellation = cancellation
        End Sub

        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            cancellation.ThrowIfCancellationRequested()
        End Sub
    End Class
End Class
