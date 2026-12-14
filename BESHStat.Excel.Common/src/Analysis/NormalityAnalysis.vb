Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class NormalityAnalysisOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional alpha As Double = 0.05R,
                   Optional includeDescriptive As Boolean = True,
                   Optional includeBoxPlot As Boolean = True,
                   Optional ks As KolmogorovSmirnovNormalityOptions = Nothing,
                   Optional header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Auto,
                   Optional orientation As SpreadsheetGroupedOrientation = SpreadsheetGroupedOrientation.GroupsInColumns,
                   Optional categoryColumnIndex As Integer = 0, Optional valueColumnIndex As Integer = 1)
        If Not (alpha > 0.0R AndAlso alpha < 1.0R) Then Throw New ArgumentOutOfRangeException(NameOf(alpha))
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), header) Then Throw New ArgumentOutOfRangeException(NameOf(header))
        If Not [Enum].IsDefined(GetType(SpreadsheetGroupedOrientation), orientation) Then Throw New ArgumentOutOfRangeException(NameOf(orientation))
        If ks IsNot Nothing Then
            Select Case ks.Mode
                Case KolmogorovSmirnovNormalityMode.FixedNormal
                    If Not Double.IsNaN(ks.Mean) AndAlso Not Double.IsInfinity(ks.Mean) AndAlso
                       ks.StandardDeviation > 0.0R AndAlso Not Double.IsInfinity(ks.StandardDeviation) Then
                        Me.KolmogorovSmirnov = New KolmogorovSmirnovNormalityOptions(ks.Mode, ks.Mean, ks.StandardDeviation)
                    Else
                        Throw New ArgumentException("Fixed KS requires finite normal parameters and a positive SD.", NameOf(ks))
                    End If
                Case KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo
                    If (ks.Replicates <> 1999 AndAlso ks.Replicates <> 9999) OrElse ks.Seed = 0UI Then
                        Throw New ArgumentException("Fitted KS requires 1999 or 9999 replicates and a nonzero seed.", NameOf(ks))
                    End If
                    Me.KolmogorovSmirnov = New KolmogorovSmirnovNormalityOptions(replicates:=ks.Replicates, seed:=ks.Seed)
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(ks))
            End Select
        End If
        Me.Alpha = alpha
        Me.IncludeDescriptive = includeDescriptive
        Me.IncludeBoxPlot = includeBoxPlot
        Me.Header = header
        Me.Orientation = orientation
        Me.CategoryColumnIndex = categoryColumnIndex
        Me.ValueColumnIndex = valueColumnIndex
    End Sub

    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property IncludeDescriptive As Boolean
    Public ReadOnly Property IncludeBoxPlot As Boolean
    Public ReadOnly Property KolmogorovSmirnov As KolmogorovSmirnovNormalityOptions
    Public ReadOnly Property Header As SpreadsheetHeaderMode
    Public ReadOnly Property Orientation As SpreadsheetGroupedOrientation
    Public ReadOnly Property CategoryColumnIndex As Integer
    Public ReadOnly Property ValueColumnIndex As Integer
End Class

Public Enum NormalityInferenceAvailability
    Inapplicable
    StatisticUnavailable
    CalibrationUnavailable
    ProbabilityAvailable
    ApproximateProbabilityAvailable
    GroupComputationFailed
End Enum

Public NotInheritable Class NormalityInference
    Friend Sub New(groupIndex As Integer, method As String, availability As NormalityInferenceAvailability,
                   statistic As Double?, probability As Double?, alpha As Double)
        Me.GroupIndex = groupIndex
        Me.Method = method
        Me.Availability = availability
        Me.Statistic = statistic
        Me.Probability = probability
        Me.Reject = If(probability.HasValue, CType(probability.Value <= alpha, Boolean?), Nothing)
    End Sub

    Public ReadOnly Property GroupIndex As Integer
    Public ReadOnly Property Method As String
    Public ReadOnly Property Availability As NormalityInferenceAvailability
    Public ReadOnly Property Statistic As Double?
    Public ReadOnly Property Probability As Double?
    Public ReadOnly Property Reject As Boolean?
End Class

Public NotInheritable Class NormalityAnalysisResult
    Friend Sub New(input As AssumptionReportInput, options As NormalityAnalysisOptions, report As AssumptionReportResult,
                   tables As List(Of AnalysisTableArtifact), box As BoxPlotSeriesData,
                   charts As KolmogorovSmirnovPreparedCharts, plots As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning))
        Me.Input = input
        Me.Options = options
        Me.Report = report
        Me.Tables = tables.AsReadOnly()
        Me.BoxPlot = box
        Me.KsCharts = charts
        Me.PlotArtifacts = plots.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
        Me.PrimaryTests = ProjectPrimaryTests(input, report, options.Alpha)
    End Sub

    Public ReadOnly Property Input As AssumptionReportInput
    Public ReadOnly Property Options As NormalityAnalysisOptions
    Public ReadOnly Property Report As AssumptionReportResult
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property BoxPlot As BoxPlotSeriesData
    Public ReadOnly Property KsCharts As KolmogorovSmirnovPreparedCharts
    Public ReadOnly Property PlotArtifacts As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property PrimaryTests As IReadOnlyList(Of NormalityInference)

    Private Shared Function ProjectPrimaryTests(input As AssumptionReportInput, report As AssumptionReportResult,
                                                alpha As Double) As IReadOnlyList(Of NormalityInference)
        Dim model = report.Tables(0).ToArtifact(0).Model
        Dim groups = input.Groups
        Dim entries As New List(Of NormalityInference)
        Dim names = {"shapiro", "dagostino", "anderson"}
        For group = 0 To groups.Length - 1
            Dim path = "groups[" & group.ToString(CultureInfo.InvariantCulture) & "]"
            Dim failed = report.Validation.Issues.Any(Function(issue) issue.Code = "KS_LEGACY_NORMALITY_UNAVAILABLE" AndAlso issue.FieldPath = path)
            Dim eligibility As New NormalityReportEligibility(groups(group).Length)
            Dim admitted = {eligibility.Shapiro, eligibility.DAgostino, eligibility.AndersonDarling}
            For method = 0 To names.Length - 1
                Dim statistic = FiniteCell(model.Values(3 * method + 2, group + 1))
                Dim p = FiniteCell(model.Values(3 * method + 3, group + 1))
                If p.HasValue AndAlso (p.Value < 0.0R OrElse p.Value > 1.0R) Then p = Nothing
                Dim status As NormalityInferenceAvailability
                If failed Then
                    status = NormalityInferenceAvailability.GroupComputationFailed
                ElseIf Not admitted(method) Then
                    status = NormalityInferenceAvailability.Inapplicable
                ElseIf Not statistic.HasValue Then
                    status = NormalityInferenceAvailability.StatisticUnavailable
                ElseIf Not p.HasValue Then
                    status = NormalityInferenceAvailability.CalibrationUnavailable
                Else
                    status = If(method = 0, NormalityInferenceAvailability.ProbabilityAvailable, NormalityInferenceAvailability.ApproximateProbabilityAvailable)
                End If
                entries.Add(New NormalityInference(group, names(method), status, statistic, p, alpha))
            Next
        Next
        Return entries.AsReadOnly()
    End Function

    Private Shared Function FiniteCell(cell As Object) As Double?
        If Not TypeOf cell Is Double Then Return Nothing
        Dim value = CDbl(cell)
        If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Return Nothing
        Return value
    End Function
End Class

Public NotInheritable Class NormalityApplicationService
    Private Sub New()
    End Sub

    Public Shared Function Run(input As SpreadsheetRangeData, Optional options As NormalityAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As NormalityAnalysisResult
        Dim selected = If(options, New NormalityAnalysisOptions())
        cancellation.ThrowIfCancellationRequested()
        Dim parsed = ConfigurableGroupedNumericParser.Parse(input, New SpreadsheetGroupedParseOptions With {
            .Header = selected.Header, .Orientation = selected.Orientation,
            .CategoryColumnIndex = selected.CategoryColumnIndex, .ValueColumnIndex = selected.ValueColumnIndex,
            .MinimumGroups = 1, .MinimumObservationsPerGroup = 1, .PreserveTypedCategoryIdentity = True})
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        VerifyEvaluatedObservations(input, parsed.Data, parsed.ObservationSources, parsed)
        Return Prepare(New AssumptionReportInput(parsed.Data.Groups, parsed.Data.GroupNames, parsed.ObservationSources),
                       selected, parsed.Validation.Issues, cancellation)
    End Function

    Public Shared Function Run(input As GroupedNumericData, Optional options As NormalityAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As NormalityAnalysisResult
        If input Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        Dim admitted As New AssumptionReportInput(input.Groups, input.GroupNames, SourcedGroupedNumericData.SourcesOf(input))
        Return Prepare(admitted, If(options, New NormalityAnalysisOptions()), Array.Empty(Of SpreadsheetValidationIssue)(), cancellation)
    End Function

    ''' <summary>Checks evaluated numeric cells. An original grouped parse is required to verify roles and admitted order.</summary>
    Public Shared Sub VerifyEvaluatedObservations(range As SpreadsheetRangeData, input As GroupedNumericData,
                                                  sources As IReadOnlyList(Of UnivariateObservationSource))
        Dim groups = input.Groups
        If sources.Count <> groups.Sum(Function(g) g.Length) Then Throw New ArgumentException("Incomplete observation binding.")
        Dim keys As New HashSet(Of Tuple(Of Integer, Integer))
        For Each source In sources
            If source Is Nothing OrElse source.GroupIndex < 0 OrElse source.GroupIndex >= groups.Length OrElse
                source.ObservationIndex < 0 OrElse source.ObservationIndex >= groups(source.GroupIndex).Length OrElse
                source.SelectedRow < 1 OrElse source.SelectedRow > range.RowCount OrElse
                source.SelectedColumn < 1 OrElse source.SelectedColumn > range.ColumnCount OrElse
                Not keys.Add(Tuple.Create(source.GroupIndex, source.ObservationIndex)) Then Throw New ArgumentException("Invalid observation binding.")
            Dim cell = range.Rows(source.SelectedRow - 1)(source.SelectedColumn - 1)
            If cell Is Nothing OrElse cell.Kind <> SpreadsheetCellKind.Number OrElse
                BitConverter.DoubleToInt64Bits(cell.NumberValue) <> BitConverter.DoubleToInt64Bits(groups(source.GroupIndex)(source.ObservationIndex)) Then
                Throw New ArgumentException("The evaluated cell contradicts its admitted observation.")
            End If
        Next
    End Sub

    ''' <summary>Checks a supplied map against the original parser's resolved role and admission decisions.</summary>
    Public Shared Sub VerifyEvaluatedObservations(range As SpreadsheetRangeData, input As GroupedNumericData,
                                                  sources As IReadOnlyList(Of UnivariateObservationSource),
                                                  parsed As SpreadsheetGroupedParseResult)
        If parsed Is Nothing OrElse Not parsed.HasObservationBinding(range) Then
            Throw New ArgumentException("The evaluated range has no verified grouped parse.")
        End If
        Dim admitted = parsed.AdmittedSnapshot
        Dim expected = admitted.Sources.ToDictionary(Function(s) Tuple.Create(s.GroupIndex, s.ObservationIndex))
        If Not admitted.Names.SequenceEqual(input.GroupNames, StringComparer.Ordinal) OrElse sources.Count <> expected.Count Then
            Throw New ArgumentException("The group labels or source count contradict the grouped parse.")
        End If
        VerifyEvaluatedObservations(range, input, sources)
        Dim original = admitted.Groups, values = input.Groups
        For Each source In sources
            Dim known As UnivariateObservationSource = Nothing
            If Not expected.TryGetValue(Tuple.Create(source.GroupIndex, source.ObservationIndex), known) OrElse
                source.SelectedRow <> known.SelectedRow OrElse source.SelectedColumn <> known.SelectedColumn OrElse
                source.WorksheetRow <> known.WorksheetRow OrElse source.WorksheetColumn <> known.WorksheetColumn OrElse
                source.WorkbookId <> known.WorkbookId OrElse source.WorksheetId <> known.WorksheetId OrElse
                source.WorksheetName <> known.WorksheetName OrElse source.Address <> known.Address OrElse
                BitConverter.DoubleToInt64Bits(values(source.GroupIndex)(source.ObservationIndex)) <>
                    BitConverter.DoubleToInt64Bits(original(known.GroupIndex)(known.ObservationIndex)) Then
                Throw New ArgumentException("An observation contradicts its admitted role, order, value or location.")
            End If
        Next
    End Sub

    Private Shared Function Prepare(input As AssumptionReportInput, options As NormalityAnalysisOptions,
                                    parserIssues As IEnumerable(Of SpreadsheetValidationIssue), cancellation As CancellationToken) As NormalityAnalysisResult
        cancellation.ThrowIfCancellationRequested()
        Dim positions As New HashSet(Of Tuple(Of String, String, Integer, Integer))
        For Each location In input.Sources
            If location Is Nothing OrElse location.WorksheetRow > 1048576 OrElse location.WorksheetColumn > 16384 OrElse
                (location.WorksheetRow > 0 AndAlso location.WorksheetColumn > 0 AndAlso
                 Not positions.Add(Tuple.Create(location.WorkbookId, If(location.WorksheetId.Length > 0, location.WorksheetId, location.WorksheetName),
                                               location.WorksheetRow, location.WorksheetColumn))) Then
                Throw New ArgumentException("An observation coordinate is invalid or reused.")
            End If
        Next

        Dim reportOptions As New AssumptionReportOptions(AssumptionReportKind.Normality, options.KolmogorovSmirnov,
                                                        descriptive:=False, boxSummary:=False, alpha:=options.Alpha)
        Dim report = AssumptionReportPolicy.Build(input, reportOptions, cancellation)
        report.ThrowIfFailed()
        cancellation.ThrowIfCancellationRequested()
        Dim warnings = parserIssues.Concat(report.Validation.Issues).
            Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)).ToList()
        Dim tables = report.Tables.Select(Function(table, i) table.ToArtifact(i)).ToList()
        Dim plots As New List(Of OutputPlotArtifact)
        Dim ksCharts As KolmogorovSmirnovPreparedCharts = Nothing
        If options.KolmogorovSmirnov IsNot Nothing Then
            ksCharts = KolmogorovSmirnovChartPreparation.Prepare(report.KolmogorovSmirnov)
            tables.Add(ksCharts.StatusTable.ToArtifact(tables.Count))
            Dim reportGroups = report.KolmogorovSmirnov.ToDictionary(Function(group) group.GroupId, StringComparer.Ordinal)
            For Each spec In ksCharts.Specs
                cancellation.ThrowIfCancellationRequested()
                Dim group = reportGroups(spec.GroupId)
                Dim sources As IEnumerable(Of UnivariateObservationSource) = group.Sources
                If group.Sources.Count > 0 AndAlso (spec.Statistic Is Nothing OrElse spec.Statistic.N <> group.N) Then
                    sources = Array.Empty(Of UnivariateObservationSource)()
                    warnings.Add(New AnalysisWarning("NORMALITY_KS_PLOT_SOURCE_UNAVAILABLE",
                        "The KS plot has no stored sample to verify its source mapping. The admitted report input is retained.", spec.GroupId))
                End If
                Dim data = OutputPlotData.FromKolmogorovSmirnov(spec, sources)
                plots.Add(New OutputPlotArtifact("plot-ks-" & spec.GroupId, "kolmogorov-smirnov", "ECDF and reference geometry",
                                                data, spec.GroupLabel, "Empirical CDF, stored normal reference and maximum separations."))
            Next
        End If
        If options.IncludeDescriptive Then
            'The full legacy summary includes its own Shapiro-Wilk columns.
            Dim supplement = AssumptionReportPolicy.Build(input, New AssumptionReportOptions(AssumptionReportKind.Descriptive), cancellation)
            cancellation.ThrowIfCancellationRequested()
            If supplement.Success Then
                tables.Add(supplement.Tables(0).ToArtifact(tables.Count))
                warnings.AddRange(supplement.Validation.Issues.Select(Function(issue) New AnalysisWarning(issue.Code, issue.Message, issue.FieldPath)))
            Else
                warnings.Add(New AnalysisWarning("NORMALITY_DESCRIPTIVE_UNAVAILABLE", "The descriptive summary is unavailable for the admitted observations.", "options.descriptive"))
            End If
        End If
        Dim box As BoxPlotSeriesData = Nothing
        If options.IncludeBoxPlot Then
            Try
                box = AssumptionReportPolicy.PrepareDescriptiveBox(input, cancellation)
                Dim groups = box.Groups
                tables.Add(AssumptionReportPolicy.BoxSummary(input.Names,
                    groups.Select(Function(g) g.Aggregate.LQuartile).ToArray(),
                    groups.Select(Function(g) g.Aggregate.Median).ToArray(),
                    groups.Select(Function(g) g.Aggregate.UQuartile).ToArray(),
                    groups.Select(Function(g) CLng(g.Aggregate.SmallOutliers.Length)).ToArray(),
                    groups.Select(Function(g) CLng(g.Aggregate.LargeOutliers.Length)).ToArray()).ToArtifact(tables.Count))
                plots.Add(New OutputPlotArtifact("plot-box", "grouped-box", "Box plot geometry",
                                                OutputPlotData.FromBox(box).WithSources(input.Sources), "Box plot", "Quartiles, median, whiskers and stored outliers."))
            Catch ex As ArithmeticException
                warnings.Add(New AnalysisWarning("NORMALITY_BOX_UNAVAILABLE", "The box summary or geometry is unavailable.", "options.box"))
            Catch ex As ArgumentException
                warnings.Add(New AnalysisWarning("NORMALITY_BOX_UNAVAILABLE", "The box summary or geometry is unavailable.", "options.box"))
            End Try
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New NormalityAnalysisResult(input, options, report, tables, box, ksCharts, plots, warnings)
    End Function
End Class
