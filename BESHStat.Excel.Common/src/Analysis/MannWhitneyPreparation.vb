Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Core.AppInfrastructure

''' <summary>One admitted snapshot, existing ranks/inference, supplements and original-measurement histogram.</summary>
Public NotInheritable Class MannWhitneyApplicationResult
    Friend Sub New(input As AssumptionReportInput, options As MannWhitneyOptions, ranks As MannWhitneyRankSnapshot,
                   shift As MannWhitneyShiftSnapshot, primary As IEnumerable(Of ResultTable), metrics As IDictionary(Of String, Double),
                   report As AssumptionReportResult, box As BoxPlotSeriesData, histogram As CategoricalHistogramResult,
                   histogramDiagnostic As String, warnings As IEnumerable(Of AnalysisWarning))
        Me.Input = input : Me.Options = options : Me.Ranks = ranks : Me.Shift = shift : Me.BoxPlot = box
        Me.Histogram = histogram : Me.HistogramDiagnostic = histogramDiagnostic : Me.SupplementaryReport = report
        Me.Metrics = New ReadOnlyDictionary(Of String, Double)(New Dictionary(Of String, Double)(metrics, StringComparer.Ordinal))
        Dim tables As New List(Of AnovaReportTable)
        For Each table In primary : tables.Add(New AnovaReportTable(tables.Count, table)) : Next
        If report IsNot Nothing Then
            For Each table In report.Tables : tables.Add(New AnovaReportTable(tables.Count, table.ToLegacyTable())) : Next
        End If
        Dim plots As New List(Of OutputPlotArtifact)
        If box IsNot Nothing Then
            Dim groups = box.Groups
            tables.Add(New AnovaReportTable(tables.Count, AssumptionReportPolicy.BoxSummary(input.Names,
                groups.Select(Function(g) g.Aggregate.LQuartile).ToArray(), groups.Select(Function(g) g.Aggregate.Median).ToArray(),
                groups.Select(Function(g) g.Aggregate.UQuartile).ToArray(), groups.Select(Function(g) CLng(g.Aggregate.SmallOutliers.Length)).ToArray(),
                groups.Select(Function(g) CLng(g.Aggregate.LargeOutliers.Length)).ToArray()).ToLegacyTable()))
            plots.Add(New OutputPlotArtifact("plot-box", "grouped-box", "Box plot data", OutputPlotData.FromBox(box).WithSources(input.Sources), "Box plot",
                ChartSemanticDescription.Create("Box plot", "Admitted group order", "Original measurements", "Stored quartiles, whiskers and observation ordinals; not confidence intervals.", seriesNames:=input.Names)))
        End If
        Dim notes As New List(Of AnalysisWarning)(warnings)
        Dim histogramData As OutputPlotData = Nothing
        If histogram IsNot Nothing Then
            Try
                HistogramPayload = PortableOutputCodec.WriteCategoricalHistogram(histogram)
                Dim chart = DistributionChartProjection.GroupedHistogram("plot-histogram", "mann-whitney-comparative-histogram",
                    histogram, input.Names, "Measurement")
                histogramData = OutputPlotData.FromPreparedDistribution(chart, HistogramPayload)
            Catch ex As ArgumentException When TypeOf ex Is ChartContractException OrElse GroupedPlotTransportPolicy.IsLimitFailure(ex) OrElse GroupedPlotTransportPolicy.IsOversizedTextFailure(ex, histogram.Series.Select(Function(series) series.Name))
                HistogramTransportDiagnostic = "Prepared histogram exceeds or violates the existing categorical-histogram transport contract; full owning data and tables remain available."
            End Try
        Else
            HistogramTransportDiagnostic = histogramDiagnostic
        End If
        If histogramData Is Nothing Then
            plots.Add(New OutputPlotArtifact("plot-histogram", "mann-whitney-comparative-histogram",
                "Automatic original-measurement comparative histogram", "Comparative histogram", HistogramTransportDiagnostic))
            notes.Add(New AnalysisWarning("mann-whitney.histogram-data-only", HistogramTransportDiagnostic, "histogram"))
        Else
            plots.Add(New OutputPlotArtifact("plot-histogram", "mann-whitney-comparative-histogram",
                "Automatic original-measurement comparative histogram", histogramData, "Comparative histogram", "Within-group percentages over common bins of the original measurements."))
        End If
        Me.Tables = tables.AsReadOnly() : Me.PlotArtifacts = plots.AsReadOnly() : Me.Warnings = notes.AsReadOnly()
    End Sub
    Public ReadOnly Property Input As AssumptionReportInput
    Public ReadOnly Property Options As MannWhitneyOptions
    Public ReadOnly Property Ranks As MannWhitneyRankSnapshot
    Public ReadOnly Property Shift As MannWhitneyShiftSnapshot
    Public ReadOnly Property Metrics As IReadOnlyDictionary(Of String, Double)
    Public ReadOnly Property Tables As IReadOnlyList(Of AnovaReportTable)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
    Public ReadOnly Property PlotArtifacts As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property BoxPlot As BoxPlotSeriesData
    Public ReadOnly Property SupplementaryReport As AssumptionReportResult
    Public ReadOnly Property Histogram As CategoricalHistogramResult
    Public ReadOnly Property HistogramDiagnostic As String
    Public ReadOnly Property HistogramPayload As String
    Public ReadOnly Property HistogramTransportDiagnostic As String
End Class

Public NotInheritable Class MannWhitneyApplicationService
    Private Sub New()
    End Sub
    Public Shared Function Run(input As SpreadsheetRangeData, Optional options As MannWhitneyOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing, Optional progress As IProgressReporter = Nothing) As MannWhitneyApplicationResult
        Dim captured = If(options, New MannWhitneyOptions())
        cancellation.ThrowIfCancellationRequested()
        Dim parsed = ConfigurableGroupedNumericParser.Parse(input, New SpreadsheetGroupedParseOptions With {
            .MinimumGroups = 2, .MinimumObservationsPerGroup = 1, .Header = captured.Header, .Orientation = captured.Orientation, .WarnOnSkippedObservations = True})
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Prepare(New SourcedGroupedNumericData(parsed.Data.GroupNames, parsed.Data.Groups, parsed.ObservationSources), captured, parsed.Validation.Issues, cancellation, progress)
    End Function
    Public Shared Function Run(input As GroupedNumericData, Optional options As MannWhitneyOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing, Optional progress As IProgressReporter = Nothing) As MannWhitneyApplicationResult
        Return Prepare(input, If(options, New MannWhitneyOptions()), Array.Empty(Of SpreadsheetValidationIssue)(), cancellation, progress)
    End Function
    Public Shared Function Run(first As SpreadsheetRangeData, second As SpreadsheetRangeData, Optional options As MannWhitneyOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing, Optional progress As IProgressReporter = Nothing) As MannWhitneyApplicationResult
        Dim captured = If(options, New MannWhitneyOptions())
        If captured.Orientation = SpreadsheetGroupedOrientation.LongFormat Then Throw New ArgumentException("Separate independent sample ranges are not a long-format category/value selection.")
        Return Run(IndependentSampleAdmission.Parse(first, second, captured.Header, 1, cancellation), captured, cancellation, progress)
    End Function
    ''' <summary>Retains the old direct native producer's undefined-input surface.
    ''' GUI acquisition and all registered typed routes still require finite observations.</summary>
    Public Shared Function PrepareCompatibilityInput(input As GroupedNumericData, options As MannWhitneyOptions,
                                                    Optional progress As IProgressReporter = Nothing) As MannWhitneyApplicationResult
        Return Prepare(input, options, Array.Empty(Of SpreadsheetValidationIssue)(), Nothing, progress, False)
    End Function
    Private Shared Function Prepare(data As GroupedNumericData, options As MannWhitneyOptions, parserIssues As IEnumerable(Of SpreadsheetValidationIssue),
                                    cancellation As CancellationToken, progress As IProgressReporter, Optional validateFinite As Boolean = True) As MannWhitneyApplicationResult
        cancellation.ThrowIfCancellationRequested()
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim input As New AssumptionReportInput(data.Groups, data.GroupNames, SourcedGroupedNumericData.SourcesOf(data))
        Dim values = input.Groups, names = input.Names
        If values.Length <> 2 OrElse names.Length <> 2 OrElse values.Any(Function(g) g Is Nothing OrElse g.Length = 0 OrElse (validateFinite AndAlso g.Any(Function(v) Double.IsNaN(v) OrElse Double.IsInfinity(v)))) Then Throw New ArgumentException("Exactly two independent nonempty finite groups are required.")
        If CLng(values(0).Length) * values(1).Length > Integer.MaxValue Then Throw New ArgumentException("The existing engine's Int32 pair-count representation is exceeded.")
        Dim warnings As New List(Of AnalysisWarning)(parserIssues.Where(Function(i) i.Severity <> SpreadsheetValidationSeverity.Error).Select(Function(i) New AnalysisWarning(i.Code, i.Message, i.FieldPath)))
        Dim histogram As CategoricalHistogramResult = Nothing, diagnostic As String = ""
        Try
            Dim grouped = HistogramInput(values, names)
            histogram = CategoricalHistogramCore.Compute(grouped.Item1, grouped.Item2, New CategoricalHistogramOptions With {
                .PlotType = CategoricalHistogramPlotType.Comparative, .ComparativeOrientation = CategoricalHistogramComparativeOrientation.Vertical,
                .BinningRule = CategoricalHistogramBinningRule.FreedmanDiaconis})
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is ArithmeticException
            diagnostic = "The comparative histogram could not be prepared; numerical results are retained."
        End Try
        cancellation.ThrowIfCancellationRequested()
        Dim engine As New MannWhitney(values, names(0), names(1))
        engine.Compute(New CancellableProgress(cancellation, progress))
        Dim ranks = engine.PreparedRanks, shift As MannWhitneyShiftSnapshot = Nothing
        If options.IncludeShift Then
            cancellation.ThrowIfCancellationRequested()
            Try
                engine.ComputeShift(options.Alpha)
            Catch ex As IndexOutOfRangeException
                'Keep the engine's exact small-sample refusal; never invent finite CI endpoints.
            End Try
            shift = engine.PreparedShift
            If Not shift.IntervalAvailable Then warnings.Add(New AnalysisWarning("mann-whitney.shift-unavailable", "The elected legacy shift confidence interval is unavailable for this sample/alpha; any computed point is retained in typed data. No interval table is fabricated.", "shift"))
        End If
        cancellation.ThrowIfCancellationRequested()
        Dim primary = engine.wrapResults()
        If shift IsNot Nothing AndAlso Not shift.IntervalAvailable AndAlso primary.Count > 1 Then primary.RemoveAt(1)
        If Not ranks.NormalAvailable Then
            warnings.Add(New AnalysisWarning("mann-whitney.normal-unavailable", "The tie-corrected normal variance is zero or undefined. Its legacy raw value is retained, but is not valid evidence of a difference and receives no automatic significance annotation. Use separately reported exact probabilities when available.", "normal"))
            primary(0).PvalCells.RemoveAll(Function(cell) cell.BodyRow = 6)
        End If
        Dim metrics As New Dictionary(Of String, Double)(StringComparer.Ordinal) From {
            {"NumberOfFirst", values(0).Length}, {"NumberOfSecond", values(1).Length}, {"RankSum1", ranks.RankSum1}, {"RankSum2", ranks.RankSum2},
            {"MeanRank1", ranks.MeanRank1}, {"MeanRank2", ranks.MeanRank2}, {"U1", ranks.U1}, {"U2", ranks.U2}, {"Alpha", options.Alpha},
            {"NormalVariance", ranks.NormalVariance}, {"NormalZ", ranks.NormalZ}, {"NormalAvailable", If(ranks.NormalAvailable, 1.0, 0.0)},
            {AnalysisMetricNames.PValue, If(ranks.NormalAvailable, ranks.NormalPValue, Double.NaN)}, {"ExactAvailable", If(ranks.ExactAvailable, 1.0, 0.0)},
            {"ExactAllocationCount", CDbl(ranks.ExactAllocationCount)}, {"ExactLowerPValue", ranks.ExactLowerPValue}, {"ExactUpperPValue", ranks.ExactUpperPValue}, {"ExactTwoSidedPValue", ranks.ExactTwoSidedPValue}}
        metrics(If(ranks.NormalAvailable, "NormalPValue", "UnavailableNormalRawValue")) = ranks.NormalPValue
        If shift IsNot Nothing Then
            metrics("ShiftEstimate") = shift.Estimate : metrics("ShiftConfidenceLower") = shift.LowerLimit : metrics("ShiftConfidenceUpper") = shift.UpperLimit
            metrics("ShiftConfidenceLevel") = 1 - options.Alpha : metrics("ShiftPointAvailable") = If(shift.PointAvailable, 1.0, 0.0)
            metrics("ShiftIntervalAvailable") = If(shift.IntervalAvailable, 1.0, 0.0)
        End If
        Dim report As AssumptionReportResult = Nothing, box As BoxPlotSeriesData = Nothing
        If options.IncludeDescriptive Then
            report = AssumptionReportPolicy.Build(input, New AssumptionReportOptions(AssumptionReportKind.Descriptive, boxSummary:=options.IncludeBoxPlot), cancellation)
            report.ThrowIfFailed()
            warnings.AddRange(report.Validation.Issues.Where(Function(i) i.Severity <> SpreadsheetValidationSeverity.Error).Select(Function(i) New AnalysisWarning(i.Code, i.Message, i.FieldPath)))
        End If
        If options.IncludeBoxPlot Then box = If(report Is Nothing, Nothing, report.BoxPlot)
        If options.IncludeBoxPlot AndAlso box Is Nothing Then box = AssumptionReportPolicy.PrepareDescriptiveBox(input, cancellation)
        cancellation.ThrowIfCancellationRequested()
        Return New MannWhitneyApplicationResult(input, options, ranks, shift, primary, metrics, report, box, histogram, diagnostic, warnings)
    End Function
    Public Shared Function HistogramInput(samples As Double()(), names As String()) As Tuple(Of Double(), String())
        If samples Is Nothing OrElse samples.Length <> 2 OrElse names Is Nothing OrElse names.Length <> 2 Then Throw New ArgumentException("Two admitted samples and names are required.")
        Dim labels(1) As String
        For i = 0 To 1 : labels(i) = If(String.IsNullOrWhiteSpace(names(i)), "Group " & (i + 1), names(i)) & " [sample " & (i + 1) & "]" : Next
        Return Tuple.Create(samples(0).Concat(samples(1)).ToArray(), Enumerable.Repeat(labels(0), samples(0).Length).Concat(Enumerable.Repeat(labels(1), samples(1).Length)).ToArray())
    End Function
    Private NotInheritable Class CancellableProgress
        Implements IProgressReporter
        Private ReadOnly token As CancellationToken, inner As IProgressReporter
        Friend Sub New(token As CancellationToken, inner As IProgressReporter)
            Me.token = token : Me.inner = inner
        End Sub
        Public Sub Report(percent As Integer, Optional message As String = Nothing) Implements IProgressReporter.Report
            token.ThrowIfCancellationRequested() : inner?.Report(percent, message) : token.ThrowIfCancellationRequested()
        End Sub
    End Class
End Class
