Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class DistributionPlotOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(kind As SpreadsheetAnalysisKind)
        Me.Kind = kind
        If kind = SpreadsheetAnalysisKind.BoxAndWhiskers Then ConnectMeans = True
    End Sub

    Public Property Kind As SpreadsheetAnalysisKind
    Public Property Rule As CategoricalHistogramBinningRule
    Public Property PrettyBreaks As Boolean = True
    Public Property NormalOverlay As Boolean
    Public Property HistogramBox As Boolean = True
    Public Property DescriptiveStatistics As Boolean = True
    Public Property GroupedMode As CategoricalHistogramPlotType
    Public Property ComparativeOrientation As CategoricalHistogramComparativeOrientation
    Public Property DiscreteFrequencies As Boolean
    Public Property Header As SpreadsheetHeaderMode = SpreadsheetHeaderMode.Required
    Public Property Bandwidth As ViolinBandwidthRule
    Public Property BandwidthValue As Double = 1.0R
    Public Property GridPoints As Integer = 128
    Public Property Scale As ViolinScaleMode
    Public Property Trim As Boolean = True
    Public Property InnerBox As Boolean = True
    Public Property Median As Boolean = True
    Public Property Mean As Boolean
    Public Property BoxMean As Boolean = True
    Public Property Observations As Boolean
    Public Property ConnectMeans As Boolean
    Public Property ConnectMinima As Boolean
    Public Property ConnectMaxima As Boolean
End Class

Public NotInheritable Class DistributionPlotResult
    Friend Sub New(kind As SpreadsheetAnalysisKind, tables As List(Of ResultTableOutputModel),
                   plots As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning))
        Me.Kind = kind
        Me.Tables = tables.AsReadOnly()
        Me.Plots = plots.AsReadOnly()
        Me.Warnings = warnings.AsReadOnly()
    End Sub

    Public ReadOnly Property Kind As SpreadsheetAnalysisKind
    Public ReadOnly Property Tables As IReadOnlyList(Of ResultTableOutputModel)
    Public ReadOnly Property Plots As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

Public NotInheritable Class DistributionPlotApplication
    Public Const ViolinCapacityCode As String = "distribution.violin-capacity"

    Private Sub New()
    End Sub

    Friend Shared Function RunRange(input As SpreadsheetRangeData, options As DistributionPlotOptions,
                                    expected As SpreadsheetAnalysisKind, cancellation As CancellationToken) As DistributionPlotResult
        options = If(options, New DistributionPlotOptions(expected))
        If options.DiscreteFrequencies Then Return RunFrequencies(input, options, cancellation)
        Dim parsed = ConfigurableGroupedNumericParser.Parse(input, New SpreadsheetGroupedParseOptions With {
            .Header = options.Header, .MinimumGroups = 1, .MinimumObservationsPerGroup = 1,
            .WarnOnSkippedObservations = True, .PreserveTypedCategoryIdentity = True})
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Run(New SourcedGroupedNumericData(parsed.Data.GroupNames, parsed.Data.Groups, parsed.ObservationSources),
            options, expected, cancellation)
    End Function

    Friend Shared Function Run(input As GroupedNumericData, options As DistributionPlotOptions,
                               expected As SpreadsheetAnalysisKind, cancellation As CancellationToken) As DistributionPlotResult
        options = If(options, New DistributionPlotOptions(expected))
        If options.Kind <> expected OrElse options.DiscreteFrequencies Then Throw New ArgumentException("Incompatible plot options.")
        Dim groups = input.Groups, labels = input.GroupNames
        If groups.Length = 0 OrElse groups.Any(Function(g) g.Length = 0 OrElse g.Any(Function(v) Double.IsNaN(v) OrElse Double.IsInfinity(v))) Then
            Throw New ArgumentException("Finite admitted observations are required in each group.")
        End If
        Dim tables As New List(Of ResultTableOutputModel), plots As New List(Of OutputPlotArtifact)
        Dim warnings As New List(Of AnalysisWarning)
        cancellation.ThrowIfCancellationRequested()
        Select Case expected
            Case SpreadsheetAnalysisKind.Histogram
                For i = 0 To groups.Length - 1
                    cancellation.ThrowIfCancellationRequested()
                    Dim heading = "Histogram – " & labels(i)
                    Dim id = "plot-histogram-" & i.ToString(CultureInfo.InvariantCulture)
                    Try
                        Dim data = HistogramPlotDataCore.Compute(groups(i), options.NormalOverlay,
                            CategoricalHistogramCore.BinningRuleToLegacyText(options.Rule), options.HistogramBox, options.PrettyBreaks)
                        tables.Add(Table(heading, {"Midpoint", "Frequency"}, data.Bins))
                        For Each message In {data.Diagnostic, data.OverlayDiagnostic, data.BoxDiagnostic}.Where(Function(t) t.Length > 0)
                            warnings.Add(New AnalysisWarning("distribution.preparation-notice", message, "histogram"))
                        Next
                        AddChart(plots, DistributionChartProjection.Histogram(id, labels(i), data, cancellation), cancellation)
                    Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is ArithmeticException OrElse TypeOf ex Is InvalidOperationException
                        AddUnavailable(plots, warnings, id, "histogram", heading, ex.Message)
                    End Try
                Next
                If options.DescriptiveStatistics Then
                    Dim summary = AssumptionReportPolicy.Build(New AssumptionReportInput(groups, labels, SourcedGroupedNumericData.SourcesOf(input)),
                        New AssumptionReportOptions(AssumptionReportKind.Descriptive), cancellation)
                    summary.ThrowIfFailed()
                    tables.AddRange(summary.Tables.Select(Function(t) t.ToLegacyTable().ToOutputModel()))
                End If
            Case SpreadsheetAnalysisKind.BoxAndWhiskers
                Dim box = BoxPlotDataCore.Compute(groups, labels)
                Dim summary = box.Groups
                Dim body(groups.Length - 1, 7) As Object
                For i = 0 To groups.Length - 1
                    Dim group = summary(i), aggregate = group.Aggregate
                    body(i, 0) = labels(i) : body(i, 1) = aggregate.N
                    body(i, 2) = aggregate.LQuartile - group.LowerWhiskerLength
                    body(i, 3) = aggregate.LQuartile : body(i, 4) = aggregate.Median : body(i, 5) = aggregate.UQuartile
                    body(i, 6) = aggregate.UQuartile + group.UpperWhiskerLength : body(i, 7) = aggregate.Mean
                Next
                tables.Add(Table("Box and Whiskers", {"Group", "N", "Lower whisker", "Q1", "Median", "Q3", "Upper whisker", "Mean"}, body))
                Dim sources = SourcedGroupedNumericData.SourcesOf(input)
                If options.DescriptiveStatistics Then
                    Dim description = AssumptionReportPolicy.Build(New AssumptionReportInput(groups, labels, sources),
                        New AssumptionReportOptions(AssumptionReportKind.Descriptive), cancellation)
                    description.ThrowIfFailed()
                    tables.AddRange(description.Tables.Select(Function(t) t.ToLegacyTable().ToOutputModel()))
                End If
                Try
                    Dim artifact As New OutputPlotArtifact("plot-box", "grouped-box", "Box plot data", "Box and Whiskers")
                    Dim chart = DistributionChartProjection.Box(artifact, box, sources, cancellation,
                        showMean:=options.BoxMean, linkMeans:=options.ConnectMeans, showObservations:=options.Observations)
                    AddChart(plots, chart, cancellation, PortableOutputCodec.WriteBox(box))
                Catch ex As ArgumentException
                    AddUnavailable(plots, warnings, "plot-box", "grouped-box", "Box and Whiskers", ex.Message)
                End Try
            Case SpreadsheetAnalysisKind.CategoricalHistogram
                Dim ids = GroupOrdinals(groups)
                Dim data = CategoricalHistogramCore.Compute(groups.SelectMany(Function(g) g).ToArray(), ids,
                    New CategoricalHistogramOptions With {.BinningRule = options.Rule, .PrettyBreaks = options.PrettyBreaks,
                        .PlotType = options.GroupedMode, .ComparativeOrientation = options.ComparativeOrientation})
                Dim mids = data.BinMidpoints
                Dim counts = data.Series.Select(Function(g) g.Counts).ToArray()
                Dim body(mids.Length - 1, counts.Length) As Object
                For row = 0 To mids.Length - 1
                    body(row, 0) = mids(row)
                    For i = 0 To counts.Length - 1
                        body(row, i + 1) = counts(i)(row)
                    Next
                Next
                tables.Add(Table("Common histogram bins", {"Midpoint"}.Concat(labels).ToArray(), body))
                Try
                    AddChart(plots, DistributionChartProjection.GroupedHistogram("plot-categorical-histogram",
                        "categorical-histogram", data, labels, "Measurement"), cancellation, PortableOutputCodec.WriteCategoricalHistogram(data))
                Catch ex As ArgumentException
                    AddUnavailable(plots, warnings, "plot-categorical-histogram", "categorical-histogram", "Categorical histogram", ex.Message)
                End Try
            Case SpreadsheetAnalysisKind.ViolinPlot
                Dim data = ViolinPlotCore.ComputeExtendedGrid(groups.SelectMany(Function(g) g).ToArray(), GroupOrdinals(groups),
                    New ViolinPlotOptions With {.BandwidthRule = options.Bandwidth, .GridPoints = options.GridPoints,
                        .BandwidthAdjustment = If(options.Bandwidth = ViolinBandwidthRule.Manual, 1.0R, options.BandwidthValue),
                        .ManualBandwidth = If(options.Bandwidth = ViolinBandwidthRule.Manual, CType(options.BandwidthValue, Double?), Nothing),
                        .Trim = options.Trim, .ScaleMode = options.Scale})
                Dim summaries = data.Series
                Dim body(summaries.Length - 1, 6) As Object
                For i = 0 To summaries.Length - 1
                    Dim group = summaries(i)
                    body(i, 0) = labels(i) : body(i, 1) = group.SampleSize : body(i, 2) = group.Bandwidth
                    body(i, 3) = group.Minimum : body(i, 4) = group.Median : body(i, 5) = group.Mean : body(i, 6) = group.Maximum
                Next
                tables.Add(Table("Violin plot", {"Group", "N", "Bandwidth", "Minimum", "Median", "Mean", "Maximum"}, body))
                Try
                    AddChart(plots, DistributionChartProjection.Violin("plot-violin", data, New ViolinConnectionOptions With {
                        .ConnectMeans = options.ConnectMeans, .ConnectMinima = options.ConnectMinima, .ConnectMaxima = options.ConnectMaxima},
                        options.InnerBox, options.Median, options.Mean, options.Observations, cancellation, labels), cancellation)
                Catch ex As ChartContractException When ex.Code = ViolinCapacityCode
                    Const reason As String = "The violin exceeds the drawing capacity. Use fewer groups or grid points, or turn off observations. Tables remain available."
                    plots.Add(New OutputPlotArtifact("plot-violin", "violin-plot", "Violin plot", "Violin plot", ViolinCapacityCode))
                    warnings.Add(New AnalysisWarning(ViolinCapacityCode, reason, "violin-plot"))
                Catch ex As ArgumentException
                    AddUnavailable(plots, warnings, "plot-violin", "violin-plot", "Violin plot", ex.Message)
                End Try
        End Select
        Return New DistributionPlotResult(expected, tables, plots, warnings)
    End Function

    Public Shared Function ValidateFrequencyRange(input As SpreadsheetRangeData, header As SpreadsheetHeaderMode,
                                                  cancellation As CancellationToken) As SpreadsheetValidationReport
        Return ReadLabels(input, header, cancellation).Item2
    End Function

    Friend Shared Function RunFrequencies(input As SpreadsheetRangeData, options As DistributionPlotOptions,
                                           cancellation As CancellationToken) As DistributionPlotResult
        If Not options.DiscreteFrequencies OrElse options.Kind <> SpreadsheetAnalysisKind.CategoricalHistogram Then
            Throw New ArgumentException("Discrete frequencies require the label-frequency option.")
        End If
        Dim read = ReadLabels(input, options.Header, cancellation)
        If Not read.Item2.IsValid Then Throw New SpreadsheetInputValidationException(read.Item2)
        Dim groups = read.Item1.GroupBy(Function(c) c.Key, StringComparer.Ordinal).ToArray()
        Dim labels = groups.Select(Function(g) g.First().DisplayText).ToArray()
        Dim counts = groups.Select(Function(g) g.Count()).ToArray()
        Dim body(groups.Length - 1, 1) As Object
        For i = 0 To groups.Length - 1
            body(i, 0) = labels(i) : body(i, 1) = counts(i)
        Next
        Dim tables As New List(Of ResultTableOutputModel) From {Table("Category frequencies", {"Category", "Frequency"}, body)}
        Dim plots As New List(Of OutputPlotArtifact), warnings As New List(Of AnalysisWarning)
        Try
            AddChart(plots, DistributionChartProjection.Frequencies("plot-category-frequencies", "Category frequencies", labels, counts), cancellation)
        Catch ex As ArgumentException
            AddUnavailable(plots, warnings, "plot-category-frequencies", "category-frequencies", "Category frequencies", ex.Message)
        End Try
        Return New DistributionPlotResult(options.Kind, tables, plots, warnings)
    End Function

    Private Shared Function ReadLabels(input As SpreadsheetRangeData, header As SpreadsheetHeaderMode,
                                       cancellation As CancellationToken) As Tuple(Of List(Of SpreadsheetCategoryValue), SpreadsheetValidationReport)
        Dim values As New List(Of SpreadsheetCategoryValue), issues As New List(Of SpreadsheetValidationIssue)
        If input Is Nothing OrElse input.ColumnCount <> 1 OrElse input.Rows Is Nothing OrElse input.Rows.Count <> input.RowCount OrElse
            input.Rows.Any(Function(row) row Is Nothing OrElse row.Count <> 1) Then
            issues.Add(New SpreadsheetValidationIssue("distribution.frequency-column", SpreadsheetValidationSeverity.Error,
                "Select a single column of category labels.", "input"))
            Return Tuple.Create(values, New SpreadsheetValidationReport(issues))
        End If
        If header <> SpreadsheetHeaderMode.Required AndAlso header <> SpreadsheetHeaderMode.None Then
            issues.Add(New SpreadsheetValidationIssue("distribution.explicit-headers", SpreadsheetValidationSeverity.Error,
                "Choose Required if the first cell is a header, or No headers if it is an observation.", "header"))
            Return Tuple.Create(values, New SpreadsheetValidationReport(issues))
        End If
        Dim first = If(header = SpreadsheetHeaderMode.Required, 1, 0)
        Dim policy As New SpreadsheetCellPolicyOptions
        For i = first To input.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim value As SpreadsheetCategoryValue = Nothing, missing As Boolean
            If RectangularCategoricalParsers.ReadCategory(input, i, 0, policy, False, issues, value, missing) AndAlso Not missing Then values.Add(value)
        Next
        If values.Count = 0 Then issues.Add(New SpreadsheetValidationIssue("distribution.no-labels", SpreadsheetValidationSeverity.Error,
            "No category labels were admitted.", "input"))
        Return Tuple.Create(values, New SpreadsheetValidationReport(issues))
    End Function

    Private Shared Function GroupOrdinals(groups As Double()()) As Integer()
        Return groups.SelectMany(Function(g, i) Enumerable.Repeat(i, g.Length)).ToArray()
    End Function

    Private Shared Function Table(title As String, headers As String(), body As Object(,)) As ResultTableOutputModel
        Dim report As New ResultTable
        report.AddTitle(title)
        report.AddHeaderTopRow(headers)
        report.SetBody(body)
        Return report.ToOutputModel()
    End Function

    Private Shared Sub AddChart(plots As List(Of OutputPlotArtifact), chart As ChartDescription,
                                cancellation As CancellationToken, Optional auxiliary As String = "")
        plots.Add(New OutputPlotArtifact(chart.ArtifactId, chart.ReferenceKey, chart.Purpose,
            OutputPlotData.FromPreparedDistribution(chart, auxiliary, cancellation), chart.Caption, chart.Description))
    End Sub

    Private Shared Sub AddUnavailable(plots As List(Of OutputPlotArtifact), warnings As List(Of AnalysisWarning),
                                      id As String, reference As String, title As String, reason As String)
        plots.Add(New OutputPlotArtifact(id, reference, title, title, reason))
        warnings.Add(New AnalysisWarning("distribution.chart-unavailable", reason, reference))
    End Sub
End Class
