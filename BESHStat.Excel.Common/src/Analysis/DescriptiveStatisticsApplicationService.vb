Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

''' <summary>Owning immutable standalone preparation. All tables come from the same
''' assumption-report policy as Windows and existing ANOVA/KW supplements. The box
''' producer retains the original admitted observations, separate from Core scratch.</summary>
Public NotInheritable Class DescriptiveStatisticsApplicationResult
    Private ReadOnly _options As DescriptiveStatisticsAnalysisOptions
    Friend Sub New(input As AssumptionReportInput, options As DescriptiveStatisticsAnalysisOptions,
                   report As AssumptionReportResult, box As BoxPlotSeriesData,
                   warnings As IEnumerable(Of AnalysisWarning), source As DescriptiveSourceIdentity)
        Me.Input = input : _options = options : Me.Report = report : Me.BoxPlot = box : Me.Source = source
        Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Dim tables = report.Tables.Select(Function(t, i) t.ToArtifact(i)).ToList()
        'The accepted native standalone route includes this summary with its box.
        'An explicitly box-only typed request contains no invented table.
        If box IsNot Nothing AndAlso options.Summary.Statistics.Count > 0 Then
            Dim groups = box.Groups
            tables.Add(AssumptionReportPolicy.BoxSummary(input.Names,
                groups.Select(Function(g) g.Aggregate.LQuartile).ToArray(), groups.Select(Function(g) g.Aggregate.Median).ToArray(),
                groups.Select(Function(g) g.Aggregate.UQuartile).ToArray(), groups.Select(Function(g) CLng(g.Aggregate.SmallOutliers.Length)).ToArray(),
                groups.Select(Function(g) CLng(g.Aggregate.LargeOutliers.Length)).ToArray()).ToArtifact(tables.Count))
        End If
        Me.Tables = tables.AsReadOnly()
        Dim plots As New List(Of OutputPlotArtifact)
        If box IsNot Nothing Then
            plots.Add(New OutputPlotArtifact("plot-box", "grouped-box", "Box plot data", OutputPlotData.FromBox(box).WithSources(input.Sources), "Box plot",
                ChartSemanticDescription.Create("Box plot", "Admitted group order", "Original measurement units",
                    "Median, first and third quartiles, 1.5 IQR whiskers, all stored outliers and original observation ordinals; these are descriptive boxes, not mean confidence intervals.",
                    seriesNames:=input.Names)))
        End If
        PlotArtifacts = plots.AsReadOnly()
    End Sub
    Public ReadOnly Property Input As AssumptionReportInput
    Public ReadOnly Property Options As DescriptiveStatisticsAnalysisOptions
        Get
            Return New DescriptiveStatisticsAnalysisOptions(_options.Summary.Statistics, _options.IncludeBoxPlot, _options.Header,
                _options.Orientation, _options.CategoryColumnIndex, _options.ValueColumnIndex) With {.Alpha = _options.Alpha}
        End Get
    End Property
    Public ReadOnly Property Source As DescriptiveSourceIdentity
    Public ReadOnly Property Report As AssumptionReportResult
    Public ReadOnly Property Tables As IReadOnlyList(Of AnalysisTableArtifact)
    Public ReadOnly Property BoxPlot As BoxPlotSeriesData
    Public ReadOnly Property PlotArtifacts As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

''' <summary>Actual range identity when supplied. Direct grouped callers have no
''' fabricated workbook/range identity; observation coordinates remain on Input.</summary>
Public NotInheritable Class DescriptiveSourceIdentity
    Friend Sub New(source As SpreadsheetRangeData)
        WorkbookId = source.WorkbookId : WorkbookName = source.WorkbookName
        WorksheetId = source.WorksheetId : WorksheetName = source.WorksheetName
        Address = source.Address : SelectionId = source.SelectionId : SelectionRevision = source.SelectionRevision
        StartRow = source.StartRow : StartColumn = source.StartColumn
    End Sub
    Public ReadOnly Property WorkbookId As String
    Public ReadOnly Property WorkbookName As String
    Public ReadOnly Property WorksheetId As String
    Public ReadOnly Property WorksheetName As String
    Public ReadOnly Property Address As String
    Public ReadOnly Property SelectionId As String
    Public ReadOnly Property SelectionRevision As String
    Public ReadOnly Property StartRow As Integer
    Public ReadOnly Property StartColumn As Integer
End Class

Public NotInheritable Class DescriptiveStatisticsApplicationService
    Private Sub New()
    End Sub
    Public Shared Function Run(input As SpreadsheetRangeData, Optional options As DescriptiveStatisticsAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As DescriptiveStatisticsApplicationResult
        Dim captured = Capture(options)
        cancellation.ThrowIfCancellationRequested()
        Dim parsed = ConfigurableGroupedNumericParser.Parse(input, New SpreadsheetGroupedParseOptions With {
            .MinimumGroups = 1, .MinimumObservationsPerGroup = 1, .Header = captured.Header, .Orientation = captured.Orientation,
            .CategoryColumnIndex = captured.CategoryColumnIndex, .ValueColumnIndex = captured.ValueColumnIndex,
            .WarnOnSkippedObservations = True})
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Prepare(parsed.Data, captured, parsed.Validation.Issues, cancellation, New DescriptiveSourceIdentity(input))
    End Function
    Public Shared Function Run(input As GroupedNumericData, Optional options As DescriptiveStatisticsAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As DescriptiveStatisticsApplicationResult
        Return Prepare(input, Capture(options), Array.Empty(Of SpreadsheetValidationIssue)(), cancellation, Nothing)
    End Function
    Private Shared Function Capture(options As DescriptiveStatisticsAnalysisOptions) As DescriptiveStatisticsAnalysisOptions
        Dim source = If(options, New DescriptiveStatisticsAnalysisOptions())
        Return New DescriptiveStatisticsAnalysisOptions(source.Summary.Statistics, source.IncludeBoxPlot, source.Header,
            source.Orientation, source.CategoryColumnIndex, source.ValueColumnIndex) With {.Alpha = source.Alpha}
    End Function
    Private Shared Function Prepare(data As GroupedNumericData, options As DescriptiveStatisticsAnalysisOptions,
                                    parserIssues As IEnumerable(Of SpreadsheetValidationIssue), cancellation As CancellationToken, source As DescriptiveSourceIdentity) As DescriptiveStatisticsApplicationResult
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        If options.Summary.Statistics.Count = 0 AndAlso Not options.IncludeBoxPlot Then
            Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({New SpreadsheetValidationIssue(
                "DESCRIPTIVE_NO_OUTPUT", SpreadsheetValidationSeverity.Error, "Select at least one statistic or the box plot.", "options.statistics")}))
        End If
        cancellation.ThrowIfCancellationRequested()
        Dim input As New AssumptionReportInput(data.Groups, data.GroupNames, SourcedGroupedNumericData.SourcesOf(data))
        Dim selected = options.Summary.Statistics.Count > 0
        Dim reportOptions As New AssumptionReportOptions(If(selected, AssumptionReportKind.Descriptive, AssumptionReportKind.Homogeneity),
            statistics:=options.Summary.StorageKeys, boxSummary:=options.IncludeBoxPlot)
        Dim report = AssumptionReportPolicy.Build(input, reportOptions, cancellation)
        cancellation.ThrowIfCancellationRequested()
        report.ThrowIfFailed()
        Dim warnings = parserIssues.Concat(report.Validation.Issues).Where(Function(i) i.Severity <> SpreadsheetValidationSeverity.Error).
            Select(Function(i) New AnalysisWarning(i.Code, i.Message, i.FieldPath)).ToList()
        If options.Summary.Statistics.Contains(DescriptiveStatistic.ShapiroWilk) Then
            For g = 0 To input.Groups.Length - 1
                Dim n = input.Groups(g).Length
                If n <= 3 OrElse n >= 5000 Then warnings.Add(New AnalysisWarning("DESCRIPTIVE_SW_UNAVAILABLE",
                    "Descriptive Shapiro-Wilk requires 4 through 4999 observations; W and p remain NaN.", "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].shapiro"))
            Next
        End If
        Dim box = If(options.IncludeBoxPlot, If(report.BoxPlot, AssumptionReportPolicy.PrepareDescriptiveBox(input, cancellation)), Nothing)
        cancellation.ThrowIfCancellationRequested()
        Return New DescriptiveStatisticsApplicationResult(input, options, report, box, warnings, source)
    End Function
End Class
