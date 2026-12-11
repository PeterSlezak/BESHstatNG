Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Core.equivalencetests

''' <summary>One admitted snapshot, inference, supplementary report and full native box data.</summary>
Public NotInheritable Class UnpairedTTestApplicationResult
    Friend Sub New(input As AssumptionReportInput, options As UnpairedTTestAnalysisOptions, table As ResultTable,
                   metrics As IDictionary(Of String, Double), decision As String, supports As Nullable(Of Boolean),
                   supplements As AssumptionReportResult, box As BoxPlotSeriesData,
                   warnings As IEnumerable(Of AnalysisWarning), assessment As PreparedMarginAssessment)
        Me.Input = input : Me.Options = options : Me.Decision = decision : Me.SupportsHypothesis = supports : Me.MarginAssessment = assessment
        Me.Metrics = New ReadOnlyDictionary(Of String, Double)(New Dictionary(Of String, Double)(metrics, StringComparer.Ordinal))
        Dim tables As New List(Of AnovaReportTable) From {New AnovaReportTable(0, table)}
        If supplements IsNot Nothing Then
            For Each item In supplements.Tables
                tables.Add(New AnovaReportTable(tables.Count, item.ToLegacyTable()))
            Next
        End If
        Me.BoxPlot = box : Me.SupplementaryReport = supplements
        If box IsNot Nothing Then
            Dim groups = box.Groups
            tables.Add(New AnovaReportTable(tables.Count, AssumptionReportPolicy.BoxSummary(input.Names,
                groups.Select(Function(g) g.Aggregate.LQuartile).ToArray(), groups.Select(Function(g) g.Aggregate.Median).ToArray(),
                groups.Select(Function(g) g.Aggregate.UQuartile).ToArray(), groups.Select(Function(g) CLng(g.Aggregate.SmallOutliers.Length)).ToArray(),
                groups.Select(Function(g) CLng(g.Aggregate.LargeOutliers.Length)).ToArray()).ToLegacyTable()))
        End If
        Me.Tables = tables.AsReadOnly() : Me.Warnings = Array.AsReadOnly(warnings.ToArray())
        Dim plots As New List(Of OutputPlotArtifact)
        If box IsNot Nothing Then plots.Add(New OutputPlotArtifact("plot-box", "grouped-box", "Box plot data", OutputPlotData.FromBox(box).WithSources(input.Sources), "Box plot",
            ChartSemanticDescription.Create("Box plot", "Admitted group order", "Original measurement units",
                "Median, quartiles, 1.5 IQR whiskers, all stored outliers and original observation ordinals; descriptive boxes, not mean confidence intervals.", seriesNames:=input.Names)))
        Me.PlotArtifacts = plots.AsReadOnly()
    End Sub
    Public ReadOnly Property Input As AssumptionReportInput
    Public ReadOnly Property Options As UnpairedTTestAnalysisOptions
    Public ReadOnly Property Tables As IReadOnlyList(Of AnovaReportTable)
    Public ReadOnly Property Metrics As IReadOnlyDictionary(Of String, Double)
    Public ReadOnly Property MarginAssessment As PreparedMarginAssessment
    Public ReadOnly Property Decision As String
    Public ReadOnly Property SupportsHypothesis As Nullable(Of Boolean)
    Public ReadOnly Property SupplementaryReport As AssumptionReportResult
    Public ReadOnly Property BoxPlot As BoxPlotSeriesData
    Public ReadOnly Property PlotArtifacts As IReadOnlyList(Of OutputPlotArtifact)
    Public ReadOnly Property Warnings As IReadOnlyList(Of AnalysisWarning)
End Class

Public NotInheritable Class UnpairedTTestApplicationService
    Private Sub New()
    End Sub
    Public Shared Function Run(input As SpreadsheetRangeData, Optional options As UnpairedTTestAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As UnpairedTTestApplicationResult
        Dim captured = If(options, New UnpairedTTestAnalysisOptions())
        cancellation.ThrowIfCancellationRequested()
        Dim parsed = ConfigurableGroupedNumericParser.Parse(input, New SpreadsheetGroupedParseOptions With {
            .MinimumGroups = 2, .MinimumObservationsPerGroup = 2, .Header = captured.Header, .Orientation = captured.Orientation, .WarnOnSkippedObservations = True})
        If Not parsed.Success Then Throw New SpreadsheetInputValidationException(parsed.Validation)
        Return Prepare(New SourcedGroupedNumericData(parsed.Data.GroupNames, parsed.Data.Groups, parsed.ObservationSources), captured, parsed.Validation.Issues, cancellation)
    End Function
    Public Shared Function Run(input As GroupedNumericData, Optional options As UnpairedTTestAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As UnpairedTTestApplicationResult
        Return Prepare(input, If(options, New UnpairedTTestAnalysisOptions()), Array.Empty(Of SpreadsheetValidationIssue)(), cancellation)
    End Function
    Public Shared Function Run(first As SpreadsheetRangeData, second As SpreadsheetRangeData, Optional options As UnpairedTTestAnalysisOptions = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As UnpairedTTestApplicationResult
        Dim captured = If(options, New UnpairedTTestAnalysisOptions())
        If captured.Orientation = SpreadsheetGroupedOrientation.LongFormat Then Throw New ArgumentException("Separate independent sample ranges are not a long-format category/value selection.")
        Return Run(IndependentSampleAdmission.Parse(first, second, captured.Header, cancellation), captured, cancellation)
    End Function
    Private Shared Function Prepare(data As GroupedNumericData, options As UnpairedTTestAnalysisOptions, parserIssues As IEnumerable(Of SpreadsheetValidationIssue),
                                    cancellation As CancellationToken) As UnpairedTTestApplicationResult
        cancellation.ThrowIfCancellationRequested()
        If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
        Dim input As New AssumptionReportInput(data.Groups, data.GroupNames, SourcedGroupedNumericData.SourcesOf(data))
        Dim values = input.Groups, names = input.Names
        If values.Length <> 2 OrElse names.Length <> 2 OrElse values.Any(Function(g) g Is Nothing OrElse g.Length < 2 OrElse g.Any(Function(v) Double.IsNaN(v) OrElse Double.IsInfinity(v))) Then Throw New ArgumentException("Exactly two independent groups with at least two finite observations each are required.")
        Dim equal = options.Variance = IndependentVariance.Pooled
        Dim metrics As New Dictionary(Of String, Double)(StringComparer.Ordinal)
        Dim table As ResultTable = Nothing, decision As String = "", supports As Nullable(Of Boolean) = Nothing
        Dim assessment As PreparedMarginAssessment = Nothing
        If options.Hypothesis = IndependentMeanHypothesis.TwoSidedDifference Then
            Dim engine As New UnpairedTtest(values, names)
            engine.compute(options.Alpha)
            Dim prepared = engine.PreparedResult(equal)
            table = engine.wrapResults()(If(equal, 0, 1))
            Capture(metrics, prepared.Estimate, prepared.StandardError, prepared.DegreesOfFreedom, prepared.TestStatistic, prepared.PValue, prepared.LowerLimit, prepared.UpperLimit)
            metrics("IntervalAlpha") = prepared.Alpha
        ElseIf options.Hypothesis = IndependentMeanHypothesis.NonInferiority Then
            Dim ni = EquivalenceNonInferiorityMethods.TestUnpairedMeansNonInferiority(values(0), values(1), options.Margin.Value, options.Alpha, equal)
            table = UnpairedTTestReportPolicy.NonInferiority(ni, names)
            Dim ci = ni.TwoSidedEquivalentConfidenceInterval
            Capture(metrics, ni.DifferenceExperimentalMinusControl, ni.StandardError, ni.DegreesOfFreedom, ni.TestStatistic, ni.PValue, ci.LowerLimit, ci.UpperLimit)
            metrics("IntervalAlpha") = ci.alpha : metrics("LowerOneSidedLimit") = ni.LowerOneSidedConfidenceLimit : metrics("NonInferiorityLimit") = ni.NonInferiorityLimit
            metrics("MeanControl") = ni.MeanControl : metrics("MeanExperimental") = ni.MeanExperimental
            decision = ni.Conclusion : supports = ni.SupportsNonInferiority : assessment = New PreparedMarginAssessment(ni.CiAssessment)
        Else
            Dim eq = EquivalenceNonInferiorityMethods.TestUnpairedMeansEquivalence(values(0), values(1), -options.Margin.Value, options.Margin.Value, options.Alpha, equal)
            table = UnpairedTTestReportPolicy.Equivalence(eq, names)
            Dim ci = eq.EquivalentConfidenceInterval
            Capture(metrics, eq.DifferenceExperimentalMinusControl, eq.StandardError, eq.DegreesOfFreedom, eq.LowerComponentStatistic, eq.TostPValue, ci.LowerLimit, ci.UpperLimit)
            metrics("IntervalAlpha") = ci.alpha : metrics("LowerComponentStatistic") = eq.LowerComponentStatistic : metrics("UpperComponentStatistic") = eq.UpperComponentStatistic
            metrics("LowerComponentPValue") = eq.LowerComponentPValue : metrics("UpperComponentPValue") = eq.UpperComponentPValue
            metrics("LowerMargin") = eq.LowerMargin : metrics("UpperMargin") = eq.UpperMargin
            metrics("MeanControl") = eq.MeanControl : metrics("MeanExperimental") = eq.MeanExperimental
            decision = eq.Conclusion : supports = eq.SupportsEquivalence : assessment = New PreparedMarginAssessment(eq.CiAssessment)
            metrics.Remove("TStatistic")
        End If
        metrics("Alpha") = options.Alpha : metrics("NumberOfFirst") = values(0).Length : metrics("NumberOfSecond") = values(1).Length
        If options.Margin.HasValue Then metrics("Margin") = options.Margin.Value
        cancellation.ThrowIfCancellationRequested()
        Dim report As AssumptionReportResult = Nothing, box As BoxPlotSeriesData = Nothing
        If options.IncludeDescriptive Then
            report = AssumptionReportPolicy.Build(input, New AssumptionReportOptions(AssumptionReportKind.Descriptive, boxSummary:=options.IncludeBoxPlot), cancellation)
            report.ThrowIfFailed()
        End If
        If options.IncludeBoxPlot Then box = If(report Is Nothing, Nothing, report.BoxPlot)
        If options.IncludeBoxPlot AndAlso box Is Nothing Then box = AssumptionReportPolicy.PrepareDescriptiveBox(input, cancellation)
        cancellation.ThrowIfCancellationRequested()
        Dim issues = parserIssues.Concat(If(report Is Nothing, Array.Empty(Of SpreadsheetValidationIssue)(), report.Validation.Issues))
        Dim warnings = issues.Where(Function(i) i.Severity <> SpreadsheetValidationSeverity.Error).Select(Function(i) New AnalysisWarning(i.Code, i.Message, i.FieldPath))
        Return New UnpairedTTestApplicationResult(input, options, table, metrics, decision, supports, report, box, warnings, assessment)
    End Function
    Private Shared Sub Capture(metrics As IDictionary(Of String, Double), estimate As Double, se As Double, df As Double, t As Double, p As Double, lower As Double, upper As Double)
        metrics("MeanDifference") = estimate : metrics("StandardError") = se : metrics("DegreesOfFreedom") = df
        metrics("TStatistic") = t : metrics(AnalysisMetricNames.PValue) = p : metrics("ConfidenceLower") = lower : metrics("ConfidenceUpper") = upper
    End Sub
End Class
