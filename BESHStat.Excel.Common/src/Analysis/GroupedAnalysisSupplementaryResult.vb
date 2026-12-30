Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric

''' <summary>One admitted snapshot and the existing shared supplementary producers.
''' Tables contains ordinary variance/descriptive/box reports in legacy order; the
''' three optional ANOVA families retain their established separate typed contracts.</summary>
Public NotInheritable Class GroupedAnalysisSupplementaryResult
    Private Sub New(input As AssumptionReportInput, report As AssumptionReportResult, box As BoxPlotSeriesData,
                    dunnett As DunnettPrepared, hsu As HsuMcbPrepared, cochran As CochranCPrepared)
        Me.Input = input : Me.Report = report : Me.BoxPlot = box
        Me.Dunnett = dunnett : Me.HsuMcb = hsu : Me.CochranC = cochran
        Dim tables = report.Tables.Select(Function(t, i) New AnovaReportTable(i, t.ToLegacyTable())).ToList()
        If box IsNot Nothing Then
            Dim groups = box.Groups
            Dim summary = AssumptionReportPolicy.BoxSummary(input.Names,
                groups.Select(Function(g) g.Aggregate.LQuartile).ToArray(), groups.Select(Function(g) g.Aggregate.Median).ToArray(),
                groups.Select(Function(g) g.Aggregate.UQuartile).ToArray(), groups.Select(Function(g) CLng(g.Aggregate.SmallOutliers.Length)).ToArray(),
                groups.Select(Function(g) CLng(g.Aggregate.LargeOutliers.Length)).ToArray())
            tables.Add(New AnovaReportTable(tables.Count, summary.ToLegacyTable()))
        End If
        Me.Tables = tables.AsReadOnly()
        HasSupplementarySelections = tables.Count > 0 OrElse dunnett IsNot Nothing OrElse hsu IsNot Nothing OrElse cochran IsNot Nothing
    End Sub
    Public ReadOnly Property Input As AssumptionReportInput
    Public ReadOnly Property Report As AssumptionReportResult
    Public ReadOnly Property Tables As IReadOnlyList(Of AnovaReportTable)
    Public ReadOnly Property BoxPlot As BoxPlotSeriesData
    Public ReadOnly Property Dunnett As DunnettPrepared
    Public ReadOnly Property HsuMcb As HsuMcbPrepared
    Public ReadOnly Property CochranC As CochranCPrepared
    ''' <summary>Compatibility gate for the old tables-only presentation. Typed
    ''' comparison data/geometry remains available independently through PlotArtifacts.</summary>
    Public ReadOnly Property HasSupplementarySelections As Boolean
    Private _plots As IReadOnlyList(Of OutputPlotArtifact) = Array.Empty(Of OutputPlotArtifact)()
    Public ReadOnly Property PlotArtifacts As IReadOnlyList(Of OutputPlotArtifact)
        Get
            Return _plots
        End Get
    End Property
    Friend Sub CapturePlots(anova As OneWayAnovaApplicationResult)
        'The old tables-only presentation remains exact for omitted supplementary choices.
        Dim plots As New List(Of OutputPlotArtifact)
        If BoxPlot IsNot Nothing Then
            plots.Add(New OutputPlotArtifact("plot-box", "grouped-box", "Box plot data", OutputPlotData.FromBox(BoxPlot), "Box plot",
                ChartSemanticDescription.Create("Box plot", "Admitted group order", "Original measurement units",
                    "Median, first and third quartiles, 1.5 IQR whiskers, all stored outliers and original observation ordinals; these are descriptive boxes, not mean confidence intervals.",
                    seriesNames:=Input.Names)))
        End If
        If anova IsNot Nothing Then
            Dim data = {anova.FisherLsdPlotData, anova.BonferroniPlotData, anova.TukeyKramerPlotData, anova.GamesHowellPlotData}
            For Each item In data.Where(Function(p) p IsNot Nothing)
                plots.Add(New OutputPlotArtifact("plot-mcp-" & plots.Count.ToString(Globalization.CultureInfo.InvariantCulture), "grouped-comparison", "Multiple comparison plot data",
                    OutputPlotData.FromComparison(item), ComparisonChartPolicy.NativeTitle(item), ComparisonChartPolicy.Describe(item)))
            Next
        End If
        If Dunnett IsNot Nothing AndAlso Dunnett.Scene IsNot Nothing AndAlso Dunnett.Result.Available Then
            Dim result = Dunnett.Result, rows = result.Comparisons
            Dim data As New MultipleComparisonPlotData With {.ProcedureName = "Dunnett", .Alpha = result.Alpha,
                .Labels = rows.Select(Function(r) DunnettPrepared.Display(r.Group) & " vs " & DunnettPrepared.Display(result.Control) & "; " & ComparisonChartPolicy.DunnettDecision(r)).ToArray(),
                .Estimates = rows.Select(Function(r) r.Difference).ToArray(), .LowerLimits = rows.Select(Function(r) r.Lower).ToArray(), .UpperLimits = rows.Select(Function(r) r.Upper).ToArray()}
            plots.Add(New OutputPlotArtifact("plot-dunnett", "dunnett", "Dunnett simultaneous CI data",
                OutputPlotData.FromComparison(data, rows.Select(Function(r) If(r.BoundaryUnresolved, "diamond: numerically unresolved", If(r.Reject, "square: reject", "circle: do not reject"))), Dunnett.Scene.Diagnostic),
                ComparisonChartPolicy.NativeTitle(data, True), ComparisonChartPolicy.DescribeDunnett(result)))
        End If
        If HsuMcb IsNot Nothing AndAlso HsuMcb.BoundSpec IsNot Nothing AndAlso HsuMcb.Result.Available Then
            Dim result = HsuMcb.Result, rows = result.Comparisons
            Dim data As New MultipleComparisonPlotData With {.ProcedureName = If(result.Direction = BestDirection.HighestMean, "Hsu MCB (highest)", "Hsu MCB (lowest)"), .Alpha = result.Alpha,
                .Labels = rows.Select(Function(r) HsuMcbPrepared.Display(r.Group) & "; " & HsuMcbPrepared.CandidateText(result, r)).ToArray(),
                .Estimates = rows.Select(Function(r) r.Estimate).ToArray(), .LowerLimits = rows.Select(Function(r) r.Lower).ToArray(), .UpperLimits = rows.Select(Function(r) r.Upper).ToArray()}
            plots.Add(New OutputPlotArtifact("plot-hsu", "hsu-mcb", "Hsu constrained bound data", OutputPlotData.FromComparison(data, unavailableReason:=HsuMcb.BoundSpec.Diagnostic),
                ComparisonChartPolicy.NativeTitle(data), ComparisonChartPolicy.DescribeHsuMcb(result)))
        End If
        If CochranC IsNot Nothing AndAlso CochranC.Plot IsNot Nothing Then
            plots.Add(New OutputPlotArtifact("plot-cochran", "cochran-variance", "Cochran variance plot data", OutputPlotData.FromCochran(CochranC.Plot), CochranC.Plot.Title, CochranC.Plot.AccessibleDescription()))
        End If
        _plots = plots.Select(Function(p) New OutputPlotArtifact(p.Id, p.ReferenceKey, p.Purpose, p.Data.WithSources(Input.Sources), p.Caption, p.Description)).ToList().AsReadOnly()
    End Sub

    Friend Shared Function SummarizePooledFamily(input As AssumptionReportInput) As DunnettGroup()
        Dim names = input.Names
        Return input.Groups.Select(Function(values, i) Global.BESHStatNG.Core.parametric.Dunnett.Summarize(
            "admitted:" & i.ToString(System.Globalization.CultureInfo.InvariantCulture), names(i), values)).ToArray()
    End Function

    ''' <summary>Compatibility entry for callers requesting only ordinary supplements.
    ''' No omnibus model or MCP family is computed here.</summary>
    Public Shared Function Prepare(input As AssumptionReportInput, options As AnovaGroupedWorkflowOptions,
                                   Optional cancellation As CancellationToken = Nothing) As GroupedAnalysisSupplementaryResult
        Return Prepare(input, options, Nothing, Nothing, cancellation)
    End Function

    Friend Shared Function Prepare(input As AssumptionReportInput, options As AnovaGroupedWorkflowOptions,
                                   anova As OneWayAnovaApplicationResult,
                                   prepareCochran As Func(Of AssumptionReportInput, CochranCOptions, Double, CancellationToken, CochranCPrepared),
                                   cancellation As CancellationToken) As GroupedAnalysisSupplementaryResult
        If input Is Nothing OrElse options Is Nothing Then Throw New ArgumentNullException(NameOf(input))
        cancellation.ThrowIfCancellationRequested()
        Dim dunnett As DunnettPrepared = Nothing, hsu As HsuMcbPrepared = Nothing, cochran As CochranCPrepared = Nothing
        If anova IsNot Nothing Then
            If options.Dunnett IsNot Nothing OrElse options.HsuMcb IsNot Nothing Then
                Dim summaries = SummarizePooledFamily(input)
                If options.Dunnett IsNot Nothing Then dunnett = DunnettPrepared.Prepare(input, options.Dunnett, options.Alpha, anova, summaries, cancellation)
                If options.HsuMcb IsNot Nothing Then hsu = HsuMcbPrepared.Prepare(options.HsuMcb, options.Alpha, anova, summaries, cancellation)
            End If
            Dim producer As Func(Of AssumptionReportInput, CochranCOptions, Double, CancellationToken, CochranCPrepared) = If(prepareCochran, AddressOf CochranCPrepared.Prepare)
            If options.CochranC IsNot Nothing Then cochran = producer(input, options.CochranC, options.Alpha, cancellation)
        End If
        Dim report = AnovaWorkflowPolicy.BuildSupplements(input, options, cancellation)
        report.ThrowIfFailed()
        cancellation.ThrowIfCancellationRequested()
        'Use admitted original values, never sorted legacy scratch or physical row IDs as ordinals.
        Dim box = If(options.BoxSummary, If(report.BoxPlot, BoxPlotDataCore.Compute(input.Groups, input.Names)), Nothing)
        cancellation.ThrowIfCancellationRequested()
        Return New GroupedAnalysisSupplementaryResult(input, report, box, dunnett, hsu, cochran)
    End Function

    Friend Function AppendTables(primary As IEnumerable(Of ResultTableOutputModel)) As List(Of ResultTableOutputModel)
        Dim output = primary.ToList()
        If Dunnett IsNot Nothing Then output.AddRange(Dunnett.Tables.Select(Function(t) t.Artifact.Model))
        If HsuMcb IsNot Nothing Then output.AddRange(HsuMcb.Tables.Select(Function(t) t.Artifact.Model))
        If CochranC IsNot Nothing Then output.AddRange(CochranC.Tables.Select(Function(t) t.ToArtifact(0).Model))
        output.AddRange(Tables.Select(Function(t) t.Artifact.Model))
        Return output
    End Function
End Class
