using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record WorksheetChartDecision(string ArtifactId, string Caption, string Outcome, string Preview,
    string? Reason, string? Fidelity, string? PreviewNotice, IReadOnlyList<string> Bindings, string? Diagnostic, string? Dimensions = null);

public sealed partial class AnalysisPilotState
{
    internal sealed record ChartReviewRequest(string ArtifactId, string Caption, bool HasPreview, string? PreviewNotice);
    private IReadOnlyList<WorksheetChartDecision>? inspectedChartDecisions;
    private WriteInspection? chartReviewInspection;
    private bool? inspectedImageCapability;

    public bool TablesOnly { get; private set; }
    internal bool OffersChartOutputChoices => host is IOfficeChartHost and IPilotPlotHost &&
        !HasBoundedCorrespondenceReport && (Plots.Count > 0 || CoxCurvePreview is not null);
    internal bool OffersImageFallback => OffersChartOutputChoices && inspectedImageCapability != false;
    internal bool HasInspectedChartDecisions => inspectedChartDecisions is not null;
    internal bool ChartPublicationBlocked => AgreementWriteBlockReason is not null || RequiresRecovery;

    internal void SetTablesOnly(bool tablesOnly)
    {
        if (disposed || TablesOnly == tablesOnly || !OffersChartOutputChoices) return;
        TablesOnly = tablesOnly;
        AllowChartImage = false;
        DestinationEdited();
    }

    private IReadOnlyList<ChartReviewRequest> RequestedWorksheetCharts()
    {
        if (host is not (IOfficeChartHost and IPilotPlotHost)) return [];
        var requests = new List<ChartReviewRequest>();
        foreach (var plot in Plots)
        {
            if (HasBoundedCorrespondenceReport && plot.Id != correspondenceOutputPlot) continue;
            var preview = PreviewPlot(plot);
            var caption = strings is null ? preview?.Caption ?? plot.Caption
                : PortableWorksheetCharts.PreviewCaption(plot, preview, strings);
            requests.Add(new(plot.Id, caption, preview is not null, VectorLabelNotice(plot)));
        }
        if (!HasBoundedCorrespondenceReport && CoxCurvePreview is { } cox &&
            requests.All(item => item.ArtifactId != cox.ArtifactId))
            requests.Add(new(cox.ArtifactId, cox.Caption, true, null));
        return requests;
    }

    internal IReadOnlyList<WorksheetChartDecision> WorksheetChartDecisions =>
        inspectedChartDecisions ?? DescribeCharts(RequestedWorksheetCharts(), null, null);

    private string ChartText(string key) => strings?[key] ?? OfficeStrings.ChartText(key, false);

    internal IReadOnlyList<WorksheetChartDecision> DescribeCharts(IReadOnlyList<ChartReviewRequest> requests,
        PortableWorksheetCharts.Plan? chartPlan, PilotReply? observation)
    {
        var outcomes = chartPlan?.Outcomes.ToDictionary(item => item.ArtifactId, StringComparer.Ordinal);
        var counts = requests.GroupBy(item => item.Caption, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.Count(), StringComparer.Ordinal);
        var occurrences = new Dictionary<string, int>(StringComparer.Ordinal);
        return requests.Select(item =>
        {
            var caption = item.Caption;
            if (counts[caption] > 1)
            {
                var occurrence = occurrences.GetValueOrDefault(caption) + 1;
                occurrences[caption] = occurrence;
                caption = string.Format(strings?.Culture, ChartText("ChartReviewRepeatedCaption"), caption, occurrence);
            }
            var outcome = outcomes?.GetValueOrDefault(item.ArtifactId);
            var route = observation?.ChartRoutes?.GetValueOrDefault(item.ArtifactId);
            var source = observation?.ChartSeriesSources?.GetValueOrDefault(item.ArtifactId);
            var outcomeKey = route switch
            {
                PortableWorksheetCharts.NativeId => "ChartReviewXY",
                PortableWorksheetCharts.ColumnsId => chartPlan!.Plots.First(plot => plot.ArtifactId == item.ArtifactId)
                    .Scatter?.Columns?.Type == "BarClustered" ? "ChartReviewBar" : "ChartReviewColumns",
                PortableWorksheetCharts.ImageId => "ChartReviewPicture",
                _ when chartPlan is not null => "ChartReviewOmitted",
                _ => ChartPublicationBlocked ? "ChartReviewBlockedOutcome" : "ChartReviewPending"
            };
            var fidelity = route switch
            {
                PortableWorksheetCharts.NativeId or PortableWorksheetCharts.ColumnsId =>
                    ChartText(source?.Kind switch
                    {
                        "report" => "ChartReviewReportSeries",
                        "report-and-helpers" => "ChartReviewCombinedSeries",
                        _ => "ChartReviewHelperSeries"
                    }) + (source?.HelperBounds is { } bounds ? " " + HelperRangeLabel(bounds) : "") +
                    " " + ChartText("ChartReviewNativeAppearance") +
                    (PortableWorksheetCharts.UsesEqualPlotUnits(item.ArtifactId) ? " " + ChartText("ChartReviewInnerUnits") : "") +
                    (item.ArtifactId == JitterGraphics.Id ? " " + ChartText("JitterNativeGroupKey") : ""),
                PortableWorksheetCharts.ImageId => ChartText("ChartReviewPictureFidelity"),
                _ => null
            };
            var reasonKey = PortableWorksheetCharts.IsNative(route) || route == PortableWorksheetCharts.ImageId ? null
                : outcome?.MessageKey ?? (chartPlan is null ? null : "PortableChartUnavailable");
            var causeKey = outcome?.FallbackReason is { } fallback ? FallbackReasonKey(fallback) : null;
            var chartArtifact = Plots.FirstOrDefault(plot => plot.Id == item.ArtifactId);
            var graphicsReason = GraphicsWorkflow.ByPlot(item.ArtifactId) is { } profile &&
                chartArtifact is not null && !GraphicsSvg.IsNative(chartArtifact) && (outcome is null || causeKey is not null)
                ? GraphicsCulture == "sk" ? profile.SlovakStaticReason : profile.StaticReason : null;
            var reason = reasonKey is null ? null : ChartText(reasonKey switch
            {
                "PortableChartBacking" => "ChartReviewBackingOmitted",
                "PortableChartImageDisabled" when causeKey is not null => "ChartReviewImageRefused",
                _ => reasonKey
            });
            if (reasonKey is not null && reason == reasonKey) reason = ChartText("PortableChartUnavailable");
            if (causeKey is not null && reasonKey is not ("PortableChartBacking" or "PortableChartBudget" or
                "DistributionImageNeededForFill" or "DistributionImageNeededForBins") &&
                !PortableWorksheetCharts.IsNative(route))
                reason = reason is null ? graphicsReason ?? ChartText(causeKey) : (graphicsReason ?? ChartText(causeKey)) + " " + reason;
            else if (graphicsReason is not null && outcome is null) reason = graphicsReason;
            var bindings = source?.Series is { } series && observation?.ChartInspection is { } inspection
                ? DescribeBindings(series, chartPlan!.Plots.First(plot => plot.ArtifactId == item.ArtifactId), inspection.WorksheetName)
                : [];
            var diagnostic = PortableWorksheetCharts.IsNative(route) || outcome?.Diagnostic == "chart.tables-only" ? null
                : string.Join(" / ", new[] { outcome?.FallbackReason, outcome?.Diagnostic }.OfType<string>().Distinct());
            var plotIndex = chartPlan?.Plots.ToList().FindIndex(plot => plot.ArtifactId == item.ArtifactId) ?? -1;
            var dimensions = observation?.PlotDimensions;
            var size = plotIndex >= 0 && dimensions is not null && plotIndex < dimensions.Count
                ? ChartFormat("ChartWorksheetDimensions", dimensions[plotIndex].Width, dimensions[plotIndex].Height) : null;
            return new WorksheetChartDecision(item.ArtifactId, caption, ChartText(outcomeKey),
                ChartText(item.HasPreview ? "ChartReviewPreview" : "ChartReviewNoPreview"), reason, fidelity,
                item.PreviewNotice is { } key && ChartText(key) != key
                    ? ChartText(key) + " " + ChartText("ChartReviewLabelLimit") : null, bindings,
                string.IsNullOrEmpty(diagnostic) ? null : diagnostic, size);
        }).ToArray();
    }

    private IReadOnlyList<string> DescribeBindings(IReadOnlyList<PilotSeriesBinding> series, WorksheetPlot plot, string sheet)
    {
        var labels = new List<string> { ChartFormat("ChartReviewSourceSheet", sheet) };
        foreach (var id in series.Select(binding => binding.TableArtifactId).OfType<string>().Distinct())
        {
            var caption = PreparedDocument?.Artifacts.OfType<OutputTableArtifact>().FirstOrDefault(table => table.Id == id)?.Caption;
            labels.Add(ChartFormat("ChartReviewSourceTable", string.IsNullOrWhiteSpace(caption) ? ChartText("ChartReviewRegressionTable") : caption));
        }
        for (var index = 0; index < series.Count; index++)
        {
            var binding = series[index];
            var key = plot.Scatter!.Columns is null ? "ChartReviewXYRanges" : "ChartReviewCategoryRanges";
            var label = ChartFormat(key, plot.Scatter.Series[index].Name, RangeAddress(binding.X), RangeAddress(binding.Y));
            if (binding.Label is { } pointLabels)
                label += " " + ChartFormat("ChartReviewLabelRange", RangeAddress(pointLabels));
            labels.Add(label);
        }
        return labels;
    }

    private string ChartFormat(string key, params object[] values) => string.Format(strings?.Culture, ChartText(key), values);

    private string HelperRangeLabel(OutputRectangle bounds) => ChartFormat("ChartReviewHelperRange", RangeAddress(bounds));

    private static string RangeAddress(OutputRectangle bounds) =>
        $"{SpreadsheetRangeAddress.ColumnLetters(bounds.StartColumn)}{bounds.StartRow}:" +
        $"{SpreadsheetRangeAddress.ColumnLetters(bounds.EndColumn)}{bounds.EndRow}";

    private static string FallbackReasonKey(string? reason) => reason switch
    {
        "output.chart-backing-unavailable" => "ChartReviewBackingReason",
        "chart.helper-budget" or "output.chart-helper-budget" => "ChartReviewBudgetReason",
        "output.chart-native-unavailable" => "ChartReviewNativeUnavailable",
        "output.chart-columns-unavailable" => "ChartReviewColumnsUnavailable",
        "output.chart-bars-unavailable" => "ChartReviewBarsUnavailable",
        "output.chart-legend-unavailable" => "ChartReviewLegendUnavailable",
        "chart.polar-axis-unsupported" => "PolarNativeReason",
        _ => "ChartReviewUnsupportedFeatures"
    };

    private PortableWorksheetCharts.Plan ReviewLegacyCharts(IReadOnlyList<ChartReviewRequest> requests,
        IReadOnlyList<WorksheetPlot> placed, WorksheetOutputPrefix prefix, OfficeChartProbe? probe,
        bool unresolvedPlacement, IReadOnlyDictionary<string, string> exclusions)
    {
        var pendingPlots = placed.ToDictionary(plot => plot.ArtifactId, StringComparer.Ordinal);
        var plots = new List<WorksheetPlot>();
        var outcomes = new List<PortableWorksheetCharts.ChartOutcome>();
        foreach (var request in requests)
        {
            var id = request.ArtifactId;
            var excluded = exclusions.GetValueOrDefault(id);
            var plot = pendingPlots.GetValueOrDefault(id);
            var fallback = excluded is "output.chart-native-unavailable" or "output.chart-backing-unavailable" or
                "output.chart-helper-budget" ? excluded : plot is { Scatter: null } ? "chart.feature-unsupported" : null;
            var message = excluded switch
            {
                "output.chart-placement-unavailable" => "PortableChartPlacement",
                "output.chart-request-capacity" => "PortableChartRequestLimit",
                "output.chart-image-disabled" => "PortableChartImageDisabled",
                "output.chart-image-unavailable" => "PortableChartImageFailed",
                "output.chart-image-unsupported" => "ChartReviewImageUnsupported",
                _ => null
            };
            var reason = excluded;
            if (message is null && plot is null)
            {
                var artifact = Plots.FirstOrDefault(item => item.Id == id);
                (message, reason) = prefix.FirstOmittedTable is not null
                    ? ("PortableChartExtractOmitted", "chart.extract-omitted")
                    : unresolvedPlacement ? ("PortableChartPlacement", "output.chart-placement-unavailable")
                    : artifact?.Data is { Available: false } ? ("PortableCurveScientificUnavailable", "chart.scientific-unavailable")
                    : request.HasPreview ? ("PortableChartCapacity", "chart.capacity")
                    : ("PortableChartUnavailable", "chart.legacy-unavailable");
            }
            if (message is null && fallback is not null && probe is { Code: "workbook.ok", Image: false })
            {
                message = excluded switch
                {
                    "output.chart-helper-budget" => "PortableChartBudget",
                    "output.chart-backing-unavailable" => "PortableChartBacking",
                    _ => "ChartReviewImageUnsupported"
                };
                reason ??= "output.chart-image-unsupported";
            }
            if (message is null && fallback is not null && !AllowChartImage)
            {
                message = "PortableChartImageDisabled";
                reason = "chart.fallback-disabled";
            }
            if (message is null && plot is not null)
                plots.Add(plot with { ReviewRoute = true, AllowStaticImage = AllowChartImage, LegacyImageOnly = fallback is not null });
            outcomes.Add(new(id, request.Caption, message, reason ?? "chart.legacy", fallback));
        }
        return new(plots, outcomes);
    }
}
