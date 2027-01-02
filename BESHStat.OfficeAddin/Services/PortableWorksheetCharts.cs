using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed record OfficeChartProbe(string Code, string Platform, bool Native, bool Image, bool LegendEntries)
{
    public bool Columns { get; init; }
}

public interface IOfficeChartHost
{
    Task<OfficeChartProbe?> ProbeChartsAsync(string sourceToken, SpreadsheetOutputDestination destination,
        string worksheetId, CancellationToken token);
}

internal static class PortableWorksheetCharts
{
    internal const string NativeId = "office.xy";
    internal const string ColumnsId = "office.columns";
    internal static bool IsNative(string? renderer) => renderer is NativeId or ColumnsId;
    internal const string ImageId = "office.png";
    internal const string PreviewId = "office.svg";
    internal const int MaximumCorrespondencePlots = 5;
    private const int MaximumNativePoints = 5000;
    private const int MaximumNativeSeries = 24;
    private static readonly SpreadsheetOutputDestination[] Destinations =
        [SpreadsheetOutputDestination.CurrentWorksheet, SpreadsheetOutputDestination.NewWorksheet];
    private static readonly string[] SvgFeatures = Enum.GetNames<ChartFeature>();
    private static readonly string[] NativeFeatures = [
        nameof(ChartFeature.XY), nameof(ChartFeature.ExplicitAxis), nameof(ChartFeature.Markers),
        nameof(ChartFeature.PlusMarker), nameof(ChartFeature.StraightLine), nameof(ChartFeature.RightContinuousStep),
        nameof(ChartFeature.Gaps), nameof(ChartFeature.Dashes), nameof(ChartFeature.Emphasis), nameof(ChartFeature.Colors),
        nameof(ChartFeature.ReferenceLines), nameof(ChartFeature.Legend), nameof(ChartFeature.AccessibleDescription)];
    private static readonly string[] Colors =
        ["#1e5d91", "#a33536", "#29734f", "#68469c", "#93591a", "#007178", "#af3476", "#525862"];

    internal static bool Supports(OutputPlotArtifact plot) => GraphicsSvg.IsGraphics(plot) || PolarSvg.IsPolar(plot) || SankeySvg.IsSankey(plot) || plot.ReferenceKey == "passing-bablok-fit" ||
        plot.Data?.Kind is "kaplan-meier" or "prepared-distribution" or "prepared-xy" or "prepared-categorical" or
            "box" or "paired-differences" or "ks";

    internal static bool UsesGuardedPublication(OutputPlotArtifact plot) => Supports(plot) ||
        plot.Data?.Kind == "comparison" || plot.ReferenceKey is "deming-fit" or "bland-altman-limits" or "lin-concordance";

    internal static bool IsSelfContainedCurve(OutputPlotArtifact plot) => GraphicsSvg.IsGraphics(plot) || PolarSvg.IsPolar(plot) || SankeySvg.IsSankey(plot) || plot.Data?.Kind is "prepared-xy" or "ks";

    internal static bool IsCorrespondencePlot(string id) => id is "ca-map" or "mca-map" or
        "ca-row-contribution-1" or "ca-row-contribution-2" or "ca-column-contribution-1" or "ca-column-contribution-2" or
        "mca-category-contribution-1" or "mca-category-contribution-2";

    internal static bool IsCorrespondenceMap(string id) => id is "ca-map" or "mca-map";

    internal static bool UsesEqualPlotUnits(string id) =>
        IsCorrespondenceMap(id) || id is PcoaReport.MapId or PcoaReport.ShepardId or PcaReport.ScorePlotId or PcaReport.LoadingPlotId or PcaReport.BiplotId or FactorReport.LoadingPlotId;

    private static bool IsFactorPlot(string id) =>
        id is FactorReport.ScreePlotId or FactorReport.LoadingPlotId or FactorReport.Loading3DPlotId;

    internal static bool IsDendrogram(string id) => id is "hierarchical-dendrogram-top" or "hierarchical-dendrogram-bottom" or
        "hierarchical-dendrogram-left" or "hierarchical-dendrogram-right";

    // Linked helpers retain source text for observation and variable coordinates.
    internal static bool IsRowProvenance(ChartDescription chart, ChartSeries series, ChartPoint point) =>
        point.ObservationKey is not null &&
        (chart.ReferenceKey == PcoaReport.MapId && series.Role == ChartSeriesRole.Observation && point.Label is not null ||
        chart.ReferenceKey is ("passing-bablok-fit" or "normal-qq" or "detrended-normal-qq" or
            PcaReport.ScorePlotId or PcaReport.LoadingPlotId or PcaReport.BiplotId or FactorReport.LoadingPlotId) &&
            series.Role == ChartSeriesRole.Observation || chart.XAxis?.Scale == ChartScale.GroupPositions ||
            IsCorrespondenceMap(chart.ReferenceKey) || IsDendrogram(chart.ReferenceKey));

    internal static string Color(ChartSeries series, IReadOnlyList<string> keys)
    {
        if (series.Color is { } color) return $"#{color:X6}";
        var index = series.ColorKey is null ? 0 : Array.IndexOf(keys.ToArray(), series.ColorKey);
        return Colors[Math.Max(0, index) % Colors.Length];
    }

    internal static string[] ColorKeys(ChartDescription chart) => chart.Series.Select(s => s.ColorKey).OfType<string>()
        .Distinct(StringComparer.Ordinal).ToArray();

    internal static string AxisTitle(ChartAxis axis) => axis.Units.Length == 0 ? axis.Title :
        axis.Title.Contains($"({axis.Units})", StringComparison.Ordinal) ? axis.Title : $"{axis.Title} ({axis.Units})";

    internal static bool IsViolinCapacity(OutputPlotArtifact plot) => plot.ReferenceKey == "violin-plot" &&
        plot.Data is null && plot.Description == DistributionPlotApplication.ViolinCapacityCode;

    private static string? DistributionTitleKey(OutputPlotArtifact plot, ChartDescription? chart) => plot.ReferenceKey switch
    {
        "category-frequencies" => "DistributionCategoryTitle",
        "mann-whitney-comparative-histogram" => "DistributionComparativeTitle",
        "categorical-histogram" => chart?.Series.Any(IsComparative) == true
            ? "DistributionComparativeTitle" : "DistributionCategoricalTitle",
        "violin-plot" => "DistributionViolinTitle",
        "grouped-box" => plot.Data?.Kind == "prepared-distribution" ? "DistributionBoxTitle" : "DistributionBoxPlotTitle",
        "blocked-box" => "DistributionTreatmentBoxTitle",
        "paired-differences" => "DistributionPairedBoxTitle",
        _ => null
    };

    private static bool IsComparative(ChartSeries series) =>
        series.Role is ChartSeriesRole.MirroredHistogram or ChartSeriesRole.HorizontalHistogram;

    internal static string PreviewCaption(OutputPlotArtifact plot, BlockedPlotPreview? preview, OfficeStrings strings) =>
        preview?.Caption ?? (PcoaReportPresentation.IsPlot(plot.ReferenceKey) ? PcoaReportPresentation.Text(plot.Caption, strings) : null) ?? PcaChartTitle(plot.ReferenceKey, strings) ?? FactorChartTitle(plot.ReferenceKey, strings) ??
        DistributionCurveText.FallbackCaption(plot.ReferenceKey, strings) ??
        (DistributionTitleKey(plot, null) is { } key ? strings[key] : plot.Caption);

    internal static string CorrespondenceUnavailableDescription(OutputPlotArtifact plot, OfficeStrings strings)
    {
        try
        {
            var chart = ChartDocumentProjection.Capture("preview", [plot]).Charts.Single();
            return chart.Warnings.FirstOrDefault(warning => warning.Key.StartsWith("correspondence.plot-", StringComparison.Ordinal))
                is { } reason ? strings.InputIssueMessage(reason.Key, reason.Text) : plot.Description;
        }
        catch (ChartContractException) { return plot.Description; }
    }

    internal static string PcaUnavailableDescription(OutputPlotArtifact plot, OfficeStrings strings)
    {
        try
        {
            var chart = ChartDocumentProjection.Capture("preview", [plot]).Charts.Single();
            return PcaNoticeKey(chart) is { } key ? strings[key] : plot.Description;
        }
        catch (ChartContractException) { return plot.Description; }
    }

    private static string? PcaNoticeKey(ChartDescription chart)
    {
        if (chart.ReferenceKey is not (PcaReport.ScorePlotId or PcaReport.LoadingPlotId or PcaReport.BiplotId)) return null;
        if (chart.Availability == ChartAvailability.TransportUnavailable) return "PcaPlotCapacity";
        if (chart.Availability != ChartAvailability.ScientificUnavailable) return null;
        if (chart.Diagnostic?.Contains("numerically resolved", StringComparison.Ordinal) == true)
            return "PcaResolvedComponentsUnavailable";
        if (chart.Diagnostic?.StartsWith("Choose two different", StringComparison.Ordinal) == true)
            return "PcaDistinctComponentsRequired";
        return "PcaSecondComponentUnavailable";
    }

    private static string? PcaChartTitle(string referenceKey, OfficeStrings strings) => referenceKey switch
    {
        "pca-scores" => strings["PcaScores"],
        "pca-loadings" => strings["PcaLoadings"],
        "pca-scree" => strings["PcaScree"],
        _ => null
    };

    private static string? FactorChartTitle(string referenceKey, OfficeStrings strings) => referenceKey switch
    {
        FactorReport.ScreePlotId => strings["FactorScreePlot"],
        FactorReport.LoadingPlotId => strings["FactorLoadingPlot"],
        FactorReport.Loading3DPlotId => strings["FactorLoading3DPlot"],
        _ => null
    };

    private static string? FactorPlotNotice(ChartDescription chart) => (chart.ReferenceKey, chart.Availability) switch
    {
        (FactorReport.Loading3DPlotId, ChartAvailability.ScientificUnavailable) => "FactorLoading3DInsufficient",
        (FactorReport.Loading3DPlotId, _) => "FactorLoading3DWindows",
        (FactorReport.LoadingPlotId, ChartAvailability.ScientificUnavailable) => "FactorLoadingsUnresolved",
        _ => null
    };

    internal static string FactorUnavailableDescription(OutputPlotArtifact plot, OfficeStrings strings)
    {
        try
        {
            var chart = ChartDocumentProjection.Capture("preview", [plot]).Charts.Single();
            return FactorPlotNotice(chart) is { } key ? strings[key] : plot.Description;
        }
        catch (ChartContractException) { return plot.Description; }
    }

    private static ChartDescription Localize(OutputPlotArtifact plot, ChartDescription chart, OfficeStrings? strings)
    {
        if (strings is null) return chart;
        if (PcoaReportPresentation.IsPlot(chart.ReferenceKey)) return PcoaReportPresentation.LocalizeChart(chart, strings);
        if (DistributionCurveText.Localize(chart, strings) is { } distributionCurve) return distributionCurve;
        if (SurvivalCurveText.Localize(chart, strings) is { } survivalCurve) return survivalCurve;
        if (chart.Availability != ChartAvailability.Available) return chart;
        if (FactorChartTitle(chart.ReferenceKey, strings) is { } factorTitle)
        {
            var scree = chart.ReferenceKey == FactorReport.ScreePlotId;
            string FactorAxis(string title) => strings.Culture.TwoLetterISOLanguageName == "sk" &&
                title.StartsWith("Factor ", StringComparison.Ordinal)
                ? strings["FactorAxisName"] + title["Factor".Length..].Replace('.', ',') : title;
            static ChartAxis Axis(ChartAxis axis, string label) => new(axis.Scale, label, axis.Units, axis.Minimum, axis.Maximum,
                axis.MajorUnit, axis.Order, axis.Categories);
            return new(chart.Id, chart.ArtifactId, chart.ReferenceKey, factorTitle, factorTitle, chart.Purpose,
                strings[scree ? "FactorScreeDescription" : "FactorLoadingDescription"], chart.Kind, chart.Availability,
                Axis(chart.XAxis, scree ? strings["FactorAxisName"] : FactorAxis(chart.XAxis.Title)),
                Axis(chart.YAxis, scree ? strings["PcaExplainedVarianceAxis"] : FactorAxis(chart.YAxis.Title)), chart.Series,
                chart.DisplayTitle, chart.ShowLegend, chart.Legend, chart.Diagnostic, chart.Warnings, chart.Annotations, chart.Dependencies);
        }
        if (chart.ReferenceKey == PcaReport.BiplotId && chart.Availability == ChartAvailability.Available)
        {
            var title = chart.Title.Replace("PCA biplot", strings["PcaBiplot"], StringComparison.Ordinal);
            return new(chart.Id, chart.ArtifactId, chart.ReferenceKey, title, title, chart.Purpose, strings["PcaBiplotDescription"],
                chart.Kind, chart.Availability, chart.XAxis, chart.YAxis, chart.Series,
                showLegend: chart.ShowLegend, legend: chart.Legend.Select(item => item.Key == "loading-tips"
                    ? new ChartLabel(item.Key, strings["PcaBiplotVariables"]) : item), dependencies: chart.Dependencies);
        }
        if (PcaChartTitle(chart.ReferenceKey, strings) is { } pcaTitle)
        {
            bool scree = chart.ReferenceKey == "pca-scree";
            ChartAxis Axis(ChartAxis axis, string label) => new(axis.Scale, label, axis.Units, axis.Minimum, axis.Maximum,
                axis.MajorUnit, axis.Order, axis.Categories);
            var description = strings[chart.ReferenceKey switch
            {
                "pca-scores" => "PcaScoresDescription",
                "pca-loadings" => "PcaLoadingsDescription",
                _ => "PcaScreeDescription"
            }];
            string ComponentAxis(ChartAxis axis) => strings.Culture.TwoLetterISOLanguageName == "sk"
                ? axis.Title.Replace('.', ',') : axis.Title;
            return new(chart.Id, chart.ArtifactId, chart.ReferenceKey, pcaTitle, pcaTitle, chart.Purpose, description,
                chart.Kind, chart.Availability,
                Axis(chart.XAxis, scree ? strings["PcaComponent"] : ComponentAxis(chart.XAxis)),
                Axis(chart.YAxis, scree ? strings["PcaExplainedVarianceAxis"] : ComponentAxis(chart.YAxis)), chart.Series,
                chart.DisplayTitle, chart.ShowLegend, chart.Legend, chart.Diagnostic, chart.Warnings, chart.Annotations, chart.Dependencies);
        }
        var titleKey = DistributionTitleKey(plot, chart);
        var ordinary = plot.ReferenceKey == "histogram";
        if (ordinary || titleKey is not null)
        {
            // Generated axes are selected by family and series role. The ordinary histogram's X title
            // and series name are worksheet data, even when they spell a resource value.
            var distribution = plot.ReferenceKey;
            var grouped = chart.XAxis.Scale == ChartScale.GroupPositions;
            var comparative = chart.Series.Any(IsComparative);
            var xTitle = ordinary ? chart.XAxis.Title : strings[grouped ? "DistributionGroup"
                : distribution == "category-frequencies" ? "DistributionCategory" : "DistributionMeasurement"];
            var yKey = grouped ? (distribution == "paired-differences" ? "DistributionDifference" : "DistributionMeasurement")
                : comparative ? "DistributionPercent"
                : chart.Series.Any(s => s.Role == ChartSeriesRole.StackedHistogram) ||
                    distribution == "categorical-histogram" && chart.YAxis.Title == "Density"
                    ? "DistributionDensity" : "DistributionFrequency";
            var title = ordinary ? strings.Format("DistributionHistogramTitle", chart.XAxis.Title) : strings[titleKey!];
            var description = ordinary ? strings.Format("DistributionHistogramDescription", chart.XAxis.Title)
                : strings[distribution switch
                {
                    "category-frequencies" => "DistributionCategoryDescription",
                    "violin-plot" => "DistributionViolinDescription",
                    "paired-differences" => "DistributionPairedBoxDescription",
                    _ when grouped => "DistributionBoxDescription",
                    _ when comparative => "DistributionComparativeDescription",
                    _ when chart.Series.Any(s => s.Role == ChartSeriesRole.StackedHistogram) => "DistributionStackedDescription",
                    _ => "DistributionCategoricalDescription"
                }];
            ChartAxis Axis(ChartAxis axis, string label) => new(axis.Scale, label, axis.Units, axis.Minimum, axis.Maximum,
                axis.MajorUnit, axis.Order, axis.Categories);
            var series = distribution == "category-frequencies" ? chart.Series.Select(s =>
                new ChartSeries(s.Id, strings["DistributionFrequency"], s.Role, s.Connection, s.Marker, s.Points,
                    s.GroupKey, s.GroupLabel, s.Color, s.Dashed, s.Emphasis, s.ColorKey)).ToArray() : chart.Series;
            return new(chart.Id, chart.ArtifactId, chart.ReferenceKey, title, title, chart.Purpose, description,
                chart.Kind, chart.Availability, Axis(chart.XAxis, xTitle), Axis(chart.YAxis, strings[yKey]), series,
                chart.DisplayTitle, chart.ShowLegend, chart.Legend, chart.Diagnostic, chart.Warnings, chart.Annotations, chart.Dependencies);
        }
        if (chart.XAxis is not { Units.Length: > 0 } x || chart.YAxis is not { } y) return chart;
        var unitKey = "SurvivalUnit_" + x.Units;
        var units = strings[unitKey] == unitKey ? x.Units : strings[unitKey];
        return new(chart.Id, chart.ArtifactId, chart.ReferenceKey, chart.Title, chart.Caption, chart.Purpose, chart.Description,
            chart.Kind, chart.Availability, new(x.Scale, strings.Format("SurvivalTimeAxis", units), units,
                x.Minimum, x.Maximum, x.MajorUnit, x.Order, x.Categories),
            new(y.Scale, strings["SurvivalProbability"], y.Units, y.Minimum, y.Maximum, y.MajorUnit, y.Order),
            chart.Series, chart.DisplayTitle, chart.ShowLegend, chart.Legend, chart.Diagnostic, chart.Warnings,
            chart.Annotations.Select(label => label.Key == "pooled-within-groups"
                ? new ChartLabel(label.Key, strings["SurvivalPooledCurve"]) : label), chart.Dependencies);
    }

    internal static BlockedPlotPreview? Preview(OutputPlotArtifact plot, OfficeStrings? strings, CdfWorksheetAppearance? appearance = null) =>
        Preview(plot, strings, appearance, default, out _);

    internal static BlockedPlotPreview? Preview(OutputPlotArtifact plot, OfficeStrings? strings, CdfWorksheetAppearance? appearance,
        CancellationToken token, out string? labelNotice, ChartViewport? size = null)
    {
        labelNotice = null;
        if (GraphicsSvg.IsGraphics(plot)) return GraphicsSvg.Preview(plot, null, size, token, out labelNotice);
        if (PolarSvg.IsPolar(plot)) return PolarSvg.Preview(plot, null, strings, size, token, out labelNotice);
        if (SankeySvg.IsSankey(plot)) return SankeySvg.Preview(plot, new(), strings, size, token, out labelNotice);
        try
        {
            var chart = Localize(plot, ChartDocumentProjection.Capture("preview", [plot], cancellation: token).Charts[0], strings);
            var report = new ChartCapabilityReport("preview", true,
                [new(PreviewId, ChartRendererKind.Vector, [ChartUse.Preview], SvgFeatures,
                    maximumPoints: PortableChartSvg.PointLimit(chart), maximumSeries: PortableChartSvg.MaximumSeries(chart),
                    maximumCategories: PortableChartSvg.CategoryLimit(chart))]);
            return ChartRendererSelector.SelectRenderer(chart, report, new("preview", ChartUse.Preview), token).Renderer is not null
                ? PortableChartSvg.Render(chart, ChartAppearance(chart, appearance), strings?.Culture, token, out labelNotice, size) : null;
        }
        catch (ChartContractException) { return null; }
    }

    private static CdfWorksheetAppearance? ChartAppearance(ChartDescription chart, CdfWorksheetAppearance? appearance) =>
        chart.ReferenceKey == "cdf-curve" ? appearance ?? new() : null;

    internal sealed record ChartOutcome(string ArtifactId, string Caption, string? MessageKey, string Diagnostic,
        string? FallbackReason = null);
    internal sealed record Plan(IReadOnlyList<WorksheetPlot> Plots, IReadOnlyList<ChartOutcome> Outcomes)
    {
        public string? Diagnostic => Outcomes.FirstOrDefault()?.Diagnostic;
    }

    internal sealed record InspectedPlan(Plan Charts, WriteIntent Intent, PilotReply? Observation, bool ImageUnavailable);

    internal static async Task<InspectedPlan> InspectAsync(Func<IReadOnlyDictionary<string, string>, Plan> planCharts,
        Func<IReadOnlyList<WorksheetPlot>, WriteIntent> makeIntent,
        Func<IReadOnlyList<WorksheetPlot>, WriteIntent, Task<PilotReply?>> inspect, CancellationToken token)
    {
        var excluded = new Dictionary<string, string>(StringComparer.Ordinal);
        var initiatingReasons = new Dictionary<string, string>(StringComparer.Ordinal);
        var inspectedPlotLimit = BlockedWorksheetPlots.MaximumPlots;
        var imageUnavailable = false;
        Plan KeepInitiatingReasons(Plan plan) => new(plan.Plots, plan.Outcomes.Select(item =>
            initiatingReasons.TryGetValue(item.ArtifactId, out var cause)
                ? item with { FallbackReason = cause } : item).ToArray());
        for (var attempt = 0; ; attempt++)
        {
            token.ThrowIfCancellationRequested();
            var charts = planCharts(excluded);
            inspectedPlotLimit = Math.Max(inspectedPlotLimit, charts.Plots.Count);
            var intent = makeIntent(charts.Plots);
            var reply = await inspect(charts.Plots, intent);
            token.ThrowIfCancellationRequested();
            if (reply is not { ChartArtifactId: { } rejected, Code: var reason } ||
                reason is not ("output.chart-backing-unavailable" or "output.chart-helper-budget" or
                    "output.chart-placement-unavailable" or "output.chart-image-unavailable" or
                    "output.chart-image-disabled" or "output.chart-request-capacity" or
                    "output.chart-native-unavailable" or "output.chart-columns-unavailable" or "output.chart-bars-unavailable" or
                    "output.chart-legend-unavailable" or "output.chart-image-unsupported") ||
                !charts.Plots.Any(plot => plot.ArtifactId == rejected) || excluded.GetValueOrDefault(rejected) == reason)
                return new(KeepInitiatingReasons(charts), intent, reply, imageUnavailable);

            imageUnavailable |= reason == "output.chart-image-unsupported";
            var previous = charts.Outcomes.FirstOrDefault(item => item.ArtifactId == rejected)?.FallbackReason;
            if (previous is not null || IsNativeRejection(reason) ||
                reason is "output.chart-backing-unavailable" or "output.chart-helper-budget")
                initiatingReasons.TryAdd(rejected, previous ?? reason);
            excluded[rejected] = reason;
            var plotLimit = charts.Outcomes.All(item => IsCorrespondencePlot(item.ArtifactId))
                ? MaximumCorrespondencePlots : inspectedPlotLimit;
            if (attempt < 2 * plotLimit + 1) continue;
            // Keep the remaining result tables writeable after bounded local layout retries.
            // Table-only publication still requires its own inspection and consent.
            var final = planCharts(excluded);
            var outcomes = final.Outcomes.Select(item => final.Plots.Any(plot => plot.ArtifactId == item.ArtifactId)
                ? item with { MessageKey = "PortableChartPlacement", Diagnostic = "chart.inspection-limit" } : item).ToArray();
            intent = makeIntent([]);
            reply = await inspect([], intent);
            token.ThrowIfCancellationRequested();
            return new(KeepInitiatingReasons(new([], outcomes)), intent, reply, imageUnavailable);
        }
    }

    internal static bool HasManovaReportTables(OfficeOutputPlan plan) =>
        new[] { "table-manova-primary", "table-manova-model", "table-manova-counts" }
            .All(id => plan.Tables.Any(table => table.ArtifactId == id));

    private sealed record Candidate(BlockedPlotPreview Preview, string? Renderer, bool LegacyImageOnly = false,
        bool SizeInPoints = false, bool ExactSize = false);

    internal static Plan Prepare(WorksheetOutputPrefix prefix, OutputTargetDecision target, OfficeOutputPlan wire,
        string resultId, OfficeChartProbe? probe, long? remaining, bool allowImage, OfficeStrings? strings,
        ChartPlacement placement, CancellationToken token, IReadOnlyDictionary<string, string>? exclusions = null,
        Func<OutputPlotArtifact, BlockedPlotPreview?>? legacyPreview = null, CdfWorksheetAppearance? cdfAppearance = null,
        Func<OutputPlotArtifact, ChartViewport?>? chartSize = null, bool manovaReport = false)
    {
        var document = prefix.SourceDocument;
        var artifacts = document.Artifacts.OfType<OutputPlotArtifact>().ToArray();
        if (artifacts.Length == 0) return new([], []);
        if (wire.UsedBounds is null)
            return new([], artifacts.Select(artifact => new ChartOutcome(artifact.Id, artifact.Caption,
                "PortableChartExtractOmitted", "chart.extract-omitted")).ToArray());

        var composite = CompositeOutputPlanner.Create(resultId, document,
            document.Artifacts.Select(item => CompositeOutputItem.FromArtifact(item)), target);
        var request = new ChartRenderRequest(resultId, ChartUse.Worksheet, target.EffectiveDestination,
            allowVector: false, allowImage: allowImage);
        ChartCapabilityReport Report(IEnumerable<ChartRendererCapability> routes) =>
            new(resultId, probe?.Code == "workbook.ok", routes);
        var projections = ChartDocumentProjection.Prepare(composite, Report([]), request, prefix, cancellation: token)
            .Selections.ToDictionary(item => item.Placement.Item.ArtifactId, StringComparer.Ordinal);
        var candidates = new List<Candidate>();
        var outcomes = new List<ChartOutcome>();
        var available = remaining;
        // MANOVA emits response-dependent chart sets. Apply the worksheet layout,
        // dependency and helper-budget checks to every prepared chart.
        var manovaCharts = manovaReport && HasManovaReportTables(wire) && artifacts.All(artifact =>
            artifact.Purpose == "MANOVA" && artifact.Id == artifact.ReferenceKey && artifact.Data is not null);
        var plotLimit = manovaCharts ? Math.Min(artifacts.Length, 256 - wire.Tables.Count) : artifacts.All(artifact => IsCorrespondencePlot(artifact.ReferenceKey))
            ? MaximumCorrespondencePlots
            : artifacts.All(artifact => PcoaReportPresentation.IsPlot(artifact.ReferenceKey)) ? 4 : BlockedWorksheetPlots.MaximumPlots;
        foreach (var artifact in artifacts)
        {
            token.ThrowIfCancellationRequested();
            var excluded = exclusions?.GetValueOrDefault(artifact.Id);
            var (candidate, outcome) = PlanArtifact(artifact, projections[artifact.Id], excluded);
            if (candidate is not null)
            {
                if (candidates.Count >= plotLimit)
                    outcome = outcome with { MessageKey = "PortableChartCapacity", Diagnostic = "chart.capacity" };
                else
                {
                    if (IsNative(candidate.Renderer)) available -= candidate.Preview.Scatter!.HelperPositions!.Value;
                    candidates.Add(candidate);
                }
            }
            outcomes.Add(outcome);
        }

        // Provisional placement only reserves write guards. Office measures and inspects every
        // actual drawing and helper range before consent. A boundary can eliminate a suffix.
        while (candidates.Count > 0)
        {
            try
            {
                var plots = BlockedWorksheetPlots.PlacePreviews(candidates.Select(item => item.Preview).ToArray(), wire, plotLimit)
                    .Select((plot, index) => plot with
                    {
                        ArtifactScoped = true, ManovaReport = manovaCharts, AllowStaticImage = allowImage, Placement = placement,
                        LegacyImageOnly = candidates[index].LegacyImageOnly,
                        SizeInPoints = candidates[index].SizeInPoints,
                        ExactSize = candidates[index].ExactSize,
                        Renderer = candidates[index].Renderer, ChartProbe = probe, HelperAllowance = remaining,
                        ProvenanceTitle = plot.ArtifactId == FactorReport.LoadingPlotId
                            ? strings?["FactorVariableLabel"] ?? "Variable label"
                            : plot.ArtifactId == PcaReport.LoadingPlotId
                            ? strings?["PcaSourceColumn"] ?? "Source column"
                            : IsCorrespondenceMap(plot.ArtifactId) || IsDendrogram(plot.ArtifactId) ? strings?["CorrespondencePointLabel"] ?? "Point label"
                            : plot.ArtifactId == PcoaReport.MapId ? PcoaReportPresentation.Text("Object ID", strings)
                            : strings?["PortableChartSourceRow"] ?? "Source row"
                    }).ToArray();
                return new(plots, outcomes);
            }
            catch (ArgumentException)
            {
                var id = candidates[^1].Preview.ArtifactId;
                candidates.RemoveAt(candidates.Count - 1);
                var index = outcomes.FindIndex(item => item.ArtifactId == id);
                outcomes[index] = outcomes[index] with { MessageKey = "PortableChartPlacement", Diagnostic = "output.chart-placement-unavailable" };
            }
        }
        return new([], outcomes);

        (Candidate?, ChartOutcome) PlanArtifact(OutputPlotArtifact artifact, PlannedChartSelection projection, string? excluded)
        {
            var chart = Localize(artifact, projection.Chart, strings);
            var appearance = ChartAppearance(chart, cdfAppearance);
            var size = chartSize?.Invoke(artifact);
            var caption = strings is not null && FactorChartTitle(chart.ReferenceKey, strings) is { } factorTitle
                ? factorTitle : Caption(chart) is { Length: > 0 } text ? text : artifact.Purpose;
            (Candidate?, ChartOutcome) Omit(string key, string reason, string? cause = null) =>
                (null, new(artifact.Id, caption, key, reason, cause));
            if (excluded == "output.chart-placement-unavailable") return Omit("PortableChartPlacement", excluded);
            if (excluded == "output.chart-request-capacity") return Omit("PortableChartRequestLimit", excluded);
            if (excluded == "output.chart-image-unavailable")
                return Omit("PortableChartImageFailed", excluded);
            if (excluded == "output.chart-image-disabled")
                return Omit("PortableChartImageDisabled", excluded);
            if (excluded == "output.chart-image-unsupported")
                return Omit("ChartReviewImageUnsupported", excluded);
            if (GraphicsSvg.IsGraphics(artifact) && !GraphicsSvg.IsNative(artifact))
            {
                const string reason = "chart.retained-graphics";
                if (artifact.Data?.Available != true)
                    return Omit("GraphicsDrawingCapacity", "graphics.drawing-limit");
                string? notice = null;
                var scene = legacyPreview is null ? GraphicsSvg.Preview(artifact, null, size, token, out notice) : legacyPreview(artifact);
                if (scene is null) return Omit(notice ?? "GraphicsDrawingFit", "graphics.drawing-fit");
                if (probe is not { Code: "workbook.ok", Image: true })
                    return Omit("ChartReviewImageUnsupported", "output.chart-image-unsupported", reason);
                if (!allowImage) return Omit("PortableChartImageDisabled", "chart.fallback-disabled", reason);
                return (new(scene, ImageId, ExactSize: true),
                    new(artifact.Id, scene.Caption, "PortableChartImage", "chart.image", reason));
            }
            if (PolarSvg.IsPolar(artifact))
            {
                const string reason = "chart.polar-axis-unsupported";
                string? notice = null;
                var scene = legacyPreview is null ? PolarSvg.Preview(artifact, null, strings, size, token, out notice)
                    : legacyPreview(artifact);
                if (scene is null)
                    return Omit(notice ?? (artifact.Data?.Available == true ? "PolarDrawingFit" : "PolarDrawingCapacity"), "chart.polar-unavailable");
                if (probe is not { Code: "workbook.ok", Image: true })
                    return Omit("ChartReviewImageUnsupported", "output.chart-image-unsupported", reason);
                if (!allowImage)
                    return Omit("PortableChartImageDisabled", "chart.fallback-disabled", reason);
                return (new(scene, ImageId, ExactSize: true),
                    new(artifact.Id, scene.Caption, "PortableChartImage", "chart.image", reason));
            }
            if (SankeySvg.IsSankey(artifact))
            {
                string? notice = null;
                var scene = legacyPreview is null ? SankeySvg.Preview(artifact, new(), strings, size, token, out notice)
                    : legacyPreview(artifact);
                if (scene is null)
                    return Omit(notice ?? (artifact.Data?.Available == true ? "SankeyDrawingFit" : "SankeyDrawingCapacity"), "chart.sankey-unavailable");
                if (probe is not { Code: "workbook.ok", Image: true })
                    return Omit("ChartReviewImageUnsupported", "output.chart-image-unsupported", "chart.feature-unsupported");
                if (!allowImage)
                    return Omit("PortableChartImageDisabled", "chart.fallback-disabled", "chart.feature-unsupported");
                return (new(scene, ImageId, ExactSize: true),
                    new(artifact.Id, scene.Caption, "PortableChartImage", "chart.image", "chart.feature-unsupported"));
            }
            var factor = IsFactorPlot(artifact.ReferenceKey);
            if (factor && FactorPlotNotice(chart) is { } factorNotice)
                return Omit(factorNotice, "chart.factor-unavailable");
            if (factor && excluded == "output.chart-backing-unavailable")
                return Omit("PortableChartBacking", excluded);
            var correspondence = IsCorrespondencePlot(artifact.ReferenceKey);
            if (prefix.FirstOmittedTable is not null && !IsSelfContainedCurve(artifact) && !correspondence)
                return Omit("PortableChartExtractOmitted", "chart.extract-omitted");
            if (projection.Decision.Code == "chart.dependency-omitted")
                return Omit("PortableChartExtractOmitted", projection.Decision.Code);
            if ((artifact.Data?.Kind == "prepared-xy" || correspondence) && chart.Availability == ChartAvailability.TransportUnavailable)
                return Omit(PcaNoticeKey(chart) ?? "PortableCurveTransportLimit", "chart.transport-unavailable");
            if (chart.Availability == ChartAvailability.ScientificUnavailable && UsesGuardedPublication(artifact))
            {
                var key = PcaNoticeKey(chart) ??
                    (correspondence ? chart.Warnings.FirstOrDefault(warning =>
                        warning.Key.StartsWith("correspondence.plot-", StringComparison.Ordinal))?.Key ?? "PortableCurveScientificUnavailable"
                    : "PortableCurveScientificUnavailable");
                return Omit(key, "chart.scientific-unavailable");
            }
            if (IsSelfContainedCurve(artifact) && chart.Availability == ChartAvailability.Available &&
                (chart.Series.Count > PortableChartSvg.MaximumSeries(chart) ||
                 chart.Series.Sum(series => series.Points.Count) > PortableChartSvg.PointLimit(chart)))
                return Omit("PortableCurveDrawingLimit", "chart.renderer-capacity");

            if (IsViolinCapacity(artifact))
                return Omit("distribution.violin-capacity", DistributionPlotApplication.ViolinCapacityCode);

            if (!Supports(artifact))
            {
                var preview = legacyPreview?.Invoke(artifact) ?? LegacyPreview(artifact, strings);
                if (preview is null || preview.Svg.Length is 0 or > 2_000_000 ||
                    preview.Caption.Length is 0 or > 256 || preview.Description.Length is 0 or > 2048 ||
                    preview.Width is <= 0 or > BlockedWorksheetPlots.MaximumDimension ||
                    preview.Height is <= 0 or > BlockedWorksheetPlots.MaximumDimension || probe?.Code != "workbook.ok")
                    return Omit("PortableChartUnavailable", "chart.legacy-unavailable");
                var fallback = excluded ?? (preview.Scatter is null ? "chart.feature-unsupported" :
                    !probe.Native ? "output.chart-native-unavailable" : null);
                var imageOnly = fallback is not null;
                if (imageOnly && (!allowImage || !probe.Image))
                {
                    if (excluded == "output.chart-helper-budget") return Omit("PortableChartBudget", excluded);
                    if (excluded == "output.chart-backing-unavailable") return Omit("PortableChartBacking", excluded);
                    return probe.Image
                        ? (null, new(artifact.Id, caption, "PortableChartImageDisabled", "chart.fallback-disabled", fallback))
                        : Omit("ChartReviewImageUnsupported", "output.chart-image-unsupported", fallback);
                }
                if (imageOnly && UsesGuardedPublication(artifact))
                    return (new(preview with { Scatter = null }, ImageId, ExactSize: size is not null),
                        new(artifact.Id, preview.Caption, "PortableChartImage", "chart.image", fallback));
                return (new(preview, null, imageOnly, ExactSize: size is not null), new(artifact.Id, preview.Caption, null, "chart.legacy", fallback));
            }

            // Compose with the complete native feature set first. A valid composition
            // identifies the capability Excel needs for this specific plot.
            var possible = ComposeColumns(chart) ?? Compose(chart, legendEntries: true, token);
            if (possible is not null && artifact.Id == JitterGraphics.Id)
            {
                // Integer major ticks begin at zero, with the two end ticks blank.
                possible = GraphicsSvg.JitterStyle(artifact) is not { } jitter ? null : possible with
                {
                    XMinimum = jitter.Horizontal ? possible.XMinimum : 0,
                    XMaximum = jitter.Horizontal ? possible.XMaximum : possible.Series.Count + 1,
                    YMinimum = jitter.Horizontal ? 0 : possible.YMinimum,
                    YMaximum = jitter.Horizontal ? possible.Series.Count + 1 : possible.YMaximum,
                    XMajor = jitter.Horizontal ? null : 1,
                    YMajor = jitter.Horizontal ? 1 : null,
                    HorizontalGridlines = !jitter.Horizontal && jitter.Grid,
                    VerticalGridlines = jitter.Horizontal && jitter.Grid,
                    JitterGroupAxis = jitter.Horizontal ? "y" : "x",
                    JitterMarkerSize = jitter.MarkerSize
                };
            }
            else if (possible is not null && GraphicsSvg.IsNative(artifact))
                possible = possible with { HideY = true, HorizontalGridlines = false, VerticalGridlines = true };
            if (possible is not null && artifact.Id == JitterGraphics.Id &&
                WorksheetChartBindings.JitterReportSource(possible, wire) is null)
                return Omit("PortableChartBacking", "output.chart-backing-unavailable");

            var capabilityReason = possible is null ? null : MissingNativeCapability(possible, probe);
            var native = capabilityReason is null && !IsNativeRejection(excluded) &&
                excluded != "output.chart-backing-unavailable" ? possible : null;
            if (native is not null && appearance is not null)
                native = native with { HorizontalGridlines = appearance.HorizontalGridlines, VerticalGridlines = appearance.VerticalGridlines };
            var nativeId = native?.Columns is null ? NativeId : ColumnsId;
            var overBudget = excluded == "output.chart-helper-budget" ||
                native is not null && available.HasValue && native.HelperPositions > available.Value;
            string? labelNotice = null;
            var requiresBackingOnBudgetFailure = factor || IsDendrogram(chart.ReferenceKey) ||
                chart.ReferenceKey is PcaReport.ScorePlotId or PcaReport.LoadingPlotId or PcaReport.ScreePlotId or PcaReport.BiplotId;
            var svg = !correspondence && !(requiresBackingOnBudgetFailure && overBudget) &&
                probe?.Image == true && (native is null || overBudget) &&
                chart.Availability == ChartAvailability.Available
                ? GraphicsSvg.IsGraphics(artifact)
                    ? legacyPreview is null || artifact.Id == JitterGraphics.Id
                        ? GraphicsSvg.Preview(artifact, null, size, token, out labelNotice) : legacyPreview(artifact)
                    : PortableChartSvg.Render(chart, appearance, strings?.Culture, token, out labelNotice, size) : null;
            var fallbackReason = excluded ?? (overBudget ? "chart.helper-budget" :
                capabilityReason ?? "chart.feature-unsupported");
            var routes = new List<ChartRendererCapability>();
            if (native is not null && !overBudget)
            {
                // Confidence limits are separate XY runs. Row provenance is linked metadata.
                var features = NativeFeatures.Concat([nameof(ChartFeature.Intervals), nameof(ChartFeature.PointLabels)]);
                if (IsCorrespondenceMap(chart.ReferenceKey))
                    features = features.Append(nameof(ChartFeature.DiamondMarker));
                if (RocReportPresentation.HasOnlyClassAnnotations(chart))
                    features = features.Append(nameof(ChartFeature.Annotations));
                if (nativeId == ColumnsId)
                    features = features.Concat([nameof(ChartFeature.Categories), nameof(ChartFeature.HistogramBins),
                        nameof(ChartFeature.CategoryColumns)]);
                routes.Add(new(nativeId, ChartRendererKind.EditableNative, [ChartUse.Worksheet], features, Destinations,
                    maximumPoints: MaximumNativePoints, maximumSeries: MaximumNativeSeries,
                    maximumCategories: MaximumNativePoints));
            }
            if (svg is not null)
                routes.Add(new(ImageId, ChartRendererKind.Image, [ChartUse.Worksheet], SvgFeatures, Destinations,
                    maximumPoints: PortableChartSvg.PointLimit(chart), maximumSeries: PortableChartSvg.MaximumSeries(chart),
                    maximumCategories: PortableChartSvg.CategoryLimit(chart)));
            else if (labelNotice is null && artifact.ReferenceKey == "violin-plot" &&
                chart.Availability == ChartAvailability.Available && probe?.Image == true)
                return Omit("distribution.violin-capacity", "chart.violin-svg-limit");

            // Prepare already validated artifact order, workbook target, complete chart data and
            // dependencies. Keep the same Common selector for each concrete Office adapter.
            var report = Report(routes);
            var selected = chart.Dependencies.Count == 0
                ? ChartRendererSelector.SelectRenderer(chart, report, request, token)
                : ChartDocumentProjection.Prepare(composite, report, request, prefix, cancellation: token)
                    .Selections.First(item => item.Placement.Item.ArtifactId == artifact.Id).Decision;
            var route = selected.Renderer?.Id;
            if (route is null)
            {
                var reason = selected.Assessments.SelectMany(assessment => assessment.Reasons).FirstOrDefault() ?? selected.Code;
                if (overBudget) return Omit("PortableChartBudget", "chart.helper-budget");
                if (excluded == "output.chart-backing-unavailable")
                    return Omit(reason == "chart.fallback-disabled" ? "PortableChartImageDisabled" : "PortableChartBacking",
                        reason == "chart.fallback-disabled" ? reason : excluded, fallbackReason);
                if (allowImage && labelNotice is not null)
                    return Omit(labelNotice, labelNotice == "CdfPercentileLabelCapacity" ? "chart.cdf-label-layout" : "chart.label-layout");
                if (reason == "chart.fallback-disabled" && chart.Series.Any(s => s.Connection == ChartConnection.FilledPolygon))
                    return Omit("DistributionImageNeededForFill", reason, fallbackReason);
                if (reason == "chart.fallback-disabled" && chart.Series.Any(s => s.Connection == ChartConnection.HistogramBins) && probe?.Columns == true)
                    return Omit("DistributionImageNeededForBins", reason, fallbackReason);
                if (IsDendrogram(chart.ReferenceKey)) return Omit("ClusterDrawingUnavailable", reason);
                if (reason == "chart.fallback-disabled")
                    return (null, new(artifact.Id, caption, "PortableChartImageDisabled", reason, fallbackReason));
                if (!correspondence && probe is { Code: "workbook.ok", Image: false } && native is null &&
                    chart.Availability == ChartAvailability.Available)
                    return (null, new(artifact.Id, caption, "ChartReviewImageUnsupported", "output.chart-image-unsupported", fallbackReason));
                if (IsNativeRejection(fallbackReason))
                    return Omit("ChartReviewNoPictureRoute", reason, fallbackReason);
                return Omit("PortableChartUnavailable", reason);
            }

            var graphicsSize = GraphicsSvg.IsGraphics(artifact) ? GraphicsSvg.DefaultSize(artifact) : (ChartViewport?)null;
            var previewForRoute = IsNative(route)
                ? new BlockedPlotPreview(artifact.Id, caption, Description(chart), "", size?.Width ?? graphicsSize?.Width ?? appearance?.Width ?? 780,
                    size?.Height ?? graphicsSize?.Height ?? appearance?.Height ?? 440) { Scatter = native }
                : svg!;
            return (new(previewForRoute, route, SizeInPoints: appearance is not null, ExactSize: size is not null || graphicsSize is not null), new(artifact.Id, caption,
                IsNative(route) ? "PortableChartEditable" : "PortableChartImage", selected.Code,
                IsNative(route) ? null : fallbackReason));
        }
    }

    private static bool IsNativeRejection(string? reason) => reason is "output.chart-native-unavailable" or
        "output.chart-columns-unavailable" or "output.chart-bars-unavailable" or "output.chart-legend-unavailable";

    private static string? MissingNativeCapability(NativeWorksheetScatter scatter, OfficeChartProbe? probe)
    {
        if (probe is not { Code: "workbook.ok", Native: true }) return "output.chart-native-unavailable";
        if (scatter.Columns is { } columns && !probe.Columns)
            return columns.Type == "BarClustered" ? "output.chart-bars-unavailable" : "output.chart-columns-unavailable";
        if (scatter.ShowLegend == true && scatter.Series.Any(series => series.Legend != true) && !probe.LegendEntries)
            return "output.chart-legend-unavailable";
        return null;
    }

    private static BlockedPlotPreview? LegacyPreview(OutputPlotArtifact artifact, OfficeStrings? strings) =>
        AgreementWorksheetPlots.Preview(artifact) ?? CategoricalWorksheetPlots.Preview(artifact) ??
        SupplementaryWorksheetPlots.Preview(artifact, slovak: strings?.Culture.TwoLetterISOLanguageName == "sk");

    internal static string Caption(ChartDescription chart) => chart.Title.Length > 0 ? chart.Title : chart.Caption;
    internal static string Description(ChartDescription chart) => chart.Description.Length > 0 ? chart.Description : Caption(chart);

    internal static NativeWorksheetScatter? ComposeColumns(ChartDescription chart)
    {
        if (chart.Availability != ChartAvailability.Available || chart.Series.Count is 0 or > MaximumNativeSeries ||
            chart.Annotations.Count != 0 || chart.YAxis.Scale != ChartScale.Linear ||
            chart.XAxis.Order != ChartAxisOrder.Forward || chart.YAxis.Order != ChartAxisOrder.Forward ||
            Caption(chart).Length is 0 or > 256 || chart.DisplayTitle && !SafeName(Caption(chart), 256) ||
            !SafeName(AxisTitle(chart.XAxis), 256) || !SafeName(AxisTitle(chart.YAxis), 256) ||
            Description(chart).Length is 0 or > 2048 ||
            chart.Series.Sum(series => series.Points.Count) > MaximumNativePoints)
            return null;

        var category = chart.XAxis.Scale == ChartScale.Categories;
        var mode = chart.Series[0].Role;
        var mirrored = mode is ChartSeriesRole.MirroredHistogram or ChartSeriesRole.HorizontalHistogram;
        var stacked = mode == ChartSeriesRole.StackedHistogram;
        var style = mode == ChartSeriesRole.HorizontalHistogram ? "BarClustered" : stacked ? "ColumnStacked" : "ColumnClustered";
        var first = chart.Series[0].Points;
        string[] labels;
        if (category)
        {
            if (chart.Series.Any(series => series.Connection != ChartConnection.CategoryColumns)) return null;
            var correspondence = IsCorrespondencePlot(chart.ReferenceKey);
            labels = chart.XAxis.Categories.Select(c => correspondence ? NativeLabel(c.Text, c.Key) : c.Text).ToArray();
        }
        else
        {
            if (chart.Series.Any(series => series.Connection != ChartConnection.HistogramBins || series.Role != mode ||
                series.Points.Count != first.Count || !series.Points.Select(p => p.X).SequenceEqual(first.Select(p => p.X)))) return null;
            var lo = first[0].X!.Value;
            var hi = first[^1].X!.Value;
            if (chart.XAxis.Minimum != lo || chart.XAxis.Maximum != hi) return null;
            var count = first.Count / 2;
            var width = (hi - lo) / count;
            if (!double.IsFinite(width) || width <= 0) return null;
            for (int i = 0; i < count; i++)
            {
                var a = first[2 * i].X!.Value;
                var b = first[2 * i + 1].X!.Value;
                // Permit arithmetic drift only when it is small relative to a bin.
                if (Math.Abs((b - a) / width - 1) > 1e-10 ||
                    Math.Abs((a - lo) / width - i) > 1e-10) return null;
            }
            labels = Enumerable.Range(0, count).Select(i =>
            {
                var a = first[i * 2].X!.Value;
                var b = first[i * 2 + 1].X!.Value;
                return (a + (b - a) / 2).ToString("G15", System.Globalization.CultureInfo.InvariantCulture);
            }).ToArray();
            if (labels.Distinct(StringComparer.Ordinal).Count() != labels.Length) return null;
        }
        if (labels.Length is 0 or > MaximumNativePoints || labels.Any(l => l.Length is 0 or > 256 || l.Any(char.IsControl))) return null;

        var colors = ColorKeys(chart);
        var legends = chart.Legend.ToDictionary(l => l.Key, l => l.Text, StringComparer.Ordinal);
        if (chart.ShowLegend && !chart.Legend.Select(l => l.Key).SequenceEqual(chart.Series.Select(s => s.Id))) return null;
        var seriesList = new List<NativeWorksheetSeries>();
        foreach (var series in chart.Series)
        {
            var name = legends.GetValueOrDefault(series.Id, series.Name);
            if (!SafeName(name, 255)) return null;
            var values = category ? series.Points.Select(p => p.Y!.Value).ToArray()
                : Enumerable.Range(0, labels.Length).Select(i => series.Points[i * 2].Y!.Value -
                    (series.Points[i * 2].Lower ?? 0)).ToArray();
            if (values.Any(v => !ExcelNumber(v))) return null;
            seriesList.Add(new(name, Enumerable.Range(1, labels.Length).Select(i => (double)i).ToArray(), values,
                Color(series, colors), false, false, false) { Legend = chart.ShowLegend, SeriesId = series.Id, Role = series.Role });
        }

        var (min, max) = Bounds(chart.YAxis, seriesList.SelectMany(s => s.Y));
        var pointKeys = IsCorrespondencePlot(chart.ReferenceKey) && category
            ? chart.XAxis.Categories.Select(c => c.Key).ToArray() : null;
        var positions = (labels.Length + 2) * (1 + seriesList.Count + (pointKeys is null ? 0 : 1));
        if (positions > 10000 || !ExcelNumber(min) || !ExcelNumber(max) || !double.IsFinite(max - min)) return null;
        return new(AxisTitle(chart.XAxis), AxisTitle(chart.YAxis), .5, labels.Length + .5, min, max, seriesList)
        {
            Columns = new(style, labels, category ? 50 : mode == ChartSeriesRole.Unspecified ? 0 : 30,
                mirrored || stacked ? 100 : 0, mirrored) { PointKeys = pointKeys },
            YMajor = chart.YAxis.MajorUnit, DisplayTitle = chart.DisplayTitle, ShowLegend = chart.ShowLegend, HelperPositions = positions
        };
    }

    internal static NativeWorksheetScatter? Compose(ChartDescription chart, bool legendEntries, CancellationToken token = default)
    {
        if (chart.Availability != ChartAvailability.Available || chart.Kind != ChartKind.XY ||
            chart.Series.Any(s => s.Connection >= ChartConnection.FilledPolygon ||
                s.Marker == ChartMarker.Diamond && !IsCorrespondenceMap(chart.ReferenceKey)) ||
            chart.Annotations.Count != 0 && !RocReportPresentation.HasOnlyClassAnnotations(chart) ||
            chart.XAxis.Scale != ChartScale.Linear || chart.YAxis.Scale != ChartScale.Linear ||
            chart.XAxis.Order != ChartAxisOrder.Forward || chart.YAxis.Order != ChartAxisOrder.Forward ||
            Caption(chart).Length is 0 or > 256 || chart.DisplayTitle && !SafeName(Caption(chart), 256) || !SafeName(AxisTitle(chart.XAxis), 256) || !SafeName(AxisTitle(chart.YAxis), 256) ||
            Description(chart).Length is 0 or > 2048 || chart.Series.Sum(series => series.Points.Count) > MaximumNativePoints)
            return null;

        var list = new List<NativeWorksheetSeries>();
        var legends = chart.Legend.ToDictionary(label => label.Key, label => label.Text, StringComparer.Ordinal);
        var visible = new List<string>();
        var colors = ColorKeys(chart);
        foreach (var series in chart.Series)
        {
            if (series.Points.Any(p => p.Label is not null && !IsRowProvenance(chart, series, p) ||
                p.Lower.HasValue || p.Upper.HasValue)) return null;
            var connect = series.Connection != ChartConnection.Disconnected;
            var markers = series.Marker != ChartMarker.NoMarker;
            var name = legends.GetValueOrDefault(series.Id, series.Name);
            if (!SafeName(name, 255)) return null;

            token.ThrowIfCancellationRequested();
            // Blank cells cannot reliably split native Excel lines. Share the prepared path runs
            // with SVG, while keeping detached markers in a single linked series.
            IEnumerable<IReadOnlyList<ChartVectorPoint>> runs = connect
                ? ChartVectorGeometry.Runs(series, p => p.X!.Value, token)
                    .Select(run => (IReadOnlyList<ChartVectorPoint>)run.Vertices.Select(vertex => vertex.Position).ToArray())
                : [series.Points.Where(p => p.Y.HasValue).Select(p => new ChartVectorPoint(p.X!.Value, p.Y!.Value)).ToArray()];
            var boundedLabels = UsesEqualPlotUnits(chart.ReferenceKey) || IsDendrogram(chart.ReferenceKey);
            var provenance = series.Points.Where(point => point.Y.HasValue && IsRowProvenance(chart, series, point))
                .Select(point => boundedLabels ? NativeLabel(point.Label ?? point.ObservationKey, point.ObservationKey)
                    : point.Label ?? point.ObservationKey).ToArray();
            if (provenance.Any(label => label.Length > 256)) return null;
            var mapKeys = (IsCorrespondenceMap(chart.ReferenceKey) || IsDendrogram(chart.ReferenceKey) ||
                chart.ReferenceKey == FactorReport.LoadingPlotId) && !connect
                ? series.Points.Where(point => point.Y.HasValue).Select(point => point.ObservationKey).ToArray() : null;
            if (mapKeys?.Any(string.IsNullOrEmpty) == true) return null;
            var first = true;
            foreach (var run in runs)
            {
                if (run.Count < (markers ? 1 : 2) || !markers && !connect) continue;
                if (run.Any(point => !ExcelNumber(point.X) || !ExcelNumber(point.Y))) return null;
                var legend = chart.ShowLegend && first && legends.ContainsKey(series.Id);
                if (legend) visible.Add(series.Id);
                list.Add(new(name, run.Select(p => p.X).ToArray(), run.Select(p => p.Y).ToArray(),
                    Color(series, colors), connect, markers, series.Dashed)
                {
                    Legend = legend, Plus = series.Marker == ChartMarker.Plus,
                    Diamond = series.Marker == ChartMarker.Diamond,
                    Weight = series.Emphasis ? (series.Role == ChartSeriesRole.Survival ? 2.25 : 1.5)
                        : series.Role == ChartSeriesRole.Fit ? 1.5 : series.Role == ChartSeriesRole.Reference ? .5 : 1,
                    Role = series.Role, SeriesId = series.Id,
                    Provenance = !connect && provenance.Length == run.Count ? provenance : null,
                    PointKeys = mapKeys
                });
                first = false;
            }
        }

        if (list.Count == 0 || list.Count > (chart.ReferenceKey == PcoaReport.MapId ? PcoaReport.MaximumMapSeries : MaximumNativeSeries) ||
            list.Sum(s => s.X.Length) > MaximumNativePoints ||
            chart.ShowLegend && (!chart.Legend.Select(label => label.Key).SequenceEqual(visible) ||
                !legendEntries && list.Any(series => series.Legend != true))) return null;
        var (xmin, xmax) = Bounds(chart.XAxis, list.SelectMany(s => s.X));
        var (ymin, ymax) = Bounds(chart.YAxis, list.SelectMany(s => s.Y));
        static int HelperColumns(NativeWorksheetSeries series) =>
            2 + (series.Provenance is null ? 0 : 1) + (series.PointKeys is null ? 0 : 1);
        var positions = chart.ReferenceKey == JitterGraphics.Key ? 0
            : (2 + list.Max(series => series.X.Length)) * list.Sum(HelperColumns);
        if (positions > 10000 && (IsCorrespondenceMap(chart.ReferenceKey) || chart.ReferenceKey == PcoaReport.ShepardId))
            positions = (1 + list.Sum(series => 1 + series.X.Length)) * list.Max(HelperColumns);
        if (positions > 10000 || !ExcelNumber(xmin) || !ExcelNumber(xmax) || !ExcelNumber(ymin) || !ExcelNumber(ymax) ||
            !double.IsFinite(xmax - xmin) || !double.IsFinite(ymax - ymin)) return null;
        var scorePlot = chart.ReferenceKey is PcaReport.ScorePlotId or PcaReport.BiplotId;
        return new(AxisTitle(chart.XAxis), AxisTitle(chart.YAxis), xmin, xmax, ymin, ymax, list)
        {
            XMajor = chart.XAxis.MajorUnit, YMajor = chart.YAxis.MajorUnit, DisplayTitle = chart.DisplayTitle,
            AutomaticXRange = scorePlot && chart.XAxis.Minimum is null && chart.XAxis.Maximum is null ? true : null,
            AutomaticYRange = scorePlot && chart.YAxis.Minimum is null && chart.YAxis.Maximum is null ? true : null,
            ShowLegend = chart.ShowLegend, HelperPositions = positions
        };
    }

    private static string NativeLabel(string text, string? sourceKey)
    {
        const int limit = 256;
        if (text.Length > limit)
        {
            var suffix = sourceKey is { Length: > 0 and <= 80 } ? " … [" + sourceKey + "]" : "…";
            var elements = StringInfo.GetTextElementEnumerator(text);
            var used = 0;
            while (elements.MoveNext() && elements.ElementIndex <= limit - suffix.Length)
                used = elements.ElementIndex;
            text = text[..used] + suffix;
        }
        return text.Any(char.IsControl) ? string.Concat(text.Select(ch => char.IsControl(ch) ? ' ' : ch)) : text;
    }

    // Chart series names can be interpreted as formula references by Excel.
    private static bool SafeName(string text, int limit) => text.Length <= limit &&
        !text.Any(char.IsControl) && !text.TrimStart().StartsWith('=') && !text.TrimStart().StartsWith('+') &&
        !text.TrimStart().StartsWith('-') && !text.TrimStart().StartsWith('@');

    private static bool ExcelNumber(double n) => double.IsFinite(n) &&
        (n == 0 || Math.Abs(n) >= WorksheetOutputPrefix.MinimumExcelProbability);

    internal static (double Min, double Max) Bounds(ChartAxis axis, IEnumerable<double> values)
    {
        var marks = values.ToArray();
        var min = axis.Minimum ?? marks.Min();
        var max = axis.Maximum ?? marks.Max();
        if (max > min) return (min, max);
        if (axis.Scale == ChartScale.Logarithmic)
            return (axis.Minimum ?? min / 2, axis.Maximum ?? max * 2);
        var padding = min == 0 ? 1 : Math.Abs(min) * .1;
        return (axis.Minimum ?? min - padding, axis.Maximum ?? max + padding);
    }
}
