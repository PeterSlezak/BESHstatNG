using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed record OfficeChartProbe(string Code, string Platform, bool Native, bool Image, bool LegendEntries);

public interface IOfficeChartHost
{
    Task<OfficeChartProbe?> ProbeChartsAsync(string sourceToken, SpreadsheetOutputDestination destination,
        string worksheetId, CancellationToken token);
}

internal static class PortableWorksheetCharts
{
    internal const string NativeId = "office.xy";
    internal const string ImageId = "office.png";
    internal const string PreviewId = "office.svg";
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

    internal static bool Supports(OutputPlotArtifact plot) => plot.ReferenceKey == "passing-bablok-fit" ||
        plot.Data?.Kind == "kaplan-meier";

    // This metadata was produced by the typed Passing–Bablok adapter. Windows displays coordinates
    // and the data series names. The row text explains where an observation came from.
    internal static bool IsRowProvenance(ChartDescription chart, ChartSeries series, ChartPoint point) =>
        chart.ReferenceKey == "passing-bablok-fit" && series.Role == ChartSeriesRole.Observation &&
        point.ObservationKey is not null;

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

    private static ChartDescription Localize(ChartDescription chart, OfficeStrings? strings)
    {
        if (strings is null || chart.XAxis is not { Units.Length: > 0 } x || chart.YAxis is not { } y) return chart;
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

    internal static BlockedPlotPreview? Preview(OutputPlotArtifact plot, OfficeStrings? strings)
    {
        try
        {
            var chart = Localize(ChartDocumentProjection.Capture("preview", [plot]).Charts[0], strings);
            var report = new ChartCapabilityReport("preview", true,
                [new(PreviewId, ChartRendererKind.Vector, [ChartUse.Preview], SvgFeatures,
                    maximumPoints: PortableChartSvg.MaximumPoints, maximumSeries: MaximumNativeSeries, maximumCategories: 24)]);
            return ChartRendererSelector.SelectRenderer(chart, report, new("preview", ChartUse.Preview)).Renderer is not null
                ? PortableChartSvg.Render(chart) : null;
        }
        catch (ChartContractException) { return null; }
    }

    internal sealed record ChartOutcome(string ArtifactId, string Caption, string? MessageKey, string Diagnostic);
    internal sealed record Plan(IReadOnlyList<WorksheetPlot> Plots, IReadOnlyList<ChartOutcome> Outcomes)
    {
        public string? Diagnostic => Outcomes.FirstOrDefault()?.Diagnostic;
    }

    internal sealed record InspectedPlan(Plan Charts, WriteIntent Intent, PilotReply? Observation);

    internal static async Task<InspectedPlan> InspectAsync(Func<IReadOnlyDictionary<string, string>, Plan> planCharts,
        Func<IReadOnlyList<WorksheetPlot>, WriteIntent> makeIntent,
        Func<IReadOnlyList<WorksheetPlot>, WriteIntent, Task<PilotReply?>> inspect, CancellationToken token)
    {
        var excluded = new Dictionary<string, string>(StringComparer.Ordinal);
        for (var attempt = 0; ; attempt++)
        {
            token.ThrowIfCancellationRequested();
            var charts = planCharts(excluded);
            var intent = makeIntent(charts.Plots);
            var reply = await inspect(charts.Plots, intent);
            token.ThrowIfCancellationRequested();
            if (reply is not { ChartArtifactId: { } rejected, Code: var reason } ||
                reason is not ("output.chart-backing-unavailable" or "output.chart-helper-budget" or
                    "output.chart-placement-unavailable" or "output.chart-image-unavailable" or
                    "output.chart-image-disabled" or "output.chart-request-capacity") ||
                !charts.Plots.Any(plot => plot.ArtifactId == rejected) || excluded.GetValueOrDefault(rejected) == reason)
                return new(charts, intent, reply);

            excluded[rejected] = reason;
            if (attempt < 2 * BlockedWorksheetPlots.MaximumPlots + 1) continue;
            // Keep the remaining result tables writeable after bounded local layout retries.
            // Table-only publication still requires its own inspection and consent.
            var final = planCharts(excluded);
            var outcomes = final.Outcomes.Select(item => final.Plots.Any(plot => plot.ArtifactId == item.ArtifactId)
                ? item with { MessageKey = "PortableChartPlacement", Diagnostic = "chart.inspection-limit" } : item).ToArray();
            intent = makeIntent([]);
            reply = await inspect([], intent);
            token.ThrowIfCancellationRequested();
            return new(new([], outcomes), intent, reply);
        }
    }

    private sealed record Candidate(BlockedPlotPreview Preview, string? Renderer, bool LegacyImageOnly = false);

    internal static Plan Prepare(WorksheetOutputPrefix prefix, OutputTargetDecision target, OfficeOutputPlan wire,
        string resultId, OfficeChartProbe? probe, long? remaining, bool allowImage, OfficeStrings? strings,
        ChartPlacement placement, CancellationToken token, IReadOnlyDictionary<string, string>? exclusions = null,
        Func<OutputPlotArtifact, BlockedPlotPreview?>? legacyPreview = null)
    {
        var document = prefix.SourceDocument;
        var artifacts = document.Artifacts.OfType<OutputPlotArtifact>().ToArray();
        if (artifacts.Length == 0) return new([], []);
        if (prefix.FirstOmittedTable is not null || wire.UsedBounds is null)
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
        var plotLimit = BlockedWorksheetPlots.MaximumPlots;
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
                    if (candidate.Renderer == NativeId) available -= candidate.Preview.Scatter!.HelperPositions!.Value;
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
                        ArtifactScoped = true, AllowStaticImage = allowImage, Placement = placement,
                        LegacyImageOnly = candidates[index].LegacyImageOnly,
                        Renderer = candidates[index].Renderer, ChartProbe = probe, HelperAllowance = remaining,
                        ProvenanceTitle = strings?["PortableChartSourceRow"] ?? "Source row"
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
            var chart = Localize(projection.Chart, strings);
            var caption = Caption(chart) is { Length: > 0 } text ? text : artifact.Purpose;
            (Candidate?, ChartOutcome) Omit(string key, string reason) =>
                (null, new(artifact.Id, caption, key, reason));
            if (excluded == "output.chart-placement-unavailable") return Omit("PortableChartPlacement", excluded);
            if (excluded == "output.chart-request-capacity") return Omit("PortableChartRequestLimit", excluded);
            if (excluded == "output.chart-image-unavailable")
                return Omit("PortableChartImageFailed", excluded);
            if (excluded == "output.chart-image-disabled")
                return Omit("PortableChartImageDisabled", excluded);
            if (projection.Decision.Code == "chart.dependency-omitted")
                return Omit("PortableChartExtractOmitted", projection.Decision.Code);

            if (!Supports(artifact))
            {
                var preview = legacyPreview?.Invoke(artifact) ?? LegacyPreview(artifact);
                if (preview is null || preview.Svg.Length is 0 or > 2_000_000 ||
                    preview.Caption.Length is 0 or > 256 || preview.Description.Length is 0 or > 2048 ||
                    preview.Width is <= 0 or > BlockedWorksheetPlots.MaximumDimension ||
                    preview.Height is <= 0 or > BlockedWorksheetPlots.MaximumDimension || probe?.Code != "workbook.ok")
                    return Omit("PortableChartUnavailable", "chart.legacy-unavailable");
                var imageOnly = preview.Scatter is null || !probe.Native ||
                    excluded is "output.chart-backing-unavailable" or "output.chart-helper-budget";
                if (imageOnly && (!allowImage || !probe.Image))
                {
                    if (excluded == "output.chart-helper-budget") return Omit("PortableChartBudget", excluded);
                    if (excluded == "output.chart-backing-unavailable") return Omit("PortableChartBacking", excluded);
                    return Omit(probe.Image ? "PortableChartImageDisabled" : "PortableChartUnavailable", "chart.legacy-unavailable");
                }
                return (new(preview, null, imageOnly), new(artifact.Id, preview.Caption, null, "chart.legacy"));
            }

            var native = probe?.Native == true && excluded != "output.chart-backing-unavailable"
                ? Compose(chart, probe.LegendEntries) : null;
            var overBudget = excluded == "output.chart-helper-budget" ||
                native is not null && available.HasValue && native.HelperPositions > available.Value;
            var svg = probe?.Image == true && (allowImage || native is null || overBudget) &&
                chart.Availability == ChartAvailability.Available ? PortableChartSvg.Render(chart) : null;
            var routes = new List<ChartRendererCapability>();
            if (native is not null && !overBudget)
            {
                // Confidence limits are separate XY runs. Row provenance is linked metadata.
                var features = NativeFeatures.Concat([nameof(ChartFeature.Intervals), nameof(ChartFeature.PointLabels)]);
                routes.Add(new(NativeId, ChartRendererKind.EditableNative, [ChartUse.Worksheet], features, Destinations,
                    maximumPoints: MaximumNativePoints, maximumSeries: MaximumNativeSeries));
            }
            if (svg is not null)
                routes.Add(new(ImageId, ChartRendererKind.Image, [ChartUse.Worksheet], SvgFeatures, Destinations));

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
                if (excluded == "output.chart-backing-unavailable") return Omit("PortableChartBacking", excluded);
                return Omit(reason == "chart.fallback-disabled" ? "PortableChartImageDisabled" : "PortableChartUnavailable", reason);
            }

            var previewForRoute = route == NativeId
                ? new BlockedPlotPreview(artifact.Id, caption, Description(chart), "", 780, 440) { Scatter = native }
                : svg!;
            return (new(previewForRoute, route), new(artifact.Id, caption,
                route == NativeId ? "PortableChartEditable" : "PortableChartImage", selected.Code));
        }
    }

    private static BlockedPlotPreview? LegacyPreview(OutputPlotArtifact artifact) =>
        AgreementWorksheetPlots.Preview(artifact) ?? CategoricalWorksheetPlots.Preview(artifact) ??
        SupplementaryWorksheetPlots.Preview(artifact);

    internal static string Caption(ChartDescription chart) => chart.Title.Length > 0 ? chart.Title : chart.Caption;
    internal static string Description(ChartDescription chart) => chart.Description.Length > 0 ? chart.Description : Caption(chart);

    // Produces separate runs because a blank is not a reliable line break on all
    // versions of Excel. The SVG renderer traverses the same right-continuous vertices.
    internal static IEnumerable<List<(double X, double Y)>> Runs(ChartSeries series, Func<ChartPoint, double> x)
    {
        var run = new List<(double X, double Y)>();
        foreach (var point in series.Points)
        {
            if (point.Y is not { } y)
            {
                if (run.Count > 0) yield return run;
                run = [];
                continue;
            }
            var value = x(point);
            if (series.Connection == ChartConnection.RightContinuousStep && run.Count > 0 &&
                run[^1].X != value && run[^1].Y != y)
                run.Add((value, run[^1].Y));
            run.Add((value, y));
        }
        if (run.Count > 0) yield return run;
    }

    internal static NativeWorksheetScatter? Compose(ChartDescription chart, bool legendEntries)
    {
        if (chart.Availability != ChartAvailability.Available || chart.Kind != ChartKind.XY ||
            chart.Annotations.Count != 0 || chart.XAxis.Scale != ChartScale.Linear || chart.YAxis.Scale != ChartScale.Linear ||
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

            IEnumerable<List<(double X, double Y)>> runs = connect ? Runs(series, p => p.X!.Value)
                : [series.Points.Where(p => p.Y.HasValue).Select(p => (p.X!.Value, p.Y!.Value)).ToList()];
            var provenance = series.Points.Where(point => point.Y.HasValue &&
                IsRowProvenance(chart, series, point)).Select(point => point.Label ?? point.ObservationKey).ToArray();
            if (provenance.Any(label => label.Length > 256)) return null;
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
                    Weight = series.Emphasis ? (series.Role == ChartSeriesRole.Survival ? 2.25 : 1.5)
                        : series.Role == ChartSeriesRole.Fit ? 1.5 : series.Role == ChartSeriesRole.Reference ? .5 : 1,
                    Role = series.Role, SeriesId = series.Id,
                    Provenance = !connect && provenance.Length == run.Count ? provenance : null
                });
                first = false;
            }
        }

        if (list.Count is 0 or > MaximumNativeSeries || list.Sum(s => s.X.Length) > MaximumNativePoints ||
            chart.ShowLegend && (!chart.Legend.Select(label => label.Key).SequenceEqual(visible) ||
                !legendEntries && list.Any(series => series.Legend != true))) return null;
        var (xmin, xmax) = Bounds(chart.XAxis, list.SelectMany(s => s.X));
        var (ymin, ymax) = Bounds(chart.YAxis, list.SelectMany(s => s.Y));
        var positions = (2 + list.Max(s => s.X.Length)) * list.Sum(series => series.Provenance is null ? 2 : 3);
        if (positions > 10000 || !ExcelNumber(xmin) || !ExcelNumber(xmax) || !ExcelNumber(ymin) || !ExcelNumber(ymax) ||
            !double.IsFinite(xmax - xmin) || !double.IsFinite(ymax - ymin)) return null;
        return new(AxisTitle(chart.XAxis), AxisTitle(chart.YAxis), xmin, xmax, ymin, ymax, list)
        {
            XMajor = chart.XAxis.MajorUnit, YMajor = chart.YAxis.MajorUnit, DisplayTitle = chart.DisplayTitle,
            ShowLegend = chart.ShowLegend, HelperPositions = positions
        };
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
