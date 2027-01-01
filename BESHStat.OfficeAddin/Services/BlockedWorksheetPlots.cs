using System.Globalization;
using System.Runtime.CompilerServices;
using System.Security;
using System.Text.Json.Serialization;
using System.Text;
using System.Xml.Linq;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public enum ChartPlacement { Auto, Right, Below }

public sealed record WorksheetPlot(string ArtifactId, string Caption, string Description, string Svg,
    double Width, double Height, OutputRectangle Bounds)
{
    public bool ArtifactScoped { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool ReviewRoute { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool ManovaReport { get; init; }
    public bool SizeInPoints { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool ExactSize { get; init; }
    public bool AllowStaticImage { get; init; }
    public bool LegacyImageOnly { get; init; }
    public ChartPlacement? Placement { get; init; }
    public string? Renderer { get; init; }
    public OfficeChartProbe? ChartProbe { get; init; }
    public long? HelperAllowance { get; init; }
    public string? ProvenanceTitle { get; init; }
    public NativeWorksheetScatter? Scatter { get; init; }
}

public sealed record NativeWorksheetScatter(string XTitle, string YTitle, double XMinimum, double XMaximum,
    double YMinimum, double YMaximum, IReadOnlyList<NativeWorksheetSeries> Series)
{
    public NativeWorksheetColumns? Columns { get; init; }
    public bool HideY { get; init; }
    public bool? DisplayTitle { get; init; }
    public bool? ShowLegend { get; init; }
    public int? HelperPositions { get; init; }
    public double? XMajor { get; init; }
    public double? YMajor { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public bool? AutomaticXRange { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public bool? AutomaticYRange { get; init; }
    public bool? HorizontalGridlines { get; init; }
    public bool? VerticalGridlines { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? JitterGroupAxis { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? JitterMarkerSize { get; init; }
}

public sealed record NativeWorksheetColumns(string Type, string[] Labels, int GapWidth, int Overlap, bool Mirror)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string[]? PointKeys { get; init; }
}

public sealed record NativeWorksheetSeries(string Name, double[] X, double[] Y, string Color,
    bool Connect, bool Markers, bool Dashed)
{
    public bool? Legend { get; init; }
    public bool Plus { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool Diamond { get; init; }
    public double? Weight { get; init; }
    public ChartSeriesRole? Role { get; init; }
    public string? SeriesId { get; init; }
    public string[]? Provenance { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string[]? PointKeys { get; init; }
}

internal sealed record BlockedPlotPreview(string ArtifactId, string Caption, string Description, string Svg,
    double Width, double Height)
{
    public NativeWorksheetScatter? Scatter { get; init; }
    internal bool SizeInPoints { get; init; }
    public string ImageSource => "data:image/svg+xml;base64," + Convert.ToBase64String(Encoding.UTF8.GetBytes(Svg));
}

internal static class BlockedWorksheetPlots
{
    internal const int MaximumPlots = 3;
    internal const int MaximumDimension = 6000;
    private sealed record CachedPreview(BlockedPlotPreview? Preview);
    private static readonly ConditionalWeakTable<OutputPlotArtifact, CachedPreview> Previews = new();

    public static BlockedPlotPreview? Preview(OutputPlotArtifact artifact) =>
        Previews.GetValue(artifact, item => new(BuildPreview(item))).Preview;

    private static BlockedPlotPreview? BuildPreview(OutputPlotArtifact artifact)
    {
        if (artifact.Data is not { Available: true } data) return null;
        if (data.BoxPlot is { } box)
            return BoxPreview(artifact, box);
        if (data.PairedDifferences is { Available: true } paired)
            return BoxPreview(artifact, paired.Series);
        if (data.Kind == "ks" && data.TransportAvailable && data.Payload.Length <= 2_000_000)
            return KsPreview(artifact, PortableOutputCodec.ReadKolmogorovSmirnovPlot(data.Payload));
        if (data.FriedmanPlot is not { } friedman || artifact.ReferenceKey is not ("friedman-mean-rank" or "friedman-critical-difference"))
            return null;
        var scene = FriedmanPlotScene.Build(friedman, artifact.ReferenceKey == "friedman-mean-rank");
        return new(artifact.Id, artifact.Caption, artifact.Description, scene.ToSvg(), scene.Width, scene.Height);
    }

    public static IReadOnlyList<WorksheetPlot> Place(IEnumerable<OutputPlotArtifact> artifacts, OfficeOutputPlan tables)
    {
        var previews = artifacts.Select(Preview).OfType<BlockedPlotPreview>().ToArray();
        return PlacePreviews(previews, tables, MaximumPlots);
    }

    public static IReadOnlyList<WorksheetPlot> PlaceSupplementary(IEnumerable<OutputPlotArtifact> artifacts, OfficeOutputPlan tables) =>
        PlacePreviews(artifacts.Select(Preview).OfType<BlockedPlotPreview>()
            .Where(preview => preview.Svg.Length <= 2_000_000 && preview.Width <= MaximumDimension && preview.Height <= MaximumDimension)
            .Take(MaximumPlots).ToArray(), tables, MaximumPlots);

    private static BlockedPlotPreview? KsPreview(OutputPlotArtifact artifact, KolmogorovSmirnovPlotSpec geometry)
    {
        if (!geometry.Available) return null;
        var svg = geometry.ToSvg();
        var view = XElement.Parse(svg).Attribute("viewBox")!.Value.Split(' ');
        var height = double.Parse(view[^1], CultureInfo.InvariantCulture);
        var series = geometry.Series.Select(item => new NativeWorksheetSeries(item.Name, item.Payload.XValues, item.Payload.YValues,
            $"#{item.Color & 0xff:X2}{(item.Color >> 8) & 0xff:X2}{(item.Color >> 16) & 0xff:X2}", true, false, item.Dashed)).ToArray();
        const string prefix = "Kolmogorov–Smirnov: ";
        var title = prefix + artifact.Caption[..Math.Min(artifact.Caption.Length, 256 - prefix.Length)];
        var description = geometry.AccessibleDescription();
        return new(artifact.Id, title, description[..Math.Min(description.Length, 2048)], svg, 960, height)
        {
            Scatter = new("Original measurement", "Probability", geometry.XMinimum, geometry.XMaximum, 0, 1, series)
        };
    }

    internal static IReadOnlyList<WorksheetPlot> PlacePreviews(IReadOnlyList<BlockedPlotPreview> previews, OfficeOutputPlan tables, int plotLimit)
    {
        if (previews.Count == 0) return [];
        if (previews.Count > plotLimit || tables.UsedBounds is not { } tableBounds)
            throw new ArgumentException("Plot placement requires bounded table output.");
        var row = tableBounds.EndRow + 2;
        const int columns = 16;
        var column = tables.Target.StartColumn;
        var rowCounts = previews.Select(preview => (int)Math.Clamp(Math.Ceiling(preview.Height * 48 / preview.Width), 16, 84)).ToArray();
        var right = tableBounds.EndColumn + 1;
        var fitsProposal = column + columns - 1 <= 16384 && row + rowCounts.Sum() + previews.Count - 2 <= 1048576;
        var placed = new List<WorksheetPlot>();
        for (var index = 0; index < previews.Count; index++)
        {
            var preview = previews[index];
            var rows = rowCounts[index];
            // These bounds pair each plot with its write guard. The Office writer measures the
            // final lane before inspecting cells and gives the pane the resulting footprint.
            OutputRectangle bounds;
            if (fitsProposal)
                bounds = new(row, column, row + rows - 1, column + columns - 1);
            else if (tableBounds.EndRow + previews.Count <= 1048576)
            {
                var reservedRow = tableBounds.EndRow + index + 1;
                bounds = new(reservedRow, column, reservedRow, column);
            }
            else if (right <= 16384 && tables.Target.StartRow + previews.Count - 1 <= 1048576)
            {
                var reservedRow = tables.Target.StartRow + index;
                bounds = new(reservedRow, right, reservedRow, right);
            }
            else throw new ArgumentException("Plot placement exceeds the worksheet bounds.");
            placed.Add(new(preview.ArtifactId, preview.Caption, preview.Description, preview.Svg, preview.Width, preview.Height,
                bounds) { Scatter = preview.Scatter });
            row += rows + 1;
        }
        return placed.AsReadOnly();
    }

    private static BlockedPlotPreview? BoxPreview(OutputPlotArtifact artifact, BoxPlotSeriesData series)
    {
        var groups = series.Groups;
        var labels = series.Labels;
        if (labels is null || groups.Length == 0 || labels.Length != groups.Length) return null;
        var width = Math.Max(560, 90 + 38 * groups.Length);
        var height = 300 + Math.Max(70, 5 * labels.Max(label => label.Length));
        if (width > MaximumDimension || height > MaximumDimension) return null;
        var axis = series.Axis;
        var magnitude = Math.Max(Math.Abs(axis.Min), Math.Abs(axis.Max));
        var scale = axis.Max / magnitude - axis.Min / magnitude;
        if (!(scale > 0) || !double.IsFinite(scale)) return null;
        // All statistic coordinates are read from the Common box model. This only maps the axis to pixels.
        double Y(double value) => 278 - 232 * ((value / magnitude - axis.Min / magnitude) / scale);
        var groupWidth = (width - 100d) / groups.Length;
        var draw = new StringBuilder().Append(CultureInfo.InvariantCulture,
            $"<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 {width} {height}\"><title>{Escape(artifact.Caption)}</title><rect x=\"0\" y=\"0\" width=\"{width}\" height=\"{height}\" fill=\"#ffffff\"/><text x=\"12\" y=\"23\" font-family=\"sans-serif\" font-size=\"16\" fill=\"#192b42\">{Escape(artifact.Caption)}</text>");
        void Line(double x1, double y1, double x2, double y2, string color = "#25486e") =>
            draw.Append(CultureInfo.InvariantCulture, $"<line x1=\"{x1:R}\" y1=\"{y1:R}\" x2=\"{x2:R}\" y2=\"{y2:R}\" stroke=\"{color}\"/>");
        void Tick(double value)
        {
            var y = Y(value);
            Line(66, y, width - 18, y, "#dce4ec");
            draw.Append(CultureInfo.InvariantCulture,
                $"<text x=\"62\" y=\"{y + 3:R}\" font-family=\"sans-serif\" font-size=\"10\" text-anchor=\"end\" fill=\"#192b42\">{value:G5}</text>");
        }
        Tick(axis.Min);
        var intervals = scale / (axis.Scale / magnitude);
        if (intervals is > 1 and <= 24)
            for (var tick = 1; tick < intervals; tick++)
                Tick((axis.Min / magnitude + tick * (axis.Scale / magnitude)) * magnitude);
        Tick(axis.Max);
        for (var index = 0; index < groups.Length; index++)
        {
            var group = groups[index];
            var stats = group.Aggregate;
            var x = 70 + (index + 0.5) * groupWidth;
            var half = Math.Min(21, groupWidth / 3);
            var upper = Y(stats.UQuartile);
            var lower = Y(stats.LQuartile);
            var middle = Y(stats.Median);
            var top = Y(stats.UQuartile + group.UpperWhiskerLength);
            var bottom = Y(stats.LQuartile - group.LowerWhiskerLength);
            var mean = Y(stats.Mean);
            if (new[] { upper, lower, middle, top, bottom, mean }.Any(y => !double.IsFinite(y))) return null;
            Line(x, top, x, upper);
            Line(x, lower, x, bottom);
            Line(x - half / 2, top, x + half / 2, top);
            Line(x - half / 2, bottom, x + half / 2, bottom);
            draw.Append(CultureInfo.InvariantCulture, $"<rect x=\"{x - half:R}\" y=\"{upper:R}\" width=\"{2 * half:R}\" height=\"{lower - upper:R}\" fill=\"#d9e8f4\" stroke=\"#25486e\"/>");
            Line(x - half, middle, x + half, middle);
            draw.Append(CultureInfo.InvariantCulture,
                $"<polygon points=\"{x:R},{mean - 4:R} {x + 4:R},{mean:R} {x:R},{mean + 4:R} {x - 4:R},{mean:R}\" fill=\"#25486e\"/>");
            foreach (var outlier in stats.SmallOutliers.Concat(stats.LargeOutliers))
            {
                var y = Y(outlier);
                if (!double.IsFinite(y)) return null;
                draw.Append(CultureInfo.InvariantCulture, $"<circle cx=\"{x:R}\" cy=\"{y:R}\" r=\"3\" fill=\"none\" stroke=\"#25486e\"/>");
            }
            draw.Append(CultureInfo.InvariantCulture,
                $"<text transform=\"rotate(45 {x:R} 291)\" x=\"{x:R}\" y=\"291\" font-family=\"sans-serif\" font-size=\"12\" fill=\"#192b42\">{Escape(labels[index])}</text>");
        }
        draw.Append("</svg>");
        return new(artifact.Id, artifact.Caption, artifact.Description, draw.ToString(), width, height);
    }

    private static string Escape(string value) => SecurityElement.Escape(value) ?? "";
}
