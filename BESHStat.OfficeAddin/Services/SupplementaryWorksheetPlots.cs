using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml.Linq;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class SupplementaryWorksheetPlots
{
    private const int MaximumPoints = 5000;
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private sealed record CachedPreview(BlockedPlotPreview? Preview);
    private static readonly ConditionalWeakTable<OutputPlotArtifact, CachedPreview> Previews = new();
    private static readonly ConditionalWeakTable<OutputPlotArtifact, CachedPreview> SlovakComparisons = new();

    public static BlockedPlotPreview? Preview(OutputPlotArtifact artifact, CategoricalHistogramResult? histogram = null,
        bool slovak = false)
    {
        var cache = slovak && artifact.Data?.Kind == "comparison" ? SlovakComparisons : Previews;
        return cache.GetValue(artifact, item => new(BuildPreview(item, histogram, slovak))).Preview;
    }

    public static IReadOnlyList<WorksheetPlot> Place(IEnumerable<OutputPlotArtifact> artifacts,
        OfficeOutputPlan tables, CategoricalHistogramResult? histogram, bool slovak = false)
    {
        var previews = artifacts.Select(plot => Preview(plot, histogram, slovak)).OfType<BlockedPlotPreview>()
            .Where(preview => preview.Svg.Length <= 2_000_000 &&
                preview.Width <= BlockedWorksheetPlots.MaximumDimension && preview.Height <= BlockedWorksheetPlots.MaximumDimension)
            .Take(BlockedWorksheetPlots.MaximumPlots).ToArray();
        return BlockedWorksheetPlots.PlacePreviews(previews, tables, BlockedWorksheetPlots.MaximumPlots);
    }

    private static BlockedPlotPreview? BuildPreview(OutputPlotArtifact artifact, CategoricalHistogramResult? histogram, bool slovak)
    {
        if (artifact.ReferenceKey == "mann-whitney-comparative-histogram")
            return histogram is null ? null : Histogram(artifact, histogram);
        if (artifact.Data is not { Available: true, TransportAvailable: true } data)
            return null;
        if (data.Kind == "grubbs" && data.GrubbsPlot is { Available: true } grubbs)
            return StatisticalScatter(artifact, grubbs.Plot, square: false);
        if (data.Kind == "symmetry" && data.SymmetryPlot is { Available: true } symmetry)
            return StatisticalScatter(artifact, symmetry.Plot, square: true);
        if (data.Kind == "comparison" && data.ScatterGeometry is { Available: true } comparison &&
            data.ComparisonData is { } rows && string.IsNullOrEmpty(data.Diagnostic))
            return Comparison(artifact, comparison, rows, DisplayComparisonLabels(artifact, comparison, rows.Labels), slovak);
        if (data.Kind == "cochran" && data.CochranPlot is { Available: true } cochran)
            return new(artifact.Id, Title(artifact.Caption), Description(artifact.Description),
                cochran.ToSvg(), cochran.Width, cochran.Height);
        return BlockedWorksheetPlots.Preview(artifact);
    }

    private static BlockedPlotPreview? Histogram(OutputPlotArtifact artifact, CategoricalHistogramResult histogram)
    {
        if (histogram is not { GroupCount: 2, BinCount: > 0 and <= MaximumPoints } ||
            histogram.Options.PlotType != CategoricalHistogramPlotType.Comparative ||
            histogram.Options.ComparativeOrientation != CategoricalHistogramComparativeOrientation.Vertical)
            return null;
        // The legacy pretty partition exposes its first edge and uniform width. Use the same
        // boundaries as its stored bin assignment. Raw partitions retain each exact edge.
        var edges = histogram.Edges ?? Enumerable.Range(0, histogram.BinCount + 1)
            .Select(i => i == histogram.BinCount ? histogram.BinMaximum : histogram.BinMinimum + i * histogram.BinWidth).ToArray();
        var xmin = edges[0];
        var xmax = edges[^1];
        var series = histogram.Series;
        var upper = series[0].PlotValues;
        var lower = series[1].PlotValues;
        if (edges.Length != histogram.BinCount + 1 || edges.Any(edge => !double.IsFinite(edge)) ||
            edges.Zip(edges.Skip(1), (a, b) => b <= a).Any(neighbor => neighbor) ||
            !double.IsFinite(xmax - xmin) || upper.Length != histogram.BinCount || lower.Length != histogram.BinCount ||
            upper.Concat(lower).Any(value => !double.IsFinite(value) || value < 0))
            return null;
        var ymax = Math.Max(upper.Max(), lower.Max());
        if (!(ymax > 0)) return null;
        const int width = 720, height = 434, left = 73, right = 692, middle = 192, halfHeight = 135;
        double X(double value) => left + (right - left) * ((value - xmin) / (xmax - xmin));
        var description = $"Mirrored percentages per bin within each independent group. {series[0].Name} (n={series[0].SampleSize}) is above zero, and {series[1].Name} (n={series[1].SampleSize}) is below.";
        var root = Root(artifact.Caption, description, width, height);
        Label(root, left, 26, artifact.Caption);
        for (var i = 0; i < upper.Length; i++)
        {
            var x = X(edges[i]);
            var binWidth = X(edges[i + 1]) - x;
            var up = halfHeight * upper[i] / ymax;
            var down = halfHeight * lower[i] / ymax;
            var bin = FormattableString.Invariant($"[{edges[i]:G8}, {edges[i + 1]:G8}{(i == upper.Length - 1 ? "]" : ")")}");
            AddBar(series[0].Name, upper[i], middle - up, up, "#245883");
            AddBar(series[1].Name, lower[i], middle, down, "#a84e29");
            void AddBar(string name, double percent, double y, double barHeight, string color)
            {
                var rect = Rect(x, y, binWidth, barHeight, color);
                rect.Add(new XElement(Svg + "title", $"{name}, {bin}: {percent.ToString("G8", CultureInfo.InvariantCulture)}%"));
                root.Add(rect);
            }
        }
        Line(root, left, middle, right, middle, "#374a5d");
        Line(root, left, middle - halfHeight, left, middle + halfHeight, "#374a5d");
        Label(root, left - 6, middle + 4, "0%", "end");
        var maximumLabel = ymax.ToString("G5", CultureInfo.InvariantCulture) + "%";
        Label(root, left - 6, middle - halfHeight + 4, maximumLabel, "end");
        Label(root, left - 6, middle + halfHeight + 4, maximumLabel, "end");
        Label(root, left, 348, xmin.ToString("G8", CultureInfo.InvariantCulture));
        Label(root, right, 348, xmax.ToString("G8", CultureInfo.InvariantCulture), "end");
        Label(root, (left + right) / 2d, 367, "Original measurement", "middle");
        root.Add(Rect(left, 382, 12, 12, "#245883"), Rect(left, 408, 12, 12, "#a84e29"));
        Label(root, left + 18, 393, $"{Title(series[0].Name, 85)} (n={series[0].SampleSize})");
        Label(root, left + 18, 419, $"{Title(series[1].Name, 85)} (n={series[1].SampleSize})");
        return Result(artifact, description, root, width, height);
    }

    private static BlockedPlotPreview? StatisticalScatter(OutputPlotArtifact artifact, StatisticalPlotSpec plot, bool square)
    {
        if (plot.Series.Sum(series => series.XValues.Length) > MaximumPoints ||
            !double.IsFinite(plot.XMaximum - plot.XMinimum) || !double.IsFinite(plot.YMaximum - plot.YMinimum))
            return null;
        const int width = 780, height = 475, left = 94, top = 40, bottom = 326;
        var right = square ? left + bottom - top : width - 18;
        double X(double value) => left + (right - left) * ((value - plot.XMinimum) / (plot.XMaximum - plot.XMinimum));
        double Y(double value) => bottom - (bottom - top) * ((value - plot.YMinimum) / (plot.YMaximum - plot.YMinimum));
        var root = Root(plot.Title, artifact.Description, width, height);
        Label(root, left, 24, Title(plot.Title, 95));
        Line(root, left, bottom, right, bottom, "#374a5d");
        Line(root, left, top, left, bottom, "#374a5d");
        Label(root, left, bottom + 16, plot.XMinimum.ToString("G6", CultureInfo.InvariantCulture));
        Label(root, right, bottom + 16, plot.XMaximum.ToString("G6", CultureInfo.InvariantCulture), "end");
        Label(root, left - 8, bottom, plot.YMinimum.ToString("G6", CultureInfo.InvariantCulture), "end");
        Label(root, left - 8, top + 8, plot.YMaximum.ToString("G6", CultureInfo.InvariantCulture), "end");
        Label(root, (left + right) / 2d, bottom + 40, plot.XAxisTitle, "middle");
        var yAxis = Label(root, 18, (top + bottom) / 2d, plot.YAxisTitle, "middle");
        yAxis.SetAttributeValue("transform", $"rotate(-90 18 {(top + bottom) / 2})");
        for (var index = 0; index < plot.Series.Count; index++)
        {
            var series = plot.Series[index];
            var xs = series.XValues;
            var ys = series.YValues;
            var labels = series.Labels;
            var color = Color(series);
            for (var i = 0; i < xs.Length; i++)
            {
                if (series.Connect && i > 0)
                    Line(root, X(xs[i - 1]), Y(ys[i - 1]), X(xs[i]), Y(ys[i]), color, series.Dashed);
                if (!series.Markers) continue;
                var marker = Marker(X(xs[i]), Y(ys[i]), color, series.Emphasis ? 5 : 3, series.Emphasis ? "diamond" : null);
                if (i < labels.Length && labels[i].Length > 0)
                    marker.Add(new XElement(Svg + "title", Plain(labels[i])));
                root.Add(marker);
            }
            var x = left + index % 2 * 335;
            var y = 394 + index / 2 * 20;
            if (series.Connect) Line(root, x, y - 3, x + 12, y - 3, color, series.Dashed);
            if (series.Markers) root.Add(Marker(x + 6, y - 4, color, 3, series.Emphasis ? "diamond" : null));
            Label(root, x + 18, y, Title(series.Name, 47));
        }
        var result = Result(artifact, artifact.Description, root, width, height);
        return square ? result : result with
        {
            Scatter = new(plot.XAxisTitle, plot.YAxisTitle, plot.XMinimum, plot.XMaximum, plot.YMinimum, plot.YMaximum,
                plot.Series.Select(series => new NativeWorksheetSeries(series.Name, series.XValues, series.YValues,
                    Color(series), series.Connect, series.Markers, series.Dashed)).ToArray())
            { XMajor = plot.XMajorUnit, YMajor = plot.YMajorUnit }
        };
    }

    private static string[] DisplayComparisonLabels(OutputPlotArtifact artifact, StatisticalPlotSpec plot, string[] labels)
    {
        if (artifact.ReferenceKey != "dunnett") return labels;
        var markers = plot.Series.Where(series => series.Markers).ToDictionary(series => series.YValues[0]);

        // The stored label carries the full decision for transport and accessibility.
        // Fit its comparison identities and marker status into the existing row width.
        return labels.Select((label, index) =>
        {
            if (label is null) return "";
            var decision = label.LastIndexOf("]; ", StringComparison.Ordinal);
            var status = markers.GetValueOrDefault(labels.Length - index)?.Name switch
            {
                "square: reject" => "Reject",
                "circle: do not reject" => "Do not reject",
                "diamond: numerically unresolved" => "Numerically unresolved",
                _ => null
            };
            return decision < 0 || status is null ? label : label[..(decision + 1)] + "; " + status;
        }).ToArray();
    }

    private static BlockedPlotPreview? Comparison(OutputPlotArtifact artifact, StatisticalPlotSpec plot,
        BESHStatNG.Core.parametric.MultipleComparisonPlotData rows, string[] labels, bool slovak)
    {
        var span = plot.XMaximum - plot.XMinimum;
        if (labels.Length == 0 || !double.IsFinite(span) || !(span > 0)) return null;
        var intervals = plot.Series.Skip(1).Where(series => !series.Markers).ToDictionary(series => series.YValues[0]);
        var points = plot.Series.Where(series => series.Markers).ToDictionary(series => series.YValues[0]);
        const int width = 940, right = 916, top = 54, maximumLabelWidth = 610;
        var text = labels.Select((label, index) => PortableChartLabelText.Measure(
            Plain(label + Availability(index)), 12, 16, default, maximumLabelWidth)).ToArray();
        var left = Math.Max(220, text.Max(block => block.Width) + 35);
        var heights = text.Select(block => Math.Max(23, block.Height + 7)).ToArray();
        var bottom = Math.Max(225, top + heights.Sum() + 12);
        var height = bottom + 56;
        if (height > BlockedWorksheetPlots.MaximumDimension) return null;
        double X(double value) => left + (right - left) * ((value - plot.XMinimum) / span);
        var root = Root(artifact.Caption, artifact.Description, width, height);
        Label(root, 15, 23, Title(plot.Title, 115));
        Line(root, left, bottom, right, bottom, "#374a5d");
        Line(root, X(0), top - 8, X(0), bottom, "#647483", true);
        var rowTop = top - 11.5;
        for (var row = 0; row < labels.Length; row++)
        {
            var y = rowTop + heights[row] / 2d;
            var coordinate = labels.Length - row;
            var baseline = y - text[row].Height / 2d + 11;
            foreach (var line in text[row].Lines)
            {
                Label(root, 15, baseline, line);
                baseline += text[row].LineSize;
            }
            rowTop += heights[row];
            if (intervals.TryGetValue(coordinate, out var interval))
            {
                var ends = interval.XValues;
                var group = new XElement(Svg + "g", new XAttribute("data-role", "comparison-interval"));
                var shade = Color(interval);
                if (ends.Length == 2 && ends[0] != ends[1])
                    Line(group, X(ends[0]), y, X(ends[1]), y, shade);
                if (double.IsFinite(rows.LowerLimits[row]))
                    Cap(rows.LowerLimits[row], rows.LowerLimits[row] == rows.UpperLimits[row] ? "coincident" : "lower");
                if (double.IsFinite(rows.UpperLimits[row]) && rows.UpperLimits[row] != rows.LowerLimits[row])
                    Cap(rows.UpperLimits[row], "upper");

                void Cap(double endpoint, string role)
                {
                    var x = X(endpoint);
                    const double cap = PortableChartSvg.IntervalCapHalfLength;
                    Line(group, x, y - cap, x, y + cap, shade);
                    group.Elements().Last().SetAttributeValue("data-endpoint", role);
                }
                root.Add(group);
            }
            if (points.TryGetValue(coordinate, out var point))
                root.Add(Marker(X(point.XValues[0]), y, Color(point), 4, point.Name));
        }
        Label(root, left, bottom + 17, plot.XMinimum.ToString("G6", CultureInfo.InvariantCulture));
        Label(root, right, bottom + 17, plot.XMaximum.ToString("G6", CultureInfo.InvariantCulture), "end");
        Label(root, (left + right) / 2d, bottom + 36, plot.XAxisTitle, "middle");
        return Result(artifact, artifact.Description, root, width, height);

        string Availability(int row)
        {
            var low = rows.LowerLimits[row];
            var high = rows.UpperLimits[row];
            var notes = new List<string>(3);
            if (double.IsNegativeInfinity(low)) notes.Add("IntervalLowerUnbounded");
            if (double.IsPositiveInfinity(high)) notes.Add("IntervalUpperUnbounded");
            if (notes.Count == 0)
            {
                if (!double.IsFinite(low) && !double.IsFinite(high)) notes.Add("IntervalLimitsUnavailable");
                else if (!double.IsFinite(low)) notes.Add("IntervalUpperOnly");
                else if (!double.IsFinite(high)) notes.Add("IntervalLowerOnly");
            }
            if (!double.IsFinite(rows.Estimates[row])) notes.Add("IntervalEstimateUnavailable");
            return string.Concat(notes.Select(key => " · " + OfficeStrings.ChartText(key, slovak)));
        }
    }

    private static BlockedPlotPreview Result(OutputPlotArtifact artifact, string description, XElement svg, double width, double height) =>
        new(artifact.Id, Title(artifact.Caption), Description(description), svg.ToString(SaveOptions.DisableFormatting), width, height);

    private static XElement Root(string title, string description, int width, int height) =>
        new(Svg + "svg", new XAttribute("viewBox", $"0 0 {width} {height}"), new XElement(Svg + "title", Plain(title)),
            new XElement(Svg + "desc", Plain(description)), Rect(0, 0, width, height, "#ffffff"));

    private static XElement Rect(double x, double y, double width, double height, string fill) =>
        new(Svg + "rect", new XAttribute("x", x), new XAttribute("y", y), new XAttribute("width", width),
            new XAttribute("height", height), new XAttribute("fill", fill));

    private static XElement Marker(double x, double y, string fill, double radius, string? role) =>
        role?.StartsWith("diamond", StringComparison.Ordinal) == true
            ? new(Svg + "polygon", new XAttribute("points", FormattableString.Invariant($"{x},{y - radius} {x + radius},{y} {x},{y + radius} {x - radius},{y}")), new XAttribute("fill", fill))
            : role?.StartsWith("square", StringComparison.Ordinal) == true
                ? Rect(x - radius, y - radius, 2 * radius, 2 * radius, fill)
                : new(Svg + "circle", new XAttribute("cx", x), new XAttribute("cy", y),
                    new XAttribute("r", radius), new XAttribute("fill", fill));

    private static void Line(XElement root, double x1, double y1, double x2, double y2, string shade, bool dashed = false) =>
        root.Add(new XElement(Svg + "line", new XAttribute("x1", x1), new XAttribute("y1", y1),
            new XAttribute("x2", x2), new XAttribute("y2", y2), new XAttribute("stroke", shade),
            dashed ? new XAttribute("stroke-dasharray", "4 3") : null));

    private static XElement Label(XElement root, double x, double y, string value, string anchor = "start")
    {
        var label = new XElement(Svg + "text", new XAttribute("x", x), new XAttribute("y", y),
            new XAttribute("font-size", 12), new XAttribute("font-family", "sans-serif"),
            new XAttribute("text-anchor", anchor), new XAttribute("fill", "#172b41"), Plain(value));
        root.Add(label);
        return label;
    }

    private static string Color(StatisticalPlotSeries series) => $"#{series.Color:X6}";
    private static string Description(string value) => Title(value, 2048);
    private static string Title(string value, int maximum = 256)
    {
        var text = Plain(value).Trim();
        if (text.Length == 0) return "Plot";
        if (text.Length <= maximum) return text;
        return text[..(char.IsHighSurrogate(text[maximum - 2]) ? maximum - 2 : maximum - 1)] + "…";
    }
    private static string Plain(string value) => string.Concat(value.EnumerateRunes().Select(rune =>
        rune.Value is 9 or 10 or 13 ? " " : rune.Value is >= 32 and not (0xfffe or 0xffff) ? rune.ToString() : ""));
}
