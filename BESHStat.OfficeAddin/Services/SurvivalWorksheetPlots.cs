using System.Globalization;
using System.Security;
using System.Text;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class SurvivalWorksheetPlots
{
    private static readonly string[] Colors =
        ["#1e5d91", "#a33536", "#29734f", "#68469c", "#93591a", "#007178", "#af3476", "#525862"];

    private sealed record CurveSeries(string Name, string Group, int GroupOrdinal, KaplanMeierSeriesRole Role,
        IReadOnlyList<double> Times, IReadOnlyList<double?> Probabilities);

    internal static BlockedPlotPreview? Preview(OutputPlotArtifact artifact, KaplanMeierPlotArtifactData curve, OfficeStrings? strings)
    {
        var settings = curve.Options;
        var unitsKey = "SurvivalUnit_" + settings.XUnits;
        var localizedUnits = strings?[unitsKey];
        var units = localizedUnits is null || localizedUnits == unitsKey ? settings.XUnits : localizedUnits;
        var timeTitle = strings?.Format("SurvivalTimeAxis", units) ?? $"Time ({units})";
        var title = settings.DisplayTitle && !string.IsNullOrWhiteSpace(settings.Title) ? settings.Title : artifact.Caption;
        var description = artifact.Description.Length > 0 ? artifact.Description : artifact.Caption;
        var series = curve.Geometry.Select(item => new CurveSeries(item.Name, item.Group, item.GroupOrdinal,
            item.Role, item.Times, item.Probabilities)).ToArray();
        return Render(artifact.Id, title, description, series, settings.DisplayTitle ? settings.Title : null,
            settings.ShowLegend, curve.Stratified, timeTitle, strings);
    }

    internal static BlockedPlotPreview? PreviewCox(OutputTableArtifact table, OfficeStrings? strings)
    {
        var model = table.Model;
        if (model.ColumnCount != 6 || model.TitleRows != 0 || model.HeaderTopRows != 1 || model.RowCount > 5001)
            return null;
        var series = new List<CurveSeries>();
        var points = Enumerable.Range(1, model.RowCount - model.FooterRows - 1).Select(row => (
            Profile: Convert.ToInt32(model.Values[row, 0], CultureInfo.InvariantCulture),
            Stratum: model.Values[row, 1] as string ?? "",
            Vertex: Convert.ToInt32(model.Values[row, 2], CultureInfo.InvariantCulture),
            Time: Convert.ToDouble(model.Values[row, 3], CultureInfo.InvariantCulture),
            Survival: Convert.ToDouble(model.Values[row, 5], CultureInfo.InvariantCulture)));
        foreach (var group in points.GroupBy(point => (point.Profile, point.Stratum)))
        {
            if (series.Count == Colors.Length) return null;
            var vertices = group.ToArray();
            for (var index = 0; index < vertices.Length; index++)
            {
                var vertex = vertices[index];
                if (vertex.Vertex != index + 1 || !double.IsFinite(vertex.Time) || vertex.Time < 0 ||
                    !double.IsFinite(vertex.Survival) || vertex.Survival is < 0 or > 1 ||
                    index > 0 && (vertex.Time < vertices[index - 1].Time || vertex.Survival > vertices[index - 1].Survival))
                    return null;
            }
            var label = group.Key.Profile == 0 ? strings?["CoxBaseline"] ?? "Baseline"
                : strings?.Format("CoxProfileNumber", group.Key.Profile) ?? $"Profile {group.Key.Profile}";
            label = group.Key.Stratum.Length > 0 ? $"{label} · {group.Key.Stratum}" : label;
            series.Add(new(label, label, series.Count, KaplanMeierSeriesRole.Survival,
                vertices.Select(point => point.Time).ToArray(), vertices.Select(point => (double?)point.Survival).ToArray()));
        }
        var title = strings?["CoxSurvivalCurve"] ?? "Fitted Cox survival";
        return Render("plot-cox-survival", title, title, series, title, true, false, strings?["CoxTimeAxis"] ?? "Time", strings);
    }

    private static BlockedPlotPreview? Render(string id, string title, string description, IReadOnlyList<CurveSeries> series,
        string? displayTitle, bool showLegend, bool pooledWithinGroups, string timeTitle, OfficeStrings? strings)
    {
        var groups = series.Where(item => item.Role == KaplanMeierSeriesRole.Survival).ToArray();
        if (groups.Length == 0) return null;
        var legend = showLegend && groups.Length > 1;
        var hasCensors = series.Any(item => item.Role == KaplanMeierSeriesRole.Censor && item.Times.Count > 0);
        var hasBounds = series.Any(item => (item.Role is KaplanMeierSeriesRole.LowerConfidence or KaplanMeierSeriesRole.UpperConfidence) &&
            item.Probabilities.Any(value => value.HasValue));
        var xMaximum = series.SelectMany(item => item.Times).DefaultIfEmpty().Max();
        if (!double.IsFinite(xMaximum) || xMaximum < 0) return null;
        var allAtOrigin = xMaximum == 0;
        if (allAtOrigin) xMaximum = 1;
        var probabilityTitle = strings?["SurvivalProbability"] ?? "Survival probability";
        var censorTitle = strings?["SurvivalCensorMarkers"] ?? "Censoring marks";
        var confidenceTitle = strings?["SurvivalConfidenceLines"] ?? "Confidence limits";
        var pooledTitle = strings?["SurvivalPooledCurve"] ?? "Observed curves pooled within groups";
        const int width = 780, left = 73, right = 744;
        var titleLines = displayTitle is not null ? Wrap(displayTitle, 78) : [];
        var top = 43 + 17 * Math.Max(0, titleLines.Length - 1);
        var bottom = top + 290;
        var legendRows = legend ? groups.Chunk(3).Select(row => row.Select(item => Wrap(item.Group, 22)).ToArray()).ToArray() : [];
        var height = bottom + 69 + legendRows.Sum(row => 9 + 17 * row.Max(lines => lines.Length)) +
            (hasCensors || hasBounds ? 22 : 0) + (pooledWithinGroups ? 22 : 0);
        if (height > BlockedWorksheetPlots.MaximumDimension) return null;
        double X(double value) => left + (right - left) * (value / xMaximum);
        double Y(double value) => bottom - (bottom - top) * value;
        var svg = new StringBuilder().Append(CultureInfo.InvariantCulture,
            $"<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 {width} {height}\"><title>{Escape(title)}</title><rect width=\"{width}\" height=\"{height}\" fill=\"white\"/>");
        void Line(double x1, double y1, double x2, double y2, string color, string dash = "none") =>
            svg.Append(CultureInfo.InvariantCulture,
                $"<line x1=\"{x1:F3}\" y1=\"{y1:F3}\" x2=\"{x2:F3}\" y2=\"{y2:F3}\" stroke=\"{color}\" stroke-dasharray=\"{dash}\"/>");
        void Label(double x, double y, string value, string anchor = "middle", bool vertical = false)
        {
            var rotation = vertical ? string.Create(CultureInfo.InvariantCulture, $" transform=\"rotate(-90 21 {y:F3})\"") : "";
            svg.Append(CultureInfo.InvariantCulture,
                $"<text x=\"{x:F3}\" y=\"{y:F3}\" font-family=\"sans-serif\" font-size=\"13\" text-anchor=\"{anchor}\" fill=\"#172b41\"{rotation}>{Escape(value)}</text>");
        }
        for (var index = 0; index < titleLines.Length; index++)
            Label((left + right) / 2d, 23 + 17 * index, titleLines[index]);

        for (var tick = 0; tick <= 5; tick++)
        {
            var fraction = tick / 5d;
            var y = Y(fraction);
            Line(left, y, right, y, "#e5eaf0");
            Label(left - 8, y + 4, Number(fraction), "end");
            if (tick != 0 && allAtOrigin) continue;
            var time = xMaximum * fraction;
            var x = X(time);
            Line(x, bottom, x, bottom + 5, "#52647a");
            Label(x, bottom + 21, Number(time));
        }
        Line(left, bottom, right, bottom, "#52647a");
        Line(left, bottom, left, top, "#52647a");
        Label((left + right) / 2d, bottom + 46, timeTitle);
        Label(21, (top + bottom) / 2d, probabilityTitle, vertical: true);

        // Existing compiled geometry repeats a time at each vertical event drop.
        // A missing probability ends a stroke. Censor marks are separate points.
        foreach (var item in series.OrderBy(DrawOrder))
        {
            var color = Colors[item.GroupOrdinal % Colors.Length];
            var dash = item.Role == KaplanMeierSeriesRole.Survival
                ? (item.GroupOrdinal / Colors.Length % 3) switch { 1 => "12 3", 2 => "3 3", _ => "none" } : "6 4";
            if (item.Role == KaplanMeierSeriesRole.Censor)
            {
                for (var index = 0; index < item.Times.Count; index++)
                    if (item.Probabilities[index] is { } probability)
                    {
                        var x = X(item.Times[index]);
                        var y = Y(probability);
                        Line(x - 4, y, x + 4, y, color);
                        Line(x, y - 4, x, y + 4, color);
                    }
                continue;
            }

            var path = new StringBuilder();
            var points = 0;
            double previousX = 0, previousY = 0;
            void Flush()
            {
                if (points > 1)
                    svg.Append(CultureInfo.InvariantCulture, $"<path d=\"{path}\" fill=\"none\" stroke=\"{color}\" stroke-width=\"{(item.Role == KaplanMeierSeriesRole.Survival ? 2 : 1)}\" stroke-dasharray=\"{dash}\"/>");
                else if (points == 1)
                    svg.Append(CultureInfo.InvariantCulture, $"<circle cx=\"{previousX:F3}\" cy=\"{previousY:F3}\" r=\"1.5\" fill=\"{color}\"/>");
                path.Clear();
                points = 0;
            }
            for (var index = 0; index < item.Times.Count; index++)
            {
                if (item.Probabilities[index] is not { } probability) { Flush(); continue; }
                previousX = X(item.Times[index]);
                previousY = Y(probability);
                path.Append(CultureInfo.InvariantCulture, $"{(points == 0 ? "M" : " L")} {previousX:F3} {previousY:F3}");
                points++;
            }
            Flush();
        }

        var legendY = bottom + 67;
        for (var row = 0; row < legendRows.Length; row++)
        {
            var groupLabels = legendRows[row];
            for (var column = 0; column < groupLabels.Length; column++)
            {
                var group = groups[row * 3 + column];
                var x = left + column * 222;
                var dash = (group.GroupOrdinal / Colors.Length % 3) switch { 1 => "12 3", 2 => "3 3", _ => "none" };
                Line(x, legendY, x + 17, legendY, Colors[group.GroupOrdinal % Colors.Length], dash);
                for (var line = 0; line < groupLabels[column].Length; line++)
                    Label(x + 24, legendY + 4 + 17 * line, groupLabels[column][line], "start");
            }
            legendY += 9 + 17 * groupLabels.Max(lines => lines.Length);
        }
        var note = string.Join("  ·  ", new[] { hasCensors ? "+ " + censorTitle : "", hasBounds ? "– – " + confidenceTitle : "" }
            .Where(item => item.Length > 0));
        if (note.Length > 0) Label(left, height - (pooledWithinGroups ? 34 : 12), note, "start");
        if (pooledWithinGroups) Label(left, height - 12, pooledTitle, "start");
        svg.Append("</svg>");
        if (svg.Length > 2_000_000) return null;
        if (pooledWithinGroups) description += ". " + pooledTitle;
        return new(id, title, description, svg.ToString(), width, height)
        {
            Scatter = pooledWithinGroups ? null : EligibleNative(series, displayTitle is not null, legend, hasCensors, hasBounds, allAtOrigin, xMaximum, timeTitle, probabilityTitle)
        };
    }

    private static NativeWorksheetScatter? EligibleNative(IReadOnlyList<CurveSeries> series, bool displayTitle,
        bool legend, bool hasCensors, bool hasBounds, bool allAtOrigin, double maximum, string xTitle, string yTitle)
    {
        // Current native charts always show the title and use a series-count legend.
        // Their marker and gap semantics differ from the survival presentation.
        if (!displayTitle || hasCensors || hasBounds || allAtOrigin || legend != (series.Count > 1) ||
            series.Count > Colors.Length || series.Sum(item => item.Times.Count) > 5000 ||
            series.Any(item => item.Role != KaplanMeierSeriesRole.Survival || item.Times.Count < 2 ||
                item.Times.Any(time => time > 0 && !double.IsNormal(time)) ||
                item.Probabilities.Any(probability => !probability.HasValue || probability.Value > 0 && !double.IsNormal(probability.Value))))
            return null;
        return new(xTitle, yTitle, 0, maximum, 0, 1, series.Select(item =>
            new NativeWorksheetSeries(item.Name, item.Times.ToArray(), item.Probabilities.Select(value => value!.Value).ToArray(),
                Colors[item.GroupOrdinal], true, false, false)).ToArray()) { YMajor = 0.2 };
    }

    private static int DrawOrder(CurveSeries series) => series.Role switch
    {
        KaplanMeierSeriesRole.Survival => 1,
        KaplanMeierSeriesRole.Censor => 2,
        _ => 0
    };

    private static string Number(double value) => value.ToString("G5", CultureInfo.InvariantCulture);

    private static string[] Wrap(string value, int characters)
    {
        var indices = StringInfo.ParseCombiningCharacters(value);
        var lines = new List<string>();
        for (var start = 0; start < indices.Length; start += characters)
        {
            var next = start + characters;
            lines.Add(value[indices[start]..(next < indices.Length ? indices[next] : value.Length)]);
        }
        return lines.ToArray();
    }

    private static string Escape(string value) => SecurityElement.Escape(string.Concat(value.EnumerateRunes()
        .Where(rune => rune.Value >= 32 && rune.Value is not (0xfffe or 0xffff)).Select(rune => rune.ToString())))!;
}
