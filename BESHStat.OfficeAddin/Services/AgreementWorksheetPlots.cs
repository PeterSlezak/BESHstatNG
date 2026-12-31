using System.Globalization;
using System.Security;
using System.Text;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class AgreementWorksheetPlots
{
    public static IReadOnlyList<WorksheetPlot> Place(IEnumerable<OutputPlotArtifact> artifacts, OfficeOutputPlan tables) =>
        BlockedWorksheetPlots.PlacePreviews(artifacts.Select(Preview).OfType<BlockedPlotPreview>().ToArray(), tables, 1);

    public static BlockedPlotPreview? Preview(OutputPlotArtifact artifact)
    {
        if (artifact.Data is not { Kind: "agreement-scatter" or "theil-sen-scatter" or "regression-scatter", ScatterGeometry: { Available: true } plot } ||
            plot.Key is not ("passing-bablok-fit" or "deming-fit" or "bland-altman-limits" or "lin-concordance" or "theil-sen-fit" or
                "regression-observed-fitted" or "regression-residual-fitted" or "regression-weighted-residual-fitted" or "regression-influence" or "regression-probability"))
            return null;

        const int width = 720, top = 38, bottom = 326;
        var theilSen = plot.Key == "theil-sen-fit";
        var regression = artifact.Data.Kind == "regression-scatter";
        var adaptive = theilSen || regression;
        var xLabels = AxisLabels(plot.XMinimum, plot.XMaximum, adaptive);
        var yLabels = AxisLabels(plot.YMinimum, plot.YMaximum, adaptive);
        var left = adaptive ? Math.Max(88, 39 + 9 * Math.Max(yLabels.Min.Length, yLabels.Max.Length)) : 88;
        const int legendRowHeight = 24;
        var right = plot.Key == "lin-concordance" ? left + bottom - top : 688;
        var legendColumns = plot.Key == "bland-altman-limits" || regression ? 2 : 3;
        var legendColumnWidth = (688 - left) / legendColumns;
        var legendRows = (plot.Series.Count + legendColumns - 1) / legendColumns;
        var note = regression ? plot.Diagnostic : "";
        var height = 432 + (legendRows - 1) * legendRowHeight + (note.Length > 0 ? 22 : 0);
        var xScale = Math.Max(Math.Abs(plot.XMinimum), Math.Abs(plot.XMaximum));
        var yScale = Math.Max(Math.Abs(plot.YMinimum), Math.Abs(plot.YMaximum));
        var xMinimum = plot.XMinimum / xScale;
        var yMinimum = plot.YMinimum / yScale;
        var xSpan = plot.XMaximum / xScale - xMinimum;
        var ySpan = plot.YMaximum / yScale - yMinimum;
        if (!adaptive && (!(xSpan > 0) || !(ySpan > 0) || !double.IsFinite(xSpan) || !double.IsFinite(ySpan))) return null;

        double X(double value) => left + (right - left) * (adaptive
            ? Position(value, plot.XMinimum, plot.XMaximum) : (value / xScale - xMinimum) / xSpan);
        double Y(double value) => bottom - (bottom - top) * (adaptive
            ? Position(value, plot.YMinimum, plot.YMaximum) : (value / yScale - yMinimum) / ySpan);
        var description = string.IsNullOrWhiteSpace(artifact.Description) ? plot.Title : artifact.Description;
        var svg = new StringBuilder().Append(CultureInfo.InvariantCulture,
            $"<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 {width} {height}\"><title>{Escape(artifact.Caption)}</title><rect x=\"0\" y=\"0\" width=\"{width}\" height=\"{height}\" fill=\"#ffffff\"/>");
        svg.Append("<desc>").Append(Escape(description)).Append("</desc>");
        if (regression) svg.Append(CultureInfo.InvariantCulture,
            $"<text x=\"{left}\" y=\"23\" font-family=\"sans-serif\" font-size=\"16\" fill=\"#172b41\">{Escape(Shorten(artifact.Caption, 62))}</text>");
        void Line(double x1, double y1, double x2, double y2, string color, bool dashed = false) =>
            svg.Append(CultureInfo.InvariantCulture,
                $"<line x1=\"{x1:R}\" y1=\"{y1:R}\" x2=\"{x2:R}\" y2=\"{y2:R}\" stroke=\"{color}\"{(dashed ? " stroke-dasharray=\"5 4\"" : "")}/>");
        void Label(double x, double y, string value, string anchor = "middle", bool vertical = false) =>
            svg.Append(CultureInfo.InvariantCulture,
                $"<text x=\"{x:R}\" y=\"{y:R}\" font-family=\"sans-serif\" font-size=\"13\" text-anchor=\"{anchor}\" fill=\"#172b41\"{(vertical ? " transform=\"rotate(-90 19 182)\"" : "")}>{Escape(value)}</text>");
        Line(left, bottom, right, bottom, "#52647a");
        Line(left, top, left, bottom, "#52647a");
        Label(left, bottom + 20, xLabels.Min, adaptive ? "start" : "middle");
        Label(right, bottom + 20, xLabels.Max, adaptive ? "end" : "middle");
        Label(left - 8, top + 5, yLabels.Max, "end");
        Label(left - 8, bottom + 5, yLabels.Min, "end");
        Label((left + right) / 2, bottom + 44, adaptive ? Shorten(plot.XAxisTitle, 54) : plot.XAxisTitle);
        Label(19, 182, adaptive ? Shorten(plot.YAxisTitle, 27) : plot.YAxisTitle, vertical: true);

        for (var index = 0; index < plot.Series.Count; index++)
        {
            var series = plot.Series[index];
            var legendX = left + index % legendColumns * legendColumnWidth;
            var legendY = bottom + 67 + index / legendColumns * legendRowHeight;
            var points = series.XValues.Zip(series.YValues, (x, y) => (X: X(x), Y: Y(y))).ToArray();
            if (points.Any(point => !double.IsFinite(point.X) || !double.IsFinite(point.Y))) return null;
            var color = "#" + series.Color.ToString("X6", CultureInfo.InvariantCulture);
            if (series.Connect)
            {
                for (var p = 1; p < points.Length; p++)
                    Line(points[p - 1].X, points[p - 1].Y, points[p].X, points[p].Y, color, series.Dashed);
                Line(legendX, legendY, legendX + 16, legendY, color, series.Dashed);
            }
            if (series.Markers)
            {
                var labels = series.Labels;
                for (int p = 0; p < points.Length; p++)
                    Marker(points[p].X, points[p].Y, color, labels.Length > p ? labels[p] : null, index, IsSubjectMeans(series));
                Marker(legendX + 8, legendY, color, null, index, IsSubjectMeans(series));
            }
            Label(legendX + 23, legendY + 4, regression ? Shorten(PlainXmlText(series.Name), 33) : series.Name, "start");
        }
        if (note.Length > 0) Label((left + right) / 2, height - 12, Shorten(note, 68));
        svg.Append("</svg>");
        return new(artifact.Id, artifact.Caption, description, svg.ToString(), width, height)
        {
            Scatter = plot.Key == "lin-concordance" || plot.Logarithmic ? null : new(plot.XAxisTitle, plot.YAxisTitle,
                plot.XMinimum, plot.XMaximum, plot.YMinimum, plot.YMaximum, plot.Series
                    .Select(series => new NativeWorksheetSeries(series.Name, series.XValues, series.YValues,
                        "#" + series.Color.ToString("X6", CultureInfo.InvariantCulture), series.Connect, series.Markers, series.Dashed)
                    { Plus = IsSubjectMeans(series) })
                    .ToArray()) { XMajor = plot.XMajorUnit, YMajor = plot.YMajorUnit }
        };

        void Marker(double x, double y, string color, string? label, int index, bool subjectMean)
        {
            if (subjectMean)
            {
                svg.Append("<g>");
                if (label is not null) svg.Append("<title>").Append(Escape(PlainXmlText(label))).Append("</title>");
                Line(x - 4, y, x + 4, y, color);
                Line(x, y - 4, x, y + 4, color);
                svg.Append("</g>");
                return;
            }
            var tag = !regression || index % 3 == 0 ? "circle" : index % 3 == 1 ? "rect" : "polygon";
            if (tag == "circle") svg.Append(CultureInfo.InvariantCulture, $"<circle cx=\"{x:R}\" cy=\"{y:R}\" r=\"3\" fill=\"{color}\"");
            else if (tag == "rect") svg.Append(CultureInfo.InvariantCulture, $"<rect x=\"{x - 3:R}\" y=\"{y - 3:R}\" width=\"6\" height=\"6\" fill=\"{color}\"");
            else svg.Append(CultureInfo.InvariantCulture, $"<polygon points=\"{x:R},{y - 4:R} {x + 4:R},{y + 3:R} {x - 4:R},{y + 3:R}\" fill=\"{color}\"");
            if (label is null) svg.Append("/>");
            else svg.Append("><title>").Append(Escape(Shorten(PlainXmlText(label), 144))).Append("</title></").Append(tag).Append('>');
        }
    }

    private static bool IsSubjectMeans(StatisticalPlotSeries series) =>
        series.Name == "Subject means" && series.Markers && !series.Connect;

    private static string PlainXmlText(string value) => string.Concat(value.EnumerateRunes()
        .Where(rune => rune.Value >= 32 && rune.Value is not (0xfffe or 0xffff)).Select(rune => rune.ToString()));

    private static string Shorten(string text, int limit)
    {
        if (text.Length <= limit) return text;
        var starts = StringInfo.ParseCombiningCharacters(text);
        return starts.Length > limit ? text[..starts[limit - 1]] + "…" : text;
    }

    private static (string Min, string Max) AxisLabels(double minimum, double maximum, bool adaptive)
    {
        if (adaptive)
        {
            if (minimum == 0) minimum = 0;
            if (maximum == 0) maximum = 0;
        }
        var format = "G6";
        var min = minimum.ToString(format, CultureInfo.InvariantCulture);
        var max = maximum.ToString(format, CultureInfo.InvariantCulture);
        for (var precision = 7; adaptive && min == max && precision <= 17; precision++)
        {
            format = "G" + precision.ToString(CultureInfo.InvariantCulture);
            min = minimum.ToString(format, CultureInfo.InvariantCulture);
            max = maximum.ToString(format, CultureInfo.InvariantCulture);
        }
        return (min, max);
    }

    private static double Position(double value, double minimum, double maximum)
    {
        var span = maximum - minimum;
        if (double.IsFinite(span)) return (value - minimum) / span;
        return (value / 2 - minimum / 2) / (maximum / 2 - minimum / 2);
    }
    private static string Escape(string value) => SecurityElement.Escape(value) ?? "";
}
