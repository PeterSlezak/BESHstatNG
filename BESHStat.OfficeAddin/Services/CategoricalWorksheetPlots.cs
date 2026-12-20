using System.Globalization;
using System.Security;
using System.Text;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class CategoricalWorksheetPlots
{
    internal static readonly IReadOnlyList<string> OrdinalKeys =
        ["ordinal.tau-b", "ordinal.tau-c", "ordinal.gamma", "ordinal.somers"];
    public static IReadOnlyList<WorksheetPlot> Place(IEnumerable<OutputPlotArtifact> artifacts, OfficeOutputPlan tables)
    {
        var previews = artifacts.Select(Preview).OfType<BlockedPlotPreview>().ToArray();
        var ordinalSet = previews.Select(plot => plot.ArtifactId).SequenceEqual(OrdinalKeys.Select(key => "plot-" + key));
        return BlockedWorksheetPlots.PlacePreviews(previews, tables, ordinalSet ? 4 : BlockedWorksheetPlots.MaximumPlots);
    }

    public static BlockedPlotPreview? Preview(OutputPlotArtifact artifact)
    {
        if (artifact.Data?.ScatterGeometry is not { Available: true } plot) return null;
        if (plot.Key is not ("odds-ratio" or "risk-ratio") && !OrdinalKeys.Contains(plot.Key)) return null;

        const int width = 720;
        var height = plot.YMaximum - plot.YMinimum > 1 ? 300 : 230;
        const double left = 64, right = 688, top = 54;
        var bottom = height - 58d;
        var minimum = plot.Logarithmic ? Math.Log10(plot.XMinimum) : plot.XMinimum;
        var maximum = plot.Logarithmic ? Math.Log10(plot.XMaximum) : plot.XMaximum;
        var scale = Math.Max(Math.Abs(minimum), Math.Abs(maximum));
        if (!(maximum > minimum) || !(scale > 0) || !double.IsFinite(scale)) return null;
        var extent = maximum / scale - minimum / scale;
        if (!(extent > 0)) return null;

        double X(double value)
        {
            var transformed = plot.Logarithmic ? Math.Log10(value) : value;
            return left + (right - left) * ((transformed / scale - minimum / scale) / extent);
        }
        double Y(double value) => bottom - (bottom - top) * ((value - plot.YMinimum) / (plot.YMaximum - plot.YMinimum));

        var svg = new StringBuilder().Append(CultureInfo.InvariantCulture,
            $"<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 {width} {height}\"><title>{Escape(artifact.Caption)}</title><rect x=\"0\" y=\"0\" width=\"{width}\" height=\"{height}\" fill=\"#ffffff\"/>");
        void WriteLine(double x1, double y1, double x2, double y2, string color, bool dashed = false) =>
            svg.Append(CultureInfo.InvariantCulture,
                $"<line x1=\"{x1:R}\" y1=\"{y1:R}\" x2=\"{x2:R}\" y2=\"{y2:R}\" stroke=\"{color}\"{(dashed ? " stroke-dasharray=\"4 3\"" : "")}/>");
        void WriteText(double x, double y, string value, string anchor = "middle") =>
            svg.Append(CultureInfo.InvariantCulture,
                $"<text x=\"{x:R}\" y=\"{y:R}\" font-family=\"sans-serif\" font-size=\"13\" text-anchor=\"{anchor}\" fill=\"#172b41\">{Escape(value)}</text>");
        WriteText(left, 23, ArtifactAxisLabel(artifact, plot), "start");
        WriteLine(left, bottom, right, bottom, "#52647a");
        WriteText(left, bottom + 21, Format(plot.XMinimum));
        WriteText(right, bottom + 21, Format(plot.XMaximum));
        var nullValue = plot.Logarithmic ? 1d : 0d;
        if (nullValue > plot.XMinimum && nullValue < plot.XMaximum)
            WriteText(X(nullValue), bottom + 21, Format(nullValue));
        WriteText((left + right) / 2, bottom + 43, plot.Logarithmic ? "Ratio (log₁₀ scale)" : "Association coefficient");

        foreach (var series in plot.Series)
        {
            var xValues = series.XValues;
            var points = xValues.Zip(series.YValues, (x, y) => (X: X(x), Y: Y(y))).ToArray();
            if (points.Any(p => !double.IsFinite(p.X) || !double.IsFinite(p.Y))) return null;
            var color = "#" + series.Color.ToString("X6", CultureInfo.InvariantCulture);
            if (series.Connect)
                for (int i = 1; i < points.Length; i++)
                    WriteLine(points[i - 1].X, points[i - 1].Y, points[i].X, points[i].Y, color, series.Dashed);
            if (series.Markers)
            {
                for (int i = 0; i < points.Length; i++)
                {
                    var point = points[i];
                    svg.Append(CultureInfo.InvariantCulture,
                        $"<circle cx=\"{point.X:R}\" cy=\"{point.Y:R}\" r=\"4\" fill=\"{color}\"><title>{Escape(series.Name)}: {Format(xValues[i])}</title></circle>");
                }
                if (plot.Logarithmic)
                    WriteText(left, points[0].Y - 15, series.Name, "start");
            }
        }
        svg.Append("</svg>");
        var description = string.IsNullOrWhiteSpace(artifact.Description) ? plot.Title : artifact.Description;
        return new(artifact.Id, artifact.Caption, description, svg.ToString(), width, height)
        {
            Scatter = plot.Logarithmic ? null : new(plot.XAxisTitle, plot.YAxisTitle, plot.XMinimum, plot.XMaximum,
                plot.YMinimum, plot.YMaximum, plot.Series
                    .Select(series => new NativeWorksheetSeries(series.Name, series.XValues, series.YValues,
                        "#" + series.Color.ToString("X6", CultureInfo.InvariantCulture), series.Connect, series.Markers, series.Dashed))
                    .ToArray()) { HideY = true, XMajor = plot.XMajorUnit, YMajor = plot.YMajorUnit }
        };
    }

    private static string ArtifactAxisLabel(OutputPlotArtifact artifact, StatisticalPlotSpec plot) =>
        (artifact.Caption.Split(" / ", 2)[0] is { Length: > 0 } caption ? caption : plot.XAxisTitle) + " · confidence interval";

    private static string Format(double value) => value.ToString("G6", CultureInfo.InvariantCulture);
    private static string Escape(string value) => SecurityElement.Escape(value) ?? "";
}
