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
        if (artifact.Data is not { Kind: "agreement-scatter", ScatterGeometry: { Available: true, Key: "passing-bablok-fit" } plot })
            return null;

        const int width = 720, height = 432, left = 88, right = 688, top = 38, bottom = 326;
        var xScale = Math.Max(Math.Abs(plot.XMinimum), Math.Abs(plot.XMaximum));
        var yScale = Math.Max(Math.Abs(plot.YMinimum), Math.Abs(plot.YMaximum));
        var xMinimum = plot.XMinimum / xScale;
        var yMinimum = plot.YMinimum / yScale;
        var xSpan = plot.XMaximum / xScale - xMinimum;
        var ySpan = plot.YMaximum / yScale - yMinimum;
        if (!(xSpan > 0) || !(ySpan > 0) || !double.IsFinite(xSpan) || !double.IsFinite(ySpan)) return null;

        double X(double value) => left + (right - left) * ((value / xScale - xMinimum) / xSpan);
        double Y(double value) => bottom - (bottom - top) * ((value / yScale - yMinimum) / ySpan);
        var svg = new StringBuilder().Append(CultureInfo.InvariantCulture,
            $"<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 {width} {height}\"><title>{Escape(artifact.Caption)}</title><rect x=\"0\" y=\"0\" width=\"{width}\" height=\"{height}\" fill=\"#ffffff\"/>");
        void Line(double x1, double y1, double x2, double y2, string color, bool dashed = false) =>
            svg.Append(CultureInfo.InvariantCulture,
                $"<line x1=\"{x1:R}\" y1=\"{y1:R}\" x2=\"{x2:R}\" y2=\"{y2:R}\" stroke=\"{color}\"{(dashed ? " stroke-dasharray=\"5 4\"" : "")}/>");
        void Label(double x, double y, string value, string anchor = "middle", bool vertical = false) =>
            svg.Append(CultureInfo.InvariantCulture,
                $"<text x=\"{x:R}\" y=\"{y:R}\" font-family=\"sans-serif\" font-size=\"13\" text-anchor=\"{anchor}\" fill=\"#172b41\"{(vertical ? " transform=\"rotate(-90 19 182)\"" : "")}>{Escape(value)}</text>");
        Line(left, bottom, right, bottom, "#52647a");
        Line(left, top, left, bottom, "#52647a");
        Label(left, bottom + 20, Format(plot.XMinimum));
        Label(right, bottom + 20, Format(plot.XMaximum));
        Label(left - 8, top + 5, Format(plot.YMaximum), "end");
        Label(left - 8, bottom + 5, Format(plot.YMinimum), "end");
        Label((left + right) / 2, bottom + 44, plot.XAxisTitle);
        Label(19, 182, plot.YAxisTitle, vertical: true);

        var legendX = left;
        foreach (var series in plot.Series)
        {
            var points = series.XValues.Zip(series.YValues, (x, y) => (X: X(x), Y: Y(y))).ToArray();
            if (points.Any(point => !double.IsFinite(point.X) || !double.IsFinite(point.Y))) return null;
            var color = "#" + series.Color.ToString("X6", CultureInfo.InvariantCulture);
            if (series.Connect)
            {
                for (var index = 1; index < points.Length; index++)
                    Line(points[index - 1].X, points[index - 1].Y, points[index].X, points[index].Y, color, series.Dashed);
                Line(legendX, bottom + 67, legendX + 16, bottom + 67, color, series.Dashed);
            }
            if (series.Markers)
            {
                foreach (var point in points)
                    Circle(point.X, point.Y, color);
                Circle(legendX + 8, bottom + 67, color);
            }
            Label(legendX + 23, bottom + 71, series.Name, "start");
            legendX += 170;
        }
        svg.Append("</svg>");
        var description = string.IsNullOrWhiteSpace(artifact.Description) ? plot.Title : artifact.Description;
        return new(artifact.Id, artifact.Caption, description, svg.ToString(), width, height);

        void Circle(double x, double y, string color) => svg.Append(CultureInfo.InvariantCulture,
            $"<circle cx=\"{x:R}\" cy=\"{y:R}\" r=\"3\" fill=\"{color}\"/>");
    }

    private static string Format(double value) => value.ToString("G6", CultureInfo.InvariantCulture);
    private static string Escape(string value) => SecurityElement.Escape(value) ?? "";
}
