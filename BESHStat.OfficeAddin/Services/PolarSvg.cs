using System.Globalization;
using System.Text;
using System.Xml.Linq;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class PolarSvg
{
    internal static readonly ChartViewport DefaultSize = new(560, 560);
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private static readonly string[] Colors =
        ["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd", "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22", "#17becf"];
    private const int Font = 12, LineHeight = 16, Pad = 8, AxisGap = 9;
    private const string Ink = "#505050";

    internal static bool IsPolar(OutputPlotArtifact plot) => plot.ReferenceKey == PolarWorksheetApplication.PlotKey;

    internal static BlockedPlotPreview? Preview(OutputPlotArtifact plot, PolarDraft? draft, OfficeStrings? strings,
        ChartViewport? viewport, CancellationToken token, out string? notice)
    {
        notice = "PolarDrawingCapacity";
        if (plot.Data?.Polar is not { } drawing) return null;
        var size = viewport ?? DefaultSize;
        var caption = strings?["PolarMenu"] ?? plot.Caption;
        var title = string.IsNullOrWhiteSpace(draft?.Title) ? caption : draft.Title.Trim();
        notice = "PolarDrawingFit";
        try
        {
            var legend = draft?.ShowLegend != false && drawing.Groups[0].Name.Length != 0;
            var preview = Draw(drawing, plot, size, title, legend, token);
            if (preview is not null) notice = null;
            return preview;
        }
        catch (ArgumentException) { return null; }
        catch (System.Xml.XmlException) { return null; }
    }

    private static BlockedPlotPreview? Draw(PolarDrawing drawing, OutputPlotArtifact plot, ChartViewport size,
        string title, bool showLegend, CancellationToken token)
    {
        var titleBlock = PortableChartLabelText.Measure(title, 16, 20, token, size.Width - 2 * Pad);
        if (titleBlock.Height > 40 || titleBlock.Width > size.Width - 2 * Pad) return null;
        var legendTextWidth = Math.Min(135, size.Width / 4);
        var legend = showLegend
            ? drawing.Groups.Select(g => PortableChartLabelText.Measure(g.Name, Font, LineHeight, token, legendTextWidth)).ToArray()
            : [];
        var legendWidth = legend.Length == 0 ? 0 : legend.Max(g => g.Width) + 32;
        var legendHeight = legend.Sum(g => g.Height + 4);
        var titleBottom = titleBlock.Height + 2 * Pad;
        if (legendHeight > size.Height - titleBottom - Pad ||
            legend.Any(block => block.Height > 3 * LineHeight || block.Width > legendTextWidth)) return null;
        var angle = drawing.Angular.Select(label => Measure(label.Text, token)).ToArray();
        var radial = drawing.Radial.Select(label => Measure(label.Text, token)).ToArray();
        if (angle.Concat(radial).Any(block => block.Lines.Count != 1)) return null;

        var sideMargin = Math.Max(angle.Max(block => block.Width) + AxisGap, radial.Max(block => block.Width) / 2 + AxisGap);
        var plotRight = size.Width - Pad - legendWidth;
        var verticalMargin = AxisGap + LineHeight;
        var plotTop = titleBottom + verticalMargin;
        var square = PolarMeasuredLayoutCore.PolarSquare(
            plotRight - Pad - 2 * sideMargin, size.Height - Pad - verticalMargin - plotTop,
            Pad + sideMargin, plotTop);
        var labelExtent = Math.Max(1, drawing.Angular.Max(label =>
            Math.Max(Math.Abs(label.Position.X), Math.Abs(label.Position.Y))));
        var scale = square.Side / (2 * labelExtent);
        if (scale < 44) return null;
        var cx = square.Left + square.Side / 2;
        var cy = square.Top + square.Side / 2;
        Screen Position(PolarDrawingPoint p) => new(cx + scale * p.X, cy - scale * p.Y);

        var root = new XElement(Svg + "svg", A("viewBox", $"0 0 {size.Width} {size.Height}"), A("role", "img"),
            new XElement(Svg + "title", title), new XElement(Svg + "desc", plot.Description),
            new XElement(Svg + "rect", A("x", 0), A("y", 0), A("width", size.Width), A("height", size.Height), A("fill", "#ffffff")));
        var ringLayer = new XElement(Svg + "g", A("data-role", "polar-rings"));
        foreach (var ring in drawing.Rings)
            ringLayer.Add(Circle(new(cx, cy), ring * scale, "none", "#dcdcdc", 1));
        var spokeLayer = new XElement(Svg + "g", A("data-role", "polar-spokes"));
        foreach (var spoke in drawing.Spokes)
            spokeLayer.Add(Line(new(cx, cy), Position(spoke), "#bebebe", 1));
        root.Add(ringLayer, spokeLayer);

        var lines = new XElement(Svg + "g", A("data-role", "polar-lines"));
        var marks = new XElement(Svg + "g", A("data-role", "polar-observations"));
        for (var index = 0; index < drawing.Groups.Length; index++)
        {
            var group = drawing.Groups[index];
            var color = Colors[index % Colors.Length];
            foreach (var path in group.Paths)
            {
                var data = new StringBuilder();
                foreach (var point in path)
                {
                    token.ThrowIfCancellationRequested();
                    var p = Position(point);
                    if (data.Length > 0) data.Append(" L ");
                    else data.Append("M ");
                    data.Append(N(p.X)).Append(' ').Append(N(p.Y));
                }
                lines.Add(new XElement(Svg + "path", A("d", data), A("fill", "none"), A("stroke", color),
                    A("stroke-width", 2), A("data-id", index)));
            }
            for (var i = 0; i < group.Markers.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                var mark = new XElement(Svg + "g", A("data-source", group.Rows[i]), A("data-id", index));
                AddMarker(mark, Position(group.Markers[i]), color, index);
                marks.Add(mark);
            }
        }
        root.Add(lines, marks);

        var boxes = new List<(double X, double Y, double Width, int Height)>();
        var angleLayer = new XElement(Svg + "g", A("data-role", "polar-angle-labels"));
        for (var i = 0; i < angle.Length; i++)
        {
            var (point, direction) = (Position(drawing.Angular[i].Position), drawing.Spokes[i]);
            var label = angle[i];
            var x = point.X + (direction.X > .15 ? 3 : direction.X < -.15 ? -label.Width - 3 : -label.Width / 2);
            var y = point.Y + (direction.Y > .5 ? -label.Height : direction.Y < -.5 ? 2 : -label.Height / 2d);
            if (!AddLabel(angleLayer, label, x, y)) return null;
        }
        var radialLayer = new XElement(Svg + "g", A("data-role", "polar-radius-labels"));
        var zero = drawing.Spokes[0];
        for (var i = 0; i < radial.Length; i++)
        {
            var point = Position(drawing.Radial[i].Position);
            var label = radial[i];
            var x = point.X - (Math.Abs(zero.X) > .5 ? label.Width / 2 : zero.Y > 0 ? label.Width + 5 : -5);
            var y = point.Y + (zero.X > .5 ? -label.Height - 3 : zero.X < -.5 ? 3 : -label.Height / 2d);
            if (!AddLabel(radialLayer, label, x, y)) return null;
        }
        root.Add(angleLayer, radialLayer);
        AddText(root, titleBlock, (size.Width - titleBlock.Width) / 2, Pad, 16, true);

        if (legend.Length > 0)
        {
            var legendLayer = new XElement(Svg + "g", A("data-role", "polar-legend"));
            var top = titleBottom + (size.Height - titleBottom - Pad - legendHeight) / 2d;
            for (var i = 0; i < legend.Length; i++)
            {
                var item = new XElement(Svg + "g", A("data-id", i));
                AddMarker(item, new(plotRight + 10, top + LineHeight / 2d), Colors[i % Colors.Length], i);
                AddText(item, legend[i], plotRight + 21, top, Font);
                legendLayer.Add(item);
                top += legend[i].Height + 4;
            }
            root.Add(legendLayer);
        }
        var markup = root.ToString(SaveOptions.DisableFormatting);
        return markup.Length > 1_000_000 ? null : new(plot.Id, title, plot.Description, markup, size.Width, size.Height);

        bool AddLabel(XElement layer, PortableChartLabelText.Block label, double x, double y)
        {
            token.ThrowIfCancellationRequested();
            if (x < Pad || x + label.Width > plotRight || y < titleBottom || y + label.Height > size.Height - Pad ||
                boxes.Any(b => x < b.X + b.Width + 1 && x + label.Width + 1 > b.X &&
                    y < b.Y + b.Height + 1 && y + label.Height + 1 > b.Y))
                return false;
            boxes.Add((x, y, label.Width, label.Height));
            AddText(layer, label, x, y, Font);
            return true;
        }
    }

    private static PortableChartLabelText.Block Measure(string text, CancellationToken token) =>
        PortableChartLabelText.Measure(text, Font, LineHeight, token, 180);

    private static void AddText(XElement parent, PortableChartLabelText.Block block, double x, double top, int font, bool bold = false)
    {
        foreach (var line in block.Lines)
        {
            parent.Add(new XElement(Svg + "text", A("x", N(x)), A("y", N(top + font)), A("font-size", font),
                A("font-family", "Arial"), A("font-weight", bold ? "bold" : "normal"),
                A("fill", Ink), new XAttribute(XNamespace.Xml + "space", "preserve"), line));
            top += block.LineSize;
        }
    }

    private static void AddMarker(XElement parent, Screen center, string color, int index)
    {
        const double r = 4;
        var (x, y) = center;
        Screen At(double dx, double dy) => new(x + dx, y + dy);
        void Stroke(double x1, double y1, double x2, double y2) =>
            parent.Add(Line(At(x1, y1), At(x2, y2), color, 1.5));
        void Polygon(params Screen[] points) => parent.Add(new XElement(Svg + "polygon",
            A("points", string.Join(" ", points.Select(p => $"{N(p.X)},{N(p.Y)}"))), A("fill", color)));
        switch (index % 8)
        {
            case 0: parent.Add(Circle(center, r, color, "none", 0)); break;
            case 1: parent.Add(new XElement(Svg + "rect", A("x", N(x - r)), A("y", N(y - r)),
                A("width", 2 * r), A("height", 2 * r), A("fill", color))); break;
            case 2: Polygon(At(0, -r), At(r, r), At(-r, r)); break;
            case 3: Polygon(At(0, -r), At(r, 0), At(0, r), At(-r, 0)); break;
            case 4: Stroke(-r, -r, r, r); Stroke(-r, r, r, -r); break;
            case 5: Stroke(-r, 0, r, 0); Stroke(0, -r, 0, r); break;
            case 6: Stroke(-r, -r, r, r); Stroke(-r, r, r, -r); Stroke(0, -r, 0, r); break;
            case 7: Stroke(-r, 0, r, 0); break;
        }
    }

    private static XElement Circle(Screen center, double radius, string fill, string stroke, double weight) =>
        new(Svg + "circle", A("cx", N(center.X)), A("cy", N(center.Y)), A("r", N(radius)),
            A("fill", fill), A("stroke", stroke), A("stroke-width", N(weight)));

    private static XElement Line(Screen start, Screen end, string color, double weight) =>
        new(Svg + "line", A("x1", N(start.X)), A("y1", N(start.Y)), A("x2", N(end.X)), A("y2", N(end.Y)),
            A("stroke", color), A("stroke-width", N(weight)));

    private static XAttribute A(string key, object value) => new(key, value);
    private static string N(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    private readonly record struct Screen(double X, double Y);
}
