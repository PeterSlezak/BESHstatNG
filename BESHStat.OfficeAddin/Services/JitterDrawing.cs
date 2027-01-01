using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class JitterDrawing
{
    private const int Font = 12, TitleFont = 17, LineHeight = 19, TitleLineHeight = 24;
    private const double Margin = 12, Gap = 6, Stroke = .85;
    private const string Ink = "#242424", Grid = "#dddddd";

    private sealed record Label(string Text, int FontSize, double Width)
    {
        internal double Descent => FontSize * .28;
        internal double CenterBaseline => FontSize * .36;
    }

    private sealed record Placed(Label Label, double Left, double Baseline, string Role, double? CenterX = null)
    {
        internal static Placed Centered(Label label, double x, double baseline, string role) =>
            new(label, x - label.Width / 2, baseline, role, x);

        internal double Right => Left + Label.Width;
        internal double Top => Baseline - Label.FontSize;
        internal double Bottom => Baseline + Label.Descent;
    }

    private sealed record Key(Label Label, double Left, int Row, int Color);
    private sealed record Tick(double Value, Label Label);

    internal static GraphicsScene? Draw(ChartDescription chart, JitterGraphicsStyle style, ChartViewport size, CancellationToken token)
    {
        var (width, height) = size;
        var radius = style.MarkerSize / ChartViewport.PointsPerPixel / 2;
        var halo = radius + Stroke / 2;
        var culture = JitterGraphics.Culture(style.Slovak ? "sk" : "en");
        var measurement = style.Horizontal ? chart.XAxis : chart.YAxis;
        var minimum = measurement.Minimum!.Value;
        var maximum = measurement.Maximum!.Value;
        var span = maximum - minimum;
        if (chart.Series.Count == 0 || !double.IsFinite(span) || span <= 0) return null;

        var title = PortableChartLabelText.Measure(chart.Title, TitleFont, TitleLineHeight, token, width - 2 * (int)Margin);
        var heading = title.Lines.Select((line, i) =>
        {
            var label = Measure(line.Trim(), TitleFont, token);
            return Placed.Centered(label, width / 2, Margin + TitleFont + i * TitleLineHeight, "plot-title");
        }).ToArray();
        if (heading.Length == 0) return null;
        var scaleTitle = Measure(measurement.Title, Font, token);
        var names = chart.Series.Select(series => Measure(series.Name, Font, token)).ToArray();
        var ids = Enumerable.Range(1, names.Length).Select(i => Measure(i.ToString(CultureInfo.InvariantCulture), Font, token)).ToArray();
        var legend = PlaceKeys(chart, width, token);

        foreach (var keyed in new[] { false, true })
        {
            if (keyed && legend is null) continue;
            var captions = keyed ? ids : names;
            var keys = keyed ? legend! : [];
            for (int divisions = 4; divisions >= 1; divisions--)
            {
                token.ThrowIfCancellationRequested();
                var ticks = Ticks(minimum, maximum, divisions, culture, token);
                if (ticks is null) continue;
                if (Fit(ticks, captions, keys) is { } scene) return scene;
            }
        }
        return null;

        GraphicsScene? Fit(Tick[] ticks, Label[] captions, Key[] keys)
        {
            var keyHeight = keys.Length == 0 ? 0 : Gap + (keys[^1].Row + 1) * LineHeight;
            var left = Margin + (style.Horizontal ? captions.Max(label => label.Width) : ticks.Max(tick => tick.Label.Width)) + Gap;
            var right = width - Margin;
            var top = heading[^1].Bottom + Gap;
            var bottom = height - Margin - keyHeight - LineHeight - Gap;
            if (style.Horizontal)
            {
                left = Math.Max(left, Margin + ticks[0].Label.Width / 2);
                right -= ticks[^1].Label.Width / 2;
                bottom -= LineHeight;
            }
            else
                top += LineHeight + Gap;
            var innerWidth = right - left - 2 * halo;
            var innerHeight = bottom - top - 2 * halo;
            if (innerWidth < 64 || innerHeight < 48) return null;

            // Leave room inside the axes for the full outline of a marker on either end of the data domain.
            double MeasurePosition(double value) => (value - minimum) / span;
            double GroupPosition(double value) => (value - .5) / captions.Length;
            double X(double fraction) => left + halo + fraction * innerWidth;
            double Y(double fraction) => bottom - halo - fraction * innerHeight;
            var labels = new List<Placed>(heading);
            foreach (var tick in ticks)
            {
                var f = MeasurePosition(tick.Value);
                labels.Add(style.Horizontal
                    ? Placed.Centered(tick.Label, X(f), bottom + Gap + Font, "measurement-tick")
                    : new(tick.Label, left - Gap - tick.Label.Width, Y(f) + tick.Label.CenterBaseline, "measurement-tick"));
            }
            for (var index = 0; index < captions.Length; index++)
            {
                var label = captions[index];
                var f = GroupPosition(index + 1);
                labels.Add(style.Horizontal
                    ? new(label, left - Gap - label.Width, Y(f) + label.CenterBaseline, "group-label")
                    : Placed.Centered(label, X(f), bottom + Gap + Font, "group-label"));
            }
            labels.Add(style.Horizontal
                ? Placed.Centered(scaleTitle, (left + right) / 2, bottom + Gap + LineHeight + Font, "measurement-title")
                : new(scaleTitle, Margin, heading[^1].Bottom + Gap + Font, "measurement-title"));
            foreach (var key in keys)
                labels.Add(new(key.Label, key.Left + 14, height - Margin - key.Label.Descent - (keys[^1].Row - key.Row) * LineHeight, "group-key"));
            // Check the final label boxes after reserving the key and both scale bands. These clearances
            // also catch runs of short numeric IDs that become crowded after the key takes space.
            if (!LabelsFit(labels, width, height)) return null;

            var marks = new List<GraphicsMark>(labels.Select(text => new GraphicsMark("text",
                [text.CenterX ?? text.Left, text.Baseline], text.Label.Text, Fill: Ink, Size: text.Label.FontSize, Role: text.Role)
                { CenterText = text.CenterX is not null }));
            void Line(double x1, double y1, double x2, double y2, string color, string role) =>
                marks.Add(new("line", [x1, y1, x2, y2], Stroke: color, Role: role));
            foreach (var tick in ticks)
            {
                var f = MeasurePosition(tick.Value);
                if (style.Horizontal)
                {
                    var x = X(f);
                    if (style.Grid) Line(x, top, x, bottom, Grid, "measurement-grid");
                    Line(x, bottom, x, bottom + 4, Ink, "measurement-tick-mark");
                }
                else
                {
                    var y = Y(f);
                    if (style.Grid) Line(left, y, right, y, Grid, "measurement-grid");
                    Line(left - 4, y, left, y, Ink, "measurement-tick-mark");
                }
            }
            Line(left, bottom, right, bottom, Ink, "x-axis");
            Line(left, bottom, left, top, Ink, "y-axis");
            foreach (var series in chart.Series)
            foreach (var point in series.Points)
            {
                token.ThrowIfCancellationRequested();
                var x = X(style.Horizontal ? MeasurePosition(point.X!.Value) : GroupPosition(point.X!.Value));
                var y = Y(style.Horizontal ? GroupPosition(point.Y!.Value) : MeasurePosition(point.Y!.Value));
                marks.Add(new("circle", [x, y, radius], Stroke: Ink, Fill: $"#{series.Color:X6}", Size: Stroke,
                    Row: point.SourceRow ?? 0, Role: "observation"));
            }
            foreach (var key in keys)
            {
                var baseline = height - Margin - key.Label.Descent - (keys[^1].Row - key.Row) * LineHeight;
                marks.Add(new("circle", [key.Left + 4, baseline - 4, 3], Stroke: Ink,
                    Fill: $"#{key.Color:X6}", Size: Stroke, Role: "legend-key"));
            }
            return new(width, height, marks.ToArray());
        }
    }

    private static Label Measure(string text, int font, CancellationToken token) =>
        new(text, font, PortableChartLabelText.Measure(text, font, LineHeight, token, int.MaxValue).Width);

    private static Key[]? PlaceKeys(ChartDescription chart, double width, CancellationToken token)
    {
        var result = new List<Key>(chart.Series.Count);
        var left = Margin;
        var row = 0;
        for (var index = 0; index < chart.Series.Count; index++)
        {
            var label = Measure(chart.Legend[index].Text, Font, token);
            var extent = label.Width + 14;
            if (extent > width - 2 * Margin) return null;
            if (left + extent > width - Margin)
            {
                row++;
                left = Margin;
            }
            result.Add(new(label, left, row, chart.Series[index].Color!.Value));
            left += extent + 14;
        }
        return result.ToArray();
    }

    private static bool LabelsFit(IReadOnlyList<Placed> labels, double width, double height)
    {
        const double clearance = 2;
        for (var i = 0; i < labels.Count; i++)
        {
            var a = labels[i];
            if (a.Left < Margin || a.Right > width - Margin + 1e-9 ||
                a.Top < Margin - 1e-9 || a.Bottom > height - Margin + 1e-9 || a.Label.Text.Length > 256)
                return false;
            for (var j = 0; j < i; j++)
            {
                var b = labels[j];
                if (a.Left < b.Right + clearance && b.Left < a.Right + clearance &&
                    a.Top < b.Bottom + clearance && b.Top < a.Bottom + clearance)
                    return false;
            }
        }
        return true;
    }

    private static Tick[]? Ticks(double minimum, double maximum, int divisions, CultureInfo culture, CancellationToken token)
    {
        var span = maximum - minimum;
        var values = new List<double>(divisions + 1) { minimum };
        for (var i = 1; i < divisions; i++)
        {
            var value = minimum + span * (i / (double)divisions);
            if (value > values[^1] && value < maximum) values.Add(value);
        }
        values.Add(maximum);
        var magnitude = Math.Max(Math.Abs(minimum), Math.Abs(maximum));
        var tolerance = span * 1e-8;
        var labels = new string[values.Count];
        if (magnitude is >= 1e-4 and < 1e10 && Format("F", 15) || Format("E", 16))
            return values.Select((value, i) => new Tick(value, Measure(labels[i], Font, token))).ToArray();
        return null;

        bool Format(string kind, int limit)
        {
            for (var precision = 0; precision <= limit; precision++)
            {
                var format = kind + precision.ToString(CultureInfo.InvariantCulture);
                var previous = double.NegativeInfinity;
                var count = 0;
                foreach (var value in values)
                {
                    var text = (value == 0 ? 0 : value).ToString(format, culture);
                    if (!double.TryParse(text, NumberStyles.Float, culture, out var decoded) || !double.IsFinite(decoded) ||
                        decoded <= previous || Math.Abs(decoded - value) > tolerance) break;
                    labels[count++] = decoded == 0 ? 0d.ToString(format, culture) : text;
                    previous = decoded;
                }
                if (count == values.Count) return true;
            }
            return false;
        }
    }
}
