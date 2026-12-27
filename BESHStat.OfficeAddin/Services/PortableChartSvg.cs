using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class PortableChartSvg
{
    internal const int MaximumPoints = 5000;
    internal static int PointLimit(ChartDescription chart) => chart.ReferenceKey == "violin-plot"
        ? ChartDocument.MaximumPreparedViolinPoints : MaximumPoints;
    internal static int CategoryLimit(ChartDescription chart) => chart.ReferenceKey == "violin-plot"
        ? ChartDocument.MaximumPreparedViolinGroups : 24;
    internal static int MaximumSeries(ChartDescription chart) => chart.ReferenceKey == "violin-plot"
        ? ChartDocument.MaximumPreparedViolinSeries : chart.XAxis?.Scale == ChartScale.GroupPositions ? 160 : 24;
    private const int Width = 780, Left = 108, Right = 744, Top = 45, Bottom = 335;
    private const string Ink = "#172b41", Grid = "#dce3eb";
    private const int CdfLabelFont = 14, CdfLabelLine = 17, CdfLabelPadding = 4;

    internal static BlockedPlotPreview? Render(ChartDescription chart, CdfWorksheetAppearance? appearance = null)
    {
        if (chart.Availability != ChartAvailability.Available || chart.Series.Count > MaximumSeries(chart) ||
            chart.Series.Sum(series => series.Points.Count) > PointLimit(chart) || chart.XAxis.Categories.Count > CategoryLimit(chart) ||
            chart.Annotations.Count > 4 || chart.Legend.Count > 24) return null;

        var category = chart.XAxis.Scale == ChartScale.Categories;
        var grouped = chart.XAxis.Scale == ChartScale.GroupPositions;
        var horizontal = chart.Series.Any(series => series.Role == ChartSeriesRole.HorizontalHistogram);
        var mirrored = horizontal || chart.Series.Any(series => series.Role == ChartSeriesRole.MirroredHistogram);
        var bins = chart.Series.Where(series => series.Connection == ChartConnection.HistogramBins).ToArray();
        var columnSeries = chart.Series.Where(series => series.Connection == ChartConnection.CategoryColumns).ToArray();
        var positions = chart.XAxis.Categories.Select((item, index) => (item.Key, Index: (double)index))
            .ToDictionary(item => item.Key, item => item.Index, StringComparer.Ordinal);
        double OriginalX(ChartPoint point) => category ? positions[point.CategoryKey] : point.X!.Value;
        var points = chart.Series.SelectMany(series => series.Points).ToArray();
        if (points.Length == 0) return null;
        var yValues = points.SelectMany(p => new[] { p.Y, p.Lower, p.Upper }).OfType<double>();
        var y = AxisProjection.Create(chart.YAxis, yValues, horizontal ? Left : Bottom, horizontal ? Right : Top);
        var x = category
            ? new AxisProjection(-.5, positions.Count - .5, Left, Right, chart.XAxis.Order, false)
            : AxisProjection.Create(chart.XAxis, points.Select(OriginalX), horizontal ? Bottom : Left, horizontal ? Top : Right);
        var xTicks = category ? positions.Values.ToArray()
            : grouped ? Enumerable.Range(1, positions.Count).Select(i => (double)i).ToArray()
            : x?.Ticks(chart.XAxis.MajorUnit);
        // The histogram's negative vertical space is for the Tukey strip, not frequencies.
        var hasTukeyStrip = chart.ReferenceKey == "histogram" && bins.Length != 0 &&
            y is { Min: < 0, Max: > 0, Log: false };
        var yTicks = hasTukeyStrip ? (y! with { Min = 0 }).Ticks(chart.YAxis.MajorUnit)
            : y?.Ticks(chart.YAxis.MajorUnit);
        if (x is null || y is null || xTicks is null || yTicks is null) return null;

        var title = PortableWorksheetCharts.Caption(chart);
        var description = PortableWorksheetCharts.Description(chart);
        if (title.Length is 0 or > 256 || description.Length is 0 or > 2048) return null;
        var legendRows = chart.ShowLegend ? (chart.Legend.Count + 1) / 2 : 0;
        IReadOnlyList<ChartLabel> annotations = RocReportPresentation.HasOnlyClassAnnotations(chart) ? [] : chart.Annotations;
        var height = 416 + 23 * (legendRows + annotations.Count);
        var cdfLabels = CdfLabelLayout(chart, appearance, x, y, height);
        if (cdfLabels is null) return null;
        var clip = "chart-clip-" + Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(chart.Id)))[..16];
        var svg = new StringBuilder();
        void Add(FormattableString markup) => svg.Append(markup.ToString(CultureInfo.InvariantCulture));
        void Segment(double x1, double y1, double x2, double y2, string color, double weight, bool dash = false) =>
            Add($"<line x1=\"{x1:0.###}\" y1=\"{y1:0.###}\" x2=\"{x2:0.###}\" y2=\"{y2:0.###}\" stroke=\"{color}\" stroke-width=\"{weight}\"{Dash(dash)}/>");
        void Label(double px, double py, string text, string anchor = "middle", int size = 13, bool rotate = false, int available = 0)
        {
            if (text.Length == 0) return;
            var fit = available > 0 && text.Length * size * .62 > available
                ? FormattableString.Invariant($" textLength=\"{available}\" lengthAdjust=\"spacingAndGlyphs\"") : "";
            var transform = rotate ? FormattableString.Invariant($" transform=\"rotate(-90 {px} {py})\"") : "";
            Add($"<text x=\"{px:0.###}\" y=\"{py:0.###}\" font-family=\"Arial, sans-serif\" font-size=\"{size}\" text-anchor=\"{anchor}\" fill=\"{Ink}\"{transform}{fit}>{Escape(text)}</text>");
        }
        void Marker(double px, double py, ChartMarker marker, string color, string? tooltip = null)
        {
            var text = tooltip is null ? "" : $"<title>{Escape(tooltip)}</title>";
            if (marker == ChartMarker.Point)
                Add($"<circle cx=\"{px:0.###}\" cy=\"{py:0.###}\" r=\"3\" fill=\"{color}\">{text}</circle>");
            else if (marker == ChartMarker.Diamond)
                Add($"<path d=\"M {px:0.###} {py - 4:0.###} L {px + 4:0.###} {py:0.###} L {px:0.###} {py + 4:0.###} L {px - 4:0.###} {py:0.###} Z\" fill=\"{color}\">{text}</path>");
            else if (marker == ChartMarker.Plus)
            {
                Add($"<g>{text}");
                Segment(px - 4, py, px + 4, py, color, 1.5);
                Segment(px, py - 4, px, py + 4, color, 1.5);
                svg.Append("</g>");
            }
        }

        var viewportWidth = appearance?.Width ?? Width;
        var viewportHeight = appearance?.Height ?? height;
        Add($"<svg xmlns=\"http://www.w3.org/2000/svg\" role=\"img\" viewBox=\"0 0 {viewportWidth} {viewportHeight}\"><title>{Escape(title)}</title><desc>{Escape(description)}</desc>");
        Add($"<rect x=\"0\" y=\"0\" width=\"{viewportWidth}\" height=\"{viewportHeight}\" fill=\"#ffffff\"/>");
        if (appearance is not null)
        {
            var scale = Math.Min((double)viewportWidth / Width, (double)viewportHeight / height);
            var dx = (viewportWidth - scale * Width) / 2;
            var dy = (viewportHeight - scale * height) / 2;
            Add($"<g transform=\"translate({dx:0.######} {dy:0.######})\"><g transform=\"scale({scale:0.######})\">");
        }
        Add($"<defs><clipPath id=\"{clip}\"><rect x=\"{Left - 4}\" y=\"{Top - 4}\" width=\"{Right - Left + 8}\" height=\"{Bottom - Top + 8}\"/></clipPath></defs>");
        if (chart.DisplayTitle) Label(Width / 2, 26, title, size: 17, available: Width - 36);
        if (horizontal)
        {
            foreach (var tick in yTicks)
            {
                var px = y.Map(tick);
                Segment(px, Top, px, Bottom + 4, Grid, 1);
                Label(px, Bottom + 22, TickText(Math.Abs(tick), yTicks), available: 75);
            }
            foreach (var tick in xTicks)
            {
                var py = x.Map(tick);
                Segment(Left - 4, py, Left, py, Ink, 1);
                Label(Left - 8, py + 4, TickText(tick, xTicks), "end", available: Left - 39);
            }
        }
        else
        {
            foreach (var tick in yTicks)
            {
                var py = y.Map(tick);
                if (appearance?.HorizontalGridlines != false) Segment(Left - 4, py, Right, py, Grid, 1);
                else Segment(Left - 4, py, Left, py, Ink, 1);
                Label(Left - 8, py + 4, TickText(mirrored ? Math.Abs(tick) : tick, yTicks), "end", available: Left - 39);
            }
            foreach (var tick in xTicks)
            {
                var px = x.Map(tick);
                if (appearance?.VerticalGridlines == true) Segment(px, Top, px, Bottom, Grid, 1);
                Segment(px, Bottom, px, Bottom + 5, Ink, 1);
                Label(px, Bottom + 22, category || grouped ? chart.XAxis.Categories[(int)tick - (grouped ? 1 : 0)].Text : TickText(tick, xTicks),
                    available: (Right - Left) / Math.Max(1, xTicks.Length - (category ? 0 : 1)) - 6);
            }
        }
        Segment(Left, Top, Left, Bottom, Ink, 1);
        Segment(Left, Bottom, Right, Bottom, Ink, 1);
        Label((Left + Right) / 2, Bottom + 48, PortableWorksheetCharts.AxisTitle(horizontal ? chart.YAxis : chart.XAxis), available: Right - Left);
        Label(21, (Top + Bottom) / 2, PortableWorksheetCharts.AxisTitle(horizontal ? chart.XAxis : chart.YAxis), rotate: true, available: Bottom - Top);
        var colors = PortableWorksheetCharts.ColorKeys(chart);
        Add($"<g clip-path=\"url(#{clip})\">");
        foreach (var series in chart.Series)
        {
            var color = PortableWorksheetCharts.Color(series, colors);
            var weight = series.Emphasis ? 2.5 : 1.4;
            Add($"<g data-role=\"{series.Role}\">");
            if (series.Connection == ChartConnection.HistogramBins)
            {
                var column = Array.IndexOf(bins, series);
                for (int i = 0; i < series.Points.Count; i += 2)
                {
                    var lo = series.Points[i];
                    var hi = series.Points[i + 1];
                    var left = lo.X!.Value;
                    var right = hi.X!.Value;
                    var width = right - left;
                    if (series.Role == ChartSeriesRole.ClusteredHistogram)
                    {
                        var barWidth = width / (bins.Length + .3);
                        var origin = left + .15 * barWidth;
                        left = origin + column * barWidth;
                        right = origin + (column + 1) * barWidth;
                    }
                    else if (mirrored || series.Role == ChartSeriesRole.StackedHistogram)
                    {
                        left += width * (0.15 / 1.3);
                        right -= width * (0.15 / 1.3);
                    }
                    var baseValue = lo.Lower ?? 0;
                    var a = x.Map(left);
                    var b = x.Map(right);
                    var c = y.Map(lo.Y!.Value);
                    var d = y.Map(baseValue);
                    Rectangle(horizontal ? c : a, horizontal ? a : c, horizontal ? d : b, horizontal ? b : d, color);
                }
            }
            else if (series.Connection == ChartConnection.CategoryColumns)
            {
                var column = Array.IndexOf(columnSeries, series);
                var barWidth = 1d / (columnSeries.Length + .5);
                foreach (var point in series.Points)
                {
                    var left = OriginalX(point) - .5 + (.25 + column) * barWidth;
                    Rectangle(x.Map(left), y.Map(point.Y!.Value), x.Map(left + barWidth), y.Map(0), color);
                }
            }
            else if (series.Connection != ChartConnection.Disconnected)
                foreach (var run in PortableWorksheetCharts.Runs(series, OriginalX).Where(run => run.Count > 1))
                {
                    if (series.Connection == ChartConnection.FilledPolygon)
                    {
                        var shade = chart.ReferenceKey == "violin-plot" && series.Id.EndsWith("-density", StringComparison.Ordinal) ? .8 : .9;
                        Add($"<path fill=\"{color}\" fill-opacity=\"{shade}\" stroke=\"{(color == "#FFFFFF" ? Ink : color)}\" stroke-width=\"{weight}\" d=\"");
                    }
                    else
                        Add($"<path fill=\"none\" stroke=\"{color}\" stroke-width=\"{weight}\"{Dash(series.Dashed)} d=\"");
                    for (int i = 0; i < run.Count; i++)
                        Add($"{(i == 0 ? "M" : " L")} {x.Map(run[i].X):0.###} {y.Map(run[i].Y):0.###}");
                    svg.Append(series.Connection == ChartConnection.FilledPolygon ? " Z\"/>" : "\"/>");
                }
            if (series.Connection != ChartConnection.HistogramBins && series.Connection != ChartConnection.CategoryColumns)
                foreach (var point in series.Points)
                {
                    if (point.Y is not { } value) continue;
                    var px = x.Map(OriginalX(point));
                    var py = y.Map(value);
                    if (point.Lower.HasValue || point.Upper.HasValue)
                    {
                        var lo = y.Map(point.Lower ?? value);
                        var hi = y.Map(point.Upper ?? value);
                        Segment(px, lo, px, hi, color, 1.4);
                        Segment(px - 4, lo, px + 4, lo, color, 1.4);
                        Segment(px - 4, hi, px + 4, hi, color, 1.4);
                    }
                    if (series.Marker != ChartMarker.NoMarker)
                        Marker(px, py, series.Marker, color, point.Label);
                }
            svg.Append("</g>");
        }
        if (mirrored || hasTukeyStrip)
        {
            if (horizontal) Segment(y.Map(0), Top, y.Map(0), Bottom, Ink, 1);
            else Segment(Left, y.Map(0), Right, y.Map(0), Ink, 1);
        }
        svg.Append("</g>");

        // Keep the unadjusted placement of labels on other types of chart.
        foreach (var series in chart.Series)
            foreach (var point in series.Points)
                if (point.Y is { } value && point.Label is { Length: > 0 } label &&
                    !PortableWorksheetCharts.IsRowProvenance(chart, series, point) && !IsCdfPercentile(chart, series))
                {
                    var px = x.Map(OriginalX(point));
                    var py = y.Map(value);
                    var atRight = px > (Left + Right) / 2;
                    Label(px + (atRight ? -6 : 6), py < Top + 15 ? py + 15 : py - 7,
                        label, atRight ? "end" : "start", 12, available: 280);
                }

        // Leaders end at the prepared elbow. Paint them before the text backgrounds.
        if (cdfLabels.Count > 0)
        {
            svg.Append("<g data-role=\"percentile-leaders\">");
            foreach (var label in cdfLabels)
                Segment(label.AnchorX, label.AnchorY,
                    Math.Clamp(label.AnchorX, label.Bounds.X, label.Bounds.Right),
                    Math.Clamp(label.AnchorY, label.Bounds.Y, label.Bounds.Bottom),
                    PortableWorksheetCharts.Color(label.Series, colors), 1.15);
            svg.Append("</g>");
            foreach (var label in cdfLabels)
            {
                var box = label.Bounds;
                var textX = box.X + CdfLabelPadding;
                var baseline = box.Y + CdfLabelPadding + CdfLabelFont;
                Add($"<g data-role=\"percentile-label\"><rect x=\"{box.X:0.###}\" y=\"{box.Y:0.###}\" width=\"{box.Width:0.###}\" height=\"{box.Height:0.###}\" fill=\"#ffffff\" fill-opacity=\"0.84\"/>");
                Add($"<text x=\"{textX:0.###}\" y=\"{baseline:0.###}\" font-family=\"Arial, sans-serif\" font-size=\"{CdfLabelFont}\" fill=\"{Ink}\">");
                if (label.Lines.Count == 1) svg.Append(Escape(label.Lines[0].Text));
                else
                    for (int line = 0; line < label.Lines.Count; line++)
                        Add($"<tspan x=\"{textX:0.###}\" y=\"{baseline + line * CdfLabelLine:0.###}\">{Escape(label.Lines[line].Text)}</tspan>");
                svg.Append("</text></g>");
            }
        }

        if (chart.ShowLegend)
            for (int index = 0; index < chart.Legend.Count; index++)
            {
                var item = chart.Legend[index];
                var series = chart.Series.Single(s => s.Id == item.Key);
                var color = PortableWorksheetCharts.Color(series, colors);
                var px = Left + index % 2 * 314;
                var py = 412 + index / 2 * 23;
                if (series.Connection is ChartConnection.HistogramBins or ChartConnection.CategoryColumns)
                    Rectangle(px, py - 4, px + 22, py + 4, color);
                else if (series.Connection != ChartConnection.Disconnected)
                    Segment(px, py, px + 22, py, color, series.Emphasis ? 2.5 : 1.4, series.Dashed);
                Marker(px + 11, py, series.Marker, color);
                Label(px + 29, py + 4, item.Text, "start", available: 279);
            }
        for (int index = 0; index < annotations.Count; index++)
            Label(Width / 2, 412 + (legendRows + index) * 23, annotations[index].Text, available: Width - 36);
        if (appearance is not null) svg.Append("</g></g>");
        svg.Append("</svg>");

        void Rectangle(double x1, double y1, double x2, double y2, string color)
        {
            Add($"<rect x=\"{Math.Min(x1, x2):0.###}\" y=\"{Math.Min(y1, y2):0.###}\" width=\"{Math.Abs(x1 - x2):0.###}\" height=\"{Math.Abs(y1 - y2):0.###}\" fill=\"{color}\"/>");
        }
        if (svg.Length > 1_000_000) return null;
        return new(chart.ArtifactId, title, description, svg.ToString(), viewportWidth, viewportHeight);
    }

    internal static bool CdfLabelsFit(ChartDescription chart, CdfWorksheetAppearance? appearance = null)
    {
        if (chart.Availability != ChartAvailability.Available ||
            !chart.Series.Any(series => IsCdfPercentile(chart, series) && series.Points.Any(HasCdfLabel)))
            return true;
        var points = chart.Series.SelectMany(series => series.Points).ToArray();
        var x = AxisProjection.Create(chart.XAxis, points.Select(p => p.X!.Value), Left, Right);
        var y = AxisProjection.Create(chart.YAxis, points.Select(p => p.Y).OfType<double>(), Bottom, Top);
        var height = 416 + 23 * ((chart.ShowLegend ? (chart.Legend.Count + 1) / 2 : 0) + chart.Annotations.Count);
        return x is not null && y is not null && CdfLabelLayout(chart, appearance, x, y, height) is not null;
    }

    private static bool IsCdfPercentile(ChartDescription chart, ChartSeries series) =>
        chart.ReferenceKey == "cdf-curve" && series.Role == ChartSeriesRole.Reference &&
        series.Id.Contains("-percentile-", StringComparison.Ordinal);

    private static bool HasCdfLabel(ChartPoint point) => point.X.HasValue && point.Y.HasValue && point.Label is { Length: > 0 };

    private static List<CdfLabel>? CdfLabelLayout(ChartDescription chart, CdfWorksheetAppearance? appearance,
        AxisProjection x, AxisProjection y, int height)
    {
        if (chart.ReferenceKey != "cdf-curve") return [];
        var labels = chart.Series.Where(series => IsCdfPercentile(chart, series))
            .SelectMany(series => series.Points.Where(HasCdfLabel)
                .Select(point => (Series: series, X: x.Map(point.X!.Value), Y: y.Map(point.Y!.Value), Text: point.Label!)))
            .ToArray();
        if (labels.Length == 0) return [];
        if (appearance is not null && CdfLabelFont *
            Math.Min((double)appearance.Width / Width, (double)appearance.Height / height) < 9)
            return null;
        var layout = new List<CdfLabel>(labels.Length);
        foreach (var label in labels)
        {
            var lines = CdfLabelLines(label.Text);
            var width = lines.Max(line => line.Width) + 2 * CdfLabelPadding;
            var boxHeight = lines.Count * CdfLabelLine + 2 * CdfLabelPadding;
            if (width > Right - Left - 4 || boxHeight > Bottom - Top - 4) return null;
            var left = Math.Clamp(label.X - width - 8, Left + 2, Right - width - 2);
            var right = Math.Clamp(label.X + 8, Left + 2, Right - width - 2);
            var sides = label.X <= (Left + Right) / 2d ? new[] { right, left } : new[] { left, right };
            LabelBounds? placement = null;
            // Try the closest rows on both sides. A bounded leader remains easy to associate with its anchor.
            for (int offset = 0; offset <= 72 && placement is null; offset += CdfLabelLine)
                foreach (var row in new[] { label.Y - 6 - boxHeight - offset, label.Y + 6 + offset })
                {
                    var top = Math.Clamp(row, Top + 2, Bottom - boxHeight - 2);
                    foreach (var side in sides)
                    {
                        var box = new LabelBounds(side, top, width, boxHeight);
                        if (layout.Any(item => item.Bounds.Intersects(box)) ||
                            labels.Any(anchor => box.Contains(anchor.X, anchor.Y))) continue;
                        placement = box;
                        break;
                    }
                    if (placement is not null) break;
                }
            if (placement is not { } placed) return null;
            layout.Add(new(label.Series, label.X, label.Y, placed, lines));
        }
        return layout;
    }

    private static List<(string Text, double Width)> CdfLabelLines(string label)
    {
        const int maximumWidth = 280;
        var offsets = StringInfo.ParseCombiningCharacters(label);
        var prefixWidth = new double[offsets.Length + 1];
        var breaks = new bool[offsets.Length];
        for (int i = 0; i < offsets.Length; i++)
        {
            var end = i + 1 < offsets.Length ? offsets[i + 1] : label.Length;
            var element = label.AsSpan(offsets[i], end - offsets[i]);
            breaks[i] = char.IsWhiteSpace(element[^1]);
            double width = 0;
            foreach (var rune in element.EnumerateRunes())
            {
                var category = Rune.GetUnicodeCategory(rune);
                if (category is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark
                    or UnicodeCategory.Format) continue;
                width += rune.Value switch
                {
                    >= 0x2e80 => 1.5,
                    'M' or 'W' or 'm' or 'w' or '@' or '%' => 1.0,
                    _ when Rune.IsWhiteSpace(rune) => .45,
                    _ when category == UnicodeCategory.UppercaseLetter => 1.0,
                    _ => .85
                };
            }
            prefixWidth[i + 1] = prefixWidth[i] + width * CdfLabelFont;
        }
        var lines = new List<(string Text, double Width)>();
        for (int start = 0; start < offsets.Length;)
        {
            var end = start + 1;
            var wordEnd = end;
            while (end < offsets.Length && prefixWidth[end + 1] - prefixWidth[start] <= maximumWidth)
            {
                if (breaks[end - 1]) wordEnd = end;
                end++;
            }
            if (end < offsets.Length && wordEnd > start + 1) end = wordEnd;
            lines.Add((label[offsets[start]..(end == offsets.Length ? label.Length : offsets[end])],
                prefixWidth[end] - prefixWidth[start]));
            start = end;
        }
        return lines;
    }

    private sealed record CdfLabel(ChartSeries Series, double AnchorX, double AnchorY, LabelBounds Bounds,
        IReadOnlyList<(string Text, double Width)> Lines);

    private readonly record struct LabelBounds(double X, double Y, double Width, double Height)
    {
        internal double Right => X + Width;
        internal double Bottom => Y + Height;
        internal bool Intersects(LabelBounds other) =>
            X < other.Right + 4 && other.X < Right + 4 && Y < other.Bottom + 3 && other.Y < Bottom + 3;
        internal bool Contains(double x, double y) => x >= X - 2 && x <= Right + 2 && y >= Y - 2 && y <= Bottom + 2;
    }

    private static string TickText(double value, double[] ticks)
    {
        string Format(int precision) => value.ToString($"G{precision}", CultureInfo.InvariantCulture);
        var shortText = Format(6);
        return ticks.Any(t => t != value && t.ToString("G6", CultureInfo.InvariantCulture) == shortText) ? Format(17) : shortText;
    }

    private static string Dash(bool dashed) => dashed ? " stroke-dasharray=\"5 4\"" : "";

    private static string Escape(string value)
    {
        var safe = string.Concat(value.EnumerateRunes().Where(r => r.Value > 0xffff || XmlConvert.IsXmlChar((char)r.Value)));
        return System.Security.SecurityElement.Escape(safe) ?? "";
    }

    private sealed record AxisProjection(double Min, double Max, double Start, double End, ChartAxisOrder Order, bool Log)
    {
        internal static AxisProjection? Create(ChartAxis axis, IEnumerable<double> values, double start, double end)
        {
            var (min, max) = PortableWorksheetCharts.Bounds(axis, values);
            var log = axis.Scale == ChartScale.Logarithmic;
            var low = log ? Math.Log10(min) : min;
            var high = log ? Math.Log10(max) : max;
            return double.IsFinite(low) && double.IsFinite(high) && low < high && double.IsFinite(high - low)
                ? new(min, max, start, end, axis.Order, log) : null;
        }

        internal double Map(double n)
        {
            var fraction = Log ? (Math.Log10(n) - Math.Log10(Min)) / (Math.Log10(Max) - Math.Log10(Min))
                : (n - Min) / (Max - Min);
            return Start + (End - Start) * (Order == ChartAxisOrder.Reverse ? 1 - fraction : fraction);
        }

        internal double[]? Ticks(double? major)
        {
            if (Log && major.HasValue) return null;
            if (Log)
            {
                var lowPower = Math.Log10(Min);
                var highPower = Math.Log10(Max);
                if (highPower - lowPower < 2)
                {
                    var detail = new List<double> { Min };
                    for (int power = (int)Math.Floor(lowPower); power <= (int)Math.Floor(highPower); power++)
                        foreach (var multiple in new[] { 1, 2, 5 })
                        {
                            var tick = multiple * Math.Pow(10, power);
                            if (tick > Min && tick < Max && Math.Log10(tick) - Math.Log10(detail[^1]) >= .07 &&
                                highPower - Math.Log10(tick) >= .07) detail.Add(tick);
                        }
                    detail.Add(Max);
                    return detail.ToArray();
                }
                var lo = (int)Math.Ceiling(lowPower);
                var hi = (int)Math.Floor(highPower);
                var stride = Math.Max(1, (hi - lo + 7) / 8);
                var ticks = new List<double>();
                for (int p = lo; p <= hi; p += stride)
                {
                    var value = Math.Pow(10, p);
                    if (value >= Min && value <= Max) ticks.Add(value);
                }
                return ticks.Count >= 2 ? ticks.ToArray() : [Min, Max];
            }
            if (major is not { } unit)
                return Enumerable.Range(0, 6).Select(i => i == 5 ? Max : Min + (Max - Min) * (i / 5d)).Distinct().ToArray();
            var count = (Max - Min) / unit;
            if (count > 48 || Min + unit == Min) return null;
            return Enumerable.Range(0, (int)Math.Floor(count + 1e-10) + 1)
                .Select(i => Math.Min(Max, Min + i * unit)).Distinct().ToArray();
        }
    }
}
