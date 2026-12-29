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
    private const int MaximumSvgBytes = 1_000_000;
    private const string CdfLabelNotice = "CdfPercentileLabelCapacity";
    private const string LabelNotice = "PortableChartLabelCapacity";

    internal static BlockedPlotPreview? Render(ChartDescription chart, CdfWorksheetAppearance? appearance = null) =>
        Render(chart, appearance, null, default, out _);

    internal static BlockedPlotPreview? Render(ChartDescription chart, CdfWorksheetAppearance? appearance,
        CultureInfo? culture, CancellationToken token, out string? labelNotice)
    {
        token.ThrowIfCancellationRequested();
        labelNotice = null;
        try { return Draw(chart, appearance, culture?.TwoLetterISOLanguageName == "sk", token, out labelNotice); }
        catch (ChartContractException error) when (error.Code == "chart.invalid-viewport") { return null; }
        catch (SvgCapacityException) { return null; }
    }

    private static BlockedPlotPreview? Draw(ChartDescription chart, CdfWorksheetAppearance? appearance,
        bool slovak, CancellationToken token, out string? labelNotice)
    {
        labelNotice = null;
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
        if (x is null || y is null) return null;
        var correspondenceMap = PortableWorksheetCharts.IsCorrespondenceMap(chart.ReferenceKey);
        var dendrogram = PortableWorksheetCharts.IsDendrogram(chart.ReferenceKey);
        var treeBottom = chart.ReferenceKey == "hierarchical-dendrogram-bottom";
        var treeLeft = chart.ReferenceKey == "hierarchical-dendrogram-left";
        var treeSideways = treeLeft || chart.ReferenceKey == "hierarchical-dendrogram-right";
        var contribution = category && PortableWorksheetCharts.IsCorrespondencePlot(chart.ReferenceKey);
        var plot = new ChartLabelBounds(Left, Top, Right - Left, Bottom - Top);
        var treeHeightOnlyZero = dendrogram && points.All(point => (treeSideways ? point.X : point.Y) == 0);
        if (dendrogram)
        {
            // Reserve screen space outside the scientific coordinate region.
            var plotTop = treeBottom ? 66 : Top;
            var plotRight = treeLeft ? 650 : Right;
            plot = new ChartLabelBounds(Left, plotTop, plotRight - Left, Bottom - plotTop);
            x = x.WithDrawingRange(plot.X, plot.Right);
            y = y.WithDrawingRange(plot.Bottom, plot.Y);
        }
        if (correspondenceMap && !horizontal && !x.Log && !y.Log)
        {
            plot = CorrespondenceMapLayout.EqualUnits(plot, x.Max - x.Min, y.Max - y.Min);
            x = x.WithDrawingRange(plot.X, plot.Right);
            y = y.WithDrawingRange(plot.Bottom, plot.Y);
        }
        var xTicks = category ? positions.Values.ToArray()
            : grouped ? Enumerable.Range(1, positions.Count).Select(i => (double)i).ToArray()
            : x.Ticks(chart.XAxis.MajorUnit);
        // The histogram's negative vertical space is for the Tukey strip, not frequencies.
        var hasTukeyStrip = chart.ReferenceKey == "histogram" && bins.Length != 0 &&
            y is { Min: < 0, Max: > 0, Log: false };
        var yTicks = hasTukeyStrip ? (y! with { Min = 0 }).Ticks(chart.YAxis.MajorUnit)
            : y.Ticks(chart.YAxis.MajorUnit);
        if (dendrogram)
        {
            xTicks = treeSideways ? TreeTicks(x, chart.XAxis.MajorUnit, treeHeightOnlyZero) : [];
            yTicks = treeSideways ? [] : TreeTicks(y, chart.YAxis.MajorUnit, treeHeightOnlyZero);
        }
        if (xTicks is null || yTicks is null) return null;

        var title = PortableWorksheetCharts.Caption(chart);
        var description = PortableWorksheetCharts.Description(chart);
        if (title.Length is 0 or > 256 || description.Length is 0 or > 2048) return null;
        ChartVectorPoint Project(double dataX, double dataY) => horizontal
            ? new(y.Map(dataY), x.Map(dataX)) : new(x.Map(dataX), y.Map(dataY));
        IReadOnlyList<ChartLabel> annotations = RocReportPresentation.HasOnlyClassAnnotations(chart) ? [] : chart.Annotations;
        var legend = LegendLayout(chart, token, out int legendHeight);
        var height = 416 + legendHeight + 23 * annotations.Count;
        var viewportWidth = appearance?.Width ?? Width;
        var viewportHeight = appearance?.Height ?? height;
        var scale = Math.Min((double)viewportWidth / Width, (double)viewportHeight / height);
        var hasCdfLabels = chart.Series.Any(series => IsCdfPercentile(chart, series) && series.Points.Any(p => p.Label is { Length: > 0 }));
        var showCorrespondenceLabels = correspondenceMap &&
            chart.Series.Sum(series => series.Points.Count(point => point.Label is not null)) <= 40;
        if (height > BlockedWorksheetPlots.MaximumDimension ||
            legend.Count > 0 && scale * LegendFont < 8)
        {
            labelNotice = hasCdfLabels ? CdfLabelNotice : LabelNotice;
            return null;
        }
        var callouts = new List<LabelDrawing>();
        foreach (var series in chart.Series)
            for (int i = 0; i < series.Points.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                var point = series.Points[i];
                if (contribution || point.Y is not { } value || point.Label is not { Length: > 0 } text ||
                    PortableWorksheetCharts.IsRowProvenance(chart, series, point)) continue;
                if (callouts.Count + legend.Count == ChartLabelPlacement.MaximumLabels || scale * PortableChartLabelText.Font < 9)
                {
                    labelNotice = hasCdfLabels ? CdfLabelNotice : LabelNotice;
                    return null;
                }
                var block = PortableChartLabelText.Measure(text, PortableChartLabelText.Font, PortableChartLabelText.LineHeight, token);
                var request = new ChartLabelRequest(FormattableString.Invariant($"point:{series.Id}:{i}"), Project(OriginalX(point), value),
                    block.Width + 2 * PortableChartLabelText.Padding, block.Height + 2 * PortableChartLabelText.Padding,
                    plot, ChartLabelPosition.Callout);
                callouts.Add(new(series, request, block, IsCdfPercentile(chart, series) ? "percentile-label" : "point-label"));
            }
        // Collect the projected marks as they are drawn, using the same plot clip.
        var protectedMarks = hasCdfLabels ? new List<ChartLabelStroke>() : null;
        var markClip = new ChartLabelBounds(plot.X - 4, plot.Y - 4, plot.Width + 8, plot.Height + 8);
        void Protect(ChartVectorPoint a, ChartVectorPoint b, double radius) =>
            protectedMarks?.Add(new(a, b, radius));
        var clip = "chart-clip-" + Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(chart.Id)))[..16];
        var svg = new StringBuilder();
        void Append(string markup)
        {
            if (markup.Length > MaximumSvgBytes - svg.Length) throw new SvgCapacityException();
            svg.Append(markup);
        }
        void Add(FormattableString markup) => Append(markup.ToString(CultureInfo.InvariantCulture));
        void DrawConnector(ChartVectorConnector connector, string color, double weight, bool dash = false)
        {
            var a = connector.Start;
            var b = connector.Finish;
            if (connector.FirstControl is { } c && connector.SecondControl is { } d)
                Add($"<path d=\"M {a.X:0.###} {a.Y:0.###} C {c.X:0.###} {c.Y:0.###} {d.X:0.###} {d.Y:0.###} {b.X:0.###} {b.Y:0.###}\" fill=\"none\" stroke=\"{color}\" stroke-width=\"{weight}\"{Dash(dash)}/>");
            else
                Add($"<line x1=\"{a.X:0.###}\" y1=\"{a.Y:0.###}\" x2=\"{b.X:0.###}\" y2=\"{b.Y:0.###}\" stroke=\"{color}\" stroke-width=\"{weight}\"{Dash(dash)}/>");
        }
        void Segment(double x1, double y1, double x2, double y2, string color, double weight, bool dash = false) =>
            DrawConnector(new(new(x1, y1), new(x2, y2)), color, weight, dash);
        void ScientificSegment(ChartVectorPoint a, ChartVectorPoint b, string color, double weight)
        {
            Protect(a, b, weight / 2);
            DrawConnector(new(a, b), color, weight);
        }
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
                Append("</g>");
            }
        }

        Add($"<svg xmlns=\"http://www.w3.org/2000/svg\" role=\"img\" viewBox=\"0 0 {viewportWidth} {viewportHeight}\"><title>{Escape(title)}</title><desc>{Escape(description)}</desc>");
        Add($"<rect x=\"0\" y=\"0\" width=\"{viewportWidth}\" height=\"{viewportHeight}\" fill=\"#ffffff\"/>");
        if (appearance is not null)
        {
            var dx = (viewportWidth - scale * Width) / 2;
            var dy = (viewportHeight - scale * height) / 2;
            Add($"<g transform=\"translate({dx:0.######} {dy:0.######})\"><g transform=\"scale({scale:0.######})\">");
        }
        Add($"<defs><clipPath id=\"{clip}\"><rect x=\"{markClip.X:0.###}\" y=\"{markClip.Y:0.###}\" width=\"{markClip.Width:0.###}\" height=\"{markClip.Height:0.###}\"/></clipPath></defs>");
        if (chart.DisplayTitle) Label(Width / 2, 26, title, size: 17, available: Width - 36);
        if (horizontal)
        {
            foreach (var tick in yTicks)
            {
                var px = y.Map(tick);
                Segment(px, Top, px, Bottom + 4, Grid, 1);
                Label(px, Bottom + 22, TickText(Math.Abs(tick), yTicks, slovak), available: 75);
            }
            foreach (var tick in xTicks)
            {
                var py = x.Map(tick);
                Segment(Left - 4, py, Left, py, Ink, 1);
                Label(Left - 8, py + 4, TickText(tick, xTicks, slovak), "end", available: Left - 39);
            }
        }
        else
        {
            foreach (var tick in yTicks)
            {
                var py = y.Map(tick);
                if (appearance?.HorizontalGridlines != false) Segment(plot.X - 4, py, plot.Right, py, Grid, 1);
                else Segment(plot.X - 4, py, plot.X, py, Ink, 1);
                if (!dendrogram || !treeSideways)
                {
                    if (dendrogram) Add($"<g data-role=\"dendrogram-height-tick\" data-id=\"{Math.Abs(tick):R}\" data-source=\"{tick:R}\">");
                    Label(plot.X - 8, py + 4, TickText(mirrored || treeBottom ? Math.Abs(tick) : tick, yTicks, slovak), "end", available: Left - 39);
                    if (dendrogram) Append("</g>");
                }
            }
            foreach (var tick in xTicks)
            {
                var px = x.Map(tick);
                if (appearance?.VerticalGridlines == true) Segment(px, plot.Y, px, plot.Bottom, Grid, 1);
                Segment(px, plot.Bottom, px, plot.Bottom + 5, Ink, 1);
                if (!dendrogram || treeSideways)
                {
                    if (dendrogram) Add($"<g data-role=\"dendrogram-height-tick\" data-id=\"{Math.Abs(tick):R}\" data-source=\"{tick:R}\">");
                    Label(px, plot.Bottom + 22, category || grouped ? chart.XAxis.Categories[(int)tick - (grouped ? 1 : 0)].Text : TickText(treeLeft ? Math.Abs(tick) : tick, xTicks, slovak),
                        available: (int)plot.Width / Math.Max(1, xTicks.Length - (category ? 0 : 1)) - 6);
                    if (dendrogram) Append("</g>");
                }
            }
        }
        if (dendrogram)
        {
            var heightAxis = treeSideways ? x : y;
            var baseline = heightAxis.Map(0);
            Add($"<g data-id=\"observation-baseline\">");
            if (treeSideways) Segment(baseline, plot.Y, baseline, plot.Bottom, Ink, 1);
            else Segment(plot.X, baseline, plot.Right, baseline, Ink, 1);
            Append("</g>");
            if (treeSideways) Segment(plot.X, plot.Bottom, plot.Right, plot.Bottom, Ink, 1);
            else Segment(plot.X, plot.Y, plot.X, plot.Bottom, Ink, 1);
            Label(plot.X + plot.Width / 2, treeBottom ? plot.Y - 17 : plot.Bottom + 48,
                PortableWorksheetCharts.AxisTitle(chart.XAxis), available: (int)plot.Width);
            Label(treeLeft ? plot.Right + 95 : 21, plot.Y + plot.Height / 2,
                PortableWorksheetCharts.AxisTitle(chart.YAxis), rotate: true, available: (int)plot.Height);
        }
        else
        {
            Segment(plot.X, plot.Y, plot.X, plot.Bottom, Ink, 1);
            Segment(plot.X, plot.Bottom, plot.Right, plot.Bottom, Ink, 1);
            Label(plot.X + plot.Width / 2, plot.Bottom + 48, PortableWorksheetCharts.AxisTitle(horizontal ? chart.YAxis : chart.XAxis), available: Right - Left);
            Label(plot.X - (Left - 21), plot.Y + plot.Height / 2, PortableWorksheetCharts.AxisTitle(horizontal ? chart.XAxis : chart.YAxis), rotate: true, available: Bottom - Top);
        }
        var colors = PortableWorksheetCharts.ColorKeys(chart);
        var marksStart = svg.Length;
        Add($"<g clip-path=\"url(#{clip})\">");
        foreach (var series in chart.Series)
        {
            var color = PortableWorksheetCharts.Color(series, colors);
            var weight = series.Emphasis ? 2.5 : 1.4;
            token.ThrowIfCancellationRequested();
            Add($"<g data-role=\"{series.Role}\" data-id=\"{DrawingId(series.Id)}\">");
            if (series.Connection == ChartConnection.HistogramBins)
            {
                var column = Array.IndexOf(bins, series);
                for (int i = 0; i < series.Points.Count; i += 2)
                {
                    token.ThrowIfCancellationRequested();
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
                    token.ThrowIfCancellationRequested();
                    var left = OriginalX(point) - .5 + (.25 + column) * barWidth;
                    Rectangle(x.Map(left), y.Map(point.Y!.Value), x.Map(left + barWidth), y.Map(0), color);
                }
            }
            else if (series.Connection != ChartConnection.Disconnected)
                foreach (var run in ChartVectorGeometry.Runs(series, OriginalX, token).Where(run => run.Vertices.Count > 1))
                {
                    if (run.Closed)
                    {
                        var shade = chart.ReferenceKey == "violin-plot" && run.SeriesId.EndsWith("-density", StringComparison.Ordinal) ? .8 : .9;
                        Add($"<path fill=\"{color}\" fill-rule=\"nonzero\" fill-opacity=\"{shade}\" stroke=\"{(color == "#FFFFFF" ? Ink : color)}\" stroke-width=\"{weight}\"{Dash(series.Dashed)} d=\"");
                    }
                    else
                        Add($"<path fill=\"none\" stroke=\"{color}\" stroke-width=\"{weight}\"{Dash(series.Dashed)} d=\"");
                    ChartVectorPoint previous = default;
                    for (int i = 0; i < run.Vertices.Count; i++)
                    {
                        token.ThrowIfCancellationRequested();
                        var vertex = run.Vertices[i].Position;
                        var point = Project(vertex.X, vertex.Y);
                        if (i > 0) Protect(previous, point, weight / 2);
                        Add($"{(i == 0 ? "M" : " L")} {point.X:0.###} {point.Y:0.###}");
                        previous = point;
                    }
                    Append(run.Closed ? " Z\"/>" : "\"/>");
                }
            if (series.Connection != ChartConnection.HistogramBins && series.Connection != ChartConnection.CategoryColumns)
                foreach (var point in series.Points)
                {
                    token.ThrowIfCancellationRequested();
                    if (point.Y is not { } value) continue;
                    var pointX = OriginalX(point);
                    var center = Project(pointX, value);
                    if (point.Lower.HasValue || point.Upper.HasValue)
                    {
                        var lo = Project(pointX, point.Lower ?? value);
                        var hi = Project(pointX, point.Upper ?? value);
                        ScientificSegment(lo, hi, color, 1.4);
                        foreach (var bound in new[] { lo, hi })
                            ScientificSegment(new(bound.X - (horizontal ? 0 : 4), bound.Y - (horizontal ? 4 : 0)),
                                new(bound.X + (horizontal ? 0 : 4), bound.Y + (horizontal ? 4 : 0)), color, 1.4);
                    }
                    if (series.Marker != ChartMarker.NoMarker)
                    {
                        Protect(center, center, series.Marker == ChartMarker.Point ? 3 : 5);
                        if (dendrogram && series.Id == "leaves") continue;
                        Marker(center.X, center.Y, series.Marker, color, point.Label);
                        if (showCorrespondenceLabels && point.Label is { Length: > 0 } caption)
                        {
                            var rightAligned = center.X > plot.X + plot.Width / 2;
                            var labelX = center.X + (rightAligned ? -6 : 6);
                            var labelY = center.Y + (center.Y < plot.Y + 14 ? 14 : -6);
                            Label(labelX, labelY, caption, rightAligned ? "end" : "start", size: 11,
                                available: (int)(rightAligned ? labelX - plot.X : plot.Right - labelX));
                        }
                    }
                }
            Append("</g>");
        }
        if (mirrored || hasTukeyStrip)
        {
            if (horizontal) Segment(y.Map(0), Top, y.Map(0), Bottom, Ink, 1);
            else Segment(Left, y.Map(0), Right, y.Map(0), Ink, 1);
        }
        Append("</g>");
        if (dendrogram && chart.Series.FirstOrDefault(series => series.Id == "leaves") is { } leaves)
        {
            const int font = 12;
            var spacing = (treeSideways ? plot.Height : plot.Width) / Math.Max(1, leaves.Points.Count);
            var stride = Math.Max(1, (int)Math.Ceiling((treeSideways ? 15 : 19) / spacing));
            if (stride > 1) labelNotice = "ClusterLabelDensity";
            var available = (int)(treeSideways ? (treeLeft ? Width - plot.Right - 21 : plot.X - 26) : spacing * stride - 7);
            Add($"<g data-id=\"observation-labels\">");
            for (int i = 0; i < leaves.Points.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                var point = leaves.Points[i];
                if (point.Label is not { Length: > 0 } full || point.X is not { } xValue || point.Y is not { } yValue) continue;
                var center = Project(xValue, yValue);
                Add($"<g data-role=\"dendrogram-leaf-label\" data-id=\"{i + 1}\" role=\"img\" aria-label=\"{Escape(full)}\"><title>{Escape(full)}</title>");
                if (i % stride == 0)
                    Label(center.X + (treeSideways ? treeLeft ? 12 : -12 : 0),
                        center.Y + (treeSideways ? 4 : treeBottom ? -13 : 25), TreeLabel(full, available, font),
                        !treeSideways ? "middle" : treeLeft ? "start" : "end", font, available: available);
                Append("</g>");
            }
            Append("</g>");
        }

        void DrawText(PortableChartLabelText.Block text, double px, double baseline, int font)
        {
            Add($"<text x=\"{px:0.###}\" y=\"{baseline:0.###}\" font-family=\"Arial, sans-serif\" font-size=\"{font}\" fill=\"{Ink}\" xml:space=\"preserve\">");
            if (text.Lines.Count == 1) Append(Escape(text.Lines[0]));
            else
                for (int line = 0; line < text.Lines.Count; line++)
                    Add($"<tspan x=\"{px:0.###}\" y=\"{baseline + line * text.LineSize:0.###}\">{Escape(text.Lines[line])}</tspan>");
            Append("</text>");
        }

        var labels = callouts.Concat(legend).ToArray();
        var layout = FindLayout();
        if (layout is null && protectedMarks is not null)
        {
            // Narrower wrapping can fit between closely spaced curves and references
            // while using the original glyph size and preserving the full caption.
            foreach (var width in new[] { 180, 140, 105 })
            {
                for (int i = 0; i < callouts.Count; i++)
                {
                    var item = labels[i];
                    var block = PortableChartLabelText.Measure(string.Concat(item.Text.Lines),
                        PortableChartLabelText.Font, PortableChartLabelText.LineHeight, token, width);
                    var request = item.Request;
                    labels[i] = item with { Text = block, Request = new(request.Id, request.Anchor,
                        block.Width + 2 * PortableChartLabelText.Padding, block.Height + 2 * PortableChartLabelText.Padding,
                        request.Allowed, request.Position) };
                }
                layout = FindLayout();
                if (layout is not null) break;
            }
        }

        IReadOnlyList<ChartPlacedLabel>? FindLayout()
        {
            var requests = labels.Select(item => item.Request).ToArray();
            return protectedMarks is not null
                ? ChartLabelPlacement.PlaceProtected(requests, protectedMarks, markClip, token)
                : ChartLabelPlacement.Place(requests, cancellation: token);
        }
        if (layout is null)
        {
            labelNotice = hasCdfLabels ? CdfLabelNotice : LabelNotice;
            return null;
        }

        if (hasCdfLabels)
        {
            // Paint short dotted leaders beneath the marks so even a transverse crossing
            // leaves the scientific stroke visually continuous. The panel swatch retains group color.
            var leaders = new StringBuilder("<g data-role=\"percentile-leaders\">");
            for (int i = 0; i < callouts.Count; i++)
            {
                var a = layout[i].Leader!.Value.Start;
                var b = layout[i].Leader!.Value.Finish;
                leaders.Append(CultureInfo.InvariantCulture,
                    $"<line data-id=\"{DrawingId(layout[i].Id)}\" x1=\"{a.X:0.###}\" y1=\"{a.Y:0.###}\" x2=\"{b.X:0.###}\" y2=\"{b.Y:0.###}\" stroke=\"#405268\" stroke-width=\"1.15\" stroke-dasharray=\"2 3\"/>");
            }
            leaders.Append("</g>");
            if (leaders.Length > MaximumSvgBytes - svg.Length) throw new SvgCapacityException();
            svg.Insert(marksStart, leaders.ToString());
        }
        else if (callouts.Count > 0)
        {
            Append("<g data-role=\"point-leaders\">");
            for (int i = 0; i < callouts.Count; i++)
                DrawConnector(layout[i].Leader!.Value, PortableWorksheetCharts.Color(callouts[i].Series, colors), 1.15);
            Append("</g>");
        }
        for (int i = 0; i < labels.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var label = labels[i];
            var box = layout[i].Bounds;
            Add($"<g data-role=\"{label.Role}\" data-id=\"{DrawingId(layout[i].Id)}\">");
            if (i < callouts.Count)
            {
                Add($"<rect x=\"{box.X:0.###}\" y=\"{box.Y:0.###}\" width=\"{box.Width:0.###}\" height=\"{box.Height:0.###}\" fill=\"#ffffff\" fill-opacity=\"0.84\"/>");
                if (hasCdfLabels)
                    Segment(box.X + 1.25, box.Y + 4, box.X + 1.25, box.Bottom - 4,
                        PortableWorksheetCharts.Color(label.Series, colors), 2);
                DrawText(label.Text, box.X + PortableChartLabelText.Padding,
                    box.Y + PortableChartLabelText.Padding + PortableChartLabelText.Font, PortableChartLabelText.Font);
            }
            else
            {
                var series = label.Series;
                var color = PortableWorksheetCharts.Color(series, colors);
                var px = box.X - 29;
                var py = box.Y + LegendFont - 4;
                if (series.Connection is ChartConnection.HistogramBins or ChartConnection.CategoryColumns)
                    Rectangle(px, py - 4, px + 22, py + 4, color);
                else if (series.Connection != ChartConnection.Disconnected)
                    Segment(px, py, px + 22, py, color, series.Emphasis ? 2.5 : 1.4, series.Dashed);
                Marker(px + 11, py, series.Marker, color);
                if (label.Text.Lines.Count != 0) DrawText(label.Text, box.X, box.Y + LegendFont, LegendFont);
            }
            Append("</g>");
        }
        for (int index = 0; index < annotations.Count; index++)
            Label(Width / 2, 412 + legendHeight + index * 23, annotations[index].Text, available: Width - 36);
        if (appearance is not null) Append("</g></g>");
        Append("</svg>");

        void Rectangle(double x1, double y1, double x2, double y2, string color)
        {
            Add($"<rect x=\"{Math.Min(x1, x2):0.###}\" y=\"{Math.Min(y1, y2):0.###}\" width=\"{Math.Abs(x1 - x2):0.###}\" height=\"{Math.Abs(y1 - y2):0.###}\" fill=\"{color}\"/>");
        }
        var result = svg.ToString();
        if (Encoding.UTF8.GetByteCount(result) > MaximumSvgBytes) return null;
        return new(chart.ArtifactId, title, description, result, viewportWidth, viewportHeight);
    }

    internal static bool CdfLabelsFit(ChartDescription chart, CdfWorksheetAppearance? appearance = null)
    {
        Render(chart, appearance, null, default, out var notice);
        return notice != CdfLabelNotice;
    }

    private static bool IsCdfPercentile(ChartDescription chart, ChartSeries series) =>
        chart.ReferenceKey == "cdf-curve" && series.Role == ChartSeriesRole.Reference &&
        series.Id.Contains("-percentile-", StringComparison.Ordinal);

    private const int LegendFont = 13, LegendLine = 17;
    private sealed record LabelDrawing(ChartSeries Series, ChartLabelRequest Request,
        PortableChartLabelText.Block Text, string Role);
    private sealed class SvgCapacityException : Exception;

    private static List<LabelDrawing> LegendLayout(ChartDescription chart, CancellationToken token, out int height)
    {
        height = 0;
        var items = new List<LabelDrawing>(chart.Legend.Count);
        if (!chart.ShowLegend) return items;
        var series = chart.Series.ToDictionary(item => item.Id, StringComparer.Ordinal);
        for (int row = 0; row < chart.Legend.Count; row += 2)
        {
            var top = 403 + height;
            var left = AddItem(row, Left + 29, top);
            var right = row + 1 < chart.Legend.Count ? AddItem(row + 1, Left + 343, top) : 0;
            height += Math.Max(23, Math.Max(left, right) + 6);
        }
        return items;

        int AddItem(int index, int x, int top)
        {
            var item = chart.Legend[index];
            var block = PortableChartLabelText.Measure(item.Text, LegendFont, LegendLine, token);
            var itemHeight = Math.Max(LegendLine, block.Height);
            var request = new ChartLabelRequest("legend:" + item.Key, new(x, top), Math.Max(1, block.Width), itemHeight,
                new(x, top, PortableChartLabelText.MaximumWidth, itemHeight), ChartLabelPosition.AlignedStart);
            items.Add(new(series[item.Key], request, block, "legend-label"));
            return itemHeight;
        }
    }

    private static double[] TreeTicks(AxisProjection axis, double? majorUnit, bool zeroOnly)
    {
        if (zeroOnly || majorUnit is not { } unit) return [0];
        var extent = Math.Max(Math.Abs(axis.Min), Math.Abs(axis.Max));
        var count = Math.Clamp((int)Math.Floor(extent / unit + 1e-10), 0, 48);
        var direction = axis.Min < 0 ? -1 : 1;
        return Enumerable.Range(0, count + 1).Select(i => i == 0 ? 0d : direction * Math.Min(extent, i * unit)).ToArray();
    }

    private static string TreeLabel(string text, int available, int font)
    {
        var elements = StringInfo.ParseCombiningCharacters(text);
        var count = Math.Max(1, (int)(available / (font * .64)));
        return elements.Length <= count ? text : text[..elements[count - 1]] + "…";
    }

    private static string TickText(double value, double[] ticks, bool slovak)
    {
        string Format(int precision) => value.ToString($"G{precision}", CultureInfo.InvariantCulture);
        var shortText = Format(6);
        var text = ticks.Any(t => t != value && t.ToString("G6", CultureInfo.InvariantCulture) == shortText) ? Format(17) : shortText;
        return slovak ? text.Replace('.', ',') : text;
    }

    private static string Dash(bool dashed) => dashed ? " stroke-dasharray=\"5 4\"" : "";

    private static string DrawingId(string value) => value.Length <= 2048 ? Escape(value)
        : "sha256-" + Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(value)));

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

        private readonly ChartVectorAxis projection = new(Min, Max, Start, End, Log, Order);

        internal AxisProjection WithDrawingRange(double start, double end) => new(Min, Max, start, end, Order, Log);

        internal double Map(double n) => projection.Map(n);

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
