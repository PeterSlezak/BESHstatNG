using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class PortableChartSvg
{
    internal const int MaximumPoints = 5000;
    internal const double IntervalCapHalfLength = 7;
    internal static int PointLimit(ChartDescription chart) => chart.ReferenceKey == "violin-plot"
        ? ChartDocument.MaximumPreparedViolinPoints : MaximumPoints;
    internal static int CategoryLimit(ChartDescription chart) => chart.ReferenceKey == "violin-plot"
        ? ChartDocument.MaximumPreparedViolinGroups : 24;
    internal static int MaximumSeries(ChartDescription chart) => chart.ReferenceKey == PcoaReport.MapId ? PcoaReport.MaximumMapSeries
        : chart.ReferenceKey == "violin-plot"
        ? ChartDocument.MaximumPreparedViolinSeries : chart.XAxis?.Scale == ChartScale.GroupPositions ? 160 : 24;
    private const int Width = 780, Left = 108, Right = 744, Top = 45, Bottom = 335;
    private const string Ink = "#172b41", Grid = "#dce3eb";
    private const int MaximumSvgBytes = 1_000_000;
    private const string CdfLabelNotice = "CdfPercentileLabelCapacity";
    private const string LabelNotice = "PortableChartLabelCapacity";
    internal const string MultivariateLabelNotice = "MultivariateLabelDensity";

    internal static BlockedPlotPreview? Render(ChartDescription chart, CdfWorksheetAppearance? appearance = null) =>
        Render(chart, appearance, null, default, out _);

    internal static BlockedPlotPreview? Render(ChartDescription chart, CdfWorksheetAppearance? appearance,
        CultureInfo? culture, CancellationToken token, out string? labelNotice, ChartViewport? size = null)
    {
        token.ThrowIfCancellationRequested();
        labelNotice = null;
        try { return Draw(chart, appearance, culture?.TwoLetterISOLanguageName == "sk", token, out labelNotice, size); }
        catch (ChartContractException error) when (error.Code == "chart.invalid-viewport") { return null; }
        catch (SvgCapacityException) { return null; }
    }

    private static BlockedPlotPreview? Draw(ChartDescription chart, CdfWorksheetAppearance? appearance,
        bool slovak, CancellationToken token, out string? labelNotice, ChartViewport? size)
    {
        labelNotice = null;
        if (chart.Availability != ChartAvailability.Available || chart.Series.Count > MaximumSeries(chart) ||
            chart.Series.Sum(series => series.Points.Count) > PointLimit(chart) || chart.XAxis.Categories.Count > CategoryLimit(chart) ||
            chart.Annotations.Count > 4 || chart.Legend.Count > (chart.ReferenceKey == PcoaReport.MapId ? PcoaReport.MaximumMapSeries : 24)) return null;

        if (size is null && appearance is { } pointSize &&
            (pointSize.Width != CdfWorksheetAppearance.DefaultWidth || pointSize.Height != CdfWorksheetAppearance.DefaultHeight))
            size = new(pointSize.Width, pointSize.Height);
        var designScale = size is { } frame ? Math.Min(1, Math.Min(frame.Width / 780d, frame.Height / 416d)) : 1;
        var designWidth = size is { } requested ? Math.Max(Width, (int)Math.Floor(requested.Width / designScale)) : Width;
        var rightEdge = Right + designWidth - Width;
        var category = chart.XAxis.Scale == ChartScale.Categories;
        var grouped = chart.XAxis.Scale == ChartScale.GroupPositions;
        var horizontal = chart.Series.Any(series => series.Role == ChartSeriesRole.HorizontalHistogram);
        var mirrored = horizontal || chart.Series.Any(series => series.Role == ChartSeriesRole.MirroredHistogram);
        var bins = chart.Series.Where(series => series.Connection == ChartConnection.HistogramBins).ToArray();
        var columnSeries = chart.Series.Where(series => series.Connection == ChartConnection.CategoryColumns).ToArray();
        var intervalSeries = chart.Series.Where(series => series.Connection != ChartConnection.HistogramBins &&
            series.Points.Any(point => point.Lower.HasValue || point.Upper.HasValue)).ToHashSet();
        var intervalGuide = intervalSeries.Any(series => series.Points.Any(point =>
            point.Lower.HasValue != point.Upper.HasValue || point.Y.HasValue && !point.Lower.HasValue));
        var positions = chart.XAxis.Categories.Select((item, index) => (item.Key, Index: (double)index))
            .ToDictionary(item => item.Key, item => item.Index, StringComparer.Ordinal);
        var scoreAxes = chart.ReferenceKey is (PcaReport.ScorePlotId or PcaReport.BiplotId) && !horizontal &&
            chart.XAxis.Scale == ChartScale.Linear && chart.YAxis.Scale == ChartScale.Linear;
        double OriginalX(ChartPoint point) => category ? positions[point.CategoryKey] : point.X!.Value;
        var points = chart.Series.SelectMany(series => series.Points).ToArray();
        if (points.Length == 0) return null;
        var yValues = points.SelectMany(p => new[] { p.Y, p.Lower, p.Upper }).OfType<double>();
        var y = AxisProjection.Create(chart.YAxis, yValues, horizontal ? Left : Bottom, horizontal ? Right : Top);
        var x = category
            ? new AxisProjection(-.5, positions.Count - .5, Left, Right, chart.XAxis.Order, false)
            : AxisProjection.Create(chart.XAxis, points.Select(OriginalX), horizontal ? Bottom : Left, horizontal ? Top : Right);
        if (x is null || y is null)
        {
            if (scoreAxes) labelNotice = LabelNotice;
            return null;
        }
        var multivariatePoints = PortableWorksheetCharts.UsesEqualPlotUnits(chart.ReferenceKey);
        var dendrogram = PortableWorksheetCharts.IsDendrogram(chart.ReferenceKey);
        var treeBottom = chart.ReferenceKey == "hierarchical-dendrogram-bottom";
        var treeLeft = chart.ReferenceKey == "hierarchical-dendrogram-left";
        var treeSideways = treeLeft || chart.ReferenceKey == "hierarchical-dendrogram-right";
        var contribution = category && PortableWorksheetCharts.IsCorrespondencePlot(chart.ReferenceKey);
        const int covariateFont = 13;
        IReadOnlyList<ChartLabel> annotations = RocReportPresentation.HasOnlyClassAnnotations(chart) ? [] : chart.Annotations;
        var legendFont = LegendFont;
        var legend = LegendLayout(chart, token, legendFont, out int legendHeight);
        var intervalGuideHeight = intervalGuide ? 22 : 0;
        var footer = legendHeight + 23 * annotations.Count + intervalGuideHeight;
        var panelExtension = size is { } frameLayout ? Math.Max(0, (int)Math.Floor(frameLayout.Height / designScale) - 416 - footer) : 0;
        var bottomEdge = Bottom + panelExtension;
        if (size is not null)
        {
            x = horizontal ? x.WithDrawingRange(bottomEdge, Top) : x.WithDrawingRange(Left, rightEdge);
            y = horizontal ? y.WithDrawingRange(Left, rightEdge) : y.WithDrawingRange(bottomEdge, Top);
        }
        var plot = new ChartLabelBounds(Left, Top, rightEdge - Left, bottomEdge - Top);
        var covariates = chart.ReferenceKey == "psm-love"
            ? chart.Series.SingleOrDefault(series => series.Id == "covariate-labels")?.Points.Where(point => point.Y.HasValue)
            : null;
        var covariateLabels = covariates?.Select(point =>
            (Row: point.Y!.Value, Text: point.Label!, Block: PortableChartLabelText.Measure(point.Label!, covariateFont, 16, token))).ToArray();
        var extraHeight = 0;
        if (covariateLabels is { Length: > 0 })
        {
            var labelWidth = Math.Max(Left, Math.Ceiling(covariateLabels.Max(item => item.Block.Width)) + 25);
            var rowHeight = covariateLabels.Max(item => item.Block.Height) + 10;
            extraHeight = Math.Max(0, rowHeight * covariateLabels.Length - (bottomEdge - Top));
            plot = new ChartLabelBounds(labelWidth, Top, rightEdge - labelWidth, bottomEdge - Top + extraHeight);
            x = x.WithDrawingRange(plot.X, plot.Right);
            y = y.WithDrawingRange(plot.Bottom, plot.Y);
        }
        var treeHeightOnlyZero = dendrogram && points.All(point => (treeSideways ? point.X : point.Y) == 0);
        if (dendrogram)
        {
            // Reserve screen space outside the scientific coordinate region.
            var plotTop = treeBottom ? 66 : Top;
            var plotRight = treeLeft ? rightEdge - 94 : rightEdge;
            plot = new ChartLabelBounds(Left, plotTop, plotRight - Left, bottomEdge - plotTop);
            x = x.WithDrawingRange(plot.X, plot.Right);
            y = y.WithDrawingRange(plot.Bottom, plot.Y);
        }
        if (multivariatePoints && !scoreAxes && !horizontal && !x.Log && !y.Log)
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
        if (covariateLabels is { Length: > 0 }) yTicks = [];
        if (dendrogram)
        {
            xTicks = treeSideways ? TreeTicks(x, chart.XAxis.MajorUnit, treeHeightOnlyZero) : [];
            yTicks = treeSideways ? [] : TreeTicks(y, chart.YAxis.MajorUnit, treeHeightOnlyZero);
        }
        var title = PortableWorksheetCharts.Caption(chart);
        var description = PortableWorksheetCharts.Description(chart);
        if (title.Length is 0 or > 256 || description.Length is 0 or > 2048) return null;
        ChartVectorPoint Project(double dataX, double dataY) => horizontal
            ? new(y.Map(dataY), x.Map(dataX)) : new(x.Map(dataX), y.Map(dataY));
        if (extraHeight + panelExtension > 0)
            legend = LegendLayout(chart, token, legendFont, out legendHeight, extraHeight + panelExtension);
        var height = 416 + panelExtension + extraHeight + legendHeight + 23 * annotations.Count + intervalGuideHeight;
        var viewportWidth = size?.Width ?? appearance?.Width ?? Width;
        var viewportHeight = size?.Height ?? appearance?.Height ?? height;
        var scale = Math.Min((double)viewportWidth / designWidth, (double)viewportHeight / height);
        if (multivariatePoints && legend.Count > 0 && scale * legendFont < 8)
        {
            legendFont = (int)Math.Min(24, Math.Ceiling(9 / scale));
            legend = LegendLayout(chart, token, legendFont, out legendHeight, extraHeight + panelExtension);
            height = 416 + panelExtension + extraHeight + legendHeight + 23 * annotations.Count + intervalGuideHeight;
            scale = Math.Min((double)viewportWidth / designWidth, (double)viewportHeight / height);
        }
        int? adaptiveAxisFont = null;
        if (scoreAxes)
        {
            var scoreLayout = LayoutScoreAxes(x, y, chart.XAxis, chart.YAxis, plot, scale, slovak, designWidth);
            if (scoreLayout is null)
            {
                labelNotice = LabelNotice;
                return null;
            }
            (x, y, plot, xTicks, yTicks, adaptiveAxisFont) = scoreLayout;
        }
        if (xTicks is null || yTicks is null) return null;
        var hasCdfLabels = chart.Series.Any(series => IsCdfPercentile(chart, series) && series.Points.Any(p => p.Label is { Length: > 0 }));
        var pointFont = (int)Math.Min(24, Math.Max(12, Math.Ceiling(9 / scale)));
        var optionalPoints = new List<(ChartSeries Series, ChartPoint Point, string Id)>();
        var tooltipBytes = MaximumSvgBytes / 4;
        var tooltipOmitted = false;
        if (height > BlockedWorksheetPlots.MaximumDimension || size is not null && scale * LegendFont < 6 ||
            covariateLabels is { Length: > 0 } && scale * covariateFont < 8 ||
            !multivariatePoints && legend.Count > 0 && scale * legendFont < 8)
        {
            labelNotice = hasCdfLabels ? CdfLabelNotice : LabelNotice;
            return null;
        }
        var callouts = new List<LabelDrawing>();
        foreach (var series in chart.Series)
        {
            if (covariateLabels is { Length: > 0 } &&
                (series.Id == "covariate-labels" || series.Id.StartsWith("psm-channel-", StringComparison.Ordinal))) continue;
            for (int i = 0; i < series.Points.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                var point = series.Points[i];
                if (point.Y is not { } value || point.Label is not { Length: > 0 } text) continue;
                if (multivariatePoints && series.Marker != ChartMarker.NoMarker)
                {
                    if (!string.IsNullOrWhiteSpace(text)) optionalPoints.Add((series, point, PointId(series, i)));
                    continue;
                }
                if (contribution ||
                    PortableWorksheetCharts.IsRowProvenance(chart, series, point)) continue;
                if (callouts.Count + legend.Count == ChartLabelPlacement.MaximumLabels || scale * PortableChartLabelText.Font < 9)
                {
                    labelNotice = hasCdfLabels ? CdfLabelNotice : LabelNotice;
                    return null;
                }
                var block = PortableChartLabelText.Measure(text, PortableChartLabelText.Font, PortableChartLabelText.LineHeight, token);
                var request = new ChartLabelRequest(PointId(series, i), Project(OriginalX(point), value),
                    block.Width + 2 * PortableChartLabelText.Padding, block.Height + 2 * PortableChartLabelText.Padding,
                    plot, ChartLabelPosition.Callout);
                callouts.Add(new(series, request, block, IsCdfPercentile(chart, series) ? "percentile-label" : "point-label"));
            }
        }
        // Collect the projected marks as they are drawn, using the same plot clip.
        var protectedMarks = hasCdfLabels || optionalPoints.Count != 0 ? new List<ChartLabelStroke>() : null;
        var markPadding = intervalSeries.Count > 0 ? IntervalCapHalfLength + 1 : 4;
        var markClip = new ChartLabelBounds(plot.X - markPadding, plot.Y - markPadding,
            plot.Width + 2 * markPadding, plot.Height + 2 * markPadding);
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
        void Marker(double px, double py, ChartMarker marker, string color, string? tooltip = null, string identity = "", double plusRadius = 4)
        {
            var text = tooltip is null ? "" : $"<title>{Escape(tooltip)}</title>";
            if (marker == ChartMarker.Point)
                Add($"<circle cx=\"{px:0.###}\" cy=\"{py:0.###}\" r=\"3\" fill=\"{color}\"{identity}>{text}</circle>");
            else if (marker == ChartMarker.Diamond)
                Add($"<path d=\"M {px:0.###} {py - 4:0.###} L {px + 4:0.###} {py:0.###} L {px:0.###} {py + 4:0.###} L {px - 4:0.###} {py:0.###} Z\" fill=\"{color}\"{identity}>{text}</path>");
            else if (marker == ChartMarker.Plus)
            {
                Add($"<g{identity}>{text}");
                Segment(px - plusRadius, py, px + plusRadius, py, color, 1.5);
                Segment(px, py - plusRadius, px, py + plusRadius, color, 1.5);
                Append("</g>");
            }
        }

        Add($"<svg xmlns=\"http://www.w3.org/2000/svg\" role=\"img\" viewBox=\"0 0 {viewportWidth} {viewportHeight}\"><title>{Escape(title)}</title><desc>{Escape(description)}</desc>");
        Add($"<rect x=\"0\" y=\"0\" width=\"{viewportWidth}\" height=\"{viewportHeight}\" fill=\"#ffffff\"/>");
        if (appearance is not null || size is not null)
        {
            var dx = (viewportWidth - scale * designWidth) / 2;
            var dy = (viewportHeight - scale * height) / 2;
            Add($"<g transform=\"translate({dx:0.######} {dy:0.######})\"><g transform=\"scale({scale:0.######})\">");
        }
        Add($"<defs><clipPath id=\"{clip}\"><rect x=\"{markClip.X:0.###}\" y=\"{markClip.Y:0.###}\" width=\"{markClip.Width:0.###}\" height=\"{markClip.Height:0.###}\"/></clipPath></defs>");
        if (chart.DisplayTitle) Label(designWidth / 2, 26, title, size: 17, available: designWidth - 36);
        if (horizontal)
        {
            foreach (var tick in yTicks)
            {
                var px = y.Map(tick);
                Segment(px, Top, px, bottomEdge + 4, Grid, 1);
                Label(px, bottomEdge + 22, TickText(Math.Abs(tick), yTicks, slovak), available: 75);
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
                    Label(plot.X - 8, py + 4, TickText(mirrored || treeBottom ? Math.Abs(tick) : tick, yTicks, slovak), "end",
                        size: adaptiveAxisFont ?? 13, available: adaptiveAxisFont.HasValue ? 0 : Left - 39);
                    if (dendrogram) Append("</g>");
                }
            }
            foreach (var tick in xTicks)
            {
                var px = x.Map(tick);
                if (appearance?.VerticalGridlines == true) Segment(px, plot.Y, px, plot.Bottom, Grid, 1);
                Segment(px, plot.Bottom, px, plot.Bottom + 5, Ink, 1);
                if (contribution)
                {
                    var index = (int)tick;
                    var item = chart.XAxis.Categories[index];
                    var slot = plot.Width / xTicks.Length;
                    var stride = Math.Max(1, (int)Math.Ceiling(48 / slot));
                    var available = (int)Math.Min(slot * stride - 6, 2 * Math.Min(px - plot.X, plot.Right - px) - 6);
                    var tooltip = PayForTooltip(item.Text) ? $"<title>{Escape(item.Text)}</title>" : "";
                    Add($"<g data-role=\"correspondence-category-label\" data-source=\"{DrawingId(item.Key)}\">{tooltip}");
                    if (index % stride == stride / 2)
                    {
                        var visible = AbbreviateLabel(item.Text, available, 13);
                        if (visible != item.Text || tooltip.Length == 0) labelNotice = MultivariateLabelNotice;
                        Label(px, plot.Bottom + 22, visible, available: available);
                    }
                    else labelNotice = MultivariateLabelNotice;
                    Append("</g>");
                    continue;
                }
                if (!dendrogram || treeSideways)
                {
                    if (dendrogram) Add($"<g data-role=\"dendrogram-height-tick\" data-id=\"{Math.Abs(tick):R}\" data-source=\"{tick:R}\">");
                    var baseline = adaptiveAxisFont is { } font ? Math.Max(22, font + 8) : 22;
                    Label(px, plot.Bottom + baseline, category || grouped ? chart.XAxis.Categories[(int)tick - (grouped ? 1 : 0)].Text : TickText(treeLeft ? Math.Abs(tick) : tick, xTicks, slovak),
                        size: adaptiveAxisFont ?? 13, available: adaptiveAxisFont.HasValue ? 0
                            : (int)plot.Width / Math.Max(1, xTicks.Length - (category ? 0 : 1)) - 6);
                    if (dendrogram) Append("</g>");
                }
            }
        }
        if (covariateLabels is not null)
        {
            foreach (var item in covariateLabels)
            {
                var py = y.Map(item.Row);
                Segment(plot.X - 4, py, plot.Right, py, Grid, 1);
                Add($"<g data-role=\"covariate-label\" data-row=\"{item.Row:R}\"><title>{Escape(item.Text)}</title>");
                var baseline = py - item.Block.Height / 2.0 + covariateFont;
                foreach (var line in item.Block.Lines)
                {
                    Label(plot.X - 8, baseline, line, "end", size: covariateFont);
                    baseline += item.Block.LineSize;
                }
                Append("</g>");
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
            Label(treeLeft ? designWidth - 21 : 21, plot.Y + plot.Height / 2,
                PortableWorksheetCharts.AxisTitle(chart.YAxis), rotate: true, available: (int)plot.Height);
        }
        else
        {
            Segment(plot.X, plot.Y, plot.X, plot.Bottom, Ink, 1);
            Segment(plot.X, plot.Bottom, plot.Right, plot.Bottom, Ink, 1);
            Label(plot.X + plot.Width / 2, plot.Bottom + 48, PortableWorksheetCharts.AxisTitle(horizontal ? chart.YAxis : chart.XAxis), available: rightEdge - Left);
            if (covariateLabels is null) Label(adaptiveAxisFont.HasValue ? 21 : plot.X - (Left - 21), plot.Y + plot.Height / 2,
                PortableWorksheetCharts.AxisTitle(horizontal ? chart.XAxis : chart.YAxis), rotate: true, available: bottomEdge - Top);
        }
        var colors = PortableWorksheetCharts.ColorKeys(chart);
        var marksStart = svg.Length;
        Add($"<g clip-path=\"url(#{clip})\">");
        foreach (var series in chart.Series)
        {
            if (covariates is not null && series.Id == "covariate-labels") continue;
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
                for (int i = 0; i < series.Points.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    var point = series.Points[i];
                    if (point.Y is null && point.Lower is null && point.Upper is null) continue;
                    var pointX = OriginalX(point);
                    if (intervalSeries.Contains(series))
                    {
                        ChartVectorPoint? lo = point.Lower is { } lower ? Project(pointX, lower) : null;
                        ChartVectorPoint? hi = point.Upper is { } upper ? Project(pointX, upper) : null;
                        if (lo is { } first && hi is { } last && !first.Equals(last))
                            ScientificSegment(first, last, color, 1.4);
                        if (lo is { } low) Cap(low);
                        if (hi is { } high && !Nullable.Equals(hi, lo)) Cap(high);
                        if (lo is null && hi is { } upperEnd) EndpointText(upperEnd, "U");
                        if (hi is null && lo is { } lowerEnd) EndpointText(lowerEnd, "L");
                        if (lo is null && hi is null && point.Y is { } loneEstimate)
                            EndpointText(Project(pointX, loneEstimate), "–");

                        void Cap(ChartVectorPoint bound) =>
                            ScientificSegment(new(bound.X - (horizontal ? 0 : IntervalCapHalfLength), bound.Y - (horizontal ? IntervalCapHalfLength : 0)),
                                new(bound.X + (horizontal ? 0 : IntervalCapHalfLength), bound.Y + (horizontal ? IntervalCapHalfLength : 0)), color, 1.4);

                        void EndpointText(ChartVectorPoint anchor, string caption)
                        {
                            var xInset = Math.Min(5, plot.Width / 2);
                            var px = Math.Clamp(anchor.X + (anchor.X + 20 <= plot.Right ? 14 : -14), plot.X + xInset, plot.Right - xInset);
                            var py = Math.Clamp(anchor.Y + (horizontal ? 15 : 4), plot.Y + Math.Min(10, plot.Height), plot.Bottom);
                            Label(px, py, caption, size: 12);
                        }
                    }
                    if (point.Y is not { } value) continue;
                    var center = Project(pointX, value);
                    if (series.Marker != ChartMarker.NoMarker)
                    {
                        Protect(center, center, series.Marker == ChartMarker.Point ? 3 : 5);
                        if (dendrogram && series.Id == "leaves") continue;
                        var identity = multivariatePoints ? $" data-id=\"{DrawingId(PointId(series, i))}\"" +
                            (point.ObservationKey is { } key ? $" data-source=\"{DrawingId(key)}\"" : "") : "";
                        var tooltip = point.Label;
                        if (multivariatePoints && tooltip is { } full && !PayForTooltip(full))
                            tooltip = null;
                        var exclusion = chart.ReferenceKey.StartsWith("spc-panel-", StringComparison.Ordinal) && series.Id == "excluded";
                        Marker(center.X, center.Y, series.Marker, color, tooltip, identity, plusRadius: exclusion ? 6 : 4);
                    }
                }
            Append("</g>");
        }
        if (mirrored || hasTukeyStrip)
        {
            if (horizontal) Segment(y.Map(0), Top, y.Map(0), bottomEdge, Ink, 1);
            else Segment(Left, y.Map(0), rightEdge, y.Map(0), Ink, 1);
        }
        Append("</g>");
        if (dendrogram && chart.Series.FirstOrDefault(series => series.Id == "leaves") is { } leaves)
        {
            const int font = 12;
            var spacing = (treeSideways ? plot.Height : plot.Width) / Math.Max(1, leaves.Points.Count);
            var stride = Math.Max(1, (int)Math.Ceiling((treeSideways ? 15 : 19) / spacing));
            if (stride > 1) labelNotice = "ClusterLabelDensity";
            var available = (int)(treeSideways ? (treeLeft ? designWidth - plot.Right - 47 : plot.X - 47) : spacing * stride - 7);
            Add($"<g data-id=\"observation-labels\">");
            for (int i = 0; i < leaves.Points.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                var point = leaves.Points[i];
                if (point.Label is not { Length: > 0 } full || point.X is not { } xValue || point.Y is not { } yValue) continue;
                var center = Project(xValue, yValue);
                var source = point.ObservationKey is { } key ? $" data-source=\"{DrawingId(key)}\"" : "";
                var tooltip = PayForTooltip(full, full.Length <= 2048 ? 2 : 1) ? $"<title>{Escape(full)}</title>" : "";
                var accessible = tooltip.Length != 0 && full.Length <= 2048 ? $" aria-label=\"{Escape(full)}\"" : "";
                Add($"<g data-role=\"dendrogram-leaf-label\" data-id=\"{i + 1}\" role=\"img\"{source}{accessible}>{tooltip}");
                if (i % stride == 0)
                {
                    var visible = AbbreviateLabel(full, available, font);
                    if (visible != full || tooltip.Length == 0) labelNotice = "ClusterLabelDensity";
                    Label(center.X + (treeSideways ? treeLeft ? 12 : -12 : 0),
                        center.Y + (treeSideways ? 4 : treeBottom ? -13 : 25), visible,
                        !treeSideways ? "middle" : treeLeft ? "start" : "end", font, available: available);
                }
                Append("</g>");
            }
            Append("</g>");
            if (tooltipOmitted) labelNotice = "ClusterLabelDensity";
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

        bool PayForTooltip(string text, int copies = 1)
        {
            // Budget escaped bytes so outlier captions cannot consume the drawing.
            if (text.Length <= tooltipBytes)
            {
                var bytes = copies * Encoding.UTF8.GetByteCount(Escape(text));
                if (bytes <= tooltipBytes)
                {
                    tooltipBytes -= bytes;
                    return true;
                }
            }
            tooltipOmitted = true;
            return false;
        }

        if (optionalPoints.Count > 0)
        {
            var attempted = Math.Min(optionalPoints.Count, 96);
            var measured = new List<LabelDrawing>(attempted);
            if (pointFont * scale >= 8.999)
                for (int i = 0; i < attempted; i++)
                {
                    token.ThrowIfCancellationRequested();
                    var (series, point, id) = optionalPoints[i * optionalPoints.Count / attempted];
                    var text = point.Label!;
                    if (text.Length > 256) continue;
                    var block = PortableChartLabelText.Measure(text, pointFont, pointFont + 3, token);
                    if (block.Lines.Count > 2 || block.Width == 0) continue;
                    var request = new ChartLabelRequest(id, Project(OriginalX(point), point.Y!.Value),
                        block.Width + 2 * PortableChartLabelText.Padding, block.Height + 2 * PortableChartLabelText.Padding,
                        plot, ChartLabelPosition.Callout);
                    measured.Add(new(series, request, block, "multivariate-point-label"));
                }
            var pointLayout = ChartLabelPlacement.PlaceOptionalPoints(measured.Select(item => item.Request).ToArray(),
                protectedMarks!, markClip, token);
            var byId = measured.ToDictionary(item => item.Request.Id, StringComparer.Ordinal);
            if (pointLayout.Count != optionalPoints.Count || tooltipOmitted) labelNotice = MultivariateLabelNotice;
            foreach (var placed in pointLayout)
            {
                token.ThrowIfCancellationRequested();
                var label = byId[placed.Id];
                var box = placed.Bounds;
                Add($"<g data-role=\"{label.Role}\" data-id=\"{DrawingId(placed.Id)}\">");
                DrawConnector(placed.Leader!.Value, PortableWorksheetCharts.Color(label.Series, colors), 1.15);
                Add($"<rect x=\"{box.X:0.###}\" y=\"{box.Y:0.###}\" width=\"{box.Width:0.###}\" height=\"{box.Height:0.###}\" fill=\"#ffffff\"/>");
                DrawText(label.Text, box.X + PortableChartLabelText.Padding,
                    box.Y + PortableChartLabelText.Padding + pointFont, pointFont);
                Append("</g>");
            }
        }

        var labels = callouts.Concat(legend).ToArray();
        var layout = FindLayout();
        if (layout is null && hasCdfLabels)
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
            return hasCdfLabels
                ? ChartLabelPlacement.PlaceProtected(requests, protectedMarks!, markClip, token)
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
                var py = box.Y + legendFont - 4;
                if (series.Connection is ChartConnection.HistogramBins or ChartConnection.CategoryColumns)
                    Rectangle(px, py - 4, px + 22, py + 4, color);
                else if (series.Connection != ChartConnection.Disconnected)
                    Segment(px, py, px + 22, py, color, series.Emphasis ? 2.5 : 1.4, series.Dashed);
                Marker(px + 11, py, series.Marker, color);
                if (label.Text.Lines.Count != 0) DrawText(label.Text, box.X, box.Y + legendFont, legendFont);
            }
            Append("</g>");
        }
        for (int index = 0; index < annotations.Count; index++)
            Label(designWidth / 2, 412 + panelExtension + extraHeight + legendHeight + index * 23, annotations[index].Text, available: designWidth - 36);
        if (intervalGuide)
            Label(designWidth / 2, height - 8, OfficeStrings.ChartText("IntervalCapKey", slovak), size: 13, available: designWidth - 36);
        if (appearance is not null || size is not null) Append("</g></g>");
        Append("</svg>");

        void Rectangle(double x1, double y1, double x2, double y2, string color)
        {
            Add($"<rect x=\"{Math.Min(x1, x2):0.###}\" y=\"{Math.Min(y1, y2):0.###}\" width=\"{Math.Abs(x1 - x2):0.###}\" height=\"{Math.Abs(y1 - y2):0.###}\" fill=\"{color}\"/>");
        }
        var result = svg.ToString();
        if (Encoding.UTF8.GetByteCount(result) > MaximumSvgBytes) return null;
        return new(chart.ArtifactId, title, description, result, viewportWidth, viewportHeight) { SizeInPoints = appearance is not null };
    }

    internal static bool CdfLabelsFit(ChartDescription chart, CdfWorksheetAppearance? appearance = null)
    {
        Render(chart, appearance, null, default, out var notice);
        return notice != CdfLabelNotice;
    }

    private static bool IsCdfPercentile(ChartDescription chart, ChartSeries series) =>
        chart.ReferenceKey == "cdf-curve" && series.Role == ChartSeriesRole.Reference &&
        series.Id.Contains("-percentile-", StringComparison.Ordinal);

    private const int LegendFont = 13;
    private sealed record LabelDrawing(ChartSeries Series, ChartLabelRequest Request,
        PortableChartLabelText.Block Text, string Role);
    private sealed class SvgCapacityException : Exception;

    private static List<LabelDrawing> LegendLayout(ChartDescription chart, CancellationToken token, int font, out int height, int verticalOffset = 0)
    {
        height = 0;
        var items = new List<LabelDrawing>(chart.Legend.Count);
        if (!chart.ShowLegend) return items;
        var series = chart.Series.ToDictionary(item => item.Id, StringComparer.Ordinal);
        for (int row = 0; row < chart.Legend.Count; row += 2)
        {
            var top = 403 + verticalOffset + height;
            var left = AddItem(row, Left + 29, top);
            var right = row + 1 < chart.Legend.Count ? AddItem(row + 1, Left + 343, top) : 0;
            height += Math.Max(23, Math.Max(left, right) + 6);
        }
        return items;

        int AddItem(int index, int x, int top)
        {
            var item = chart.Legend[index];
            var line = font + 4;
            var block = PortableChartLabelText.Measure(item.Text, font, line, token);
            var itemHeight = Math.Max(line, block.Height);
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

    private static string AbbreviateLabel(string text, int available, int font)
    {
        var elements = StringInfo.GetTextElementEnumerator(text);
        var count = Math.Max(1, (int)(available / (font * 1.05)));
        var last = 0;
        for (int i = 0; i < count; i++)
        {
            if (!elements.MoveNext()) return text;
            last = elements.ElementIndex;
        }
        return elements.MoveNext() ? text[..last] + "…" : text;
    }

    private static string TickText(double value, double[] ticks, bool slovak)
    {
        string Format(int precision) => value.ToString($"G{precision}", CultureInfo.InvariantCulture);
        var shortText = Format(6);
        var text = ticks.Any(t => t != value && t.ToString("G6", CultureInfo.InvariantCulture) == shortText) ? Format(17) : shortText;
        return slovak ? text.Replace('.', ',') : text;
    }

    private static string Dash(bool dashed) => dashed ? " stroke-dasharray=\"5 4\"" : "";

    private static string PointId(ChartSeries series, int index) =>
        FormattableString.Invariant($"point:{series.Id}:{index}");

    private static string DrawingId(string value) => value.Length <= 2048 ? Escape(value)
        : "sha256-" + Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(value)));

    private static string Escape(string value)
    {
        var safe = string.Concat(value.EnumerateRunes().Where(r => r.Value > 0xffff || XmlConvert.IsXmlChar((char)r.Value)));
        return System.Security.SecurityElement.Escape(safe) ?? "";
    }

    private sealed record ScoreAxisLayout(AxisProjection X, AxisProjection Y, ChartLabelBounds Plot,
        double[] XTicks, double[] YTicks, int? AdaptiveFont);

    private static ScoreAxisLayout? LayoutScoreAxes(AxisProjection x, AxisProjection y, ChartAxis xAxis, ChartAxis yAxis,
        ChartLabelBounds available, double scale, bool slovak, int designWidth)
    {
        var nominal = FitScorePlot(available, x.Min, x.Max, y.Min, y.Max);
        if (nominal is { Width: >= PcaAxisLayout.MinimumWidth, Height: >= PcaAxisLayout.MinimumHeight } ordinary &&
            x.Ticks(xAxis.MajorUnit) is { } ordinaryX && y.Ticks(yAxis.MajorUnit) is { } ordinaryY)
        {
            var displayedX = x.WithDrawingRange(ordinary.X, ordinary.Right);
            var displayedY = y.WithDrawingRange(ordinary.Bottom, ordinary.Y);
            if (TickLabelsSeparate(displayedX, ordinaryX, true, 13, slovak) &&
                TickLabelsSeparate(displayedY, ordinaryY, false, 13, slovak) &&
                WidestTick(ordinaryX, 13, slovak) <= ordinary.Width / Math.Max(1, ordinaryX.Length - 1) - 6 &&
                WidestTick(ordinaryX, 13, slovak) / 2 <= Math.Min(ordinary.X, designWidth - ordinary.Right) - 4 &&
                WidestTick(ordinaryY, 13, slovak) <= Left - 39)
                return new(displayedX, displayedY, ordinary, ordinaryX, ordinaryY, null);
        }

        // The layout is verified in unscaled design units. Adaptive labels reserve at least eight
        // viewport pixels at the nominal display size, without stretching individual glyphs.
        var minimumFont = Math.Ceiling(8 / scale);
        if (minimumFont > 24) return null;
        var font = Math.Max(13, (int)minimumFont);
        var xAutomatic = xAxis.Minimum is null && xAxis.Maximum is null;
        var yAutomatic = yAxis.Minimum is null && yAxis.Maximum is null;
        var area = available;
        for (int attempt = 0; attempt < 3; attempt++)
        {
            var bounds = PcaAxisLayout.Expand(area, x.Min, x.Max, y.Min, y.Max, xAutomatic, yAutomatic);
            if (FitScorePlot(area, bounds.XMinimum, bounds.XMaximum, bounds.YMinimum, bounds.YMaximum) is not { } fitted)
                return null;
            var displayedX = new AxisProjection(bounds.XMinimum, bounds.XMaximum, fitted.X, fitted.Right, x.Order, false);
            var displayedY = new AxisProjection(bounds.YMinimum, bounds.YMaximum, fitted.Bottom, fitted.Y, y.Order, false);
            if (ScoreAxisTicks(displayedX, xAxis.MajorUnit, true, font, slovak) is not { } xTicks ||
                ScoreAxisTicks(displayedY, yAxis.MajorUnit, false, font, slovak) is not { } yTicks)
                return null;
            var xHalf = WidestTick(xTicks, font, slovak) / 2 + 6;
            var yWidth = WidestTick(yTicks, font, slovak) + 39;
            // A thousandth is also the serialized coordinate precision. Ignore inconsequential
            // floating-point error when the outer text padding exactly matches a reserved margin.
            if (xHalf <= fitted.X + .001 && xHalf <= designWidth - fitted.Right + .001 && yWidth <= fitted.X + .001)
                return new(displayedX, displayedY, fitted, xTicks, yTicks, font);

            var left = Math.Max(area.X, Math.Max(xHalf, yWidth));
            var right = Math.Min(area.Right, designWidth - xHalf);
            if (right <= left) return null;
            area = new ChartLabelBounds(left, area.Y, right - left, area.Height);
        }
        return null;
    }

    private static ChartLabelBounds? FitScorePlot(ChartLabelBounds area, double xMin, double xMax, double yMin, double yMax)
    {
        // Normalizing both spans avoids infinity for the ratio of drawing units to a subnormal span.
        var xSpan = xMax - xMin;
        var ySpan = yMax - yMin;
        var longest = Math.Max(xSpan, ySpan);
        var normalizedX = xSpan / longest;
        var normalizedY = ySpan / longest;
        if (!(normalizedX > 0 && normalizedY > 0)) return null;
        var fitted = CorrespondenceMapLayout.EqualUnits(area, normalizedX, normalizedY);
        return fitted.Right > fitted.X && fitted.Bottom > fitted.Y ? fitted : null;
    }

    private static double[]? ScoreAxisTicks(AxisProjection axis, double? majorUnit, bool horizontal, int font, bool slovak)
    {
        if (majorUnit is not null)
            return axis.Ticks(majorUnit) is { } explicitTicks && TickLabelsSeparate(axis, explicitTicks, horizontal, font, slovak)
                ? explicitTicks : null;

        var endpoints = new[] { axis.Min, axis.Max };
        var spacing = horizontal ? WidestTick(endpoints, font, slovak) + 6 : font + 5;
        var available = Math.Abs(axis.End - axis.Start);
        // Center the numerical grid on exact multiples of the step, which retains a true zero
        // when the score extent straddles the origin. Each trial is bounded to at most nine ticks.
        for (int attempt = 0; attempt < 4; attempt++, spacing *= 1.5)
        {
            var unit = PcaAxisLayout.AutomaticMajorUnit(axis.Min, axis.Max, available, spacing);
            if (unit <= 0) break;
            var first = Math.Ceiling(axis.Min / unit);
            var count = Math.Floor(axis.Max / unit) - first + 1;
            if (!(count is >= 2 and <= 9)) continue;
            var ticks = Enumerable.Range(0, (int)count).Select(i => (first + i) * unit)
                .Where(tick => tick >= axis.Min && tick <= axis.Max)
                .Select(tick => tick == 0 ? 0 : tick).Distinct().ToArray();
            if (TickLabelsSeparate(axis, ticks, horizontal, font, slovak)) return ticks;
        }

        if (axis.Min < 0 && axis.Max > 0)
        {
            var withZero = new[] { axis.Min, 0, axis.Max };
            if (TickLabelsSeparate(axis, withZero, horizontal, font, slovak)) return withZero;
        }
        return TickLabelsSeparate(axis, endpoints, horizontal, font, slovak) ? endpoints : null;
    }

    private static bool TickLabelsSeparate(AxisProjection axis, double[] ticks, bool horizontal, int font, bool slovak)
    {
        if (ticks.Length < 2) return false;
        var labels = ticks.Select(tick => (Position: axis.Map(tick), Text: TickText(tick, ticks, slovak)))
            .OrderBy(tick => tick.Position).ToArray();
        if (labels.Select(label => label.Text).Distinct(StringComparer.Ordinal).Count() != labels.Length) return false;
        for (int index = 1; index < labels.Length; index++)
        {
            var spacing = horizontal
                ? (TickWidth(labels[index - 1].Text, font) + TickWidth(labels[index].Text, font)) / 2 + 6
                : font + 3;
            if (labels[index].Position - labels[index - 1].Position < spacing) return false;
        }
        return true;
    }

    private static double WidestTick(double[] ticks, int font, bool slovak) =>
        ticks.Max(tick => TickWidth(TickText(tick, ticks, slovak), font));

    // Tick strings contain only decimal digits, exponent markers, signs and punctuation.
    // These Arial estimates leave room around the typographic bounds before the inter-label gap.
    private static double TickWidth(string text, int font) => text.Sum(character => character switch
    {
        '.' or ',' => .36, '-' => .47, '+' => .67, 'E' => .76, _ => .64
    }) * font;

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
