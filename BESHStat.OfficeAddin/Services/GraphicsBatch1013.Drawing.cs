using BESHStatNG.Core;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

internal static partial class GraphicsBatch1013
{
    private const double Width = 760, Height = 460, Padding = 12, LabelGap = 10;
    private const double ScaleGap = 2, TickLength = 3, ScaleHeight = 13, ValueHeight = 12, ValueGap = 4;
    private const int MeasureFont = 12, SubtitleFont = 10, ScaleFont = 11, ValueFont = 11;
    private const string Ink = "#3f3f3f";

    private static GraphicsScene? Draw(BulletChartItem[] items, int firstRow, GraphicsProfile profile,
        GraphicsOptions options, CancellationToken token)
    {
        var title = options.Text("title").Trim();
        if (title.Length == 0) title = options.Local(profile.English, profile.Slovak);
        var titleBlock = PortableChartLabelText.Measure(title, 16, 20, token, (int)Width - 2 * (int)Padding);
        if (titleBlock.Lines.Count != 1 || titleBlock.Width > Width - 2 * Padding) return null;

        var showMeasures = options.Flag("measure-labels");
        var showSubtitles = options.Flag("subtitles");
        var showScales = options.Flag("scale-labels");
        var showTicks = options.Flag("tick-marks");
        var showActual = options.Flag("actual-labels");
        var showTarget = options.Flag("target-labels");
        var actualHeight = options.Number("actual-height", 36);
        var targetHeight = options.Number("target-height", 78);
        var targetWidth = options.Number("target-width", 2.25);

        var captions = items.Select(item => (
            Measure: MeasureText(showMeasures ? item.MeasureLabel : "", MeasureFont, 14, token, 205),
            Subtitle: MeasureText(showSubtitles ? item.Subtitle : "", SubtitleFont, 12, token, 205))).ToArray();
        var labelWidth = Math.Max(112, captions.Max(pair => Math.Max(pair.Measure.Width, pair.Subtitle.Width)));

        BulletDrawingLayout layout;
        try
        {
            layout = BulletMeasuredGeometryCore.ComputeLayout(Width, Height, items.Length, items.Any(item => item.HasSubtitle),
                Padding, title, 24, showMeasures, showSubtitles, labelWidth, LabelGap,
                showScales, showTicks, ScaleGap, TickLength, ScaleHeight, showTarget, ValueHeight, ValueGap, 8, 26);
        }
        catch (InvalidOperationException) { return null; }

        List<GraphicsMark> marks = [Text((Width - titleBlock.Width) / 2, Padding + 16, title, 16, 0, "bullet-title")];
        var palette = Palette(options.Text("palette"));
        var bandOutline = options.Flag("band-outlines") ? "#c0c0c0" : "none";
        var actualOutline = options.Flag("actual-outline") ? "#303030" : "none";
        for (var index = 0; index < items.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            var item = items[index];
            var sourceRow = firstRow + item.SourceIndex;
            var row = BulletMeasuredGeometryCore.ComputeRow(layout, index, showScales, showTicks, ScaleGap, TickLength,
                ScaleHeight, showTarget, ValueHeight, ValueGap);
            var (plotLeft, plotWidth) = (layout.PlotLeft, layout.PlotWidth);
            if (!DrawCaption(marks, layout, row, captions[index], sourceRow)) return null;

            foreach (var band in item.Bands)
            {
                var geometry = BulletMeasuredGeometryCore.BulletBand(band.NormalizedStart, band.NormalizedEnd, plotLeft, plotWidth);
                var colorIndex = BulletMeasuredGeometryCore.BulletPaletteIndex(band.DesirabilityRank, item.QualitativeRangeCount, palette.Length).Index;
                marks.Add(new("rect", [geometry.X1, row.BandTop, geometry.X2 - geometry.X1, layout.BandHeight],
                    Stroke: bandOutline, Fill: palette[colorIndex], Size: .5, Row: sourceRow, Role: "bullet-band"));
            }

            var actual = BulletMeasuredGeometryCore.BulletActual(item.ActualNormalized, layout.BandHeight,
                actualHeight / 100, row.BandCentreY, plotWidth);
            if (actual is not null)
                marks.Add(new("rect", [plotLeft, actual.Top, actual.Width, actual.Height], Stroke: actualOutline,
                    Fill: Ink, Size: .5, Row: sourceRow, Role: "bullet-actual"));
            var target = BulletMeasuredGeometryCore.BulletTarget(item.TargetNormalized, plotLeft, plotWidth,
                layout.BandHeight, targetHeight / 100, row.BandCentreY);
            var targetSegment = new[] { target.X, target.Y1, target.X, target.Y2 };
            // A light edge separates the dark target from the dark bar. Both
            // strokes share endpoints, so the selected height stays exact.
            if (actual is not null && actual.Width > 0 &&
                target.X - targetWidth / 2 <= plotLeft + actual.Width + (actualOutline == "none" ? 0 : .25))
                marks.Add(new("line", targetSegment, Stroke: "#ffffff", Size: targetWidth + 2,
                    Row: sourceRow, Role: "bullet-target-contrast"));
            marks.Add(new("line", targetSegment, Stroke: Ink, Size: targetWidth, Row: sourceRow, Role: "bullet-target"));

            if (!DrawScale(marks, item, layout, row, sourceRow, showScales, showTicks, options, token)) return null;
            var valueFormat = options.Text("value-format");
            if (showActual)
            {
                var valueLabel = Format(item, item.ActualValue, valueFormat, item.ActualValue);
                if (!DrawActualLabel(marks, item, valueLabel, layout, row, target.X, targetWidth, sourceRow, token))
                    return null;
            }
            if (showTarget)
            {
                var targetLabel = Format(item, item.TargetValue, valueFormat, item.TargetValue);
                var text = MeasureText(targetLabel, ValueFont, 13, token, 96);
                if (text.Lines.Count != 1 || text.Width > 96) return null;
                var area = BulletMeasuredGeometryCore.BulletTargetLabel(item.TargetNormalized, plotLeft, plotWidth, text.Width);
                marks.Add(Text(area.Left, row.TargetValueLabelTop + ValueFont, targetLabel, ValueFont, sourceRow, "bullet-target-label"));
            }
        }

        return new(Width, Height, marks.ToArray());
    }

    private static bool DrawCaption(List<GraphicsMark> marks, BulletDrawingLayout layout, BulletRowLayout row,
        (PortableChartLabelText.Block Measure, PortableChartLabelText.Block Subtitle) caption, int sourceRow)
    {
        if (!layout.LeftLabelsVisible) return true;
        var (measure, subtitle) = caption;
        var left = BulletMeasuredGeometryCore.BulletLeftArea(Padding, layout.PlotLeft, LabelGap);
        var height = measure.Height + subtitle.Height;
        if (height > layout.RowHeight - 4 || measure.Width > left.Width || subtitle.Width > left.Width) return false;
        var top = BulletMeasuredGeometryCore.BulletCenteredLabel(row.BandCentreY, height).Top;
        // A centered label block may sit above the band. Keep it within its own row's space.
        top = Math.Clamp(top, row.RowTop + 1, row.RowBottom - height - 1);
        for (var i = 0; i < measure.Lines.Count; i++)
            marks.Add(Text(left.Left + left.Width - measure.Width, top + MeasureFont + i * measure.LineSize,
                measure.Lines[i], MeasureFont, sourceRow, "bullet-measure"));
        top += measure.Height;
        for (var i = 0; i < subtitle.Lines.Count; i++)
            marks.Add(Text(left.Left + left.Width - subtitle.Width, top + SubtitleFont + i * subtitle.LineSize,
                subtitle.Lines[i], SubtitleFont, sourceRow, "bullet-subtitle"));
        return true;
    }

    private static bool DrawScale(List<GraphicsMark> marks, BulletChartItem item, BulletDrawingLayout layout,
        BulletRowLayout row, int sourceRow, bool showScales, bool showTicks, GraphicsOptions options, CancellationToken token)
    {
        if (!showScales && !showTicks) return true;
        var ticks = item.ScaleTicks;
        var format = options.Text("scale-format");
        var previousRight = double.NegativeInfinity;
        for (var i = 0; i < ticks.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var tick = BulletMeasuredGeometryCore.BulletTick(ticks[i], item.ScaleMaximum, layout.PlotLeft,
                layout.PlotWidth, row.BandBottom, TickLength);
            if (showTicks)
                marks.Add(new("line", [tick.X, row.BandBottom, tick.X, tick.Bottom], Stroke: Ink, Size: .5,
                    Row: sourceRow, Role: "bullet-tick"));
            if (!showScales) continue;
            var label = Format(item, ticks[i], format);
            var text = MeasureText(label, ScaleFont, 13, token, 96);
            if (text.Lines.Count != 1 || text.Width > 96) return false;
            var left = BulletMeasuredGeometryCore.BulletScaleLabel(i, ticks.Length, tick.X, layout.PlotLeft,
                layout.PlotWidth, text.Width).Left;
            if (left < previousRight + 3) return false;
            marks.Add(Text(left, row.ScaleLabelTop + ScaleFont, label, ScaleFont, sourceRow, "bullet-scale-label"));
            previousRight = left + text.Width;
        }
        return true;
    }

    private static bool DrawActualLabel(List<GraphicsMark> marks, BulletChartItem item, string label,
        BulletDrawingLayout layout, BulletRowLayout row, double targetX, double targetWidth, int sourceRow,
        CancellationToken token)
    {
        var text = MeasureText(label, ValueFont, 13, token, 96);
        if (text.Lines.Count != 1 || text.Width > 96) return false;
        var area = BulletMeasuredGeometryCore.BulletActualLabel(item.ActualNormalized, layout.PlotLeft,
            layout.PlotWidth, text.Width, ValueGap);
        var x = area.Left;
        var targetMargin = targetWidth / 2 + 2;
        if (x + text.Width >= targetX - targetMargin && x <= targetX + targetMargin)
            x = area.RightAligned ? targetX - text.Width - targetMargin : targetX + targetMargin;
        if (x < layout.PlotLeft || x + text.Width > layout.PlotLeft + layout.PlotWidth) return false;
        marks.Add(Text(x, row.BandCentreY + ValueFont * .35, label, ValueFont, sourceRow, "bullet-actual-label"));
        return true;
    }

    private static PortableChartLabelText.Block MeasureText(string text, int font, int lineHeight,
        CancellationToken token, int width) => PortableChartLabelText.Measure(text, font, lineHeight, token, width);

    private static string Format(BulletChartItem item, double value, string requested, double? additional = null) =>
        BulletChartPreparation.FormatNumeric(value, BulletChartPreparation.ResolveNumberFormat(item, requested, additional));

    private static GraphicsMark Text(double x, double y, string value, int font, int row, string role) =>
        new("text", [x, y], value, Stroke: "none", Fill: Ink, Size: font, Row: row, Role: role);

    private static string[] Palette(string palette) => palette switch
    {
        "blue" => ["#67849e", "#849eb5", "#a4b8c9", "#c5d3de", "#e2ebf2"],
        "green" => ["#698b6b", "#86a487", "#a6bea6", "#c7d8c6", "#e4efe3"],
        "warm" => ["#97775e", "#b1947c", "#cab29d", "#e0cfbe", "#f1e8de"],
        _ => ["#9c9c9c", "#b7b7b7", "#d0d0d0", "#e1e1e1", "#ececec"]
    };
}
