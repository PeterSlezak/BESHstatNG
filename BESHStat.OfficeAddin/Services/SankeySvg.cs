using System.Globalization;
using System.Text;
using System.Xml.Linq;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

internal static class SankeySvg
{
    internal static readonly ChartViewport DefaultSize = new(1013, 613);
    internal static bool IsSankey(OutputPlotArtifact plot) => plot.ReferenceKey == SankeyWorksheetApplication.PlotKey;
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private const int Font = 12, Line = 15, Padding = 19, MaximumSceneLength = 1_000_000;
    private const string Ink = "#202020";

    internal static BlockedPlotPreview? Preview(OutputPlotArtifact plot, SankeyAppearance appearance, OfficeStrings? strings,
        ChartViewport? size, CancellationToken token, out string? notice)
    {
        notice = "SankeyDrawingCapacity";
        if (plot.Data?.Sankey is not { } retained) return null;
        try
        {
            var culture = strings?.Culture ?? CultureInfo.GetCultureInfo("en-US");
            var chart = Draw(plot, retained, appearance, culture, size ?? DefaultSize, token);
            notice = chart is null ? "SankeyDrawingFit" : null;
            return chart;
        }
        catch (ArgumentException) { notice = "SankeyDrawingFit"; return null; }
        catch (InvalidOperationException) { notice = "SankeyDrawingFit"; return null; }
        catch (System.Xml.XmlException) { notice = "SankeyDrawingFit"; return null; }
    }

    private static BlockedPlotPreview? Draw(OutputPlotArtifact plot, SankeyPlotResult retained, SankeyAppearance a,
        CultureInfo culture, ChartViewport size, CancellationToken token)
    {
        var title = a.Title.Length == 0 ? plot.Caption : a.Title.Trim();
        var caption = title.Length == 0 ? plot.Caption : title;
        var legendText = culture.TwoLetterISOLanguageName == "sk" ? "Legenda" : "Legend";
        var graph = SankeyPlotCore.Relayout(retained, new SankeyPlotOptions
        {
            NodeOrder = a.Order, NodeGapFraction = a.Gap / 100d, CrossingReductionPasses = a.Passes,
            VerticalAlignment = a.Alignment
        });
        var nodes = graph.Nodes;
        var links = graph.Links;
        var headings = graph.StageNames;
        var byId = nodes.ToDictionary(node => node.Id, StringComparer.Ordinal);
        var categories = SpecialtyLegendPolicy.SankeyNodeOrder(nodes).DistinctBy(node => node.ColorKey).ToArray();
        var palette = Colors(a.Palette);
        var color = categories.Select((node, i) => (node.ColorKey, Fill: palette[i % palette.Length]))
            .ToDictionary(item => item.ColorKey, item => item.Fill, StringComparer.Ordinal);
        var labelMode = new SankeyChartSettings(inputPercentageBasis: a.Basis, inputNodeLabelMode: a.LabelMode);
        var width = a.NodeWidth / ChartViewport.PointsPerPixel;
        const double labelGap = 7, labelWidth = 150, legendWidth = 154, legendRow = 32, swatch = 12;
        var headingBlocks = a.Headings ? headings.Select(name => TextBlock(name, Font, Line, 220, token)).ToArray() : [];
        double padding = Padding;
        if (headingBlocks.Length > 0) padding = Math.Max(padding, headingBlocks[0].Width / 2 + 5 - width / 2);
        var layout = SankeyMeasuredGeometryCore.ComputeLayout(size.Width, size.Height, graph.StageCount, categories.Length,
            padding, title, 32, a.Headings, 35, a.Legend, legendText, legendRow, 14, legendWidth,
            a.Labels, labelGap, labelWidth, width);
        var stageX = SankeyMeasuredGeometryCore.StageCentres(graph.StageCount, layout.StageCentreLeft, layout.StageCentreRight);
        var ceilings = SankeyMeasuredGeometryCore.SankeyNodeCeilings(graph);
        var root = new XElement(Svg + "svg", A("viewBox", $"0 0 {size.Width} {size.Height}"),
            A("role", "img"), new XElement(Svg + "title", caption), new XElement(Svg + "desc", plot.Description),
            Rect(0, 0, size.Width, size.Height, "#ffffff"));
        var ribbons = new XElement(Svg + "g", A("data-role", "sankey-ribbons"));
        root.Add(ribbons);
        foreach (var link in links)
        {
            token.ThrowIfCancellationRequested();
            var source = byId[link.SourceNodeId];
            var target = byId[link.TargetNodeId];
            var stroke = a.Outline ? Math.Min(2d / 3, link.Thickness * layout.PlotHeight / 4) : 0;
            var route = SankeyMeasuredGeometryCore.SankeyRibbonRoute(source, target, link, stageX, ceilings,
                width, a.Curvature / 100d, layout.PlotTop, layout.PlotHeight, 1, stroke);
            if (route is null) return null;
            var path = RibbonPath(route, a.Curvature != 0);
            var fill = a.RibbonColor switch
            {
                SankeyRibbonColor.Target => color[target.ColorKey],
                SankeyRibbonColor.Neutral => "#bebebe",
                _ => color[source.ColorKey]
            };
            ribbons.Add(new XElement(Svg + "path", A("data-role", "sankey-ribbon"), A("data-source", source.Id),
                A("data-endpoint", target.Id), A("data-value", N(link.Value)), A("d", path), A("fill", fill),
                A("fill-opacity", N(1 - a.Transparency / 100d)), A("fill-rule", "nonzero"),
                a.Outline ? new[] { A("stroke", "#b0b0b0"),
                    A("stroke-width", N(stroke)) } : null));
        }
        var boxes = new XElement(Svg + "g", A("data-role", "sankey-nodes"));
        var labels = new XElement(Svg + "g", A("data-role", "sankey-node-labels"));
        root.Add(boxes, labels);
        var labelBottom = new double[graph.StageCount];
        foreach (var node in nodes)
        {
            token.ThrowIfCancellationRequested();
            var box = SankeyMeasuredGeometryCore.SankeyNode(node.X, node.Y, node.Height, width,
                layout.StageCentreLeft, layout.StageCentreRight, layout.PlotTop, layout.PlotHeight);
            var height = node.Height * layout.PlotHeight;
            var rect = Rect(box.Left, box.Top, width, height, color[node.ColorKey]);
            rect.Add(A("data-id", node.Id), A("data-value", N(node.Value)), A("stroke", "#707070"),
                A("stroke-width", N(Math.Min(1, height / 4))));
            boxes.Add(rect);
            if (!a.Labels) continue;
            var measured = SankeyMeasuredGeometryCore.SankeyNodeLabel(node.X, node.Y, node.Height, node.StageIndex,
                stageX, width, labelGap, labelWidth, Font, layout.StageCentreLeft, layout.StageCentreRight, layout.PlotTop, layout.PlotHeight);
            var label = SankeyChartPreparation.FormatNodeLabel(node, graph, labelMode, culture);
            var block = TextBlock(label, Font, Line,
                (int)Math.Min(labelWidth, measured.Width), token);
            var y = Math.Clamp(box.Top + height / 2 - block.Height / 2d, layout.PlotTop,
                layout.PlotTop + layout.PlotHeight - block.Height);
            if (block.Height > 3 * Line || label.Length > 2048 || block.Width > measured.Width || y < labelBottom[node.StageIndex] + 1 ||
                measured.Left + block.Width > size.Width ||
                (node.StageIndex + 1 < stageX.Length && measured.Left + block.Width + 2 > stageX[node.StageIndex + 1] - width / 2))
                return null;
            labelBottom[node.StageIndex] = y + block.Height;
            var labelGroup = new XElement(Svg + "g", A("aria-label", label));
            labels.Add(labelGroup);
            AddText(labelGroup, block, measured.Left, y, Font);
        }
        if (title.Length > 0)
        {
            var allotted = SankeyMeasuredGeometryCore.SankeyTitle(size.Width, padding, layout.LegendWidth, layout.LegendLeft).Width;
            var block = TextBlock(title, 18, 24, (int)allotted, token);
            if (block.Height > 24 || block.Width > allotted) return null;
            AddText(root, block, padding, padding - 1, 18, bold: true);
        }
        if (a.Headings)
        {
            var group = new XElement(Svg + "g", A("data-role", "sankey-stage-headings"));
            root.Add(group);
            var labelArea = SankeyMeasuredGeometryCore.SankeyStageLabel(graph.StageCount, layout.PlotWidth,
                layout.StageCentreLeft, layout.StageCentreRight, layout.PlotTop, layout.PlotHeight);
            double right = -2;
            for (int i = 0; i < stageX.Length; i++)
            {
                var block = headingBlocks[i];
                var x = SankeyMeasuredGeometryCore.SankeyStageLabelLeft(stageX[i], block.Width).Left;
                if (block.Height > 2 * Line || x < right + 2 || x + block.Width > size.Width) return null;
                AddText(group, block, stageX[i], labelArea.Top + 2, Font, bold: true, center: true);
                right = x + block.Width;
            }
        }
        if (a.Legend)
        {
            var group = new XElement(Svg + "g", A("data-role", "sankey-legend"));
            root.Add(group);
            AddText(group, TextBlock(legendText, Font, Line, 130, token), layout.LegendLeft, layout.LegendTop, Font, bold: true);
            for (int i = 0; i < categories.Length; i++)
            {
                var node = categories[i];
                var item = SankeyMeasuredGeometryCore.SankeyLegendItem(i, layout.LegendRowsPerColumn, layout.LegendLeft,
                    layout.LegendTop, legendRow, legendWidth, legendRow, swatch);
                var text = SankeyMeasuredGeometryCore.SankeyLegendText(item.Left, swatch, legendWidth);
                var block = TextBlock(node.Label, 11, 14, (int)text.Width, token);
                if (block.Height > 28 || block.Width > text.Width || text.Left + block.Width > size.Width) return null;
                group.Add(Rect(item.Left, item.SwatchTop, swatch, swatch, color[node.ColorKey]));
                AddText(group, block, text.Left, item.Top + 3, 11);
            }
        }
        var markup = root.ToString(SaveOptions.DisableFormatting);
        return markup.Length > MaximumSceneLength ? null : new(plot.Id, caption, plot.Description, markup, size.Width, size.Height);
    }

    private static string RibbonPath(SankeyRibbonGeometry[] route, bool curved)
    {
        var path = new StringBuilder("M ").Append(P(route[0].SourceX, route[0].SourceTop));
        foreach (var band in route)
        {
            if (curved) path.Append(" C ").Append(P(band.C1X, band.SourceTop)).Append(' ').Append(P(band.C2X, band.TargetTop)).Append(' ');
            else path.Append(" L ");
            path.Append(P(band.TargetX, band.TargetTop));
        }
        path.Append(" L ").Append(P(route[^1].TargetX, route[^1].TargetBottom));
        for (var i = route.Length - 1; i >= 0; i--)
        {
            var band = route[i];
            if (curved) path.Append(" C ").Append(P(band.C2X, band.TargetBottom)).Append(' ').Append(P(band.C1X, band.SourceBottom)).Append(' ');
            else path.Append(" L ");
            path.Append(P(band.SourceX, band.SourceBottom));
        }
        return path.Append(" Z").ToString();
    }

    private static PortableChartLabelText.Block TextBlock(string text, int font, int line, int width, CancellationToken token) =>
        PortableChartLabelText.Measure(text, font, line, token, width);

    private static void AddText(XElement parent, PortableChartLabelText.Block block, double x, double y, int font,
        bool bold = false, bool center = false)
    {
        foreach (var line in block.Lines)
        {
            parent.Add(new XElement(Svg + "text", A("x", N(x)), A("y", N(y + font)),
                A("font-size", font), A("font-family", "Arial"), A("font-weight", bold ? "bold" : "normal"),
                A("text-anchor", center ? "middle" : "start"), A("fill", Ink), new XAttribute(XNamespace.Xml + "space", "preserve"), line));
            y += block.LineSize;
        }
    }

    private static XElement Rect(double x, double y, double w, double h, string fill) =>
        new(Svg + "rect", A("x", N(x)), A("y", N(y)), A("width", N(w)), A("height", N(h)), A("fill", fill));
    private static XAttribute A(string key, object value) => new(key, value);
    private static string N(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    private static string P(double x, double y) => N(x) + " " + N(y);

    private static string[] Colors(SankeyPalette palette) => palette switch
    {
        SankeyPalette.OkabeIto => ["#e69f00", "#56b4e9", "#009e73", "#f0e442", "#0072b2", "#d55e00", "#cc79a7", "#000000"],
        SankeyPalette.Set1 => ["#e41a1c", "#377eb8", "#4daf4a", "#984ea3", "#ff7f00", "#ffff33", "#a65628", "#f781bf", "#999999"],
        SankeyPalette.Grayscale => ["#404040", "#606060", "#808080", "#a0a0a0", "#c0c0c0", "#e0e0e0"],
        _ => ["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd", "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22", "#17becf"]
    };
}
