using System.Globalization;
using System.Xml.Linq;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<OutputPlotArtifact, SizedPlot> sizedPlots = new();
    private sealed record SizedPlot(ChartViewport Size);
    internal bool HasCustomCoxSize => sizedCoxCurve is not null;

    internal ChartViewport? ChartSize(OutputPlotArtifact plot) => sizedPlots.TryGetValue(plot, out var saved) ? saved.Size : null;

    internal bool SetChartSize(OutputPlotArtifact? plot, string widthText, string heightText)
    {
        if (disposed || writing || (plot is null ? coxCurve is null : !Plots.Contains(plot) || plot.ReferenceKey == "cdf-curve") ||
            !int.TryParse(widthText, NumberStyles.None, CultureInfo.InvariantCulture, out var width) ||
            !int.TryParse(heightText, NumberStyles.None, CultureInfo.InvariantCulture, out var height) ||
            !ChartViewport.TryCreate(width, height, out var size))
            return false;
        if (plot is null)
        {
            if (sizedCoxCurve is { } current && current.Width == size.Width && current.Height == size.Height) return true;
            if (ResizeLegacy(coxCurve, size) is not { } resized) return false;
            sizedCoxCurve = resized;
            DestinationEdited();
            return true;
        }
        if (size == ChartSize(plot)) return true;

        if (SankeySvg.IsSankey(plot) || PolarSvg.IsPolar(plot) || GraphicsSvg.IsGraphics(plot))
        {
            // A valid viewport can be too small for a faithful route. Keep that
            // requested size and retire the previous picture and confirmation.
            sizedPlots.Remove(plot);
            sizedPlots.Add(plot, new(size));
            RetireChartSize(plot);
            return true;
        }
        var preview = host is IOfficeChartHost && PortableWorksheetCharts.Supports(plot)
            ? PortableWorksheetCharts.Preview(plot, strings, CdfAppearance, lifetime.Token, out _, size)
            : ResizeLegacy(LegacyPreviewPlot(plot), size);
        if (preview is null) return false;

        sizedPlots.Remove(plot);
        sizedPlots.Add(plot, new(size));
        RetireChartSize(plot);
        return true;
    }

    internal void ResetChartSize(OutputPlotArtifact? plot)
    {
        if (disposed || writing) return;
        if (plot is null)
        {
            if (sizedCoxCurve is null) return;
            sizedCoxCurve = null;
            DestinationEdited();
            return;
        }
        if (!Plots.Contains(plot)) return;
        if (plot.ReferenceKey == "cdf-curve" && draft is DistributionCurveDraft curves)
            curves.ResetDimensions();
        else if (sizedPlots.Remove(plot)) RetireChartSize(plot);
    }

    private void RetireChartSize(OutputPlotArtifact plot)
    {
        portablePreviews.Remove(plot);
        if (GraphicsSvg.IsGraphics(plot)) AllowChartImage = false;
        DestinationEdited();
    }

    private static BlockedPlotPreview? ResizeLegacy(BlockedPlotPreview? preview, ChartViewport? size)
    {
        if (preview is null || size is not { } target) return preview;
        if (preview is not { Width: > 0, Height: > 0 } || preview.Svg.Length > 2_000_000) return null;
        var scale = Math.Min(target.Width / preview.Width, target.Height / preview.Height);
        if (scale < .55) return null;
        var svg = XElement.Parse(preview.Svg, LoadOptions.PreserveWhitespace);
        var left = (target.Width - preview.Width * scale) / 2;
        var top = (target.Height - preview.Height * scale) / 2;
        var view = svg.Name.Namespace;
        var elements = svg.Elements().Where(e => e.Name != view + "title" && e.Name != view + "desc").ToArray();
        foreach (var element in elements) element.Remove();
        svg.SetAttributeValue("viewBox", FormattableString.Invariant($"0 0 {target.Width} {target.Height}"));
        svg.SetAttributeValue("width", null);
        svg.SetAttributeValue("height", null);
        svg.Add(new XElement(view + "rect", new XAttribute("x", 0), new XAttribute("y", 0),
            new XAttribute("width", target.Width), new XAttribute("height", target.Height), new XAttribute("fill", "#ffffff")),
            new XElement(view + "g", new XAttribute("transform", FormattableString.Invariant($"translate({left:0.######} {top:0.######})")),
                new XElement(view + "g", new XAttribute("transform", FormattableString.Invariant($"scale({scale:0.######})")), elements)));
        return preview with { Svg = svg.ToString(SaveOptions.DisableFormatting), Width = target.Width, Height = target.Height };
    }
}
