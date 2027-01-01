using System.Globalization;
using System.Text.Json;
using System.Xml.Linq;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

internal sealed record JitterDrawingRecipe(int Version, JitterGraphicsStyle Style);

internal static class GraphicsSvg
{
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private static readonly GraphicsWorkerJson Json = new(new JsonSerializerOptions { MaxDepth = 12 });
    private const int MaximumMarks = 16000, MaximumSceneCharacters = 1500000;
    internal static bool IsGraphics(OutputPlotArtifact plot) =>
        GraphicsWorkflow.ByPlot(plot.Id) is { } profile && plot.ReferenceKey == profile.Key;
    internal static bool IsNative(OutputPlotArtifact plot) => IsGraphics(plot) && plot.Data?.Kind == "prepared-xy";
    private static string Payload(OutputPlotArtifact plot) =>
        IsNative(plot) ? plot.Data?.GeometryPayload ?? "" : plot.Data?.Payload ?? "";

    internal const string JitterFitNotice = "JitterDrawingFit";
    internal static string PackJitterStyle(JitterGraphicsStyle style) =>
        JsonSerializer.Serialize(new JitterDrawingRecipe(1, style), Json.JitterDrawingRecipe);

    internal static JitterGraphicsStyle? JitterStyle(OutputPlotArtifact plot)
    {
        if (plot.Id != JitterGraphics.Id || !IsNative(plot)) return null;
        var payload = Payload(plot);
        if (payload.Length is > 0 and <= 256)
        {
            try
            {
                if (JsonSerializer.Deserialize(payload, Json.JitterDrawingRecipe) is
                    { Version: 1, Style: { MarkerSize: >= 2 and <= 12 } style }) return style;
            }
            catch (JsonException) { return null; }
        }
        // Accept a report retained in the reviewed version, which carried the style in its scene.
        return Retained(plot)?.Jitter is { MarkerSize: >= 2 and <= 12 } previous ? previous : null;
    }

    private sealed record RetainedScene(GraphicsScene? Scene);
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<OutputPlotArtifact, RetainedScene> Scenes = new();
    private static GraphicsScene? Retained(OutputPlotArtifact plot) => Scenes.GetValue(plot,
        artifact => new(Unpack(Payload(artifact)))).Scene;

    internal static ChartViewport DefaultSize(OutputPlotArtifact plot) =>
        plot.Id == JitterGraphics.Id ? new(JitterChartPreparation.DefaultWidth, JitterChartPreparation.DefaultHeight)
        : Retained(plot) is { } scene ? new((int)scene.Width, (int)scene.Height) : new(720, 480);

    internal static string Pack(GraphicsScene? scene)
    {
        if (!Valid(scene)) return "";
        var text = JsonSerializer.Serialize(scene, Json.GraphicsScene);
        return text.Length <= MaximumSceneCharacters ? text : "";
    }

    internal static GraphicsScene? Unpack(string payload)
    {
        if (payload.Length is 0 or > MaximumSceneCharacters) return null;
        try
        {
            var scene = JsonSerializer.Deserialize(payload, Json.GraphicsScene);
            return Valid(scene) ? scene : null;
        }
        catch (JsonException) { return null; }
    }

    private static bool Valid(GraphicsScene? scene)
    {
        return scene is { Width: >= 100 and <= 2400, Height: >= 100 and <= 1800 } &&
            (scene.ViewData is null || scene.ViewData.Length <= 800000) && ValidMarks(scene.Marks);
    }

    private static bool ValidMarks(GraphicsMark[]? marks)
    {
        if (marks is not { Length: > 0 and <= MaximumMarks }) return false;
        int points = 0;
        foreach (var mark in marks)
        {
            if (mark?.Coordinates is not { } xy || xy.Length > 24000 || (points += xy.Length) > 160000 ||
                xy.Any(n => !double.IsFinite(n) || Math.Abs(n) > 24000) || mark.Size is < 0 or > 96 ||
                !double.IsFinite(mark.Size) || mark.Row is < 0 or > 1048576 ||
                !Color(mark.Fill) || !Color(mark.Stroke) || mark.Role?.Length > 64 ||
                (mark.Role is not null && mark.Role.Any(c => !char.IsAsciiLetterOrDigit(c) && c is not '-' and not '_')))
                return false;
            if (!(mark.Kind switch
            {
                "line" => xy.Length == 4,
                "rect" => xy.Length == 4 && xy[2] >= 0 && xy[3] >= 0,
                "circle" => xy.Length == 3 && xy[2] >= 0,
                "path" => xy.Length >= 4 && xy.Length % 2 == 0,
                "polygon" => xy.Length >= 6 && xy.Length % 2 == 0,
                "text" => xy.Length == 2 && mark.Text is { Length: <= 256 } && mark.Size >= 7,
                _ => false
            })) return false;
        }
        return true;
    }

    private static bool Color(string? color) => color == "none" || color is { Length: 7 } &&
        color[0] == '#' && color.AsSpan(1).ToString().All(char.IsAsciiHexDigit);

    internal static BlockedPlotPreview? Preview(OutputPlotArtifact plot, GraphicsOptions? view, ChartViewport? viewport,
        CancellationToken token, out string? notice)
    {
        notice = "GraphicsDrawingCapacity";
        if (!IsGraphics(plot)) return null;
        GraphicsScene? scene;
        if (plot.Id == JitterGraphics.Id)
        {
            if (JitterStyle(plot) is not { } jitter || plot.Data?.PreparedXY is not { } chart) return null;
            var size = viewport ?? DefaultSize(plot);
            notice = JitterFitNotice;
            if (!ChartViewport.TryCreate(size.Width, size.Height, out _)) return null;
            // Lay out at final CSS size. No scene scaling can enlarge the point-sized markers.
            scene = JitterDrawing.Draw(chart, jitter, size, token);
            if (scene is null) return null;
            if (!ValidMarks(scene.Marks)) { notice = "GraphicsDrawingCapacity"; return null; }
        }
        else
        {
            scene = Retained(plot);
            if (scene is null) return null;
            notice = "GraphicsDrawingFit";
            if (view is not null && scene.ViewData is not null && plot.Id == "plot-" + GraphicsWorkflow.Profile(AnalysisIds.XYZ3DScatterplot).Key)
            {
                try { scene = GraphicsBatch1011.ReviewXyz(scene, view, token); }
                catch (Exception ex) when (ex is ArgumentException or JsonException or InvalidOperationException) { return null; }
                if (!Valid(scene)) return null;
            }
        }
        var width = viewport?.Width ?? scene.Width;
        var height = viewport?.Height ?? scene.Height;
        var scale = Math.Min(width / scene.Width, height / scene.Height);
        if (scale < .62) return null;
        var dx = (width - scene.Width * scale) / 2;
        var dy = (height - scene.Height * scale) / 2;
        var root = new XElement(Svg + "svg", A("viewBox", $"0 0 {N(width)} {N(height)}"), A("role", "img"),
            new XElement(Svg + "title", plot.Caption), new XElement(Svg + "desc", plot.Description),
            new XElement(Svg + "rect", A("x", 0), A("y", 0), A("width", width), A("height", height), A("fill", "#ffffff")));

        double X(double x) => dx + scale * x;
        double Y(double y) => dy + scale * y;
        try
        {
            foreach (var mark in scene.Marks)
            {
                token.ThrowIfCancellationRequested();
                var xy = mark.Coordinates;
                string Pairs(string separator) => string.Join(separator, Enumerable.Range(0, xy.Length / 2)
                    .Select(index => $"{N(X(xy[index * 2]))} {N(Y(xy[index * 2 + 1]))}"));
                var element = mark.Kind switch
                {
                    "line" => new XElement(Svg + "line", A("x1", X(xy[0])), A("y1", Y(xy[1])),
                        A("x2", X(xy[2])), A("y2", Y(xy[3]))),
                    "rect" => new XElement(Svg + "rect", A("x", X(xy[0])), A("y", Y(xy[1])),
                        A("width", scale * xy[2]), A("height", scale * xy[3])),
                    "circle" => new XElement(Svg + "circle", A("cx", X(xy[0])), A("cy", Y(xy[1])), A("r", scale * xy[2])),
                    "path" => new XElement(Svg + "path", A("d", "M " + Pairs(" L "))),
                    "polygon" => new XElement(Svg + "polygon", A("points", Pairs(" "))),
                    _ => new XElement(Svg + "text", A("x", X(xy[0])), A("y", Y(xy[1])),
                        A("font-size", mark.Size * scale), A("font-family", "Arial"),
                        plot.Id == JitterGraphics.Id && mark.CenterText ? A("text-anchor", "middle") : null, mark.Text)
                };
                element.SetAttributeValue("fill", mark.Fill);
                if (mark.Kind != "text")
                {
                    element.SetAttributeValue("stroke", mark.Stroke);
                    element.SetAttributeValue("stroke-width", N(mark.Size * scale));
                }
                if (mark.Row != 0) element.SetAttributeValue("data-source", mark.Row);
                if (mark.Role is { } role) element.SetAttributeValue("data-role", role);
                root.Add(element);
            }
            var svg = root.ToString(SaveOptions.DisableFormatting);
            if (svg.Length > 2_000_000) { notice = "GraphicsDrawingCapacity"; return null; }
            notice = null;
            return new(plot.Id, plot.Caption, plot.Description, svg, width, height);
        }
        catch (ArgumentException) { return null; }
        catch (System.Xml.XmlException) { return null; }
    }

    private static XAttribute A(string name, string value) => new(name, value);
    private static XAttribute A(string name, double value) => new(name, N(value));
    private static string N(double value) => value.ToString("0.###############", CultureInfo.InvariantCulture);
}
