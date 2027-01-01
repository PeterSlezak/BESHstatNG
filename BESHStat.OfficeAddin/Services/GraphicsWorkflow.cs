using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record GraphicsProfile(string Key, string English, string Slovak, GraphicsRange[] Ranges,
    GraphicsSetting[] Settings, string StaticReason, string SlovakStaticReason);
internal sealed record GraphicsRange(string Key, string English, string Slovak, bool Optional = false,
    bool SingleColumn = false, int AlignmentGroup = 0);
internal sealed record GraphicsSetting(string Key, string English, string Slovak, string Default, string Kind = "number",
    string[]? Values = null, string[]? EnglishValues = null, string[]? SlovakValues = null)
{
    internal bool ViewOnly => Kind.StartsWith("view-", StringComparison.Ordinal);
    internal string EditorKind => ViewOnly ? Kind[5..] : Kind;
    internal bool Accepts(string value) => value.Length <= 256 && EditorKind switch
    {
        "check" => value is "true" or "false",
        "select" => Values?.Contains(value, StringComparer.Ordinal) == true,
        "number" => value.Length == 0 || double.IsFinite(GraphicsOptions.Parse(value)),
        "text" => true,
        _ => false
    };
}

internal sealed class GraphicsInput(SpreadsheetRangeData?[] ranges) : SpreadsheetAnalysisInput
{
    public SpreadsheetRangeData?[] Ranges { get; } = ranges;
}

internal sealed class GraphicsOptions(bool headings, string culture, Dictionary<string, string> values) : SpreadsheetAnalysisOptions
{
    public bool Headings { get; init; } = headings;
    public string Culture { get; init; } = culture;
    public Dictionary<string, string> Values { get; init; } = values;
    internal string Text(string key) => Values.GetValueOrDefault(key, "");
    internal bool Flag(string key) => Text(key) == "true";
    internal double Number(string key, double fallback = 0) =>
        Text(key) is { Length: > 0 } text && double.IsFinite(Parse(text)) ? Parse(text) : fallback;
    internal string Local(string english, string slovak) => Culture == "sk" ? slovak : english;
    internal static double Parse(string value) => double.TryParse(value.Replace(',', '.'), NumberStyles.Float,
        CultureInfo.InvariantCulture, out var n) ? n : double.NaN;
}

internal sealed record GraphicsResult(OutputArtifact[] Artifacts, GraphicsScene? Scene,
    ChartDescription? Native = null, string? Notice = null, JitterGraphicsStyle? JitterStyle = null);
internal sealed record GraphicsScene(double Width, double Height, GraphicsMark[] Marks, string? ViewData = null)
{
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    public JitterGraphicsStyle? Jitter { get; init; }
}
internal sealed record GraphicsMark(string Kind, double[] Coordinates, string? Text = null, string Stroke = "#505050",
    string Fill = "none", double Size = 1, int Row = 0, string? Role = null)
{
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingDefault)]
    public bool CenterText { get; init; }
}

internal static class GraphicsData
{
    internal static double Number(SpreadsheetCellValue cell) =>
        cell.Kind == SpreadsheetCellKind.Number && double.IsFinite(cell.NumberValue) ? cell.NumberValue : double.NaN;

    internal static object? Value(SpreadsheetCellValue cell) => cell.Kind switch
    {
        SpreadsheetCellKind.Number when double.IsFinite(cell.NumberValue) => cell.NumberValue,
        SpreadsheetCellKind.Text => cell.TextValue,
        SpreadsheetCellKind.Bool => cell.BooleanValue,
        SpreadsheetCellKind.CellError => cell.NativeErrorCode.Length == 0 ? cell.TextValue
            : $"{cell.TextValue} ({cell.NativeErrorCode})",
        _ => null
    };

    internal static OutputTableArtifact Table(string id, string caption, string[] columns, IEnumerable<object?[]> rows)
    {
        var data = rows.Take(OfficeOutputPlanAdapter.MaximumPreparedCells / columns.Length).ToArray();
        if ((long)(data.Length + 1) * columns.Length > OfficeOutputPlanAdapter.MaximumPreparedCells)
            throw new GraphicsInputException("graphics.report-limit", "The complete audit exceeds the report capacity.",
                "Úplná kontrolná tabuľka prekračuje kapacitu výsledkov.");
        var cells = new object?[data.Length + 1, columns.Length];
        for (var col = 0; col < columns.Length; col++) cells[0, col] = columns[col];
        for (var row = 0; row < data.Length; row++)
        {
            if (data[row].Length != columns.Length) throw new InvalidOperationException("Graphics audit row shape.");
            for (var col = 0; col < columns.Length; col++) cells[row + 1, col] = data[row][col];
        }
        return new(id, new ResultTableOutputModel(cells, 1, 0, 0, isResultTable: true), caption);
    }
}

internal sealed class GraphicsInputException(string code, string english, string slovak) : ArgumentException(english)
{
    internal string Code { get; } = code;
    internal string Slovak { get; } = slovak;
}

internal static class GraphicsWorkflow
{
    private sealed record Registration(SpreadsheetAnalysisKind Kind, Func<string, GraphicsProfile> Profile,
        Func<string, GraphicsInput, GraphicsOptions, CancellationToken, GraphicsResult> Run);
    private static readonly Dictionary<string, Registration> Methods = new(StringComparer.Ordinal)
    {
        [AnalysisIds.JitterPlot] = new(SpreadsheetAnalysisKind.JitterPlot, _ => JitterGraphics.Profile, JitterGraphics.Run),
        [AnalysisIds.ScatterPlotMatrix] = new(SpreadsheetAnalysisKind.ScatterPlotMatrix, GraphicsBatch1011.Profile, GraphicsBatch1011.Run),
        [AnalysisIds.XYZ3DScatterplot] = new(SpreadsheetAnalysisKind.XYZ3DScatterplot, GraphicsBatch1011.Profile, GraphicsBatch1011.Run),
        [AnalysisIds.DumbbellPlot] = new(SpreadsheetAnalysisKind.DumbbellPlot, GraphicsBatch1012.Profile, GraphicsBatch1012.Run),
        [AnalysisIds.LadderPlot] = new(SpreadsheetAnalysisKind.LadderPlot, GraphicsBatch1012.Profile, GraphicsBatch1012.Run),
        [AnalysisIds.BulletChart] = new(SpreadsheetAnalysisKind.BulletChart, GraphicsBatch1013.Profile, GraphicsBatch1013.Run),
        [AnalysisIds.ConvexHull] = new(SpreadsheetAnalysisKind.ConvexHull, GraphicsBatch1014.Profile, GraphicsBatch1014.Run),
        [AnalysisIds.KiteChart] = new(SpreadsheetAnalysisKind.KiteChart, GraphicsBatch1015.Profile, GraphicsBatch1015.Run)
    };

    internal static bool Supports(string? method) => method is not null && Methods.ContainsKey(method);
    private static readonly Dictionary<string, GraphicsProfile> Profiles = Methods.ToDictionary(item => item.Key,
        item => item.Value.Profile(item.Key), StringComparer.Ordinal);
    private static readonly Dictionary<string, GraphicsProfile> PlotProfiles = Profiles.Values.ToDictionary(
        profile => "plot-" + profile.Key, StringComparer.Ordinal);

    internal static GraphicsProfile Profile(string method) => Profiles[method];
    private static readonly Dictionary<string, IAnalysisDescriptor> Descriptors = Methods.ToDictionary(item => item.Key, item =>
    {
        var meta = GeneratedMethodMetadata.GetByAnalysisId(item.Key);
        return (IAnalysisDescriptor)new AnalysisDescriptor(item.Key, meta.DisplayName, meta.Category, meta.Description, meta.HelpUrl, 1,
            "graphics.worksheet.v1", item.Key + ".options.v1", [typeof(GraphicsInput)], typeof(GraphicsOptions),
            () => Defaults(item.Key), AnalysisOutputKinds.Tables | AnalysisOutputKinds.ChartDocument,
            AnalysisAvailability.ImplementedInOffice, AnalysisExecutionCost.Moderate, [], item.Value.Kind);
    }, StringComparer.Ordinal);

    internal static IEnumerable<IAnalysisDescriptor> Catalog => Descriptors.Values;
    internal static bool Registered(IAnalysisDescriptor descriptor) =>
        ReferenceEquals(Descriptors.GetValueOrDefault(descriptor.Id), descriptor);
    internal static GraphicsProfile? ByPlot(string plotId) => PlotProfiles.GetValueOrDefault(plotId);
    internal static GraphicsOptions Defaults(string method) =>
        new(true, "en", Profile(method).Settings.ToDictionary(setting => setting.Key, setting => setting.Default));

    internal static GraphicsResult Run(string method, GraphicsInput input, GraphicsOptions options, CancellationToken token) =>
        Methods[method].Run(method, input, options, token);
}
