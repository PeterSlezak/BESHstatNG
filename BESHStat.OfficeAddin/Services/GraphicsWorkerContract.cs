using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record GraphicsWorkerSetting(string Key, string Value);
internal sealed record GraphicsWorkerOptions(bool Headings, string Culture, GraphicsWorkerSetting[] Values);
internal sealed record GraphicsWorkerRequest(int Version, string Method, SpreadsheetRangeData?[] Ranges, GraphicsWorkerOptions Options);

internal static class GraphicsWorkerContract
{
    internal const string Workflow = "graphics";
    private static readonly GraphicsWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    internal static WorksheetWorkerRequest Prepare(string method, GraphicsInput input, GraphicsOptions options) =>
        WorksheetWorkerRequest.Create(Workflow, Validate(new(1, method, input.Ranges,
            new(options.Headings, options.Culture, options.Values.Select(item => new GraphicsWorkerSetting(item.Key, item.Value)).ToArray()))),
            Json.GraphicsWorkerRequest);

    internal static GraphicsWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.GraphicsWorkerRequest));

    private static GraphicsWorkerRequest Validate(GraphicsWorkerRequest? request)
    {
        if (request is not { Version: 1, Options: { Culture: "en" or "sk", Values: not null }, Ranges: not null } ||
            !GraphicsWorkflow.Supports(request.Method))
            throw new JsonException("Invalid graphics request.");
        var profile = GraphicsWorkflow.Profile(request.Method);
        if (profile.Ranges.Length != request.Ranges.Length || profile.Settings.Length != request.Options.Values.Length)
            throw new JsonException("Invalid graphics roles or options.");
        var keys = new HashSet<string>(StringComparer.Ordinal);
        foreach (var item in request.Options.Values)
        {
            if (item?.Key is not { } key || item.Value is not { } value || !keys.Add(key) ||
                profile.Settings.FirstOrDefault(setting => setting.Key == key)?.Accepts(value) != true)
                throw new JsonException("Invalid graphics setting.");
        }

        var groups = new Dictionary<int, SpreadsheetRangeData>();
        SpreadsheetRangeData? first = null;
        long remaining = WorkbookAdapter.SnapshotBytes;
        for (var index = 0; index < request.Ranges.Length; index++)
        {
            var role = profile.Ranges[index];
            var range = request.Ranges[index];
            if (range is null)
            {
                if (!role.Optional) throw new JsonException("A graphics input role is missing.");
                continue;
            }
            GeeWorkerContract.ValidateRange(range);
            if (range.StartRow < 1 || range.StartColumn < 1 || range.RowCount < 1)
                throw new JsonException("Graphics ranges require physical source coordinates.");
            if (role.SingleColumn && range.ColumnCount != 1)
                throw new JsonException("A graphics role requires a single column.");
            first ??= range;
            if (range.WorksheetId != first.WorksheetId || range.WorkbookId != first.WorkbookId)
                throw new JsonException("Graphics ranges must belong to one worksheet.");
            if (!groups.TryAdd(role.AlignmentGroup, range))
            {
                var anchor = groups[role.AlignmentGroup];
                if (range.RowCount != anchor.RowCount || range.StartRow != anchor.StartRow)
                    throw new JsonException("Graphics roles must use aligned rows.");
            }
            foreach (var row in range.Rows)
                foreach (var cell in row)
                    if ((remaining -= WorkbookAdapter.SnapshotCellCost(cell)) < 0)
                        throw new JsonException("Graphics ranges exceed the snapshot budget.");
        }
        return request;
    }

    internal static OutputDocument Compute(GraphicsWorkerRequest request) =>
        Compute(request.Method, new(request.Ranges), new(request.Options.Headings, request.Options.Culture,
            request.Options.Values.ToDictionary(setting => setting.Key, setting => setting.Value, StringComparer.Ordinal)));

    internal static OutputDocument Compute(string method, GraphicsInput input, GraphicsOptions options,
        CancellationToken token = default)
    {
        var profile = GraphicsWorkflow.Profile(method);
        try
        {
            var result = GraphicsWorkflow.Run(method, input, options, token);
            if (result.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault))
                return new(result.Artifacts);
            var id = "plot-" + profile.Key;
            var caption = method == AnalysisIds.JitterPlot && result.Native is { } jitter
                ? jitter.Caption : options.Local(profile.English, profile.Slovak);
            var description = options.Local(profile.StaticReason, profile.SlovakStaticReason);
            // The Jitter recipe accompanies the prepared XY chart even when the requested picture cannot fit.
            var payload = result.JitterStyle is { } style ? GraphicsSvg.PackJitterStyle(style) : GraphicsSvg.Pack(result.Scene);
            var data = result.Native is null || payload.Length == 0
                ? OutputPlotData.FromRetainedGraphics(payload, payload.Length == 0 ? "graphics.drawing-limit" : "", token)
                : OutputPlotData.FromRetainedGraphics(payload, "", token, result.Native);
            if (result.JitterStyle is not null && data.Kind != "prepared-xy")
                data = OutputPlotData.FromRetainedGraphics("", "graphics.drawing-limit", token);
            var plot = new OutputPlotArtifact(id, profile.Key, caption, data, caption, description);
            var provenance = GraphicsData.Table("graphics-worksheet-sources", options.Local("Worksheet sources", "Zdroje v hárku"),
                [options.Local("Role", "Úloha"), options.Local("Workbook", "Zošit"), options.Local("Worksheet", "Hárok"),
                 options.Local("Range", "Rozsah"), options.Local("First row", "Prvý riadok"), options.Local("First column", "Prvý stĺpec"),
                 options.Local("Rows", "Riadky"), options.Local("Columns", "Stĺpce")],
                input.Ranges.Select((range, index) => (Range: range, Index: index)).Where(item => item.Range is not null)
                    .Select(item =>
                    {
                        var range = item.Range!;
                        var role = profile.Ranges[item.Index];
                        return new object?[] { options.Local(role.English, role.Slovak), range.WorkbookName, range.WorksheetName,
                            range.QualifiedAddress, range.StartRow, range.StartColumn, range.RowCount, range.ColumnCount };
                    }));
            var artifacts = result.Artifacts.Append<OutputArtifact>(provenance).Append(plot);
            if (result.Notice is { Length: > 0 } notice)
                artifacts = artifacts.Append(new OutputDiagnosticArtifact("graphics-notice", OutputDiagnosticSeverity.Warning,
                    "graphics.notice", notice));
            return new(artifacts);
        }
        catch (GraphicsInputException ex)
        {
            return new([new OutputDiagnosticArtifact("graphics-fault", OutputDiagnosticSeverity.Fault,
                ex.Code, options.Local(ex.Message, ex.Slovak))]);
        }
        catch (ArgumentException ex)
        {
            return new([new OutputDiagnosticArtifact("graphics-fault", OutputDiagnosticSeverity.Fault,
                "graphics.invalid-data", options.Local("Check the selected values and options. ", "Skontrolujte vybrané hodnoty a nastavenia. ")
                    + ex.Message)]);
        }
    }
}

[JsonSerializable(typeof(GraphicsWorkerRequest))]
[JsonSerializable(typeof(GraphicsScene))]
[JsonSerializable(typeof(JitterDrawingRecipe))]
internal sealed partial class GraphicsWorkerJson : JsonSerializerContext;
