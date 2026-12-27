using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record DistributionCurveWorkerRequest(int Version, DistributionCurveOptions Options,
    string[] Names, double[][] Groups, NormalityWorkerSource[] Sources,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string[]? GroupKeys = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? PositiveGroupIdentity = null);

internal static class DistributionCurveWorkerContract
{
    internal const string Workflow = "distribution-curve";
    private static readonly DistributionCurveWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static WorksheetWorkerRequest Prepare(SpreadsheetAnalysisInput input, DistributionCurveOptions options)
    {
        if (input is not GroupedNumericData groups)
            throw new ArgumentException("Expected admitted grouped curve input.", nameof(input));
        var roc = options.Kind == SpreadsheetAnalysisKind.RocCurve;
        var keys = (groups as SourcedGroupedNumericData)?.GroupKeys;
        var request = new DistributionCurveWorkerRequest(GeeWorkerContract.Version, options,
            groups.GroupNames, groups.Groups,
            SourcedGroupedNumericData.SourcesOf(groups).Select(NormalityWorkerSource.Capture).ToArray(),
            roc && keys is { Count: > 0 } ? keys.ToArray() : null, roc ? options.PositiveGroupIdentity : null);
        return WorksheetWorkerRequest.Create(Workflow, Validate(request), Json.DistributionCurveWorkerRequest);
    }

    internal static DistributionCurveWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.DistributionCurveWorkerRequest));

    private static DistributionCurveWorkerRequest Validate(DistributionCurveWorkerRequest? request)
    {
        if (request is not { Version: GeeWorkerContract.Version, Options: { } options,
            Names: { } names, Groups: { Length: > 0 } groups, Sources: { } sources } ||
            AnalysisId(options.Kind) is null || names.Length != groups.Length || names.Any(n => n is null) ||
            groups.Any(g => g is not { Length: > 0 } || g.Any(n => !double.IsFinite(n))) ||
            options.Kind == SpreadsheetAnalysisKind.RocCurve && groups.Length != 2)
            throw new JsonException("Invalid distribution curve input.");
        try { options.Validate(); }
        catch (ArgumentException ex) { throw new JsonException("Invalid distribution curve options.", ex); }
        var roc = options.Kind == SpreadsheetAnalysisKind.RocCurve;
        if (request.PositiveGroupIdentity is { } identity && (!roc || identity.Length == 0) ||
            request.GroupKeys is { } keys && (!roc || options.Orientation != SpreadsheetGroupedOrientation.LongFormat ||
                keys.Length != groups.Length || keys.Any(string.IsNullOrEmpty) || keys.Distinct(StringComparer.Ordinal).Count() != keys.Length))
            throw new JsonException("Invalid ROC group identities.");

        var count = groups.Sum(group => (long)group.Length);
        if (count > WorkbookAdapter.MaximumInteractiveSnapshotCells || sources.Length != 0 && sources.Length != count)
            throw new JsonException("Invalid distribution curve size.");
        var positions = new HashSet<(int Group, int Observation)>();
        foreach (var source in sources)
            if (source is null || source.GroupIndex < 0 || source.GroupIndex >= groups.Length ||
                source.ObservationIndex < 0 || source.ObservationIndex >= groups[source.GroupIndex].Length ||
                !positions.Add((source.GroupIndex, source.ObservationIndex)))
                throw new JsonException("Invalid distribution curve observation identity.");
        return request;
    }

    internal static OutputDocument Compute(DistributionCurveWorkerRequest request, CancellationToken token = default)
    {
        var input = new SourcedGroupedNumericData(request.Names, request.Groups, request.Sources.Select(s => s.Bind()), request.GroupKeys);
        request.Options.BindPositiveGroup(request.PositiveGroupIdentity);
        return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(
            AnalysisId(request.Options.Kind)!, input, request.Options, token));
    }

    private static string? AnalysisId(SpreadsheetAnalysisKind kind) => kind switch
    {
        SpreadsheetAnalysisKind.CumulativeDistributionPlot => AnalysisIds.CumulativeDistributionPlot,
        SpreadsheetAnalysisKind.RocCurve => AnalysisIds.RocCurve,
        SpreadsheetAnalysisKind.NormalPlot => AnalysisIds.NormalPlot,
        _ => null
    };
}

[JsonSerializable(typeof(DistributionCurveWorkerRequest))]
internal partial class DistributionCurveWorkerJson : JsonSerializerContext;
