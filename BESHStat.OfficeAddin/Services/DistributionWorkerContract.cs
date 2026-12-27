using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record DistributionWorkerRequest(int Version, DistributionPlotOptions Options,
    string[]? Names, double[][]? Groups, NormalityWorkerSource[]? Sources, SpreadsheetRangeData? Labels);

internal static class DistributionWorkerContract
{
    internal const string Workflow = "distribution";
    private static readonly DistributionWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static WorksheetWorkerRequest Prepare(SpreadsheetAnalysisInput input, DistributionPlotOptions options)
    {
        var request = input switch
        {
            GroupedNumericData groups => new DistributionWorkerRequest(GeeWorkerContract.Version, options,
                groups.GroupNames, groups.Groups,
                SourcedGroupedNumericData.SourcesOf(groups).Select(NormalityWorkerSource.Capture).ToArray(), null),
            SpreadsheetRangeData labels => new DistributionWorkerRequest(GeeWorkerContract.Version, options, null, null, null, labels),
            _ => throw new ArgumentException("Expected admitted distribution input.", nameof(input))
        };
        return WorksheetWorkerRequest.Create(Workflow, Validate(request), Json.DistributionWorkerRequest);
    }

    internal static DistributionWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.DistributionWorkerRequest));

    private static DistributionWorkerRequest Validate(DistributionWorkerRequest? request)
    {
        if (request is not { Version: GeeWorkerContract.Version, Options: { } options } ||
            AnalysisId(options.Kind) is null || !Enum.IsDefined(options.Header) ||
            !Enum.IsDefined(options.Rule) || !Enum.IsDefined(options.GroupedMode) || !Enum.IsDefined(options.ComparativeOrientation) ||
            !Enum.IsDefined(options.Bandwidth) || !Enum.IsDefined(options.Scale) || options.GridPoints is < ViolinPlotCore.MinimumExtendedGridPoints or > ViolinPlotCore.MaximumExtendedGridPoints ||
            !double.IsFinite(options.BandwidthValue) || options.BandwidthValue <= 0)
            throw new JsonException("Invalid distribution options.");
        if (options.DiscreteFrequencies)
        {
            if (options.Kind != SpreadsheetAnalysisKind.CategoricalHistogram || request.Labels is not { ColumnCount: 1 } labels ||
                request.Names is not null || request.Groups is not null || request.Sources is not null)
                throw new JsonException("Invalid category input.");
            GeeWorkerContract.ValidateRange(labels);
            return request;
        }
        if (request.Labels is not null || request.Names is not { } names || request.Groups is not { Length: > 0 } groups ||
            request.Sources is not { } sources || names.Length != groups.Length || names.Any(n => n is null) ||
            groups.Any(g => g is not { Length: > 0 } || g.Any(n => !double.IsFinite(n))))
            throw new JsonException("Invalid grouped plot input.");
        var count = groups.Sum(group => (long)group.Length);
        if (count > WorkbookAdapter.MaximumInteractiveSnapshotCells || sources.Length != 0 && sources.Length != count)
            throw new JsonException("Invalid grouped plot input size.");
        var positions = new HashSet<(int Group, int Observation)>();
        foreach (var source in sources)
            if (source is null || source.GroupIndex < 0 || source.GroupIndex >= groups.Length ||
                source.ObservationIndex < 0 || source.ObservationIndex >= groups[source.GroupIndex].Length ||
                !positions.Add((source.GroupIndex, source.ObservationIndex)))
                throw new JsonException("Invalid distribution observation identity.");
        return request;
    }

    internal static OutputDocument Compute(DistributionWorkerRequest request, CancellationToken token = default)
    {
        SpreadsheetAnalysisInput input = request.Labels is { } labels ? labels :
            new SourcedGroupedNumericData(request.Names!, request.Groups!, request.Sources!.Select(s => s.Bind()));
        return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(
            AnalysisId(request.Options.Kind)!, input, request.Options, token));
    }

    private static string? AnalysisId(SpreadsheetAnalysisKind kind) => kind switch
    {
        SpreadsheetAnalysisKind.Histogram => AnalysisIds.Histogram,
        SpreadsheetAnalysisKind.CategoricalHistogram => AnalysisIds.CategoricalHistogram,
        SpreadsheetAnalysisKind.BoxAndWhiskers => AnalysisIds.BoxAndWhiskers,
        SpreadsheetAnalysisKind.ViolinPlot => AnalysisIds.ViolinPlot,
        _ => null
    };
}

[JsonSerializable(typeof(DistributionWorkerRequest))]
internal partial class DistributionWorkerJson : JsonSerializerContext;
