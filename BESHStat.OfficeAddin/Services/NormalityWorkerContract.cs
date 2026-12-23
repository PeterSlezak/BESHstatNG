using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record NormalityWorkerSource(int GroupIndex, int ObservationIndex, int SelectedRow, int SelectedColumn,
    int WorksheetRow, int WorksheetColumn, string WorkbookId, string WorksheetId, string WorksheetName, string Address)
{
    internal static NormalityWorkerSource Capture(UnivariateObservationSource source) =>
        new(source.GroupIndex, source.ObservationIndex, source.SelectedRow, source.SelectedColumn,
            source.WorksheetRow, source.WorksheetColumn, source.WorkbookId, source.WorksheetId, source.WorksheetName, source.Address);

    internal UnivariateObservationSource Bind() =>
        new(GroupIndex, ObservationIndex, SelectedRow, SelectedColumn, WorksheetRow, WorksheetColumn,
            WorkbookId, WorksheetId, WorksheetName, Address);
}

internal sealed record NormalityWorkerRequest(int Version, string[] Names, double[][] Groups, NormalityWorkerSource[] Sources,
    double Alpha, bool Descriptive, bool BoxPlot, SpreadsheetHeaderMode Header, SpreadsheetGroupedOrientation Orientation,
    int CategoryColumn, int ValueColumn, KolmogorovSmirnovNormalityMode Mode, double Mean, double StandardDeviation,
    int Replicates, uint Seed);

internal static class NormalityWorkerContract
{
    private static readonly NormalityWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static string Capture(GroupedNumericData input, NormalityAnalysisOptions options) =>
        PrepareRequest(input, options).EncodeStandalone();

    internal static WorksheetWorkerRequest PrepareRequest(GroupedNumericData input, NormalityAnalysisOptions options)
    {
        var ks = options.KolmogorovSmirnov ?? throw new ArgumentException("KS is required.", nameof(options));
        var request = new NormalityWorkerRequest(GeeWorkerContract.Version, input.GroupNames, input.Groups,
            SourcedGroupedNumericData.SourcesOf(input).Select(NormalityWorkerSource.Capture).ToArray(),
            options.Alpha, options.IncludeDescriptive, options.IncludeBoxPlot, options.Header, options.Orientation,
            options.CategoryColumnIndex, options.ValueColumnIndex, ks.Mode, ks.Mean, ks.StandardDeviation, ks.Replicates, ks.Seed);
        return WorksheetWorkerRequest.Create("normality", request, Json.NormalityWorkerRequest);
    }

    internal static NormalityWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        return DecodeRequest(JsonSerializer.Deserialize(wire, Json.NormalityWorkerRequest));
    }

    internal static NormalityWorkerRequest DecodeFragments(System.Buffers.ReadOnlySequence<byte> utf8) =>
        DecodeRequest(WorksheetWorkerRequest.Deserialize(utf8, Json.NormalityWorkerRequest));

    private static NormalityWorkerRequest DecodeRequest(NormalityWorkerRequest? request)
    {
        if (request is not { Version: GeeWorkerContract.Version, Names: not null, Groups: { Length: > 0 }, Sources: not null } ||
            request.Names.Length != request.Groups.Length || request.Names.Any(name => name is null) ||
            request.Groups.Any(group => group is not { Length: > 0 } || group.Any(value => !double.IsFinite(value))))
            throw new JsonException();
        var count = request.Groups.Sum(group => (long)group.Length);
        if (count > WorkbookAdapter.MaximumInteractiveSnapshotCells ||
            request.Sources.Length != 0 && request.Sources.Length != count)
            throw new JsonException();
        var positions = new HashSet<(int Group, int Observation)>();
        foreach (var source in request.Sources)
        {
            if (source is null || source.GroupIndex < 0 || source.GroupIndex >= request.Groups.Length ||
                source.ObservationIndex < 0 || source.ObservationIndex >= request.Groups[source.GroupIndex].Length ||
                !positions.Add((source.GroupIndex, source.ObservationIndex))) throw new JsonException();
        }
        return request;
    }

    internal static OutputDocument Compute(NormalityWorkerRequest request, CancellationToken cancellation = default)
    {
        var ks = new KolmogorovSmirnovNormalityOptions(request.Mode, request.Mean, request.StandardDeviation,
            request.Replicates, request.Seed);
        var options = new NormalityAnalysisOptions(request.Alpha, request.Descriptive, request.BoxPlot, ks, request.Header,
            request.Orientation, request.CategoryColumn, request.ValueColumn);
        var input = new SourcedGroupedNumericData(request.Names, request.Groups, request.Sources.Select(source => source.Bind()));
        return OutputDocument.FromPreparedAnalysis(
            SharedAnalysisApplicationService.RunDocument(AnalysisIds.NormalityTests, input, options, cancellation));
    }
}

[JsonSerializable(typeof(NormalityWorkerRequest))]
internal partial class NormalityWorkerJson : JsonSerializerContext;
