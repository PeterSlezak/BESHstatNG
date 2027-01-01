using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record PolarWorkerRequest(int Version, SpreadsheetRangeData[] Ranges, int RadiusColumn, int AngleColumn,
    int GroupColumn, PolarWorksheetOptions Options);

internal static class PolarWorkerContract
{
    internal const string Workflow = "polar";
    private static readonly PolarWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    internal static WorksheetWorkerRequest Prepare(PolarWorksheetInput input, PolarWorksheetOptions options) =>
        WorksheetWorkerRequest.Create(Workflow, Validate(new(1, input.Ranges, input.RadiusColumn,
            input.AngleColumn, input.GroupColumn, options)), Json.PolarWorkerRequest);

    internal static PolarWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.PolarWorkerRequest));

    private static PolarWorkerRequest Validate(PolarWorkerRequest? request)
    {
        if (request is not { Version: 1, Ranges.Length: >= 1 and <= 3, Options.Culture: "en" or "sk" } ||
            !Enum.IsDefined(request.Options.AngleUnit) || !Enum.IsDefined(request.Options.Rotation) ||
            !Enum.IsDefined(request.Options.ZeroAngle))
            throw new JsonException("Invalid polar worksheet input.");
        long remaining = WorkbookAdapter.SnapshotBytes;
        foreach (var range in request.Ranges)
        {
            GeeWorkerContract.ValidateRange(range);
            if (range.ColumnCount != 1) throw new JsonException("Polar roles need single worksheet columns.");
            foreach (var cell in range.Rows.SelectMany(row => row))
                if ((remaining -= WorkbookAdapter.SnapshotCellCost(cell)) < 0)
                    throw new JsonException("Polar worksheet input exceeds the snapshot budget.");
        }
        return request;
    }

    internal static OutputDocument Compute(PolarWorkerRequest request) =>
        Compute(new(request.Ranges, request.RadiusColumn, request.AngleColumn, request.GroupColumn), request.Options);

    internal static OutputDocument Compute(PolarWorksheetInput input, PolarWorksheetOptions options, CancellationToken token = default) =>
        OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.PolarPlot, input, options, token));
}

[JsonSerializable(typeof(PolarWorkerRequest))]
internal sealed partial class PolarWorkerJson : JsonSerializerContext;
