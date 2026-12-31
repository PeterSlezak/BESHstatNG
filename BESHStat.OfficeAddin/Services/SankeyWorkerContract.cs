using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record SankeyWorkerRequest(int Version, SpreadsheetRangeData[] Ranges, int FirstColumn, int StageWidth,
    int TargetColumn, int WeightColumn, int SourceStageColumn, int TargetStageColumn, SankeyWorksheetOptions Options);

internal static class SankeyWorkerContract
{
    internal const string Workflow = "sankey";
    private static readonly SankeyWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    internal static WorksheetWorkerRequest Prepare(SankeyWorksheetInput input, SankeyWorksheetOptions options) =>
        WorksheetWorkerRequest.Create(Workflow, Validate(new(1, input.Ranges, input.FirstColumn, input.StageWidth,
            input.TargetColumn, input.WeightColumn, input.SourceStageColumn, input.TargetStageColumn, options)),
            Json.SankeyWorkerRequest);

    internal static SankeyWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.SankeyWorkerRequest));

    private static SankeyWorkerRequest Validate(SankeyWorkerRequest? request)
    {
        if (request is not { Version: 1, Ranges.Length: >= 1 and <= 5, Options.Culture: "en" or "sk" })
            throw new JsonException("Invalid Sankey worksheet input.");
        long remaining = WorkbookAdapter.SnapshotBytes;
        foreach (var range in request.Ranges)
        {
            GeeWorkerContract.ValidateRange(range);
            foreach (var cell in range.Rows.SelectMany(row => row))
                if ((remaining -= WorkbookAdapter.SnapshotCellCost(cell)) < 0)
                    throw new JsonException("Sankey worksheet input exceeds the snapshot budget.");
        }
        return request;
    }

    internal static OutputDocument Compute(SankeyWorkerRequest request) =>
        Compute(new(request.Ranges, request.FirstColumn, request.StageWidth, request.TargetColumn, request.WeightColumn,
            request.SourceStageColumn, request.TargetStageColumn), request.Options);

    internal static OutputDocument Compute(SankeyWorksheetInput input, SankeyWorksheetOptions options, CancellationToken token = default)
    {
        try
        {
            return OutputDocument.FromPreparedAnalysis(
                SharedAnalysisApplicationService.RunDocument(AnalysisIds.SankeyPlot, input, options, token));
        }
        catch (SpreadsheetInputValidationException ex)
        {
            return new(ex.Report.Issues.Select((issue, index) => new OutputDiagnosticArtifact($"sankey-diagnostic-{index}",
                issue.Severity == SpreadsheetValidationSeverity.Error ? OutputDiagnosticSeverity.Fault : OutputDiagnosticSeverity.Warning,
                issue.Code, issue.Message, issue.FieldPath)));
        }
    }
}

[JsonSerializable(typeof(SankeyWorkerRequest))]
internal sealed partial class SankeyWorkerJson : JsonSerializerContext;
