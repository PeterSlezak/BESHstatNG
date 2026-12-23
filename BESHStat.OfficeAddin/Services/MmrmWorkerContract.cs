using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record MmrmWorkerRequest(int Version, GeeWorkerShape Shape, SpreadsheetRangeData Source,
    SpreadsheetModelParseOptions Model, int SubjectColumn, int VisitColumn,
    MixedModelWorkflowOptions Options, MixedModelReportOptions Report)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public string? FitId { get; init; }

    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public MmrmPostHocOptions? PostHoc { get; init; }
}

internal static class MmrmWorkerContract
{
    private static readonly MmrmWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static string Capture(SpreadsheetRangeData source, MmrmAnalysisOptions options,
        GeeWorkerShape shape = GeeWorkerShape.Prepared, string? fitId = null) =>
        PrepareRequest(source, options, shape, fitId).EncodeStandalone();

    internal static WorksheetWorkerRequest PrepareRequest(SpreadsheetRangeData source, MmrmAnalysisOptions options,
        GeeWorkerShape shape = GeeWorkerShape.Prepared, string? fitId = null)
    {
        var request = new MmrmWorkerRequest(GeeWorkerContract.Version, shape, source, options.Model,
            options.SubjectColumn, options.VisitColumn, options.Options, options.Report) { FitId = fitId, PostHoc = options.PostHoc };
        Validate(request);
        return WorksheetWorkerRequest.Create("mmrm", request, Json.MmrmWorkerRequest);
    }

    internal static MmrmWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        return DecodeRequest(() => JsonSerializer.Deserialize(wire, Json.MmrmWorkerRequest));
    }

    internal static MmrmWorkerRequest DecodeFragments(System.Buffers.ReadOnlySequence<byte> utf8) =>
        DecodeRequest(() => WorksheetWorkerRequest.Deserialize(utf8, Json.MmrmWorkerRequest));

    private static MmrmWorkerRequest DecodeRequest(Func<MmrmWorkerRequest?> read)
    {
        MmrmWorkerRequest request;
        try { request = read() ?? throw new JsonException(); }
        catch (Exception ex) when (ex is InvalidOperationException or FormatException)
        {
            throw new JsonException("Invalid MMRM worker value encoding.", ex);
        }
        Validate(request);
        return request;
    }

    private static void Validate(MmrmWorkerRequest request)
    {
        if (request is not { Version: GeeWorkerContract.Version, Model: not null, Options: not null, Report: not null,
            Shape: GeeWorkerShape.Range or GeeWorkerShape.Prepared } ||
            !Enum.IsDefined(request.Model.Header) || !Enum.IsDefined(request.Model.Missing) ||
            !Enum.IsDefined(request.Report.MeansMode) || request.Model.FormulaText?.Length > 2048 ||
            request.Model.MaximumExpandedColumns < 1)
            throw new JsonException();
        if (request.PostHoc is not null &&
            (!Enum.IsDefined(request.Report.Contrast) || !Enum.IsDefined(request.Report.Direction) ||
             !Enum.IsDefined(request.Report.Weighting) || !Enum.IsDefined(request.Report.CovariateMode) ||
             !Enum.IsDefined(request.Report.Multiplicity)))
            throw new JsonException("Invalid MMRM post-estimation choice.");
        GeeWorkerContract.ValidateRange(request.Source);
        FittedModelReceipt.ValidateRequestId(request.FitId);
    }

    internal static OutputDocument Compute(MmrmWorkerRequest request, CancellationToken cancellation = default)
    {
        var options = new MmrmAnalysisOptions(request.Model, request.SubjectColumn, request.VisitColumn, request.Options, request.Report,
            request.PostHoc);
        var ranges = new SpreadsheetRangeSetData { Ranges = [request.Source] };
        SpreadsheetAnalysisInput input = ranges;
        if (request.Shape == GeeWorkerShape.Prepared)
        {
            var prepared = MmrmApplicationService.Prepare(ranges, options, cancellation);
            if (!prepared.Success)
            {
                var faults = prepared.Validation.Issues.Where(issue => issue.Severity == SpreadsheetValidationSeverity.Error)
                    .Select(issue => new AnalysisFault(issue.Code, issue.WorksheetRow > 0
                        ? FormattableString.Invariant($"{issue.Message} Worksheet row {issue.WorksheetRow}.")
                        : issue.Message, issue.FieldPath));
                return OutputDocument.FromPreparedAnalysis(new AnalysisResultDocument(AnalysisIds.Mmrm, [], [], null, faults: faults));
            }
            input = prepared.Data;
        }
        var result = SharedAnalysisApplicationService.RunDocument(AnalysisIds.Mmrm, input, options, cancellation);
        return FittedModelReceipt.Attach(OutputDocument.FromPreparedAnalysis(result),
            request.FitId, AnalysisIds.Mmrm, request.Source, request.Report.Alpha);
    }
}

[JsonSerializable(typeof(MmrmWorkerRequest))]
internal partial class MmrmWorkerJson : JsonSerializerContext;
