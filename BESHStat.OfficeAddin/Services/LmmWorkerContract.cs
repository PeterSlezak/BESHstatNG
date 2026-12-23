using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record LmmWorkerRequest(int Version, GeeWorkerShape Shape, SpreadsheetRangeData Source,
    SpreadsheetModelParseOptions Model, int SubjectColumn, int? VisitColumn,
    MixedModelWorkflowOptions Options, MixedModelReportOptions Report, IReadOnlyList<string> RandomTerms)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public string? FitId { get; init; }
}

internal static class LmmWorkerContract
{
    private static readonly LmmWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static string Capture(SpreadsheetRangeData source, LmmAnalysisOptions options,
        GeeWorkerShape shape = GeeWorkerShape.Prepared, string? fitId = null) =>
        PrepareRequest(source, options, shape, fitId).EncodeStandalone();

    internal static WorksheetWorkerRequest PrepareRequest(SpreadsheetRangeData source, LmmAnalysisOptions options,
        GeeWorkerShape shape = GeeWorkerShape.Prepared, string? fitId = null)
    {
        var request = new LmmWorkerRequest(GeeWorkerContract.Version, shape, source, options.Model,
            options.SubjectColumn, options.VisitColumn, options.Options, options.Report, options.RandomTerms) { FitId = fitId };
        Validate(request);
        return WorksheetWorkerRequest.Create("lmm", request, Json.LmmWorkerRequest);
    }

    internal static LmmWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        return DecodeRequest(() => JsonSerializer.Deserialize(wire, Json.LmmWorkerRequest));
    }

    internal static LmmWorkerRequest DecodeFragments(System.Buffers.ReadOnlySequence<byte> utf8) =>
        DecodeRequest(() => WorksheetWorkerRequest.Deserialize(utf8, Json.LmmWorkerRequest));

    private static LmmWorkerRequest DecodeRequest(Func<LmmWorkerRequest?> read)
    {
        LmmWorkerRequest request;
        try { request = read() ?? throw new JsonException(); }
        catch (Exception ex) when (ex is InvalidOperationException or FormatException)
        {
            throw new JsonException("Invalid LMM worker value encoding.", ex);
        }
        Validate(request);
        return request;
    }

    private static void Validate(LmmWorkerRequest request)
    {
        if (request is not { Version: GeeWorkerContract.Version, Model: not null, Options: not null, Report: not null,
            RandomTerms: not null, Shape: GeeWorkerShape.Range or GeeWorkerShape.Prepared } ||
            !Enum.IsDefined(request.Model.Header) || !Enum.IsDefined(request.Model.Missing) ||
            request.Model.FormulaText?.Length > 2048 || request.Model.MaximumExpandedColumns < 1 ||
            request.RandomTerms.Count > 32 || request.RandomTerms.Any(term => term is null || term.Length > 2048) ||
            request.RandomTerms.Sum(term => term.Length) > 2048)
            throw new JsonException();
        GeeWorkerContract.ValidateRange(request.Source);
        FittedModelReceipt.ValidateRequestId(request.FitId);
    }

    internal static OutputDocument Compute(LmmWorkerRequest request, CancellationToken cancellation = default)
    {
        var options = new LmmAnalysisOptions(request.Model, request.SubjectColumn, request.VisitColumn, request.Options,
            request.Report, request.RandomTerms);
        var ranges = new SpreadsheetRangeSetData { Ranges = [request.Source] };
        SpreadsheetAnalysisInput input = ranges;
        if (request.Shape == GeeWorkerShape.Prepared)
        {
            var prepared = LmmApplicationService.Prepare(ranges, options, cancellation);
            if (!prepared.Success)
                return RegressionWorkerPrediction.Faults(AnalysisIds.Lmm, prepared.Validation);
            input = prepared.Data;
        }

        var result = SharedAnalysisApplicationService.RunDocument(AnalysisIds.Lmm, input, options, cancellation);
        return FittedModelReceipt.Attach(OutputDocument.FromPreparedAnalysis(result),
            request.FitId, AnalysisIds.Lmm, request.Source, request.Report.Alpha);
    }
}

[JsonSerializable(typeof(LmmWorkerRequest))]
internal partial class LmmWorkerJson : JsonSerializerContext;
