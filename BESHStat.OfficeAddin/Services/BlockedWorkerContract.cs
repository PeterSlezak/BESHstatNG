using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record BlockedWorkerRequest(int Version, SpreadsheetRangeData Source, SpreadsheetHeaderMode Header,
    UnexpectedNumericCellPolicy UnexpectedCells, double Alpha, bool Descriptive, bool BoxPlot,
    RepeatedMeasuresWorkerOptions? RepeatedMeasures, FriedmanWorkerOptions? Friedman);

internal sealed record RepeatedMeasuresWorkerOptions(bool Mauchly, bool GreenhouseGeisser, bool HuynhFeldt, bool Tukey);
internal sealed record FriedmanWorkerOptions(bool CriticalDifference, bool MeanRank, bool Nemenyi);

internal static class BlockedWorkerContract
{
    private static readonly BlockedWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static string Capture(SpreadsheetRangeData source, SpreadsheetHeaderMode header,
        UnexpectedNumericCellPolicy unexpectedCells, SpreadsheetAnalysisOptions options) =>
        PrepareRequest(source, header, unexpectedCells, options).EncodeStandalone();

    internal static WorksheetWorkerRequest PrepareRequest(SpreadsheetRangeData source, SpreadsheetHeaderMode header,
        UnexpectedNumericCellPolicy unexpectedCells, SpreadsheetAnalysisOptions options)
    {
        GeeWorkerContract.ValidateRange(source);
        var request = options switch
        {
            RepeatedMeasuresAnovaAnalysisOptions a => new BlockedWorkerRequest(GeeWorkerContract.Version,
                source, header, unexpectedCells, a.Alpha, a.IncludeDescriptive, a.IncludeBoxPlot,
                new(a.Mauchly, a.GreenhouseGeisser, a.HuynhFeldt, a.Tukey), null),
            FriedmanAnalysisOptions f => new BlockedWorkerRequest(GeeWorkerContract.Version,
                source, header, unexpectedCells, f.Alpha, f.IncludeDescriptive, f.IncludeBoxPlot, null,
                new(f.CriticalDifference, f.MeanRank, f.IncludeNemenyi)),
            _ => throw new ArgumentException("Expected RM ANOVA or Friedman options.", nameof(options))
        };
        return WorksheetWorkerRequest.Create("blocked", request, Json.BlockedWorkerRequest);
    }

    internal static BlockedWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        return DecodeRequest(JsonSerializer.Deserialize(wire, Json.BlockedWorkerRequest));
    }

    internal static BlockedWorkerRequest DecodeFragments(System.Buffers.ReadOnlySequence<byte> utf8) =>
        DecodeRequest(WorksheetWorkerRequest.Deserialize(utf8, Json.BlockedWorkerRequest));

    private static BlockedWorkerRequest DecodeRequest(BlockedWorkerRequest? request)
    {
        if (request is not { Version: GeeWorkerContract.Version, Source: not null } ||
            (request.RepeatedMeasures is null) == (request.Friedman is null) ||
            request.Header is not (SpreadsheetHeaderMode.None or SpreadsheetHeaderMode.Required) ||
            !Enum.IsDefined(request.UnexpectedCells) || !(request.Alpha > 0 && request.Alpha < 1))
            throw new JsonException();
        GeeWorkerContract.ValidateRange(request.Source);
        return request;
    }

    internal static OutputDocument Compute(BlockedWorkerRequest request, Action? startingAnalysis = null)
    {
        var analysisId = request.RepeatedMeasures is null ? AnalysisIds.Friedman : AnalysisIds.RepeatedMeasuresAnova;
        var policy = new BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks, 1, 2);
        var preparation = BlockedSubjectCompilation.CompileWide(request.Source, request.Header, policy, request.UnexpectedCells);
        if (!preparation.Success)
            return RegressionWorkerPrediction.Faults(analysisId, preparation.Validation);
        SpreadsheetAnalysisOptions options = request.RepeatedMeasures is { } a
            ? new RepeatedMeasuresAnovaAnalysisOptions(request.Alpha, a.Mauchly, a.GreenhouseGeisser, a.HuynhFeldt,
                a.Tukey, request.Descriptive, request.BoxPlot)
            : new FriedmanAnalysisOptions(request.Alpha, request.Descriptive, request.BoxPlot,
                request.Friedman!.CriticalDifference, request.Friedman.MeanRank, request.Friedman.Nemenyi);
        startingAnalysis?.Invoke();
        return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(analysisId, preparation.Data, options));
    }
}

[JsonSerializable(typeof(BlockedWorkerRequest))]
internal partial class BlockedWorkerJson : JsonSerializerContext;
