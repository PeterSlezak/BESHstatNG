using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record CategoricalLogitWorkerRequest(int Version, GeeWorkerShape Shape, SpreadsheetRangeData Source,
    SpreadsheetModelParseOptions? Model, CategoricalLogitWorkerOptions Options)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public SpreadsheetRangeData? Prediction { get; init; }
}

internal sealed record CategoricalLogitWorkerOptions(CategoricalLogitKind Kind, bool Intercept, double Alpha,
    int MaximumIterations, double Epsilon, bool Covariance, bool Residuals, bool IterationDetails,
    double[]? InitialValues, int WeightColumn, int OffsetColumn, ReferenceCategory? Reference, string? Baseline,
    string[]? LevelOrder, bool? ReverseOrder)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool FittedOutput { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool DiagnosticPlots { get; init; }

    internal static CategoricalLogitWorkerOptions Capture(CategoricalLogitOptions options)
    {
        var nominal = options as MultinomialLogitOptions;
        var ordinal = options as OrdinalLogitOptions;
        return new(options.Kind, options.IncludeIntercept, options.Alpha, options.MaximumIterations, options.Epsilon,
            options.Covariance, options.Residuals, options.IterationDetails, options.InitialValues?.ToArray(), options.WeightColumn,
            options.OffsetColumn, nominal?.Reference, nominal?.BaselineKey, ordinal?.LevelOrder?.ToArray(), ordinal?.ReverseOrder)
            { FittedOutput = options.Diagnostics.Fitted, DiagnosticPlots = options.Diagnostics.Plots };
    }

    internal CategoricalLogitOptions Bind() => (CategoricalLogitOptions)(Kind switch
    {
        CategoricalLogitKind.Multinomial when Reference.HasValue && LevelOrder is null && ReverseOrder is null =>
            (CategoricalLogitOptions)new MultinomialLogitOptions(Reference.Value, Baseline, Intercept, Alpha, MaximumIterations, Epsilon,
                Covariance, Residuals, IterationDetails, InitialValues, WeightColumn, OffsetColumn),
        CategoricalLogitKind.Ordinal when Reference is null && Baseline is null && ReverseOrder.HasValue && !Intercept =>
            new OrdinalLogitOptions(LevelOrder, ReverseOrder.Value, Alpha, MaximumIterations, Epsilon,
                Covariance, Residuals, IterationDetails, InitialValues, WeightColumn, OffsetColumn),
        _ => throw new JsonException()
    }).WithDiagnostics(new(FittedOutput, DiagnosticPlots));
}

internal static class CategoricalLogitWorkerContract
{
    private const int Version = 1;
    private static readonly CategoricalLogitJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static string Capture(SpreadsheetRangeData source, SpreadsheetModelParseOptions? model, CategoricalLogitOptions options) =>
        PrepareRequest(source, model, options).EncodeStandalone();

    internal static WorksheetWorkerRequest PrepareRequest(SpreadsheetRangeData source, SpreadsheetModelParseOptions? model, CategoricalLogitOptions options)
    {
        GeeWorkerContract.ValidateRange(source);
        var shape = model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared;
        var request = new CategoricalLogitWorkerRequest(Version, shape, source, model, CategoricalLogitWorkerOptions.Capture(options))
            { Prediction = options.Prediction?.CopySource() };
        return WorksheetWorkerRequest.Create("categorical-logit", request, Json.CategoricalLogitWorkerRequest);
    }

    internal static (CategoricalLogitWorkerRequest Request, CategoricalLogitOptions Options) Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        return DecodeRequest(JsonSerializer.Deserialize(wire, Json.CategoricalLogitWorkerRequest));
    }

    internal static (CategoricalLogitWorkerRequest Request, CategoricalLogitOptions Options) DecodeFragments(System.Buffers.ReadOnlySequence<byte> utf8) =>
        DecodeRequest(WorksheetWorkerRequest.Deserialize(utf8, Json.CategoricalLogitWorkerRequest));

    private static (CategoricalLogitWorkerRequest Request, CategoricalLogitOptions Options) DecodeRequest(CategoricalLogitWorkerRequest? request)
    {
        if (request is not { Version: Version, Source: not null, Options: not null } ||
            request.Shape != (request.Model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared) ||
            request.Options.InitialValues is { Length: > 128 } || request.Options.LevelOrder is { Length: > 32 }) throw new JsonException();
        GeeWorkerContract.ValidateRange(request.Source);
        return (request, request.Options.Bind());
    }

    internal static OutputDocument Compute(CategoricalLogitWorkerRequest request, CategoricalLogitOptions options)
    {
        var id = options.Kind == CategoricalLogitKind.Ordinal ? AnalysisIds.OrdinalLogit : AnalysisIds.MultinomialLogit;
        try { options = (CategoricalLogitOptions)options.WithPrediction(RegressionWorkerPrediction.Bind(request.Prediction)); }
        catch (SpreadsheetInputValidationException ex) { return RegressionWorkerPrediction.Faults(id, ex.Report); }
        if (request.Model is null)
            return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, request.Source, options));

        var preparation = CategoricalLogitApplicationService.Prepare(request.Source, request.Model, options);
        if (preparation.Success)
            return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, preparation.Data, options));
        return OutputDocument.FromPreparedAnalysis(new AnalysisResultDocument(id, [], [], null, faults:
            preparation.Validation.Issues.Where(i => i.Severity == SpreadsheetValidationSeverity.Error)
                .Select(i => new AnalysisFault(i.Code, i.Message, i.FieldPath))));
    }

    internal static string EncodeResult(OutputDocument result)
    {
        try { return PortableOutputCodec.WriteDocument(result); }
        catch (ArgumentException) when (result.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Code == "categorical-logit.unsafe-write"))
        {
            var retained = result.Artifacts.Where(item => item is OutputDiagnosticArtifact || item.Id is
                "table-categorical-logit-specification" or "table-categorical-logit-levels" or "table-categorical-logit-coefficients" or "table-categorical-logit-fit");
            return PortableOutputCodec.WriteDocument(new OutputDocument(retained.Append(new OutputDiagnosticArtifact(
                "categorical-logit-worker-output-budget", OutputDiagnosticSeverity.Warning, "categorical-logit.transport-budget",
                "Optional results exceeded the background transport budget. Reduce optional output and fit again.", "output"))));
        }
    }
}

[JsonSerializable(typeof(CategoricalLogitWorkerRequest))]
internal partial class CategoricalLogitJson : JsonSerializerContext;
