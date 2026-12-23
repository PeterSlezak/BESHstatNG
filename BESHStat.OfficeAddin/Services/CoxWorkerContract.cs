using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record CoxWorkerRequest(int Version, GeeWorkerShape Shape, SpreadsheetRangeData Source,
    SpreadsheetModelParseOptions Model, int StatusColumn, int StratumColumn, CoxWorkerOptions Options)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public string? FitId { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public SpreadsheetRangeData? Profiles { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public double[]? Times { get; init; }
}

internal sealed record CoxWorkerOptions(TieMethod Ties, double Alpha, int Iterations, double Epsilon,
    bool RobustVariance, bool Covariance, bool Residuals, bool PHScoreTest, bool IterationDetails, double[]? Starts)
{
    internal static CoxWorkerOptions Capture(CoxAnalysisOptions input)
    {
        var options = input.Options;
        return new(options.Ties, options.Alpha, options.MaximumIterations, options.Epsilon, options.RobustVariance,
            options.ReturnCovariance, options.AllResiduals, options.PHScoreTest, options.IterationDetails, input.Starts);
    }

    internal CoxOptions Bind() => new()
    {
        Ties = Ties, Alpha = Alpha, MaximumIterations = Iterations, Epsilon = Epsilon, RobustVariance = RobustVariance,
        ReturnCovariance = Covariance, AllResiduals = Residuals, PHScoreTest = PHScoreTest, IterationDetails = IterationDetails
    };
}

internal static class CoxWorkerContract
{
    private static readonly CoxWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static string Capture(SpreadsheetRangeData source, CoxAnalysisOptions options,
        GeeWorkerShape shape = GeeWorkerShape.Prepared, string? fitId = null, CoxPredictionRequest? prediction = null) =>
        PrepareRequest(source, options, shape, fitId, prediction).EncodeStandalone();

    internal static WorksheetWorkerRequest PrepareRequest(SpreadsheetRangeData source, CoxAnalysisOptions options,
        GeeWorkerShape shape = GeeWorkerShape.Prepared, string? fitId = null, CoxPredictionRequest? prediction = null)
    {
        var request = new CoxWorkerRequest(GeeWorkerContract.Version, shape, source, options.Model,
            options.StatusColumn, options.StratumColumn, CoxWorkerOptions.Capture(options))
        {
            FitId = fitId, Profiles = prediction?.Profiles.CopySource(), Times = prediction?.Times.ToArray()
        };
        Validate(request);
        return WorksheetWorkerRequest.Create("cox", request, Json.CoxWorkerRequest);
    }

    internal static CoxWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        return DecodeRequest(() => JsonSerializer.Deserialize(wire, Json.CoxWorkerRequest));
    }

    internal static CoxWorkerRequest DecodeFragments(System.Buffers.ReadOnlySequence<byte> utf8) =>
        DecodeRequest(() => WorksheetWorkerRequest.Deserialize(utf8, Json.CoxWorkerRequest));

    private static CoxWorkerRequest DecodeRequest(Func<CoxWorkerRequest?> read)
    {
        CoxWorkerRequest request;
        try { request = read() ?? throw new JsonException(); }
        catch (Exception ex) when (ex is InvalidOperationException or FormatException)
        {
            throw new JsonException("Invalid Cox worker value encoding.", ex);
        }
        Validate(request);
        return request;
    }

    private static void Validate(CoxWorkerRequest request)
    {
        if (request is not { Version: GeeWorkerContract.Version, Model: not null, Options: not null,
            Shape: GeeWorkerShape.Range or GeeWorkerShape.Prepared } ||
            !Enum.IsDefined(request.Options.Ties) || !Enum.IsDefined(request.Model.Header) ||
            !Enum.IsDefined(request.Model.Missing) || request.Model.FormulaText?.Length > 2048 ||
            request.Model.MaximumExpandedColumns < 1 || request.Options.Starts?.Length > 128)
            throw new JsonException();
        GeeWorkerContract.ValidateRange(request.Source);
        FittedModelReceipt.ValidateRequestId(request.FitId);
        if (request.Profiles is not null) GeeWorkerContract.ValidateRange(request.Profiles);
        if ((request.Profiles is null) != (request.Times is null) ||
            request.Times is { Length: < 1 or > CoxPredictionRequest.MaximumTimeSlots } ||
            request.Times?.Any(time => !double.IsFinite(time) || time < 0) == true)
            throw new JsonException("Invalid Cox profile request.");
    }

    internal static OutputDocument Compute(CoxWorkerRequest request, CancellationToken cancellation = default)
    {
        var options = new CoxAnalysisOptions(request.Model, request.StatusColumn, request.StratumColumn,
            request.Options.Bind(), request.Options.Starts);
        if (request.Profiles is { } profiles)
        {
            try { options = options.WithPrediction(new(new RegressionPredictionRequest(profiles), request.Times!)); }
            catch (SpreadsheetInputValidationException ex) { return RegressionWorkerPrediction.Faults(AnalysisIds.CoxPh, ex.Report); }
        }
        var ranges = new SpreadsheetRangeSetData { Ranges = [request.Source] };
        SpreadsheetAnalysisInput input = ranges;
        if (request.Shape == GeeWorkerShape.Prepared)
        {
            var prepared = CoxApplicationService.Prepare(ranges, options, cancellation);
            if (!prepared.Success)
            {
                var faults = prepared.Validation.Issues.Where(issue => issue.Severity == SpreadsheetValidationSeverity.Error)
                    .Select(issue => new AnalysisFault(issue.Code, issue.WorksheetRow > 0
                        ? FormattableString.Invariant($"{issue.Message} Worksheet row {issue.WorksheetRow}.")
                        : issue.Message, issue.FieldPath));
                return OutputDocument.FromPreparedAnalysis(new AnalysisResultDocument(AnalysisIds.CoxPh, [], [], null, faults: faults));
            }
            input = prepared.Data;
        }

        var result = SharedAnalysisApplicationService.RunDocument(AnalysisIds.CoxPh, input, options, cancellation);
        return FittedModelReceipt.Attach(OutputDocument.FromPreparedAnalysis(result),
            request.FitId, AnalysisIds.CoxPh, request.Source, request.Options.Alpha);
    }

    internal static bool IsPreflightDocument(OutputDocument document) =>
        document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(artifact => artifact.Code == CoxAnalysisResult.UnsafeWriteCode) &&
        document.Artifacts.OfType<OutputTableArtifact>().All(table =>
            table.Id is "table-cox-fit" or "table-cox-strata" or "table-cox-exclusions");
}

[JsonSerializable(typeof(CoxWorkerRequest))]
internal partial class CoxWorkerJson : JsonSerializerContext;
