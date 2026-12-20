using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record CoxWorkerRequest(int Version, GeeWorkerShape Shape, SpreadsheetRangeData Source,
    SpreadsheetModelParseOptions Model, int StatusColumn, int StratumColumn, CoxWorkerOptions Options);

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

    internal static string Capture(SpreadsheetRangeData source, CoxAnalysisOptions options, GeeWorkerShape shape = GeeWorkerShape.Prepared)
    {
        var request = new CoxWorkerRequest(GeeWorkerContract.Version, shape, source, options.Model,
            options.StatusColumn, options.StratumColumn, CoxWorkerOptions.Capture(options));
        Validate(request);
        var wire = JsonSerializer.Serialize(request, Json.CoxWorkerRequest);
        GeeWorkerContract.CheckLength(wire);
        return wire;
    }

    internal static CoxWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        CoxWorkerRequest request;
        try { request = JsonSerializer.Deserialize(wire, Json.CoxWorkerRequest) ?? throw new JsonException(); }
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
    }

    internal static OutputDocument Compute(CoxWorkerRequest request, CancellationToken cancellation = default)
    {
        var options = new CoxAnalysisOptions(request.Model, request.StatusColumn, request.StratumColumn,
            request.Options.Bind(), request.Options.Starts);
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

        return OutputDocument.FromPreparedAnalysis(
            SharedAnalysisApplicationService.RunDocument(AnalysisIds.CoxPh, input, options, cancellation));
    }

    internal static bool IsPreflightDocument(OutputDocument document) =>
        document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(artifact => artifact.Code == CoxAnalysisResult.UnsafeWriteCode) &&
        document.Artifacts.OfType<OutputTableArtifact>().All(table =>
            table.Id is "table-cox-fit" or "table-cox-strata" or "table-cox-exclusions");
}

[JsonSerializable(typeof(CoxWorkerRequest))]
internal partial class CoxWorkerJson : JsonSerializerContext;
