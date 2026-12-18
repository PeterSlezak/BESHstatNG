using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal enum BasicRegressionKind { Linear = 1, PoissonLog = 2 }

internal sealed record BasicRegressionWorkerRequest(int Version, GeeWorkerShape Shape, BasicRegressionKind Kind,
    SpreadsheetRangeData Source, SpreadsheetModelParseOptions? Model, SpreadsheetRangeData? Prediction,
    BasicLinearOptions? Linear, BasicPoissonOptions? Count, int Weight, int Offset);

internal sealed record BasicLinearOptions(double Alpha, LinearModelSumOfSquares SumOfSquares, bool Residuals, bool Covariance,
    bool FittedOutput, bool Plots);

internal sealed record BasicPoissonOptions(double Alpha, int Iterations, double Tolerance, bool Residuals, bool Covariance,
    bool IterationDetails, double[]? InitialValues, bool FittedOutput, bool Plots);

internal static class RegressionWorkerPrediction
{
    internal static RegressionPredictionRequest? Bind(SpreadsheetRangeData? source) =>
        source is null ? null : new RegressionPredictionRequest(source);

    internal static OutputDocument Faults(string id, SpreadsheetValidationReport report) =>
        OutputDocument.FromPreparedAnalysis(new AnalysisResultDocument(id, [], [], null, faults:
            report.Issues.Where(i => i.Severity == SpreadsheetValidationSeverity.Error)
                .Select(i => new AnalysisFault(i.Code, i.Message, i.FieldPath))));
}

internal static class BasicRegressionWorkerContract
{
    private static readonly BasicRegressionJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static string Capture(SpreadsheetRangeData source, SpreadsheetModelParseOptions? model,
        RegressionSpreadsheetAnalysisOptions options, int weight = -1, int offset = -1)
    {
        GeeWorkerContract.ValidateRange(source);
        var shape = model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared;
        var presentation = options.Diagnostics;
        var prediction = options.Prediction?.CopySource();
        var request = options switch
        {
            LinearModelAnalysisOptions linear => new BasicRegressionWorkerRequest(1, shape, BasicRegressionKind.Linear, source, model,
                prediction, new(linear.Alpha, linear.SumOfSquares, linear.Residuals, linear.Covariance, presentation.Fitted, presentation.Plots),
                null, weight, offset),
            PoissonLogAnalysisOptions count when count.Family == BESHStatNG.Excel.Common.RegressionFamily.Poisson &&
                count.Link == BESHStatNG.Excel.Common.RegressionLink.Log =>
                new BasicRegressionWorkerRequest(1, shape, BasicRegressionKind.PoissonLog, source, model, prediction, null,
                    new(count.Alpha, count.MaximumIterations, count.Epsilon, count.Residuals, count.Covariance,
                        count.IterationDetails, count.InitialValues?.ToArray(), presentation.Fitted, presentation.Plots), weight, offset),
            _ => throw new JsonException()
        };
        var wire = JsonSerializer.Serialize(request, Json.BasicRegressionWorkerRequest);
        GeeWorkerContract.CheckLength(wire);
        return wire;
    }

    internal static BasicRegressionWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        var request = JsonSerializer.Deserialize(wire, Json.BasicRegressionWorkerRequest);
        if (request is not { Version: 1, Source: not null } ||
            request.Shape != (request.Model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared) ||
            (request.Model is null && (request.Weight != -1 || request.Offset != -1)) ||
            request.Kind switch
            {
                BasicRegressionKind.Linear => request.Linear is null || request.Count is not null || request.Offset != -1,
                BasicRegressionKind.PoissonLog => request.Count is null || request.Linear is not null || request.Count.InitialValues is { Length: > 128 },
                _ => true
            }) throw new JsonException();
        GeeWorkerContract.ValidateRange(request.Source);
        return request;
    }

    internal static OutputDocument Compute(BasicRegressionWorkerRequest request)
    {
        var id = request.Kind == BasicRegressionKind.Linear ? AnalysisIds.LinearModel : AnalysisIds.PoissonLog;
        try
        {
            var prediction = RegressionWorkerPrediction.Bind(request.Prediction);
            RegressionSpreadsheetAnalysisOptions options;
            if (request.Linear is { } linear)
                options = new LinearModelAnalysisOptions(linear.Alpha, linear.SumOfSquares, linear.Residuals, linear.Covariance)
                    .WithDiagnostics(new(linear.FittedOutput, linear.Plots)).WithPrediction(prediction);
            else
            {
                var count = request.Count!;
                options = new PoissonLogAnalysisOptions(count.Alpha, count.Iterations, count.Tolerance,
                    count.Residuals, count.Covariance, count.IterationDetails, count.InitialValues)
                    .WithDiagnostics(new(count.FittedOutput, count.Plots)).WithPrediction(prediction);
            }
            if (request.Model is null)
                return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, request.Source, options));
            if (request.Kind == BasicRegressionKind.Linear)
            {
                var prepared = LinearModelApplicationService.Prepare(request.Source, request.Model, request.Weight);
                return prepared.Success ? OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, prepared.Data, options))
                    : RegressionWorkerPrediction.Faults(id, prepared.Validation);
            }
            var poisson = PoissonLogApplicationService.Prepare(request.Source, request.Model, request.Weight, request.Offset);
            return poisson.Success ? OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, poisson.Data, options))
                : RegressionWorkerPrediction.Faults(id, poisson.Validation);
        }
        catch (SpreadsheetInputValidationException ex) { return RegressionWorkerPrediction.Faults(id, ex.Report); }
    }
}

[JsonSerializable(typeof(BasicRegressionWorkerRequest))]
internal sealed partial class BasicRegressionJson : JsonSerializerContext;
