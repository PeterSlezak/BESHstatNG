using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal enum BasicRegressionKind { Linear = 1, PoissonLog = 2, GaussianIdentity = 3, NegativeBinomial2 = 4 }

internal sealed record BasicRegressionWorkerRequest(int Version, GeeWorkerShape Shape, BasicRegressionKind Kind,
    SpreadsheetRangeData Source, SpreadsheetModelParseOptions? Model, SpreadsheetRangeData? Prediction,
    BasicLinearOptions? Linear, BasicGlmOptions? Count, int Weight, int Offset, BasicGlmOptions? Gaussian = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BasicGlmOptions? NegativeBinomial2 = null);

internal sealed record BasicLinearOptions(double Alpha, LinearModelSumOfSquares SumOfSquares, bool Residuals, bool Covariance,
    bool FittedOutput, bool Plots);

internal sealed record BasicGlmOptions(double Alpha, int Iterations, double Tolerance, bool Residuals, bool Covariance,
    bool IterationDetails, double[]? InitialValues, bool FittedOutput, bool Plots);

internal static class RegressionWorkerPrediction
{
    internal static RegressionPredictionRequest? Bind(SpreadsheetRangeData? source) =>
        source is null ? null : new RegressionPredictionRequest(source);

    internal static OutputDocument Faults(string id, SpreadsheetValidationReport report) =>
        OutputDocument.FromPreparedAnalysis(new AnalysisResultDocument(id, [], [], null, faults:
            report.Issues.Where(i => i.Severity == SpreadsheetValidationSeverity.Error)
                .Select(i => new AnalysisFault(i.Code, FaultMessage(id, i), i.FieldPath))));

    private static string FaultMessage(string id, SpreadsheetValidationIssue issue)
    {
        if (id != AnalysisIds.NegativeBinomial2) return issue.Message;
        if (issue.WorksheetRow > 0)
            return FormattableString.Invariant($"{issue.Message} Worksheet row {issue.WorksheetRow}.");
        if (issue.SelectedRow > 0)
            return FormattableString.Invariant($"{issue.Message} Selected row {issue.SelectedRow}.");
        return issue.Message;
    }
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
            GaussianIdentityAnalysisOptions gaussian when gaussian.Family == RegressionFamily.Gaussian &&
                gaussian.Link == RegressionLink.Identity =>
                new BasicRegressionWorkerRequest(1, shape, BasicRegressionKind.GaussianIdentity, source, model, prediction, null,
                    null, weight, offset, new(gaussian.Alpha, gaussian.MaximumIterations, gaussian.Epsilon, gaussian.Residuals,
                        gaussian.Covariance, gaussian.IterationDetails, gaussian.InitialValues?.ToArray(), presentation.Fitted, presentation.Plots)),
            NegativeBinomial2AnalysisOptions nb2 when nb2.Family == RegressionFamily.NegativeBinomial &&
                nb2.Link == RegressionLink.Log =>
                new BasicRegressionWorkerRequest(1, shape, BasicRegressionKind.NegativeBinomial2, source, model, prediction,
                    null, null, weight, offset, NegativeBinomial2: new(nb2.Alpha, nb2.MaximumIterations, nb2.Epsilon,
                        nb2.Residuals, nb2.Covariance, nb2.IterationDetails, nb2.InitialValues?.ToArray(),
                        presentation.Fitted, presentation.Plots)),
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
                BasicRegressionKind.Linear => request.Linear is null || request.Count is not null || request.Gaussian is not null ||
                    request.NegativeBinomial2 is not null || request.Offset != -1,
                BasicRegressionKind.PoissonLog => request.Count is null || request.Gaussian is not null || request.Linear is not null ||
                    request.NegativeBinomial2 is not null || request.Count.InitialValues is { Length: > 128 },
                BasicRegressionKind.GaussianIdentity => request.Gaussian is null || request.Count is not null || request.Linear is not null ||
                    request.NegativeBinomial2 is not null || request.Gaussian.InitialValues is { Length: > 128 },
                BasicRegressionKind.NegativeBinomial2 => request.NegativeBinomial2 is null || request.Count is not null ||
                    request.Gaussian is not null || request.Linear is not null || request.NegativeBinomial2.InitialValues is { Length: > 16 } ||
                    request.Model is { } model && (!Enum.IsDefined(model.Header) || !Enum.IsDefined(model.Missing)),
                _ => true
            }) throw new JsonException();
        GeeWorkerContract.ValidateRange(request.Source);
        if (request.Kind == BasicRegressionKind.NegativeBinomial2 && request.Prediction is { } prediction)
            GeeWorkerContract.ValidateRange(prediction);
        return request;
    }

    internal static OutputDocument Compute(BasicRegressionWorkerRequest request)
    {
        var id = request.Kind switch
        {
            BasicRegressionKind.Linear => AnalysisIds.LinearModel,
            BasicRegressionKind.PoissonLog => AnalysisIds.PoissonLog,
            BasicRegressionKind.GaussianIdentity => AnalysisIds.GaussianIdentity,
            BasicRegressionKind.NegativeBinomial2 => AnalysisIds.NegativeBinomial2,
            _ => throw new JsonException()
        };
        try
        {
            var prediction = RegressionWorkerPrediction.Bind(request.Prediction);
            RegressionSpreadsheetAnalysisOptions options;
            if (request.Linear is { } linear)
                options = new LinearModelAnalysisOptions(linear.Alpha, linear.SumOfSquares, linear.Residuals, linear.Covariance)
                    .WithDiagnostics(new(linear.FittedOutput, linear.Plots)).WithPrediction(prediction);
            else if (request.Gaussian is { } gaussian)
                options = new GaussianIdentityAnalysisOptions(gaussian.Alpha, gaussian.Iterations, gaussian.Tolerance,
                    gaussian.Residuals, gaussian.Covariance, gaussian.IterationDetails, gaussian.InitialValues)
                    .WithDiagnostics(new(gaussian.FittedOutput, gaussian.Plots)).WithPrediction(prediction);
            else if (request.NegativeBinomial2 is { } nb2)
                options = new NegativeBinomial2AnalysisOptions(nb2.Alpha, nb2.Iterations, nb2.Tolerance,
                    nb2.Residuals, nb2.Covariance, nb2.IterationDetails, nb2.InitialValues)
                    .WithDiagnostics(new(nb2.FittedOutput, nb2.Plots)).WithPrediction(prediction);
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
            if (request.Kind == BasicRegressionKind.GaussianIdentity)
            {
                var prepared = GaussianIdentityApplicationService.Prepare(request.Source, request.Model, request.Weight, request.Offset);
                return prepared.Success ? OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, prepared.Data, options))
                    : RegressionWorkerPrediction.Faults(id, prepared.Validation);
            }
            if (request.Kind == BasicRegressionKind.NegativeBinomial2)
            {
                var prepared = NegativeBinomial2ApplicationService.Prepare(request.Source, request.Model, request.Weight, request.Offset);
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
