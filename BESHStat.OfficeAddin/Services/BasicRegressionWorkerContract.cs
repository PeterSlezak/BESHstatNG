using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core.regression;

namespace BESHStat.OfficeAddin.Services;

internal enum BasicRegressionKind { Linear = 1, PoissonLog = 2, GaussianIdentity = 3, NegativeBinomial2 = 4, BinomialGlm = 5, GammaGlm = 6, ZeroInflatedPoisson = 7 }

internal sealed record BasicRegressionWorkerRequest(int Version, GeeWorkerShape Shape, BasicRegressionKind Kind,
    SpreadsheetRangeData Source, SpreadsheetModelParseOptions? Model, SpreadsheetRangeData? Prediction,
    BasicLinearOptions? Linear, BasicGlmOptions? Count, int Weight, int Offset, BasicGlmOptions? Gaussian = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BasicGlmOptions? NegativeBinomial2 = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BinomialWorkerOptions? Binomial = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] GammaWorkerOptions? Gamma = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] ZipWorkerOptions? Zip = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] StepwiseWorkerOptions? Selection = null);

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record StepwiseWorkerOptions(
    [property: JsonRequired] StepwiseDirection Direction,
    [property: JsonRequired] StepwiseCriterion Criterion,
    [property: JsonRequired] string[] Forced, string[]? Start, double Penalty, double Entry, double Removal,
    [property: JsonRequired] int MaximumSteps, [property: JsonRequired] int FitBudget, bool FullTrace,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool BlockEntry = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] RegressionGenerationWorkerOptions? Generation = null)
{
    internal static StepwiseWorkerOptions? Capture(StepwiseOptions? options, RegressionGenerationOptions? generation = null) => options is null ? null :
        new(options.Direction, options.Criterion, options.Forced.ToArray(), options.Start?.ToArray(), options.Penalty,
            options.Entry, options.Removal, options.MaximumSteps, options.FitBudget, options.FullTrace, options.BlockEntry,
            generation is not { Active: true } ? null : new(generation.Pairs, generation.Triples, generation.Powers,
                generation.Degree, generation.Pool?.ToArray(), generation.RetainedParents.ToArray()));

    internal StepwiseOptions Bind()
    {
        if (Forced is null || InvalidScope(Forced) || Start is not null && InvalidScope(Start))
            throw new JsonException("Invalid stepwise term identities.");
        try { return new(Direction, BlockEntry, Criterion, Forced, Start, Penalty, Entry, Removal, MaximumSteps, FitBudget, FullTrace); }
        catch (ArgumentException ex) { throw new JsonException("Invalid stepwise selection options.", ex); }
    }

    private static bool InvalidScope(string[] ids) => ids.Length > 2048 || ids.Any(id => string.IsNullOrEmpty(id) || id.Length > 2048);
}

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record RegressionGenerationWorkerOptions(bool Pairs, bool Triples, bool Powers, int Degree, string[]? Pool, string[]? RetainedParents)
{
    internal RegressionGenerationOptions Bind()
    {
        if (Triples && !Pairs || !Powers && Degree != 2 || !Pairs && !Powers && RetainedParents is null or { Length: 0 })
            throw new JsonException("Inconsistent candidate generation options.");
        try { return new(Pairs, Triples, Powers, Degree, Pool, RetainedParents); }
        catch (ArgumentException ex) { throw new JsonException("Invalid candidate generation options.", ex); }
    }
}

internal sealed record BasicLinearOptions(double Alpha, LinearModelSumOfSquares SumOfSquares, bool Residuals, bool Covariance,
    bool FittedOutput, bool Plots,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] LinearModelCovariance CoefficientCovariance = LinearModelCovariance.ModelBased,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool OutputObservationWeights = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BasicLinearWeighting? Weighting = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool RetainObservationWeights = false);

internal sealed record BasicLinearWeighting(LinearModelWeightMethod Method, LinearModelWeightScaling Scaling,
    int[] Predictors, bool AuxiliaryIntercept)
{
    internal LinearModelWeightOptions Options() => new(Method, Scaling, Predictors, AuxiliaryIntercept);

    internal static BasicLinearWeighting? Capture(LinearModelWeightOptions options) =>
        options.Method == LinearModelWeightMethod.FromSelection && options.Scaling == LinearModelWeightScaling.MethodDefault &&
            options.Predictors.Count == 0 && options.IncludeAuxiliaryIntercept ? null :
            new(options.Method, options.Scaling, options.Predictors.ToArray(), options.IncludeAuxiliaryIntercept);
}

internal sealed record BasicGlmOptions(double Alpha, int Iterations, double Tolerance, bool Residuals, bool Covariance,
    bool IterationDetails, double[]? InitialValues, bool FittedOutput, bool Plots);

internal sealed record BinomialWorkerOptions(BasicGlmOptions Fit, RegressionLink Link, bool Classification,
    double? Threshold, bool ThresholdTable, bool Calibration, int? CalibrationBins, bool Brier, bool HosmerLemeshow);

internal sealed record GammaWorkerOptions(BasicGlmOptions Fit, RegressionLink Link);

internal static class RegressionWorkerPrediction
{
    internal static RegressionPredictionRequest? Bind(SpreadsheetRangeData? source) =>
        source is null ? null : new RegressionPredictionRequest(source);

    internal static OutputDocument Faults(string id, SpreadsheetValidationReport report) =>
        OutputDocument.FromPreparedAnalysis(new AnalysisResultDocument(id, [], [], null, faults:
            report.Issues.Where(i => i.Severity == SpreadsheetValidationSeverity.Error)
                .Select(i => new AnalysisFault(i.Code, FaultMessage(id, i), i.FieldPath)).Concat(report.RelatedFaults)));

    private static string FaultMessage(string id, SpreadsheetValidationIssue issue)
    {
        if (id != AnalysisIds.NegativeBinomial2 && id != AnalysisIds.BinomialGlm && id != AnalysisIds.GammaGlm && id != AnalysisIds.ZeroInflatedPoisson) return issue.Message;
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
        RegressionSpreadsheetAnalysisOptions options, int weight = -1, int offset = -1) =>
        PrepareRequest(source, model, options, weight, offset).EncodeStandalone();

    internal static WorksheetWorkerRequest PrepareRequest(SpreadsheetRangeData source, SpreadsheetModelParseOptions? model,
        RegressionSpreadsheetAnalysisOptions options, int weight = -1, int offset = -1, bool retainObservationWeights = false)
    {
        GeeWorkerContract.ValidateRange(source);
        var shape = model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared;
        if (options.Selection is not null && model is null) throw new JsonException("Stepwise selection requires prepared model roles.");
        var presentation = options.Diagnostics;
        var prediction = options.Prediction?.CopySource();
        var request = options switch
        {
            LinearModelAnalysisOptions linear => new BasicRegressionWorkerRequest(1, shape, BasicRegressionKind.Linear, source, model,
                prediction, new(linear.Alpha, linear.SumOfSquares, linear.Residuals, linear.Covariance, presentation.Fitted, presentation.Plots,
                    linear.CoefficientCovariance, linear.OutputObservationWeights && !retainObservationWeights,
                    BasicLinearWeighting.Capture(linear.Weighting), retainObservationWeights),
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
            BinomialGlmAnalysisOptions binomial when binomial.Family == RegressionFamily.Binomial &&
                GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.BinomialId, binomial.Link) is null =>
                new BasicRegressionWorkerRequest(1, shape, BasicRegressionKind.BinomialGlm, source, model, prediction,
                    null, null, weight, offset, Binomial: new(
                        new(binomial.Alpha, binomial.MaximumIterations, binomial.Epsilon, binomial.Residuals,
                            binomial.Covariance, binomial.IterationDetails, binomial.InitialValues?.ToArray(),
                            presentation.Fitted, presentation.Plots),
                        binomial.Link, binomial.Classification, binomial.Threshold, binomial.ThresholdTable,
                        binomial.Calibration, binomial.CalibrationBins, binomial.Brier, binomial.HosmerLemeshow)),
            GammaGlmAnalysisOptions gamma when gamma.Family == RegressionFamily.Gamma &&
                GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.GammaId, gamma.Link) is null =>
                new BasicRegressionWorkerRequest(1, shape, BasicRegressionKind.GammaGlm, source, model, prediction,
                    null, null, weight, offset, Gamma: new(
                        new(gamma.Alpha, gamma.MaximumIterations, gamma.Epsilon, gamma.Residuals,
                            gamma.Covariance, gamma.IterationDetails, gamma.InitialValues?.ToArray(),
                            presentation.Fitted, presentation.Plots), gamma.Link)),
            _ => throw new JsonException()
        };
        return WorksheetWorkerRequest.Create("basic-regression", request with {
            Selection = StepwiseWorkerOptions.Capture(options.Selection, model?.GetSelectionGeneration())
        }, Json.BasicRegressionWorkerRequest);
    }

    internal static BasicRegressionWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        return DecodeRequest(JsonSerializer.Deserialize(wire, Json.BasicRegressionWorkerRequest));
    }

    internal static BasicRegressionWorkerRequest DecodeFragments(System.Buffers.ReadOnlySequence<byte> utf8) =>
        DecodeRequest(WorksheetWorkerRequest.Deserialize(utf8, Json.BasicRegressionWorkerRequest));

    private static BasicRegressionWorkerRequest DecodeRequest(BasicRegressionWorkerRequest? request)
    {
        if (request is not { Version: 1, Source: not null }) throw new JsonException();
        request.Selection?.Bind();
        request.Selection?.Generation?.Bind();
        if (request.Selection is not null && request.Kind != BasicRegressionKind.ZeroInflatedPoisson && request.Model is null)
            throw new JsonException("Stepwise selection requires prepared model roles.");
        if (request.Kind == BasicRegressionKind.ZeroInflatedPoisson)
        {
            if (request.Zip is null || request.Model is not null || request.Linear is not null || request.Count is not null ||
                request.Gaussian is not null || request.NegativeBinomial2 is not null ||
                request.Binomial is not null || request.Gamma is not null || request.Weight != -1 || request.Offset != -1 ||
                !Enum.IsDefined(request.Shape)) throw new JsonException();
            request.Zip.ValidateEnvelope();
            GeeWorkerContract.ValidateRange(request.Source);
            if (request.Prediction is { } zipPrediction) GeeWorkerContract.ValidateRange(zipPrediction);
            return request;
        }
        if (request.Zip is not null ||
            request.Shape != (request.Model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared) ||
            (request.Model is null && (request.Weight != -1 || request.Offset != -1)) ||
            (request.Kind != BasicRegressionKind.BinomialGlm && request.Binomial is not null) ||
            (request.Kind != BasicRegressionKind.GammaGlm && request.Gamma is not null) ||
            request.Kind switch
            {
                BasicRegressionKind.Linear => request.Linear is null || request.Count is not null || request.Gaussian is not null ||
                    request.NegativeBinomial2 is not null || request.Offset != -1 ||
                    !Enum.IsDefined(request.Linear.CoefficientCovariance) ||
                    (request.Linear.RetainObservationWeights && (request.Model is null || request.Linear.OutputObservationWeights)) ||
                    request.Linear.Weighting is { } weighting && (weighting.Predictors is null or { Length: > 128 } ||
                        !Enum.IsDefined(weighting.Method) || !Enum.IsDefined(weighting.Scaling)),
                BasicRegressionKind.PoissonLog => request.Count is null || request.Gaussian is not null || request.Linear is not null ||
                    request.NegativeBinomial2 is not null || request.Count.InitialValues is { Length: > 128 },
                BasicRegressionKind.GaussianIdentity => request.Gaussian is null || request.Count is not null || request.Linear is not null ||
                    request.NegativeBinomial2 is not null || request.Gaussian.InitialValues is { Length: > 128 },
                BasicRegressionKind.NegativeBinomial2 => request.NegativeBinomial2 is null || request.Count is not null ||
                    request.Gaussian is not null || request.Linear is not null || request.NegativeBinomial2.InitialValues is { Length: > 16 } ||
                    request.Model is { } model && (!Enum.IsDefined(model.Header) || !Enum.IsDefined(model.Missing)),
                BasicRegressionKind.BinomialGlm => request.Binomial is not { Fit: not null } binomial ||
                    request.Count is not null || request.Gaussian is not null ||
                    request.Linear is not null || request.NegativeBinomial2 is not null ||
                    binomial.Fit.InitialValues is { Length: > 128 } ||
                    request.Model is { } specification && (!Enum.IsDefined(specification.Header) || !Enum.IsDefined(specification.Missing)),
                BasicRegressionKind.GammaGlm => request.Gamma is not { Fit: not null } gamma ||
                    request.Count is not null || request.Gaussian is not null ||
                    request.Linear is not null || request.NegativeBinomial2 is not null ||
                    gamma.Fit.InitialValues is { Length: > 128 } ||
                    request.Model is { } gammaModel && (!Enum.IsDefined(gammaModel.Header) || !Enum.IsDefined(gammaModel.Missing)),
                _ => true
            }) throw new JsonException();
        GeeWorkerContract.ValidateRange(request.Source);
        if (request.Kind is BasicRegressionKind.NegativeBinomial2 or BasicRegressionKind.BinomialGlm or BasicRegressionKind.GammaGlm &&
            request.Prediction is { } prediction)
            GeeWorkerContract.ValidateRange(prediction);
        return request;
    }

    internal static string CaptureZip(SpreadsheetRangeData source, SpreadsheetModelParseOptions countModel,
        SpreadsheetModelParseOptions? zeroModel, ZeroInflatedPoissonAnalysisOptions options, int offset = -1,
        GeeWorkerShape shape = GeeWorkerShape.Prepared) =>
        PrepareRequestZip(source, countModel, zeroModel, options, offset, shape).EncodeStandalone();

    internal static WorksheetWorkerRequest PrepareRequestZip(SpreadsheetRangeData source, SpreadsheetModelParseOptions countModel,
        SpreadsheetModelParseOptions? zeroModel, ZeroInflatedPoissonAnalysisOptions options, int offset = -1,
        GeeWorkerShape shape = GeeWorkerShape.Prepared)
    {
        GeeWorkerContract.ValidateRange(source);
        var prediction = options.Prediction?.CopySource();
        if (prediction is not null) GeeWorkerContract.ValidateRange(prediction);
        var zip = ZipWorkerOptions.Capture(countModel, zeroModel, offset, options);
        zip.ValidateEnvelope();
        if (!Enum.IsDefined(shape)) throw new JsonException();
        var request = new BasicRegressionWorkerRequest(1, shape, BasicRegressionKind.ZeroInflatedPoisson, source, null,
            prediction, null, null, -1, -1, Zip: zip, Selection: StepwiseWorkerOptions.Capture(options.Selection, countModel.GetSelectionGeneration()));
        return WorksheetWorkerRequest.Create("basic-regression", request, Json.BasicRegressionWorkerRequest);
    }

    internal static OutputDocument Compute(BasicRegressionWorkerRequest request, Action<int>? progress = null)
    {
        var id = request.Kind switch
        {
            BasicRegressionKind.Linear => AnalysisIds.LinearModel,
            BasicRegressionKind.PoissonLog => AnalysisIds.PoissonLog,
            BasicRegressionKind.GaussianIdentity => AnalysisIds.GaussianIdentity,
            BasicRegressionKind.NegativeBinomial2 => AnalysisIds.NegativeBinomial2,
            BasicRegressionKind.BinomialGlm => AnalysisIds.BinomialGlm,
            BasicRegressionKind.GammaGlm => AnalysisIds.GammaGlm,
            BasicRegressionKind.ZeroInflatedPoisson => AnalysisIds.ZeroInflatedPoisson,
            _ => throw new JsonException()
        };
        try
        {
            var prediction = RegressionWorkerPrediction.Bind(request.Prediction);
            var selection = request.Selection?.Bind();
            var generation = request.Selection?.Generation?.Bind();
            if (request.Kind == BasicRegressionKind.ZeroInflatedPoisson)
                return request.Zip!.Compute(request.Source, request.Shape, prediction, selection, progress, generation);
            request.Model?.PrepareSelection(selection, generation);
            RegressionSpreadsheetAnalysisOptions options;
            if (request.Linear is { } linear)
                options = new LinearModelAnalysisOptions(linear.Alpha, linear.SumOfSquares, linear.Residuals, linear.Covariance,
                    linear.Weighting?.Options() ?? new LinearModelWeightOptions(), linear.CoefficientCovariance, linear.OutputObservationWeights)
                    .WithDiagnostics(new(linear.FittedOutput, linear.Plots)).WithPrediction(prediction);
            else if (request.Gaussian is { } gaussian)
                options = new GaussianIdentityAnalysisOptions(gaussian.Alpha, gaussian.Iterations, gaussian.Tolerance,
                    gaussian.Residuals, gaussian.Covariance, gaussian.IterationDetails, gaussian.InitialValues)
                    .WithDiagnostics(new(gaussian.FittedOutput, gaussian.Plots)).WithPrediction(prediction);
            else if (request.NegativeBinomial2 is { } nb2)
                options = new NegativeBinomial2AnalysisOptions(nb2.Alpha, nb2.Iterations, nb2.Tolerance,
                    nb2.Residuals, nb2.Covariance, nb2.IterationDetails, nb2.InitialValues)
                    .WithDiagnostics(new(nb2.FittedOutput, nb2.Plots)).WithPrediction(prediction);
            else if (request.Binomial is { } binomial)
            {
                var fit = binomial.Fit;
                options = new BinomialGlmAnalysisOptions(fit.Alpha, fit.Iterations, fit.Tolerance, fit.Residuals,
                    fit.Covariance, fit.IterationDetails, fit.InitialValues, link: binomial.Link,
                    classification: binomial.Classification, threshold: binomial.Threshold,
                    thresholdTable: binomial.ThresholdTable, calibration: binomial.Calibration, calibrationBins: binomial.CalibrationBins,
                    brier: binomial.Brier, hosmerLemeshow: binomial.HosmerLemeshow)
                    .WithDiagnostics(new(fit.FittedOutput, fit.Plots)).WithPrediction(prediction);
            }
            else if (request.Gamma is { } gamma)
            {
                var fit = gamma.Fit;
                options = new GammaGlmAnalysisOptions(fit.Alpha, fit.Iterations, fit.Tolerance, fit.Residuals,
                    fit.Covariance, fit.IterationDetails, fit.InitialValues, link: gamma.Link)
                    .WithDiagnostics(new(fit.FittedOutput, fit.Plots)).WithPrediction(prediction);
            }
            else
            {
                var count = request.Count!;
                options = new PoissonLogAnalysisOptions(count.Alpha, count.Iterations, count.Tolerance,
                    count.Residuals, count.Covariance, count.IterationDetails, count.InitialValues)
                    .WithDiagnostics(new(count.FittedOutput, count.Plots)).WithPrediction(prediction);
            }
            if (request.Model is null)
                return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, request.Source, options));
            options = options.WithSelection(selection, progress);
            if (request.Kind == BasicRegressionKind.Linear)
            {
                var prepared = LinearModelApplicationService.Prepare(request.Source, request.Model, request.Weight, ((LinearModelAnalysisOptions)options).Weighting);
                if (!prepared.Success) return RegressionWorkerPrediction.Faults(id, prepared.Validation);
                var result = SharedAnalysisApplicationService.RunDocument(id, prepared.Data, options);
                var output = OutputDocument.FromPreparedAnalysis(result);
                LinearModelAnalysisResult? fit = null;
                if (request.Linear!.RetainObservationWeights && result.TypedDetail is { } detail &&
                    detail.TryGet(ref fit) && fit is not null)
                    return new OutputDocument(output.Artifacts.Append(LinearModelObservationReceipt.Create(fit.ObservationWeights)));
                return output;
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
            if (request.Kind == BasicRegressionKind.BinomialGlm)
            {
                var prepared = BinomialGlmApplicationService.Prepare(request.Source, request.Model, request.Weight, request.Offset);
                return prepared.Success ? OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, prepared.Data, options))
                    : RegressionWorkerPrediction.Faults(id, prepared.Validation);
            }
            if (request.Kind == BasicRegressionKind.GammaGlm)
            {
                var prepared = GammaGlmApplicationService.Prepare(request.Source, request.Model, request.Weight, request.Offset);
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
