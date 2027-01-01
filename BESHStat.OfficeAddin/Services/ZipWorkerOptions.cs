using System.Text.Json;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core.regression;

namespace BESHStat.OfficeAddin.Services;

internal sealed record ZipWorkerOptions(SpreadsheetModelParseOptions CountDesign, SpreadsheetModelParseOptions? ZeroDesign,
    int CountOffset, double Alpha, int Iterations, int EmIterations, double Tolerance, bool Residuals, bool Covariance,
    bool IterationDetails, double[]? CountStarts, double[]? ZeroStarts, bool FittedOutput, bool Plots)
{
    internal static ZipWorkerOptions Capture(SpreadsheetModelParseOptions count, SpreadsheetModelParseOptions? zero,
        int offset, ZeroInflatedPoissonAnalysisOptions options) =>
        new(count, zero, offset, options.Alpha, options.MaximumIterations, options.EmIterations, options.Epsilon,
            options.Residuals, options.Covariance, options.IterationDetails, options.CountInitialValues?.ToArray(),
            options.ZeroInitialValues?.ToArray(), options.Diagnostics.Fitted, options.Diagnostics.Plots);

    internal void ValidateEnvelope()
    {
        if (CountDesign is null || !ValidDesign(CountDesign) || ZeroDesign is { } zero && !ValidDesign(zero) ||
            CountOffset < -1) throw new JsonException();
    }

    private static bool ValidDesign(SpreadsheetModelParseOptions design) =>
        Enum.IsDefined(design.Header) && Enum.IsDefined(design.Missing);

    internal OutputDocument Compute(SpreadsheetRangeData source, GeeWorkerShape shape, RegressionPredictionRequest? prediction,
        StepwiseOptions? selection = null, Action<int>? progress = null, RegressionGenerationOptions? generation = null)
    {
        var options = new ZeroInflatedPoissonAnalysisOptions(Alpha, Iterations, EmIterations, Tolerance,
            Residuals, Covariance, IterationDetails, CountStarts, ZeroStarts);
        CountDesign.PrepareSelection(selection, generation);
        var execution = options.WithDiagnostics(new(FittedOutput, Plots)).WithPrediction(prediction).WithSelection(selection, progress);
        if (shape == GeeWorkerShape.Range)
        {
            var rangeOptions = ((ZeroInflatedPoissonAnalysisOptions)execution).WithDesigns(CountDesign, ZeroDesign, CountOffset);
            return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(
                AnalysisIds.ZeroInflatedPoisson, source, rangeOptions));
        }
        var prepared = ZeroInflatedPoissonApplicationService.Prepare(source, CountDesign, ZeroDesign, CountOffset);
        return prepared.Success
            ? OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.ZeroInflatedPoisson, prepared.Data, execution))
            : RegressionWorkerPrediction.Faults(AnalysisIds.ZeroInflatedPoisson, prepared.Validation);
    }
}
