using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record PsmWorkerRequest(int Version, SpreadsheetRangeData Source, PsmAnalysisOptions Options, bool ValidateOnly);

internal static class PsmWorkerContract
{
    internal const string Workflow = "psm";
    private const string AnalysisId = "causal.propensity-score-matching";
    private static readonly PsmWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    internal static WorksheetWorkerRequest Prepare(SpreadsheetRangeData source, PsmAnalysisOptions options, bool validateOnly = false) =>
        WorksheetWorkerRequest.Create(Workflow, Validate(new(1, source, options, validateOnly)), Json.PsmWorkerRequest);

    internal static PsmWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.PsmWorkerRequest));

    private static PsmWorkerRequest Validate(PsmWorkerRequest? request)
    {
        if (request is not { Version: 1, Source: not null, Options: { Culture: "en" or "sk" } options } ||
            options.Covariates?.Length > 16_384 || options.CategoricalCovariates?.Length > 16_384 ||
            options.ExactColumns?.Length > 16_384 || options.TreatedText is { Length: > 32_767 } ||
            options.AdditionalTerms?.Length > PsmOptionDraft.MaximumTerms ||
            options.AdditionalTerms?.Any(term => term is null || term.Columns?.Length > 4) == true ||
            options.CategoryReferences?.Length > 16_384 ||
            options.CategoryReferences?.Any(reference => reference is null || reference.Level is { Length: > 32_767 }) == true)
            throw new JsonException("Invalid propensity score matching request.");
        GeeWorkerContract.ValidateRange(request.Source);
        return request;
    }

    internal static OutputDocument Compute(PsmWorkerRequest request, CancellationToken token = default,
        Action<int>? progress = null)
    {
        try
        {
            if (request.ValidateOnly)
                return Diagnostics(PsmApplicationService.Validate(request.Source, request.Options, token), request.Options.Culture);
            return OutputDocument.FromPreparedAnalysis(
                SharedAnalysisApplicationService.RunDocument(AnalysisId, request.Source, request.Options, token, progress));
        }
        catch (SpreadsheetInputValidationException ex)
        {
            return Diagnostics(ex.Report, request.Options.Culture);
        }
    }

    private static OutputDocument Diagnostics(SpreadsheetValidationReport report, string culture) =>
        new(report.Issues.Select((issue, index) =>
                new OutputDiagnosticArtifact($"psm-diagnostic-{index}", issue.Severity == SpreadsheetValidationSeverity.Error
                    ? OutputDiagnosticSeverity.Fault : OutputDiagnosticSeverity.Warning, issue.Code,
                    issue.WorksheetRow > 0
                        ? $"{issue.Message} {(culture == "sk" ? "Riadok / stĺpec" : "Row / column")} {issue.WorksheetRow}/{issue.WorksheetColumn}."
                        : issue.Message, issue.FieldPath)));
}

[JsonSerializable(typeof(PsmWorkerRequest))]
internal sealed partial class PsmWorkerJson : JsonSerializerContext;
