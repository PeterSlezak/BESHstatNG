using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record SpcWorkerRequest(int Version, string Method, SpreadsheetRangeData Source, SpcWorksheetOptions Options, bool ValidateOnly);

internal static class SpcWorkerContract
{
    internal const string Workflow = "spc";
    private static readonly SpcWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    internal static WorksheetWorkerRequest Prepare(string method, SpreadsheetRangeData input, SpcWorksheetOptions options, bool validateOnly = false) =>
        WorksheetWorkerRequest.Create(Workflow, Validate(new(1, method, input, options, validateOnly)), Json.SpcWorkerRequest);

    internal static SpcWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.SpcWorkerRequest));

    internal static OutputDocument Compute(SpcWorkerRequest request, CancellationToken token = default)
    {
        var (unusedVersion, method, source, options, validateOnly) = request;
        if (validateOnly && SpcWorksheetApplicationService.IsMultivariate(options.Chart) == (method == AnalysisIds.MultivariateControlCharts))
            return ValidationDocument(SpcWorksheetApplicationService.Validate(source, options, token));
        return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(method, source, options, token));
    }

    internal static OutputDocument ValidationDocument(SpreadsheetValidationReport report) => new(report.Issues.Select((issue, index) =>
        new OutputDiagnosticArtifact($"spc-validation-{index + 1}",
            issue.Severity == SpreadsheetValidationSeverity.Error ? OutputDiagnosticSeverity.Fault : OutputDiagnosticSeverity.Warning,
            issue.Code, issue.Message, issue.FieldPath)));

    private static SpcWorkerRequest Validate(SpcWorkerRequest? request)
    {
        if (request is not { Version: 1, Source: not null, Options: not null } ||
            request.Method is not (AnalysisIds.ControlCharts or AnalysisIds.MultivariateControlCharts))
            throw new JsonException("Invalid control chart worksheet request.");
        GeeWorkerContract.ValidateRange(request.Source);
        return request;
    }
}

[JsonSerializable(typeof(SpcWorkerRequest))]
internal sealed partial class SpcWorkerJson : JsonSerializerContext;
