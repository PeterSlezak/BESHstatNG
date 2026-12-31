using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record ManovaWorkerOptions(int FactorA, int[] Responses, int FactorB, ManovaDesign Design, bool Repeated,
    bool HasHeadings, bool SkipIncomplete, int RowLabel, ManovaSumsOfSquares SS, double Alpha, ManovaCriterion Primary,
    ManovaAdjustment Adjustment, ManovaOutput Output, string ContrastText, string Culture, string? PlotEffect, int PlotX, int PlotY, int DiagnosticX = 0, int DiagnosticY = 1)
{
    internal ManovaOptions ToOptions() => new(FactorA, Responses, FactorB, Design, Repeated, HasHeadings, SkipIncomplete,
        RowLabel, SS, Alpha, Primary, Adjustment, Output, ContrastText, Culture, PlotEffect ?? "A", PlotX, PlotY, DiagnosticX, DiagnosticY);
}

internal sealed record ManovaWorkerRequest(int Version, SpreadsheetRangeData? Source, ManovaWorkerOptions Options,
    bool ValidateOnly, string FitIdentity);

internal static class ManovaWorkerContract
{
    internal const string Workflow = "manova";
    private static readonly ManovaWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    internal static WorksheetWorkerRequest Prepare(SpreadsheetRangeData? source, ManovaOptions options, bool validateOnly, string fitIdentity)
    {
        var request = new ManovaWorkerRequest(1, source, new(options.FactorA, options.Responses.ToArray(), options.FactorB,
            options.Design, options.Repeated, options.HasHeadings, options.SkipIncomplete, options.RowLabel, options.SS,
            options.Alpha, options.Primary, options.Adjustment, options.Output, options.ContrastText, options.Culture,
            options.PlotEffect, options.PlotX, options.PlotY, options.DiagnosticX, options.DiagnosticY), validateOnly, fitIdentity);
        return WorksheetWorkerRequest.Create(Workflow, Validate(request), Json.ManovaWorkerRequest);
    }

    internal static ManovaWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.ManovaWorkerRequest));

    private static ManovaWorkerRequest Validate(ManovaWorkerRequest? request)
    {
        if (request is not { Version: 1, Options: { Responses: not null, ContrastText: not null } options } ||
            (request.ValidateOnly && request.Source is null) || !Guid.TryParseExact(request.FitIdentity, "N", out _) ||
            options.Responses.Length > SpreadsheetRangeAddress.ExcelMaxColumns ||
            options.Culture is not { Length: > 0 and <= 85 } || options.PlotEffect is { Length: > 30 } || !double.IsFinite(options.Alpha))
            throw new JsonException("Invalid MANOVA worksheet request.");
        if (request.Source is not null) GeeWorkerContract.ValidateRange(request.Source);
        return request;
    }

    internal static OutputDocument Rejected(SpreadsheetValidationReport report) =>
        new(report.Issues.Select((issue, index) => new OutputDiagnosticArtifact($"manova-fault-{index}",
            issue.Severity == SpreadsheetValidationSeverity.Error ? OutputDiagnosticSeverity.Fault : OutputDiagnosticSeverity.Warning,
            issue.Code, issue.Message + (issue.WorksheetRow > 0 ? $" · {issue.WorksheetRow}" : ""), issue.FieldPath)));

    internal static OutputDocument Stale() => new([new OutputDiagnosticArtifact("manova-stale", OutputDiagnosticSeverity.Fault,
        "manova.stale", "The retained MANOVA fit is unavailable. Run the model again.", "input")]);
}

internal sealed class ManovaWorkerSession
{
    private string? identity;
    private ManovaResult? retained;

    internal OutputDocument Run(ManovaWorkerRequest request) =>
        Run(request.Source, request.Options.ToOptions(), request.ValidateOnly, request.FitIdentity);

    internal OutputDocument Run(SpreadsheetRangeData? source, ManovaOptions options, bool validateOnly, string fitIdentity,
        CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        if (source is null)
        {
            if (retained is null || identity != fitIdentity) return ManovaWorkerContract.Stale();
            try { return ManovaApplicationService.Project(retained, options, token); }
            catch (SpreadsheetInputValidationException ex) { return ManovaWorkerContract.Rejected(ex.Report); }
            catch (ArgumentException) { return ManovaWorkerContract.Stale(); }
        }
        var result = ManovaApplicationService.Evaluate(source, options, validateOnly, token);
        if (!validateOnly)
        {
            retained = result.Fit is null ? null : result;
            identity = retained is null ? null : fitIdentity;
        }
        return result.Output ?? ManovaWorkerContract.Rejected(result.Validation);
    }
}

[JsonSerializable(typeof(ManovaWorkerRequest))]
internal sealed partial class ManovaWorkerJson : JsonSerializerContext;
