using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record AncovaWorkerOptions(int Response, int FactorA, int[] Covariates, int FactorB,
    AncovaDesign Design, bool Heterogeneous, bool HasHeadings, bool SkipIncomplete, double?[] Reference, int RowLabel,
    double Alpha, LinearModelSumOfSquares SS, AncovaAdjustment Adjustment, AncovaOutput Output,
    string NumericCulture, int PlotCovariate, string? ReportCulture);

internal sealed record AncovaWorkerRequest(int Version, SpreadsheetRangeData Source, AncovaWorkerOptions Options, bool ValidateOnly);

internal static class AncovaWorkerContract
{
    internal const string Workflow = "ancova";
    private static readonly AncovaWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    internal static WorksheetWorkerRequest Prepare(SpreadsheetRangeData source, AncovaOptions options, bool validateOnly)
    {
        var request = new AncovaWorkerRequest(1, source, new(options.Response, options.FactorA, options.Covariates.ToArray(),
            options.FactorB, options.Design, options.Heterogeneous, options.HasHeadings, options.SkipIncomplete,
            options.Reference.ToArray(), options.RowLabel, options.Alpha, options.SS, options.Adjustment, options.Output,
            options.NumericCulture, options.PlotCovariate, options.ReportCulture), validateOnly);
        return WorksheetWorkerRequest.Create(Workflow, Validate(request), Json.AncovaWorkerRequest);
    }

    internal static AncovaWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.AncovaWorkerRequest));

    private static AncovaWorkerRequest Validate(AncovaWorkerRequest? request)
    {
        if (request is not { Version: 1, Source: not null, Options: { Covariates: not null, Reference: not null } options } ||
            options.Reference.Length != options.Covariates.Length || options.NumericCulture is not { Length: > 0 and <= 85 } ||
            options.ReportCulture is { Length: > 85 })
            throw new JsonException("Invalid ANCOVA worksheet request.");
        GeeWorkerContract.ValidateRange(request.Source);
        return request;
    }

    internal static OutputDocument Compute(AncovaWorkerRequest request) =>
        Run(request.Source, new(request.Options.Response, request.Options.FactorA, request.Options.Covariates,
            request.Options.FactorB, request.Options.Design, request.Options.Heterogeneous, request.Options.HasHeadings,
            request.Options.SkipIncomplete, request.Options.Reference, request.Options.RowLabel, request.Options.Alpha,
            request.Options.SS, request.Options.Adjustment, request.Options.Output, request.Options.NumericCulture,
            request.Options.PlotCovariate, request.Options.ReportCulture ?? "en-US"), request.ValidateOnly, CancellationToken.None);

    internal static OutputDocument Run(SpreadsheetRangeData source, AncovaOptions options, bool validateOnly, CancellationToken token)
    {
        var result = AncovaApplicationService.Evaluate(source, options, validateOnly, token);
        return result.Output ?? new OutputDocument(AncovaApplicationService.Faults(result.Validation, options.ReportCulture)
            .Select((issue, index) => new OutputDiagnosticArtifact($"ancova-fault-{index}", OutputDiagnosticSeverity.Fault,
                issue.Code, issue.Message, issue.FieldPath)));
    }
}

[JsonSerializable(typeof(AncovaWorkerRequest))]
internal sealed partial class AncovaWorkerJson : JsonSerializerContext;
