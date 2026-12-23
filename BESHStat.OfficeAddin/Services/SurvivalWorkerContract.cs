using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record SurvivalWorkerRequest(int Version, GeeWorkerShape Shape, string AnalysisId,
    SpreadsheetRangeSetData Source, SurvivalWorkerRoles Roles, SpreadsheetHeaderMode Header,
    SpreadsheetIncompleteObservationPolicy Missing, SurvivalWorkerOptions Options);

internal sealed record SurvivalWorkerRoles(int Time, int Status, int Group, int Stratum)
{
    internal static SurvivalWorkerRoles Capture(SurvivalRoleColumns roles) =>
        new(roles.Time, roles.Status, roles.Group, roles.Stratum);

    internal SurvivalRoleColumns Bind() => new(Time, Status, Group, Stratum);
}

internal sealed record SurvivalWorkerOptions(double Alpha, SurvivalWeight Weight, bool MedianConfidenceInterval,
    bool DetailedTable, bool EqualityOfMedians, bool FixedTimeComparison, bool PlotConfidenceIntervals,
    bool ShowLegend, bool DisplayTitle, string Title, string XUnits)
{
    internal static SurvivalWorkerOptions Capture(SurvivalOptions options) =>
        new(options.Alpha, options.Weight, options.MedianConfidenceInterval, options.DetailedTable,
            options.EqualityOfMedians, options.FixedTimeComparison, options.PlotConfidenceIntervals,
            options.ShowLegend, options.DisplayTitle, options.Title ?? "", options.XUnits ?? "");

    internal SurvivalOptions Bind() => new()
    {
        Alpha = Alpha, Weight = Weight, MedianConfidenceInterval = MedianConfidenceInterval,
        DetailedTable = DetailedTable, EqualityOfMedians = EqualityOfMedians,
        FixedTimeComparison = FixedTimeComparison, PlotConfidenceIntervals = PlotConfidenceIntervals,
        ShowLegend = ShowLegend, DisplayTitle = DisplayTitle, Title = Title, XUnits = XUnits
    };
}

internal static class SurvivalWorkerContract
{
    private static readonly SurvivalWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static string Capture(string id, SpreadsheetRangeData source, SurvivalAnalysisOptions options, int shape = 1) =>
        Capture(id, new SpreadsheetRangeSetData { Ranges = [source] }, options, shape);

    internal static string Capture(string id, SpreadsheetRangeSetData source, SurvivalAnalysisOptions options, int shape = 1) =>
        PrepareRequest(id, source, options, shape).EncodeStandalone();

    internal static WorksheetWorkerRequest PrepareRequest(string id, SpreadsheetRangeSetData source, SurvivalAnalysisOptions options, int shape = 1)
    {
        var request = new SurvivalWorkerRequest(GeeWorkerContract.Version, (GeeWorkerShape)shape, id, source,
            SurvivalWorkerRoles.Capture(options.Roles), options.Header, options.Missing,
            SurvivalWorkerOptions.Capture(options.Options));
        if (options.Mode != Mode(id)) throw new JsonException();
        Validate(request);
        return WorksheetWorkerRequest.Create("survival", request, Json.SurvivalWorkerRequest);
    }

    internal static SurvivalWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        return DecodeRequest(JsonSerializer.Deserialize(wire, Json.SurvivalWorkerRequest));
    }

    internal static SurvivalWorkerRequest DecodeFragments(System.Buffers.ReadOnlySequence<byte> utf8) =>
        DecodeRequest(WorksheetWorkerRequest.Deserialize(utf8, Json.SurvivalWorkerRequest));

    private static SurvivalWorkerRequest DecodeRequest(SurvivalWorkerRequest? request)
    {
        if (request is null) throw new JsonException();
        Validate(request);
        return request;
    }

    private static void Validate(SurvivalWorkerRequest request)
    {
        if (request is not { Version: GeeWorkerContract.Version, Source.Ranges.Count: >= 1 and <= 4,
            Roles: not null, Options: not null, Shape: GeeWorkerShape.Range or GeeWorkerShape.Prepared } ||
            !Enum.IsDefined(request.Header) || !Enum.IsDefined(request.Missing) ||
            !Enum.IsDefined(request.Options.Weight) || request.Options.Title is not { Length: <= 256 } ||
            request.Options.XUnits is not { Length: <= 80 })
            throw new JsonException();

        _ = Mode(request.AnalysisId);
        foreach (var range in request.Source.Ranges)
            GeeWorkerContract.ValidateRange(range);
    }

    private static SurvivalAnalysisMode Mode(string id) => id switch
    {
        AnalysisIds.KaplanMeier => SurvivalAnalysisMode.KaplanMeier,
        AnalysisIds.SurvivalLogRank => SurvivalAnalysisMode.LogRank,
        _ => throw new JsonException()
    };

    internal static OutputDocument Compute(SurvivalWorkerRequest request, Action? fitEntered = null,
        CancellationToken cancellation = default)
    {
        var options = new SurvivalAnalysisOptions(Mode(request.AnalysisId), request.Roles.Bind(), request.Header,
            request.Missing, request.Options.Bind());
        var prepared = SurvivalApplicationService.Prepare(request.Source, options, cancellation);
        if (!prepared.Success)
        {
            var faults = prepared.Validation.Issues.Where(i => i.Severity == SpreadsheetValidationSeverity.Error)
                .Select(i => new AnalysisFault(i.Code, i.WorksheetRow > 0
                    ? FormattableString.Invariant($"{i.Message} Worksheet row {i.WorksheetRow}.")
                    : i.Message, i.FieldPath));
            return OutputDocument.FromPreparedAnalysis(new AnalysisResultDocument(request.AnalysisId, [], [], null, faults: faults));
        }

        cancellation.ThrowIfCancellationRequested();
        fitEntered?.Invoke();
        var input = request.Shape == GeeWorkerShape.Prepared ? (SpreadsheetAnalysisInput)prepared.Data : request.Source;
        return OutputDocument.FromPreparedAnalysis(
            SharedAnalysisApplicationService.RunDocument(request.AnalysisId, input, options, cancellation));
    }
}

[JsonSerializable(typeof(SurvivalWorkerRequest))]
internal partial class SurvivalWorkerJson : JsonSerializerContext;
