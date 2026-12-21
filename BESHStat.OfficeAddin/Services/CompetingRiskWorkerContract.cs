using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record CompetingRiskMapEntry(SpreadsheetCellValue Code, string Label, bool Censor, bool Selected);
internal sealed record CompetingRiskReference(int Column, SpreadsheetCellValue Level);
internal sealed record CompetingRiskConfiguration(int Time, int Status, int Subject, int Group, SpreadsheetHeaderMode Header,
    SpreadsheetIncompleteObservationPolicy Missing, string Unit, CompetingRiskMapEntry[] Map, int[] Predictors,
    int[] Factors, CompetingRiskReference[] References, double[]? Horizons)
{
    internal CompetingRiskWorksheetOptions Bind(bool fineGray, SpreadsheetRangeData? profiles)
    {
        var censor = Map.Where(entry => entry.Censor).ToArray();
        if (censor.Length != 1 || censor[0].Selected) throw new ArgumentException("Confirm exactly one censor code.");
        var statusMap = new CompetingRiskStatusMap(new(censor[0].Code, censor[0].Label),
            Map.Where(entry => !entry.Censor).Select(entry => new CompetingRiskStatusDefinition(entry.Code, entry.Label)));
        var first = new CompetingRiskAnalysisOptions(statusMap, Time, Status, Subject, Group, Header, Missing, timeUnit: Unit);
        var selected = Map.Where(entry => entry.Selected).Select(entry => entry.Code).ToArray();
        if (fineGray ? selected.Length != 1 : selected.Length < 1)
            throw new ArgumentException(fineGray ? "Confirm one target cause." : "Select one or more cause columns to show.");
        if (!fineGray)
        {
            if (Predictors.Length != 0 || Factors.Length != 0 || References.Length != 0 || profiles is not null || Horizons is not null)
                throw new ArgumentException("Remove regression inputs from the Aalen–Johansen request.");
            return new(first, selected);
        }
        if (profiles is null && Horizons is not null) throw new ArgumentException("Select a profile range before entering prediction times.");
        return new CompetingRiskWorksheetOptions(new FineGrayInputOptions(first, selected[0], Predictors, Factors,
            References.ToDictionary(reference => reference.Column, reference => reference.Level)),
            CompetingRiskWorksheetWorkflow.Prediction(profiles, Horizons));
    }
}

internal sealed record CompetingRiskWorkerRequest(int Version, string Method, string RunId, SpreadsheetRangeData Source,
    CompetingRiskConfiguration Configuration, SpreadsheetRangeData? Profiles, string? TrainingOwner = null);

internal sealed class FineGrayProjectionCache
{
    internal FineGrayFittedModel? Model { get; private set; }
    private string? trainingKey;

    internal FineGrayFittedModel? Find(string key) => key == trainingKey ? Model : null;
    internal void Remember(string key, FineGrayFittedModel model)
    {
        trainingKey = key;
        Model = model;
    }
}

internal static class CompetingRiskWorkerContract
{
    private const string ReceiptId = "competing-risk-request-receipt";
    private static readonly CompetingRiskWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static string Capture(CompetingRiskWorkerRequest request)
    {
        Validate(request);
        var wire = JsonSerializer.Serialize(request, Json.CompetingRiskWorkerRequest);
        GeeWorkerContract.CheckLength(wire);
        return wire;
    }

    internal static CompetingRiskWorkerRequest Decode(string wire)
    {
        GeeWorkerContract.CheckLength(wire);
        var request = JsonSerializer.Deserialize(wire, Json.CompetingRiskWorkerRequest) ?? throw new JsonException();
        Validate(request);
        return request;
    }

    private static void Validate(CompetingRiskWorkerRequest request)
    {
        if (request.Version != GeeWorkerContract.Version || request.Method is not (AnalysisIds.AalenJohansen or AnalysisIds.FineGray) ||
            request.RunId is null || !Guid.TryParseExact(request.RunId, "N", out _) ||
            request.TrainingOwner is { } owner && !Guid.TryParseExact(owner, "N", out _) ||
            request.Configuration is not { Map.Length: >= 2 and <= 250, Predictors.Length: <= 32, Factors.Length: <= 32,
                References.Length: <= 32, Unit.Length: > 0 and <= 64 } config ||
            config.Header is not (SpreadsheetHeaderMode.None or SpreadsheetHeaderMode.Required) ||
            config.Missing is not (SpreadsheetIncompleteObservationPolicy.Skip or SpreadsheetIncompleteObservationPolicy.Reject) ||
            config.Horizons is { Length: < 1 or > 20000 } || config.Horizons?.Any(t => !double.IsFinite(t) || t < 0) == true)
            throw new JsonException("Invalid competing-risk request.");
        GeeWorkerContract.ValidateRange(request.Source);
        CheckCells(request.Source, 100000);
        if (request.Profiles is { } profiles)
        {
            GeeWorkerContract.ValidateRange(profiles);
            CheckCells(profiles, 8705);
            if (profiles.RowCount is < 2 or > 513 || profiles.WorkbookId != request.Source.WorkbookId)
                throw new JsonException("Prediction profiles must be captured in the training workbook.");
        }
        var columns = request.Source.ColumnCount;
        if (config.Time < 0 || config.Status < 0 || config.Subject < -1 || config.Group < -1 ||
            new[] { config.Time, config.Status, config.Subject, config.Group }.Concat(config.Predictors).Any(i => i >= columns) ||
            config.Predictors.Any(i => i < 0) ||
            config.Map.Any(entry => entry is null || entry.Code is null || entry.Label is not { Length: > 0 and <= 128 }) ||
            config.References.Any(entry => entry is null || entry.Level is null))
            throw new JsonException("Invalid input role or status dictionary.");
    }

    private static void CheckCells(SpreadsheetRangeData range, int budget)
    {
        if ((long)range.RowCount * range.ColumnCount > budget ||
            range.Rows.SelectMany(row => row).Any(cell => cell is null || !Enum.IsDefined(cell.Kind) ||
                cell.TextValue?.Length > 16384 || cell.NumberFormat?.Length > 1024 || cell.NativeErrorCode?.Length > 256))
            throw new JsonException("Invalid or oversized competing-risk worksheet cells.");
    }

    internal static OutputDocument Compute(CompetingRiskWorkerRequest request, CancellationToken cancellation = default,
        FineGrayProjectionCache? cache = null, Action<bool>? started = null)
    {
        OutputDocument output;
        try
        {
            var options = request.Configuration.Bind(request.Method == AnalysisIds.FineGray, request.Profiles);
            if (request.Method == AnalysisIds.FineGray && cache is not null && request.TrainingOwner is not null)
            {
                var key = TrainingKey(request);
                var model = cache.Find(key);
                if (model is null)
                {
                    var parsed = FineGrayPreparation.Prepare(request.Source, options.Model, cancellation: cancellation);
                    if (!parsed.Success) throw new SpreadsheetInputValidationException(parsed.Validation);
                    started?.Invoke(false);
                    model = FineGrayApplicationService.Fit(parsed.Data, cancellation: cancellation);
                    if (model.Fit.Status == BESHStatNG.Core.survival.FineGrayFitStatus.Completed)
                        cache.Remember(key, model);
                }
                else started?.Invoke(true);
                output = FineGrayApplicationService.Project(model, options.Prediction, cancellation).Output;
            }
            else
            {
                started?.Invoke(false);
                var input = new SpreadsheetRangeSetData { Ranges = [request.Source] };
                output = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(request.Method, input, options, cancellation));
            }
        }
        catch (SpreadsheetInputValidationException ex)
        {
            output = RegressionWorkerPrediction.Faults(request.Method, ex.Report);
        }
        catch (ArgumentException ex)
        {
            output = new([new OutputDiagnosticArtifact("competing-risk-input-refused", OutputDiagnosticSeverity.Fault,
                "competing-risk.input", ex.Message, "options")]);
        }
        var receipt = new OutputDiagnosticArtifact(ReceiptId, OutputDiagnosticSeverity.Warning, request.Method, request.RunId, "execution");
        return new(output.Artifacts.Append(receipt));
    }

    private static string TrainingKey(CompetingRiskWorkerRequest request)
    {
        var source = request.Source;
        var training = new SpreadsheetRangeData
        {
            WorksheetId = source.WorksheetId, WorksheetName = source.WorksheetName, Address = source.Address,
            AddressDialect = source.AddressDialect, WorkbookId = source.WorkbookId, WorkbookName = source.WorkbookName,
            DateSystem = source.DateSystem, DateSerialOrigin = source.DateSerialOrigin, StartRow = source.StartRow,
            StartColumn = source.StartColumn, Rows = source.Rows, RowCount = source.RowCount, ColumnCount = source.ColumnCount
        };
        return JsonSerializer.Serialize(request with
        {
            Source = training, RunId = "", Profiles = null,
            Configuration = request.Configuration with { Horizons = null }
        }, Json.CompetingRiskWorkerRequest);
    }

    internal static OutputDocument ReadCompleted(OutputDocument document, string method, string runId, bool profiles = false)
    {
        if (document.Artifacts.SingleOrDefault(a => a.Id == ReceiptId) is not OutputDiagnosticArtifact receipt ||
            receipt.Code != method || receipt.Message != runId)
            throw new FormatException("Competing-risk response belongs to a different run.");
        var output = document.Artifacts.Where(a => a.Id != ReceiptId).ToArray();
        var tables = output.OfType<OutputTableArtifact>().Select(table => table.Id).ToArray();
        var failed = output.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault);
        var fineGray = method == AnalysisIds.FineGray;
        var ordered = fineGray
            ? new[] { "fine-gray-summary", "fine-gray-statuses", "fine-gray-censoring-groups", "fine-gray-factor-levels",
                "fine-gray-coefficients", "fine-gray-baseline", "fine-gray-predictions", "fine-gray-exclusions" }
            : new[] { "competing-risk-summary", "competing-risk-statuses", "competing-risk-groups", "competing-risk-incidence",
                "competing-risk-exclusions" };
        var optional = fineGray
            ? new[] { "fine-gray-factor-levels", "fine-gray-exclusions" }
            : new[] { "competing-risk-exclusions" };
        var expected = ordered.Where(id => (!optional.Contains(id) || tables.Contains(id)) &&
            (id != "fine-gray-predictions" || profiles));
        if (output.Any(a => a is not (OutputDiagnosticArtifact or OutputTableArtifact)) ||
            output.OfType<OutputTableArtifact>().Any(table => table.Model.PvalueColumns.Count != 0 || table.Model.PvalueCells.Count != 0) ||
            (failed ? tables.Length != 0 : !tables.SequenceEqual(expected, StringComparer.Ordinal)))
            throw new FormatException("Unexpected competing-risk result artifacts.");
        return new(output);
    }
}

[JsonSerializable(typeof(CompetingRiskWorkerRequest))]
internal partial class CompetingRiskWorkerJson : JsonSerializerContext;
