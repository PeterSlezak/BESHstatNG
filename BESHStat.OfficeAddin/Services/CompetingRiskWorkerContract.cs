using System.Buffers;
using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core.survival;
using BESHStatNG.Core;

namespace BESHStat.OfficeAddin.Services;

internal sealed record CompetingRiskMapEntry(SpreadsheetCellValue Code, string Label, bool Censor, bool Selected);
internal sealed record CompetingRiskReference(int Column, SpreadsheetCellValue Level);
internal sealed record CompetingRiskConfiguration(int Time, int Status, int Subject, int Group, SpreadsheetHeaderMode Header,
    SpreadsheetIncompleteObservationPolicy Missing, string Unit, CompetingRiskMapEntry[] Map, int[] Predictors,
    int[] Factors, CompetingRiskReference[] References, double[]? Horizons, bool Gray = false,
    int ComparisonGroup = -1, double ConfidenceLevel = 0.95,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool ObservedCif = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool PredictedCif = false)
{
    internal CompetingRiskWorksheetOptions Bind(bool fineGray, SpreadsheetRangeData? profiles, SpreadsheetRangeData? source = null)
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
            if (Predictors.Length != 0 || Factors.Length != 0 || References.Length != 0 || profiles is not null || Horizons is not null ||
                ComparisonGroup != -1 || PredictedCif)
                throw new ArgumentException("Remove regression inputs from the Aalen–Johansen request.");
            return new(first, selected, Gray);
        }
        if (profiles is null && Horizons is not null) throw new ArgumentException("Select a profile range before entering prediction times.");
        if (profiles is null && PredictedCif) throw new ArgumentException("Select a profile range for the predicted CIF chart.");
        if ((Gray && ComparisonGroup < 0) || ((Gray || ObservedCif) && ComparisonGroup >= 0 &&
            (source is null || ComparisonGroup == Time || ComparisonGroup == Status || ComparisonGroup == Subject)))
            throw new ArgumentException("Select a comparison group column distinct from follow-up time, status and subject ID.");
        return new CompetingRiskWorksheetOptions(new FineGrayInputOptions(first, selected[0], Predictors, Factors,
            References.ToDictionary(reference => reference.Column, reference => reference.Level)),
            CompetingRiskWorksheetWorkflow.Prediction(profiles, Horizons, allowRepeatedLabels: true), ConfidenceLevel,
            (Gray || ObservedCif) && ComparisonGroup >= 0 ? new FineGrayComparisonColumn(source, ComparisonGroup) : null, Gray);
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
    private const string ReceiptId = "competing-risk-request-receipt-v2";
    private const string AalenJohansenChart = "aalen-johansen-cif";
    private const string FineGrayObservedChart = "fine-gray-observed-cif";
    private const string FineGrayPredictedChart = "fine-gray-predicted-cif";
    private static readonly CompetingRiskWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());
    internal static readonly InputSizeLimits InputLimits = new(maxRangeCells: WorkbookAdapter.MaximumInteractiveSnapshotCells,
        maxTotalCells: WorkbookAdapter.MaximumInteractiveSnapshotCells,
        maxEstimatedBytes: WorkbookAdapter.SnapshotBytes, estimatedBytesPerCell: WorkbookAdapter.SnapshotCellBytes);

    internal static OutputDocument ReadResultPages(string[] pages)
        => CompetingRiskResultPages.Read(pages, ReceiptId);

    internal static Task<OutputDocument> ReadResultPagesAsync(int count, Func<int, ValueTask<string>> take,
        string? operation = null, Action? verifiedProgress = null)
        => CompetingRiskResultPages.ReadAsync(count, take, ReceiptId, operation, verifiedProgress);

    internal static void SendResultPages(OutputDocument output, Action<int, int, string> publish)
        => CompetingRiskResultPages.Send(output, ReceiptId, publish);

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

    internal static CompetingRiskWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8)
    {
        var reader = new Utf8JsonReader(utf8, new JsonReaderOptions { MaxDepth = 16 });
        var request = JsonSerializer.Deserialize(ref reader, Json.CompetingRiskWorkerRequest) ?? throw new JsonException();
        if (reader.Read()) throw new JsonException();
        Validate(request);
        return request;
    }

    internal static Task SendFragmentsAsync(CompetingRiskWorkerRequest request,
        Func<string, CancellationToken, Task> send, CancellationToken cancellation)
    {
        Validate(request);
        return GeeWorkerContract.SendFragmentsAsync(request, Json.CompetingRiskWorkerRequest, send, cancellation);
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
        CheckCells(request.Source, WorkbookAdapter.MaximumInteractiveSnapshotCells);
        if (request.Profiles is { } profiles)
        {
            GeeWorkerContract.ValidateRange(profiles);
            CheckCells(profiles, 8705);
            if (profiles.RowCount is < 2 or > 513 || profiles.WorkbookId != request.Source.WorkbookId ||
                (long)profiles.RowCount * profiles.ColumnCount + (long)request.Source.RowCount * request.Source.ColumnCount >
                    WorkbookAdapter.MaximumInteractiveSnapshotCells)
                throw new JsonException("Prediction profiles must be captured in the training workbook.");
        }
        var columns = request.Source.ColumnCount;
        if (config.Time < 0 || config.Status < 0 || config.Subject < -1 || config.Group < -1 || config.ComparisonGroup < -1 ||
            !(config.ConfidenceLevel > 0 && config.ConfidenceLevel < 1) ||
            new[] { config.Time, config.Status, config.Subject, config.Group, config.ComparisonGroup }.Concat(config.Predictors).Any(i => i >= columns) ||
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
            var options = request.Configuration.Bind(request.Method == AnalysisIds.FineGray, request.Profiles, request.Source);
            if (request.Method == AnalysisIds.FineGray)
            {
                var key = cache is not null && request.TrainingOwner is not null ? TrainingKey(request) : null;
                var model = key is not null ? cache!.Find(key) : null;
                if (model is null)
                {
                    var parsed = FineGrayPreparation.Prepare(request.Source, options.Model, cancellation: cancellation, limits: InputLimits);
                    if (!parsed.Success) throw new SpreadsheetInputValidationException(parsed.Validation);
                    started?.Invoke(false);
                    model = FineGrayApplicationService.Fit(parsed.Data, cancellation: cancellation);
                    if (key is not null && model.Fit.Status == BESHStatNG.Core.survival.FineGrayFitStatus.Completed)
                        cache!.Remember(key, model);
                }
                else started?.Invoke(true);
                output = CompetingRiskWorksheetWorkflow.ProjectFineGray(model, options, request.Configuration.ObservedCif,
                    request.Configuration.PredictedCif, cancellation);
            }
            else
            {
                started?.Invoke(false);
                var parsed = CompetingRiskPreparation.Prepare(request.Source, options.FirstEvent, cancellation: cancellation, limits: InputLimits);
                if (!parsed.Success) throw new SpreadsheetInputValidationException(parsed.Validation);
                var result = CompetingRiskApplicationService.Run(parsed.Data, options.Display, options.Gray, false, cancellation);
                output = request.Configuration.ObservedCif
                    ? CompetingRiskWorksheetWorkflow.ProjectAalenJohansen(result, cancellation)
                    : result.Output;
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
        var config = request.Configuration;
        var roles = new[] { config.Time, config.Status, config.Subject, config.Group }.Concat(config.Predictors)
            .Where(i => i >= 0).Distinct().ToArray();
        var training = new SpreadsheetRangeData
        {
            WorksheetId = source.WorksheetId, WorksheetName = source.WorksheetName, Address = source.Address,
            AddressDialect = source.AddressDialect, WorkbookId = source.WorkbookId, WorkbookName = source.WorkbookName,
            DateSystem = source.DateSystem, DateSerialOrigin = source.DateSerialOrigin, StartRow = source.StartRow,
            StartColumn = source.StartColumn, Rows = source.Rows.Select(row => roles.Select(i => row[i]).ToList()).ToList(),
            RowCount = source.RowCount, ColumnCount = roles.Length
        };
        return JsonSerializer.Serialize(request with
        {
            Source = training, RunId = "", Profiles = null,
            Configuration = config with { Horizons = null, Gray = false, ComparisonGroup = -1, ConfidenceLevel = 0.95,
                ObservedCif = false, PredictedCif = false }
        }, Json.CompetingRiskWorkerRequest);
    }

    internal static OutputDocument ReadCompleted(OutputDocument document, string method, string runId, bool profiles = false,
        bool gray = false, double? confidence = null, bool observedCif = false, bool predictedCif = false)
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
                "fine-gray-coefficients", "fine-gray-coefficient-covariance", "fine-gray-baseline", "fine-gray-predictions", "fine-gray-exclusions" }
            : new[] { "competing-risk-summary", "competing-risk-statuses", "competing-risk-groups", "competing-risk-incidence",
                "competing-risk-exclusions" };
        var optional = fineGray
            ? new[] { "fine-gray-factor-levels", "fine-gray-exclusions", "fine-gray-coefficient-covariance" }
            : new[] { "competing-risk-exclusions" };
        var expected = ordered.Where(id => (!optional.Contains(id) || tables.Contains(id)) &&
            (id != "fine-gray-predictions" || profiles));
        if (gray)
        {
            expected = expected.Append("competing-risk-gray-tests");
            if (tables.Contains("competing-risk-gray-groups")) expected = expected.Append("competing-risk-gray-groups");
        }
        var plots = output.OfType<OutputPlotArtifact>().ToArray();
        var expectedPlots = new List<string>();
        if (observedCif) expectedPlots.Add(fineGray ? FineGrayObservedChart : AalenJohansenChart);
        if (fineGray && predictedCif && profiles) expectedPlots.Add(FineGrayPredictedChart);
        if (output.Any(a => a is not (OutputDiagnosticArtifact or OutputTableArtifact or OutputPlotArtifact)) ||
            (failed ? tables.Length != 0 || plots.Length != 0
                : !tables.SequenceEqual(expected, StringComparer.Ordinal) ||
                  !plots.Select(p => p.Id).SequenceEqual(expectedPlots, StringComparer.Ordinal) ||
                  plots.Any(p => !IsCurvePlot(p, method))))
            throw new FormatException("Unexpected competing-risk result artifacts.");
        var models = output.OfType<OutputTableArtifact>().ToDictionary(table => table.Id, table => table.Model);
        foreach (var (id, model) in models)
        {
            if (model.Values.Cast<object?>().Any(value => value is double d && !double.IsFinite(d) ||
                value is float f && !float.IsFinite(f)))
                throw new FormatException("Nonfinite competing-risk table value.");
            int? probabilityColumn = id switch
            {
                "fine-gray-coefficients" when model.ColumnCount == 11 => 5,
                "competing-risk-gray-tests" => 4,
                _ => null
            };
            if (model.PvalueColumns.Count != 0)
                throw new FormatException("Unexpected competing-risk probability column role.");
            var remaining = new HashSet<(int Row, int Column)>();
            foreach (var cell in model.PvalueCells)
                if (!remaining.Add((cell.BodyRow, cell.BodyColumn)))
                    throw new FormatException("Duplicate competing-risk probability role.");
            if (probabilityColumn is int column)
            {
                int left = column == 5 ? 1 : 0;
                if (model.ColumnCount != (column == 5 ? 11 : 6) || model.RowCount < 2 ||
                    model.HeaderTopRows != 1 || model.HeaderLeftColumns != left || model.FooterRows != 0 ||
                    model.TitleRows != 0 || !model.IsResultTable ||
                    !Equals(model.Values[0, column], column == 5 ? "Two-sided p" : "Unadjusted p"))
                    throw new FormatException("Invalid competing-risk probability table schema.");
                for (int row = 1; row < model.RowCount; row++)
                {
                    if (model.Values[row, column] is double p && p > 0 && p <= 1)
                    {
                        if (!remaining.Remove((row, column + 1 - left)))
                            throw new FormatException("Missing competing-risk probability role.");
                        if (column == 4 && (model.Values[row, 2] is not double statistic || statistic < 0 ||
                            model.Values[row, 3] is not int df || df < 1))
                            throw new FormatException("Invalid estimable Gray test.");
                    }
                    else if (model.Values[row, column] is not null ||
                             Equals(model.Values[row, column == 5 ? 10 : 5], "Available"))
                        throw new FormatException("Invalid competing-risk probability availability.");
                }
            }
            if (remaining.Count != 0)
                throw new FormatException("Unexpected competing-risk probability role.");
        }
        if (models.TryGetValue("fine-gray-coefficients", out var coefficients))
        {
            bool hasCovariance = models.TryGetValue("fine-gray-coefficient-covariance", out var covariance);
            if (coefficients.ColumnCount != (hasCovariance ? 11 : 3) || coefficients.RowCount < 2 ||
                (hasCovariance && (covariance!.RowCount != coefficients.RowCount ||
                    covariance.ColumnCount != coefficients.RowCount)))
                throw new FormatException("Inconsistent Fine–Gray covariance dimensions or availability.");
            var termCount = coefficients.RowCount - 1;
            if (termCount > FineGrayModel.MaximumColumns)
                throw new FormatException("Unexpected number of Fine–Gray terms.");
            var entries = covariance is null ? null : new double[termCount, termCount];
            for (int row = 1; row < coefficients.RowCount; row++)
            {
                if (coefficients.Values[row, 0] is not string term || coefficients.Values[row, 1] is not double ||
                    coefficients.Values[row, 2] is not double ratio || ratio <= 0)
                    throw new FormatException("Invalid Fine–Gray coefficient or ratio.");
                if (covariance is null) continue;
                if (!Equals(covariance.Values[row, 0], term) || !Equals(covariance.Values[0, row], term) ||
                    covariance.Values[row, row] is not double variance || variance <= 0 ||
                    !Equals(coefficients.Values[row, 3], Math.Sqrt(variance)))
                    throw new FormatException("Fine–Gray covariance disagrees with the coefficient table.");
                for (int column = 1; column < covariance.ColumnCount; column++)
                {
                    if (covariance.Values[row, column] is not double value)
                        throw new FormatException("Invalid Fine–Gray covariance matrix.");
                    entries![row - 1, column - 1] = value;
                }
            }
            if (entries is not null && !FineGrayModel.IsAdmissibleCoefficientCovariance(entries))
                throw new FormatException("Fine–Gray covariance is indefinite, singular or ill-conditioned.");
            if (confidence is double level && (!models.TryGetValue("fine-gray-summary", out var summary) ||
                summary.RowCount <= 20 || summary.ColumnCount != 2 || !Equals(summary.Values[20, 1], level * 100)))
                throw new FormatException("Fine–Gray interval confidence differs from the request.");
        }
        if (models.TryGetValue("competing-risk-gray-tests", out var grayTests))
            ValidateGrayAudit(models, grayTests, fineGray);
        return new(output);
    }

    internal static bool IsCurvePlot(OutputArtifact artifact, string method) =>
        artifact is OutputPlotArtifact { Data.Kind: "prepared-xy" } plot && plot.ReferenceKey == plot.Id &&
        (method == AnalysisIds.AalenJohansen && plot.Id == AalenJohansenChart ||
         method == AnalysisIds.FineGray && plot.Id is FineGrayObservedChart or FineGrayPredictedChart);

    private static void ValidateGrayAudit(Dictionary<string, ResultTableOutputModel> models,
        ResultTableOutputModel tests, bool fineGray)
    {
        FormatException Invalid() => new("Gray test is inconsistent with its cause, cohort or group audit.");
        var prefix = fineGray ? "fine-gray-" : "competing-risk-";
        var summary = models[prefix + "summary"];
        var statuses = models[prefix + "statuses"];
        if (summary.ColumnCount != 2 || summary.RowCount <= 2 || summary.Values[2, 1] is not int retained || retained < 1 ||
            statuses.ColumnCount != 5 || statuses.RowCount < 3)
            throw Invalid();

        var selected = new SortedDictionary<int, (string Cause, int Target)>();
        long count = 0;
        int censors = 0;
        for (int row = 1; row < statuses.RowCount; row++)
        {
            if (statuses.Values[row, 4] is not int total || total < 0 || statuses.Values[row, 2] is not string cause ||
                !Equals(statuses.Values[row, 0], row - 1))
                throw Invalid();
            count += total;
            if (row == 1) censors = total;
            if (fineGray ? Equals(statuses.Values[row, 3], "Target") : statuses.Values[row, 3] is int)
            {
                int position = fineGray ? 1 : (int)statuses.Values[row, 3];
                if (row == 1 || position < 1 || position >= statuses.RowCount || !selected.TryAdd(position, (cause, total)))
                    throw Invalid();
            }
        }
        if (count != retained || selected.Count != tests.RowCount - 1 ||
            !selected.Keys.SequenceEqual(Enumerable.Range(1, selected.Count))) throw Invalid();

        Dictionary<string, (string Label, int Subjects, int Censors)>? reference = null;
        if (!fineGray)
        {
            var groups = models["competing-risk-groups"];
            if (groups.ColumnCount != 6 || groups.RowCount < 2) throw Invalid();
            reference = new(StringComparer.Ordinal);
            for (int row = 1; row < groups.RowCount; row++)
            {
                if (groups.Values[row, 1] is not string label || !TypedGroup(groups.Values[row, 2], label, out var identity) ||
                    groups.Values[row, 3] is not int subjects || subjects < 1 ||
                    groups.Values[row, 4] is not int events || events < 0 ||
                    groups.Values[row, 5] is not int censored || censored < 0 || (long)events + censored != subjects ||
                    !reference.TryAdd(identity, (label, subjects, censored))) throw Invalid();
            }
        }

        models.TryGetValue("competing-risk-gray-groups", out var audit);
        if (audit is not null && (audit.ColumnCount != 7 || audit.RowCount < 2 || audit.HeaderTopRows != 1 ||
            audit.HeaderLeftColumns != 0 || audit.TitleRows != 0 || audit.FooterRows != 0))
            throw Invalid();
        if (audit is null && !fineGray) throw Invalid();
        var groupRow = 1;
        foreach (var (position, (cause, targetTotal)) in selected)
        {
            if (!Equals(tests.Values[position, 0], cause) ||
                !Equals(tests.Values[position, 1], fineGray ? "Retained Fine–Gray regression cohort" : "Retained Aalen–Johansen cohort"))
                throw Invalid();
            var identities = new Dictionary<string, (string Label, int Subjects, int Censors)>(StringComparer.Ordinal);
            long groupTotal = 0, target = 0, censoredTotal = 0;
            while (audit is not null && groupRow < audit.RowCount && Equals(audit.Values[groupRow, 0], cause))
            {
                if (audit.Values[groupRow, 1] is not string label || !TypedGroup(audit.Values[groupRow, 2], label, out var identity) ||
                    (fineGray && audit.Values[groupRow, 2] is null) ||
                    audit.Values[groupRow, 3] is not int subjects || subjects < 1 ||
                    audit.Values[groupRow, 4] is not int events || events < 0 ||
                    audit.Values[groupRow, 5] is not int other || other < 0 ||
                    audit.Values[groupRow, 6] is not int censored || censored < 0 ||
                    (long)events + other + censored != subjects || !identities.TryAdd(identity, (label, subjects, censored)))
                    throw Invalid();
                groupRow++;
                groupTotal += subjects;
                target += events;
                censoredTotal += censored;
            }
            if (audit is not null && (groupTotal != retained || target != targetTotal || censoredTotal != censors)) throw Invalid();
            if (reference is not null &&
                (reference.Count != identities.Count || reference.Any(kv =>
                    !identities.TryGetValue(kv.Key, out var values) || values != kv.Value)))
                throw Invalid();
            reference ??= identities;
            if (tests.Values[position, 2] is double statistic && statistic >= 0 &&
                tests.Values[position, 3] is int df && df >= 1 && df < GrayTest.MaximumGroups &&
                df == identities.Count - 1 && target > 0)
            {
                var computed = GrayTest.RightTailProbability(statistic, df);
                if (computed > 0 ? !Equals(tests.Values[position, 4], computed) || !Equals(tests.Values[position, 5], GrayTest.Method) :
                    tests.Values[position, 4] is not null || tests.Values[position, 5] is not string { Length: > 0 })
                    throw Invalid();
            }
            else if (tests.Values[position, 2] is not null || tests.Values[position, 3] is not null ||
                     tests.Values[position, 4] is not null || tests.Values[position, 5] is not string { Length: > 0 })
                throw Invalid();
        }
        if (audit is not null && groupRow != audit.RowCount) throw Invalid();
    }

    private static bool TypedGroup(object? value, string label, out string identity)
    {
        identity = value as string ?? "";
        if (value is null) return label == "Pooled";
        if (value is not string key || key.Length < 3) return false;
        if (key is "B:0" or "B:1") return true;
        if (key.StartsWith("N:", StringComparison.Ordinal))
            return double.TryParse(key.AsSpan(2), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
                double.IsFinite(number) && number.ToString("R", CultureInfo.InvariantCulture) == key[2..];
        if (!key.StartsWith("T:", StringComparison.Ordinal)) return false;
        var separator = key.IndexOf(':', 2);
        return separator >= 3 && (key.Length - separator - 1).ToString(CultureInfo.InvariantCulture) == key[2..separator];
    }
}

[JsonSerializable(typeof(CompetingRiskWorkerRequest))]
internal partial class CompetingRiskWorkerJson : JsonSerializerContext;
