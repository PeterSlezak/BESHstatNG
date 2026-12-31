using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Core.nonparametric;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed record KruskalWallisWorkerInput(int Version, string RunId, string[] Names, double[][] Groups,
    string[] GroupKeys, NormalityWorkerSource[] Sources, double Alpha, KruskalWallisPostHocMethod Method,
    KruskalWallisAdjustment? Adjustment, HomogeneityMethods Homogeneity, bool Descriptive, bool BoxPlot);

internal sealed record KruskalWallisWorkerMetrics(double H, double? CorrectedH, double P, double? CorrectedP);

internal static class KruskalWallisWorkerContract
{
    internal const string Workflow = "kruskal-wallis";
    private const string MetricsId = "kruskal-wallis-worker-metrics";
    private static readonly KruskalWallisWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions());

    internal static KruskalWallisWorkerInput Capture(GroupedNumericData input, KruskalWallisAnalysisOptions options)
    {
        var selection = options.PostHoc ?? throw new ArgumentException("Expected explicit post hoc options.", nameof(options));
        return new(GeeWorkerContract.Version, Guid.NewGuid().ToString("N"), input.GroupNames.ToArray(),
            input.Groups.Select(group => group.ToArray()).ToArray(),
            (input as SourcedGroupedNumericData)?.GroupKeys.ToArray() ?? [],
            SourcedGroupedNumericData.SourcesOf(input).Select(NormalityWorkerSource.Capture).ToArray(),
            options.Alpha, selection.Method, selection.Adjustment, options.Homogeneity, options.IncludeDescriptive, options.IncludeBoxPlot);
    }

    internal static WorksheetWorkerRequest Prepare(KruskalWallisWorkerInput request) =>
        WorksheetWorkerRequest.Create(Workflow, request, Json.KruskalWallisWorkerInput);

    internal static KruskalWallisWorkerInput Decode(ReadOnlySequence<byte> utf8)
    {
        var input = WorksheetWorkerRequest.Deserialize(utf8, Json.KruskalWallisWorkerInput);
        if (input is not { Version: GeeWorkerContract.Version, Names: not null, Groups: { Length: >= 2 },
                GroupKeys: not null, Sources: not null } ||
            !Guid.TryParseExact(input.RunId, "N", out _) || !(input.Alpha > 0 && input.Alpha < 1) ||
            !Enum.IsDefined(input.Method) || input.Method == KruskalWallisPostHocMethod.None ||
            ((input.Homogeneity & ~HomogeneityMethods.All) != 0) ||
            (input.Method is KruskalWallisPostHocMethod.Dunn or KruskalWallisPostHocMethod.ConoverIman
                ? input.Adjustment is not (KruskalWallisAdjustment.Holm or KruskalWallisAdjustment.Bonferroni)
                : input.Adjustment is not null) ||
            input.Names.Length != input.Groups.Length || input.Names.Any(name => name is null) ||
            input.Groups.Any(group => group is not { Length: > 0 } || group.Any(value => !double.IsFinite(value))) ||
            input.Groups.Sum(group => (long)group.Length) > WorkbookAdapter.MaximumInteractiveSnapshotCells ||
            (input.GroupKeys.Length != 0 && (input.GroupKeys.Length != input.Groups.Length ||
                input.GroupKeys.Any(string.IsNullOrEmpty) || input.GroupKeys.Distinct(StringComparer.Ordinal).Count() != input.Groups.Length)))
            throw new JsonException();
        var positions = new HashSet<(int, int)>();
        foreach (var source in input.Sources)
        {
            if (source is null || source.GroupIndex < 0 || source.GroupIndex >= input.Groups.Length ||
                source.ObservationIndex < 0 || source.ObservationIndex >= input.Groups[source.GroupIndex].Length ||
                source.SelectedRow < 0 || source.SelectedColumn < 0 || source.WorksheetRow < 0 || source.WorksheetColumn < 0 ||
                !positions.Add((source.GroupIndex, source.ObservationIndex)))
                throw new JsonException();
        }
        return input;
    }

    internal static OutputDocument Compute(KruskalWallisWorkerInput request, CancellationToken cancellation = default)
    {
        var input = new SourcedGroupedNumericData(request.Names, request.Groups, request.Sources.Select(source => source.Bind()), request.GroupKeys);
        var options = new KruskalWallisAnalysisOptions {
            Alpha = request.Alpha, PostHoc = new(request.Method, request.Adjustment),
            Homogeneity = request.Homogeneity, IncludeDescriptive = request.Descriptive, IncludeBoxPlot = request.BoxPlot
        };
        var result = SharedAnalysisApplicationService.RunDocument(AnalysisIds.KruskalWallis, input, options, cancellation);
        if (result.Faults.Count > 0) return OutputDocument.FromPreparedAnalysis(result);
        var metrics = result.Metrics.ToDictionary(metric => metric.Name, metric => metric.Value, StringComparer.Ordinal);
        double? Finite(string name) => double.IsFinite(metrics[name]) ? metrics[name] : null;
        var receipt = new KruskalWallisWorkerMetrics(metrics[AnalysisMetricNames.HStatistic], Finite(AnalysisMetricNames.TieCorrectedHStatistic),
            metrics[AnalysisMetricNames.PValue], Finite(AnalysisMetricNames.TieCorrectedPValue));
        return OutputDocument.FromPreparedAnalysis(result, [new OutputDiagnosticArtifact(MetricsId, OutputDiagnosticSeverity.Warning,
            Workflow, JsonSerializer.Serialize(receipt, Json.KruskalWallisWorkerMetrics), request.RunId)]);
    }

    internal static (OutputDocument Output, IReadOnlyList<KeyValuePair<string, double>> Metrics) ReadCompleted(
        OutputDocument output, KruskalWallisWorkerInput request)
    {
        var hasFault = output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault);
        if (hasFault && output.Artifacts.All(item => item is OutputDiagnosticArtifact && item.Id != MetricsId))
            return (output, []);
        if (hasFault || output.Artifacts.LastOrDefault() is not OutputDiagnosticArtifact {
                Id: MetricsId, Code: Workflow, Severity: OutputDiagnosticSeverity.Warning } receipt || receipt.FieldPath != request.RunId ||
            output.Artifacts[0] is not OutputTableArtifact { Id: "table-0", RowCount: 7, ColumnCount: 3 } omnibus)
            throw new FormatException("Invalid Kruskal-Wallis worker receipt.");
        KruskalWallisWorkerMetrics? metrics;
        try { metrics = JsonSerializer.Deserialize(receipt.Message, Json.KruskalWallisWorkerMetrics); }
        catch (JsonException ex) { throw new FormatException("Invalid Kruskal-Wallis worker metrics.", ex); }
        var values = omnibus.Model.Values;
        bool Match(int row, double? expected)
        {
            if (values[row, 1] is double actual) return expected == actual;
            return expected is null ? Equals(values[row, 1], "Unavailable") :
                expected >= 0 && expected < WorksheetOutputPrefix.MinimumExcelProbability &&
                Equals(values[row, 1], "Below worksheet numeric range");
        }
        if (metrics is null || !double.IsFinite(metrics.H) || metrics.H < 0 || metrics.P is < 0 or > 1 ||
            metrics.CorrectedH is < 0 || metrics.CorrectedP is < 0 or > 1 ||
            !Equals(values[4, 0], "P-value (uncorrected)") || !Equals(values[6, 0], "P-value (tie-corrected)") ||
            !Match(3, metrics.H) || !Match(4, metrics.P) || !Match(5, metrics.CorrectedH) || !Match(6, metrics.CorrectedP))
            throw new FormatException("The Kruskal-Wallis worker metrics contradict the report.");
        return (new OutputDocument(output.Artifacts.Take(output.Artifacts.Count - 1)), [
            new(AnalysisMetricNames.HStatistic, metrics.H),
            new(AnalysisMetricNames.TieCorrectedHStatistic, metrics.CorrectedH ?? double.NaN),
            new(AnalysisMetricNames.PValue, metrics.P),
            new(AnalysisMetricNames.TieCorrectedPValue, metrics.CorrectedP ?? double.NaN)
        ]);
    }
}

[JsonSerializable(typeof(KruskalWallisWorkerInput))]
[JsonSerializable(typeof(KruskalWallisWorkerMetrics))]
internal partial class KruskalWallisWorkerJson : JsonSerializerContext;
