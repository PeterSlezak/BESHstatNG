using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Core.parametric;

namespace BESHStat.OfficeAddin.Services;

internal sealed record PcaWorkerOptions(bool Correlation, MultivariatePcaRetention Retention,
    double Eigenvalue, int FixedCount, double VariancePercent, int Label, int Group, int[]? Variables, bool IncludePlots);

internal sealed record HotellingWorkerOptions(HotellingMeanTestMode Mode, double Alpha);
internal sealed record CorrespondenceWorkerOptions(bool Multiple, bool RowLabels, bool IncludePlots);
internal sealed record FactorWorkerOptions(MultivariateFactorOptions Model, int[]? Variables,
    int RequestedRows, int RequestedColumns);
internal sealed record DiscriminantWorkerPrior(string? Key, double Weight);
internal sealed record DiscriminantWorkerOptions(string MethodId, MultivariateDiscriminantOptions Model,
    int Group, int[]? Predictors, int Label, DiscriminantWorkerPrior[]? Priors, int? ConfiguredSeed,
    int RequestedRows, int RequestedColumns);
internal sealed record MultivariateWorkerRequest(int Version, SpreadsheetHeaderMode Header,
    SpreadsheetRangeData First, SpreadsheetRangeData? Second, PcaWorkerOptions? Pca, HotellingWorkerOptions? Hotelling,
    CorrespondenceWorkerOptions? Correspondence = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] ClusteringAnalysisOptions? Clustering = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] SpreadsheetRangeData? Third = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] FactorWorkerOptions? Factor = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] DiscriminantWorkerOptions? Discriminant = null);

internal static class MultivariateWorkerContract
{
    internal const string Workflow = "multivariate";
    private static readonly MultivariateWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    internal static WorksheetWorkerRequest Prepare(SpreadsheetAnalysisInput input, SpreadsheetAnalysisOptions options)
    {
        var request = (input, options) switch
        {
            (SpreadsheetRangeSetData { Ranges.Count: >= 1 and <= 3 } set, ClusteringAnalysisOptions clustering) =>
                new MultivariateWorkerRequest(GeeWorkerContract.Version, clustering.Header, set.Ranges[0],
                    set.Ranges.ElementAtOrDefault(1), null, null, Clustering: clustering, Third: set.Ranges.ElementAtOrDefault(2)),
            (SpreadsheetRangeData range, PcaAnalysisOptions pca) => new MultivariateWorkerRequest(GeeWorkerContract.Version,
                pca.Header, range, null, new(pca.Correlation, pca.Retention, pca.Eigenvalue, pca.FixedCount,
                    pca.VariancePercent, pca.LabelColumnIndex, pca.GroupColumnIndex, pca.NumericColumnIndices?.ToArray(), pca.IncludePlots), null),
            (SpreadsheetRangeData range, FactorInputAnalysisOptions factor) =>
                new(GeeWorkerContract.Version, factor.Header, range, null, null, null,
                    Factor: new(FactorInputApplicationService.NormalizeOptions(factor.Model), factor.Variables?.ToArray(),
                        factor.RequestedRows, factor.RequestedColumns)),
            (SpreadsheetRangeData range, DiscriminantInputAnalysisOptions discriminant) =>
                new(GeeWorkerContract.Version, discriminant.Header, range, null, null, null,
                    Discriminant: PrepareDiscriminant(discriminant)),
            (SpreadsheetRangeSetData { Ranges.Count: 2 } ranges, HotellingAnalysisOptions h) =>
                new(GeeWorkerContract.Version, h.Header, ranges.Ranges[0], ranges.Ranges[1], null, new(h.Mode, h.Alpha)),
            (SpreadsheetRangeData range, CorrespondenceAnalysisOptions ca) =>
                new(GeeWorkerContract.Version, ca.Header, range, null, null, null,
                    new(ca.Multiple, ca.RowLabels, ca.IncludePlots)),
            _ => throw new ArgumentException("Expected a typed multivariate request.")
        };
        return WorksheetWorkerRequest.Create(Workflow, Validate(request), Json.MultivariateWorkerRequest);
    }

    internal static MultivariateWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8) =>
        Validate(WorksheetWorkerRequest.Deserialize(utf8, Json.MultivariateWorkerRequest));

    private static DiscriminantWorkerOptions PrepareDiscriminant(DiscriminantInputAnalysisOptions options)
    {
        var model = DiscriminantInputApplicationService.NormalizeOptions(options.Model);
        var priors = model.Priors == DiscriminantPriorMode.UserSpecified
            ? options.UserPriors?.Entries.Select(entry => new DiscriminantWorkerPrior(
                DiscriminantAnalysis.NormalizeGroupLabel(entry.SourceValue), entry.Weight)).ToArray()
            : null;
        var configuredSeed = model.Validation is DiscriminantValidationMode.KFold or DiscriminantValidationMode.Holdout
            ? options.ConfiguredSeed : null;
        return new(AnalysisIds.DiscriminantAnalysis, model, options.GroupingColumnIndex,
            options.PredictorColumnIndices?.ToArray(), options.LabelColumnIndex, priors, configuredSeed,
            options.RequestedRows, options.RequestedColumns);
    }

    private static MultivariateWorkerRequest Validate(MultivariateWorkerRequest? request)
    {
        if (request is not { Version: GeeWorkerContract.Version, First: not null } ||
            request.Header is not (SpreadsheetHeaderMode.None or SpreadsheetHeaderMode.Required) ||
            MultivariateOptionCount(request) != 1 ||
            request.Correspondence is { Multiple: true, RowLabels: true } ||
            request.Factor is { } factor &&
                (factor.Model is null || factor.RequestedRows is < 0 or > 1_048_576 ||
                 factor.RequestedRows != 0 && factor.RequestedRows < request.First.RowCount ||
                 factor.RequestedColumns != 0 && factor.RequestedColumns != request.First.ColumnCount) ||
            request.Discriminant is { } discriminant &&
                (discriminant.MethodId != AnalysisIds.DiscriminantAnalysis || discriminant.Model is null ||
                 discriminant.RequestedRows is < 0 or > 1_048_576 ||
                 discriminant.RequestedRows != 0 && discriminant.RequestedRows < request.First.RowCount ||
                 discriminant.RequestedColumns != 0 && discriminant.RequestedColumns != request.First.ColumnCount ||
                 discriminant.Priors?.Any(prior => prior is null) == true) ||
            request.Clustering is null && ((request.Second is null) != (request.Hotelling is null) || request.Third is not null) ||
            request.Clustering is { } cluster &&
                (cluster.Header != request.Header || (request.Second is not null) != (cluster.HasLabels || cluster.UsesCenters) ||
                 (request.Third is not null) != (cluster.HasLabels && cluster.UsesCenters)))
            throw new JsonException("Invalid multivariate worksheet request.");
        GeeWorkerContract.ValidateRanges(request.First, request.Second, request.Third);
        return request;
    }

    private static int MultivariateOptionCount(MultivariateWorkerRequest request) =>
        (request.Pca is null ? 0 : 1) + (request.Hotelling is null ? 0 : 1) + (request.Correspondence is null ? 0 : 1) +
        (request.Clustering is null ? 0 : 1) + (request.Factor is null ? 0 : 1) + (request.Discriminant is null ? 0 : 1);

    internal static OutputDocument Compute(MultivariateWorkerRequest request, CancellationToken token = default)
    {
        if (request.Discriminant is { } discriminant)
        {
            var priors = discriminant.Model.Priors == DiscriminantPriorMode.UserSpecified ? discriminant.Priors : null;
            return Run(AnalysisIds.DiscriminantAnalysis, request.First, new DiscriminantInputAnalysisOptions
            {
                Header = request.Header, Model = discriminant.Model,
                GroupingColumnIndex = discriminant.Group, PredictorColumnIndices = discriminant.Predictors,
                LabelColumnIndex = discriminant.Label, ConfiguredSeed = discriminant.ConfiguredSeed,
                RequestedRows = discriminant.RequestedRows, RequestedColumns = discriminant.RequestedColumns,
                UserPriors = priors is null ? null : MultivariateUserPriorIntent.FromEntries(
                    priors.Select(prior => (object?)prior.Key).ToArray(), priors.Select(prior => prior.Weight).ToArray())
            }, token);
        }
        if (request.Factor is { } factor)
            return Run(AnalysisIds.FactorAnalysis, request.First, new FactorInputAnalysisOptions
            {
                Header = request.Header, Model = factor.Model, Variables = factor.Variables,
                RequestedRows = factor.RequestedRows, RequestedColumns = factor.RequestedColumns
            }, token);
        if (request.Clustering is { } clustering)
        {
            var ranges = new List<SpreadsheetRangeData> { request.First };
            if (request.Second is not null) ranges.Add(request.Second);
            if (request.Third is not null) ranges.Add(request.Third);
            return Run(clustering.Hierarchical ? AnalysisIds.HierarchicalClustering : AnalysisIds.KMeans,
                new SpreadsheetRangeSetData { Ranges = ranges }, clustering, token);
        }
        if (request.Correspondence is { } correspondence)
            return Run(correspondence.Multiple ? AnalysisIds.MultipleCorrespondenceAnalysis : AnalysisIds.CorrespondenceAnalysis,
                request.First, new CorrespondenceAnalysisOptions
                {
                    Header = request.Header, Multiple = correspondence.Multiple,
                    RowLabels = correspondence.RowLabels, IncludePlots = correspondence.IncludePlots
                }, token);
        if (request.Pca is { } pca)
            return Run(AnalysisIds.Pca, request.First, new PcaAnalysisOptions
            {
                Header = request.Header, Correlation = pca.Correlation, Retention = pca.Retention,
                Eigenvalue = pca.Eigenvalue, FixedCount = pca.FixedCount, VariancePercent = pca.VariancePercent,
                LabelColumnIndex = pca.Label, GroupColumnIndex = pca.Group, NumericColumnIndices = pca.Variables,
                IncludePlots = pca.IncludePlots
            }, token);
        var hotelling = request.Hotelling!;
        return Run(AnalysisIds.Hotelling, new SpreadsheetRangeSetData { Ranges = [request.First, request.Second!] },
            new HotellingAnalysisOptions(hotelling.Mode, hotelling.Alpha, request.Header), token);
    }

    internal static OutputDocument Run(string id, SpreadsheetAnalysisInput input,
        SpreadsheetAnalysisOptions options, CancellationToken token)
    {
        var output = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, input, options, token));
        var cells = output.Artifacts.OfType<OutputTableArtifact>().Sum(table => (long)table.RowCount * table.ColumnCount);
        if (cells <= OfficeOutputPlanAdapter.MaximumPreparedCells) return output;
        return new OutputDocument([new OutputDiagnosticArtifact("multivariate-report-capacity", OutputDiagnosticSeverity.Fault,
            "multivariate.report-capacity", "The fitted report exceeds the retained-result capacity. Use a smaller input or select fewer components.", "output")]);
    }
}

[JsonSerializable(typeof(MultivariateWorkerRequest))]
internal partial class MultivariateWorkerJson : JsonSerializerContext;
