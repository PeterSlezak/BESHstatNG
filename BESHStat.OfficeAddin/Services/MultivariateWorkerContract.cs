using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Core.parametric;

namespace BESHStat.OfficeAddin.Services;

internal sealed record PcaWorkerOptions(bool Correlation, MultivariatePcaRetention Retention,
    double Eigenvalue, int FixedCount, double VariancePercent, int Label, int Group, int[]? Variables, bool IncludePlots);

internal sealed record PcoaWorkerOptions(PcoaAnalysisOptions Model, SpreadsheetRangeData? Labels = null,
    SpreadsheetRangeData? Weights = null, SpreadsheetRangeData? Descriptors = null);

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
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] DiscriminantWorkerOptions? Discriminant = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] PcoaWorkerOptions? Pcoa = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault), JsonPropertyOrder(-1)] bool CompactCells = false);

internal static class MultivariateWorkerContract
{
    internal const string Workflow = "multivariate";
    private static readonly MultivariateWorkerJson Json = new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));
    private static readonly MultivariateWorkerJson CompactJson = new(CompactOptions());

    private static JsonSerializerOptions CompactOptions()
    {
        var options = GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true);
        options.Converters.Add(new CompactCorrespondenceWorkerCell());
        return options;
    }

    internal static WorksheetWorkerRequest Prepare(SpreadsheetAnalysisInput input, SpreadsheetAnalysisOptions options)
    {
        var request = (input, options) switch
        {
            (SpreadsheetRangeSetData { Ranges.Count: >= 1 and <= 3 } set, ClusteringAnalysisOptions clustering) =>
                new MultivariateWorkerRequest(GeeWorkerContract.Version, clustering.Header, set.Ranges[0],
                    set.Ranges.ElementAtOrDefault(1), null, null, Clustering: clustering, Third: set.Ranges.ElementAtOrDefault(2)),
            (SpreadsheetRangeData range, PcoaAnalysisOptions pcoa) => new MultivariateWorkerRequest(GeeWorkerContract.Version,
                SpreadsheetHeaderMode.None, range, null, null, null, Pcoa: new(pcoa)),
            (PcoaRangeInputs ranges, PcoaAnalysisOptions pcoa) => new MultivariateWorkerRequest(GeeWorkerContract.Version,
                SpreadsheetHeaderMode.None, ranges.Data, null, null, null,
                Pcoa: new(pcoa, ranges.Labels, ranges.Weights, ranges.Descriptors)),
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
                    new(ca.Multiple, ca.RowLabels, ca.IncludePlots), CompactCells: !ca.Multiple),
            _ => throw new ArgumentException("Expected a typed multivariate request.")
        };
        var reportProfile = request.Correspondence switch
        {
            { Multiple: false } => CorrespondenceResultPages.Simple,
            { Multiple: true } when request.First.ColumnCount == 1 => CorrespondenceResultPages.Indicator,
            _ => null
        };
        var cellFormat = request.CompactCells ? CompactJson : Json;
        return WorksheetWorkerRequest.Create(Workflow, Validate(request), cellFormat.MultivariateWorkerRequest, reportProfile);
    }

    internal static MultivariateWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8)
    {
        // A leading opt-in keeps ordinary request bytes and the PCA converter path unchanged.
        var prefix = new Utf8JsonReader(utf8, new JsonReaderOptions { MaxDepth = Json.Options.MaxDepth });
        if (!prefix.Read() || prefix.TokenType != JsonTokenType.StartObject)
            throw new JsonException("Invalid multivariate worksheet request.");
        var compact = prefix.Read() && prefix.TokenType == JsonTokenType.PropertyName &&
            prefix.ValueTextEquals("CompactCells"u8) && prefix.Read() && prefix.TokenType == JsonTokenType.True;
        var type = (compact ? CompactJson : Json).MultivariateWorkerRequest;
        if (utf8.IsSingleSegment)
            return Validate(JsonSerializer.Deserialize(utf8.FirstSpan, type), compact);

        // A fragmented worksheet is read through the serializer's streaming buffer.
        using var source = new WorksheetInputStream(utf8);
        return Validate(JsonSerializer.Deserialize(source, type), compact);
    }

    private sealed class WorksheetInputStream(ReadOnlySequence<byte> bytes) : Stream
    {
        private ReadOnlySequence<byte> remaining = bytes;

        public override int Read(Span<byte> destination)
        {
            int count = (int)Math.Min(destination.Length, remaining.Length);
            var input = remaining.Slice(0, count);
            input.CopyTo(destination);
            remaining = remaining.Slice(input.End);
            return count;
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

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

    private static MultivariateWorkerRequest Validate(MultivariateWorkerRequest? request, bool? compactPrefix = null)
    {
        if (request is not { Version: GeeWorkerContract.Version, First: not null } ||
            request.Header is not (SpreadsheetHeaderMode.None or SpreadsheetHeaderMode.Required) ||
            MultivariateOptionCount(request) != 1 ||
            (compactPrefix.HasValue && compactPrefix.Value != request.CompactCells) ||
            request.CompactCells && request.Correspondence is not { Multiple: false } ||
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
        if (request.Pcoa is { } pcoa)
        {
            if (pcoa.Model is null) throw new JsonException("Missing PCoA options.");
            try { PcoaApplicationService.CheckSelection(request.First.RowCount, request.First.ColumnCount, pcoa.Model); }
            catch (ArgumentException error) { throw new JsonException("Invalid PCoA source shape.", error); }
            GeeWorkerContract.ValidateRanges(request.First, pcoa.Labels, pcoa.Weights);
            if (pcoa.Descriptors is not null) GeeWorkerContract.ValidateRanges(pcoa.Descriptors, null);
        }
        if (request.Correspondence is { Multiple: false })
            GeeWorkerContract.ValidateSimpleCorrespondenceRange(request.First);
        else
            GeeWorkerContract.ValidateRanges(request.First, request.Second, request.Third);
        return request;
    }

    private static int MultivariateOptionCount(MultivariateWorkerRequest request) =>
        (request.Pca is null ? 0 : 1) + (request.Hotelling is null ? 0 : 1) + (request.Correspondence is null ? 0 : 1) +
        (request.Clustering is null ? 0 : 1) + (request.Factor is null ? 0 : 1) + (request.Discriminant is null ? 0 : 1) + (request.Pcoa is null ? 0 : 1);

    internal static OutputDocument Compute(MultivariateWorkerRequest request, CancellationToken token = default, Action<int>? fitProgress = null)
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
                new SpreadsheetRangeSetData { Ranges = ranges }, clustering, token, fitProgress);
        }
        if (request.Correspondence is { } correspondence)
        {
            var options = new CorrespondenceAnalysisOptions
            {
                Header = request.Header, Multiple = correspondence.Multiple,
                RowLabels = correspondence.RowLabels, IncludePlots = correspondence.IncludePlots
            };
            return Run(correspondence.Multiple ? AnalysisIds.MultipleCorrespondenceAnalysis : AnalysisIds.CorrespondenceAnalysis,
                request.First, options, token, fitProgress);
        }
        if (request.Pcoa is { } pcoa)
            return Run(AnalysisIds.Pcoa, new PcoaRangeInputs
            {
                Data = request.First, Labels = pcoa.Labels, Weights = pcoa.Weights, Descriptors = pcoa.Descriptors
            }, pcoa.Model, token);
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
        SpreadsheetAnalysisOptions options, CancellationToken token, Action<int>? fitProgress = null)
    {
        if (input is SpreadsheetRangeData range && options is CorrespondenceAnalysisOptions correspondence &&
            (id == AnalysisIds.CorrespondenceAnalysis && !correspondence.Multiple ||
             id == AnalysisIds.MultipleCorrespondenceAnalysis && correspondence.Multiple && range.ColumnCount == 1))
        {
            var report = CorrespondenceApplicationService.RetainOfficeReport(range, correspondence, token, fitProgress);
            if (report.Artifacts.OfType<OutputTableArtifact>().Any(table => table.IsCompact)) return report;
            return EnforceOrdinaryReportBudget(report);
        }
        var output = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, input, options, token, fitProgress));
        return EnforceOrdinaryReportBudget(output);
    }

    private static OutputDocument EnforceOrdinaryReportBudget(OutputDocument output)
    {
        var cells = output.Artifacts.OfType<OutputTableArtifact>().Sum(table => (long)table.RowCount * table.ColumnCount);
        if (cells <= OfficeOutputPlanAdapter.MaximumPreparedCells) return output;
        return new OutputDocument([new OutputDiagnosticArtifact("multivariate-report-capacity", OutputDiagnosticSeverity.Fault,
            "multivariate.report-capacity", "The fitted report exceeds the retained-result capacity. Use a smaller input or select fewer components.", "output")]);
    }
}

[JsonSerializable(typeof(MultivariateWorkerRequest))]
internal partial class MultivariateWorkerJson : JsonSerializerContext;
