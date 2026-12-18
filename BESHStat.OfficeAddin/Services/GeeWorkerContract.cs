using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

// Replaying preparation on the detached typed range retains the existing shared grammar,
// sorting, category coding and validation on both sides of the runtime boundary.
internal enum GeeWorkerShape { Range = 1, Prepared = 2 }

internal sealed record GeeWorkerRequest(int Version, GeeWorkerShape Shape, SpreadsheetRangeData Source,
    SpreadsheetModelParseOptions? Model, GeeWorkerOptions Options)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public SpreadsheetRangeData? Prediction { get; init; }
}

internal sealed record GeeWorkerOptions(RegressionFamily Family, RegressionLink? Link,
    GeeWorkingCorrelation Correlation, GeeStandardError StandardError, double Alpha,
    int MaximumIterations, double Epsilon, bool UseP, bool IncludeIntercept, double? Power,
    double? Dispersion, double ScalingFactor, bool Residuals, bool IterationDetails,
    double[]? InitialValues, int ClusterColumn, int VisitColumn, int WeightColumn, int OffsetColumn)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool FittedOutput { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool DiagnosticPlots { get; init; }

    internal static GeeWorkerOptions Capture(GeeAnalysisOptions o) => new(o.Family, o.Link, o.Correlation, o.StandardError,
        o.Alpha, o.MaximumIterations, o.Epsilon, o.UseP, o.IncludeIntercept, o.Power, o.Dispersion, o.ScalingFactor,
        o.Residuals, o.IterationDetails, o.InitialValues?.ToArray(), o.ClusterColumn, o.VisitColumn, o.WeightColumn, o.OffsetColumn)
        { FittedOutput = o.Diagnostics.Fitted, DiagnosticPlots = o.Diagnostics.Plots };

    internal GeeAnalysisOptions Bind() => (GeeAnalysisOptions)new GeeAnalysisOptions(Family, Link, Correlation, StandardError, Alpha, MaximumIterations, Epsilon,
        UseP, IncludeIntercept, Power, Dispersion, ScalingFactor, Residuals, IterationDetails, InitialValues,
        ClusterColumn, VisitColumn, WeightColumn, OffsetColumn).WithDiagnostics(new(FittedOutput, DiagnosticPlots));
}

internal static class GeeWorkerContract
{
    internal const int Version = 1;
    internal const int MaxCharacters = 24 * 1024 * 1024;
    private static readonly GeeWorkerJson Json = new(WorkerJsonOptions());

    internal static JsonSerializerOptions WorkerJsonOptions() => new()
    {
        IgnoreReadOnlyProperties = true,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        AllowDuplicateProperties = false,
        RespectRequiredConstructorParameters = true,
        MaxDepth = 16,
        Converters = { new Binary64(), new Utf16Text() }
    };

    internal static string Capture(SpreadsheetRangeData source, SpreadsheetModelParseOptions? model, GeeAnalysisOptions options)
    {
        ValidateRange(source);
        var shape = model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared;
        var wire = JsonSerializer.Serialize(new GeeWorkerRequest(Version, shape, source, model, GeeWorkerOptions.Capture(options))
            { Prediction = options.Prediction?.CopySource() }, Json.GeeWorkerRequest);
        CheckLength(wire);
        return wire;
    }

    internal static GeeWorkerRequest Decode(string wire)
    {
        CheckLength(wire);
        var request = JsonSerializer.Deserialize(wire, Json.GeeWorkerRequest);
        if (request is not { Version: Version, Source: not null, Options: not null } ||
            request.Shape != (request.Model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared)) throw new JsonException();
        ValidateRange(request.Source);
        if (request.Options.InitialValues is { Length: > 128 }) throw new JsonException();
        return request;
    }

    internal static OutputDocument Compute(GeeWorkerRequest request)
    {
        GeeAnalysisOptions options;
        try { options = (GeeAnalysisOptions)request.Options.Bind().WithPrediction(RegressionWorkerPrediction.Bind(request.Prediction)); }
        catch (SpreadsheetInputValidationException ex) { return RegressionWorkerPrediction.Faults(AnalysisIds.Gee, ex.Report); }
        if (request.Model is null)
            return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.Gee, request.Source, options));

        var preparation = GeeApplicationService.Prepare(request.Source, request.Model, options);
        if (preparation.Success)
            return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.Gee, preparation.Data, options));
        return OutputDocument.FromPreparedAnalysis(new AnalysisResultDocument(AnalysisIds.Gee, [], [], null, faults:
            preparation.Validation.Issues.Where(i => i.Severity == SpreadsheetValidationSeverity.Error)
                .Select(i => new AnalysisFault(i.Code, i.Message, i.FieldPath))));
    }

    internal static string EncodeResult(OutputDocument document)
    {
        try { return PortableOutputCodec.WriteDocument(document); }
        catch (ArgumentException) when (document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Code == "gee.unsafe-write"))
        {
            // An already ineligible report can still show its specification and inference
            // summary when optional tables exceed the separate portable transport bound.
            var retained = document.Artifacts.Where(item => item is OutputDiagnosticArtifact ||
                item.Id is "table-gee-specification" or "table-gee-coefficients" or "table-gee-model");
            return PortableOutputCodec.WriteDocument(new OutputDocument(retained.Append(new OutputDiagnosticArtifact(
                "gee-worker-output-budget", OutputDiagnosticSeverity.Warning, "gee.output.transport-budget",
                "Some tables exceed the background transport budget. Reduce the selected diagnostics or design size.", "output"))));
        }
    }

    internal static void CheckLength(string wire)
    {
        if (wire.Length is 0 or > MaxCharacters) throw new JsonException();
    }

    internal static void ValidateRange(SpreadsheetRangeData source)
    {
        if (source is null || source.RowCount is < 1 or > 10000 || source.ColumnCount < 1 ||
            (long)source.RowCount * source.ColumnCount > 250000 || source.Rows?.Count != source.RowCount ||
            source.Rows.Any(row => row?.Count != source.ColumnCount)) throw new JsonException();
    }

    private sealed class Binary64 : JsonConverter<double>
    {
        public override double Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
        {
            var text = reader.GetString();
            if (text is null || text.Length != 16 || !long.TryParse(text, NumberStyles.AllowHexSpecifier,
                CultureInfo.InvariantCulture, out long bits)) throw new JsonException();
            return BitConverter.Int64BitsToDouble(bits);
        }

        public override void Write(Utf8JsonWriter writer, double value, JsonSerializerOptions options) =>
            writer.WriteStringValue(BitConverter.DoubleToInt64Bits(value).ToString("x16", CultureInfo.InvariantCulture));
    }

    private sealed class Utf16Text : JsonConverter<string>
    {
        public override string Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
        {
            var bytes = reader.GetBytesFromBase64();
            if (bytes.Length % 2 != 0) throw new JsonException();
            return new string(MemoryMarshal.Cast<byte, char>(bytes));
        }

        public override void Write(Utf8JsonWriter writer, string value, JsonSerializerOptions options) =>
            writer.WriteBase64StringValue(MemoryMarshal.AsBytes(value.AsSpan()));
    }
}

[JsonSerializable(typeof(GeeWorkerRequest))]
internal partial class GeeWorkerJson : JsonSerializerContext;
