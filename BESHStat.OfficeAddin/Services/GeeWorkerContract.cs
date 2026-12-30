using System.Globalization;
using System.Buffers;
using System.Buffers.Text;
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
    internal const int FragmentBytes = 512 * 1024;
    // Distinct from the worksheet cohort budget. This bounds the encoded buffers
    // held alongside the decoded 64 MiB snapshot and includes typed wire overhead.
    internal const int MaximumEncodedBytes = 160 * 1024 * 1024;
    private static readonly GeeWorkerJson Json = new(WorkerJsonOptions());

    internal static JsonSerializerOptions WorkerJsonOptions(bool parseContiguousNumbers = false) => new()
    {
        IgnoreReadOnlyProperties = true,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        AllowDuplicateProperties = false,
        RespectRequiredConstructorParameters = true,
        MaxDepth = 16,
        Converters = { new Binary64(parseContiguousNumbers), new Utf16Text(parseContiguousNumbers) }
    };

    internal static string Capture(SpreadsheetRangeData source, SpreadsheetModelParseOptions? model, GeeAnalysisOptions options)
    {
        var wire = JsonSerializer.Serialize(PrepareRequest(source, model, options), Json.GeeWorkerRequest);
        CheckLength(wire);
        return wire;
    }

    internal static GeeWorkerRequest PrepareRequest(SpreadsheetRangeData source, SpreadsheetModelParseOptions? model, GeeAnalysisOptions options)
    {
        var prediction = options.Prediction?.CopySource();
        ValidateRanges(source, prediction);
        var shape = model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared;
        return new GeeWorkerRequest(Version, shape, source, model, GeeWorkerOptions.Capture(options))
            { Prediction = prediction };
    }

    internal static GeeWorkerRequest Decode(string wire)
    {
        CheckLength(wire);
        return ValidateRequest(JsonSerializer.Deserialize(wire, Json.GeeWorkerRequest));
    }

    internal static GeeWorkerRequest DecodeFragments(ReadOnlySequence<byte> utf8)
    {
        var reader = new Utf8JsonReader(utf8, new JsonReaderOptions { MaxDepth = 16 });
        var request = ValidateRequest(JsonSerializer.Deserialize(ref reader, Json.GeeWorkerRequest));
        if (reader.Read()) throw new JsonException();
        return request;
    }

    private static GeeWorkerRequest ValidateRequest(GeeWorkerRequest? request)
    {
        if (request is not { Version: Version, Source: not null, Options: not null } ||
            request.Shape != (request.Model is null ? GeeWorkerShape.Range : GeeWorkerShape.Prepared)) throw new JsonException();
        ValidateRanges(request.Source, request.Prediction);
        if (request.Options.InitialValues is { Length: > 128 }) throw new JsonException();
        return request;
    }

    internal static Task SendFragmentsAsync(GeeWorkerRequest request, Func<string, CancellationToken, Task> send,
        CancellationToken cancellation) => SendFragmentsAsync(request, Json.GeeWorkerRequest, send, cancellation);

    internal static async Task SendFragmentsAsync<T>(T request, System.Text.Json.Serialization.Metadata.JsonTypeInfo<T> type,
        Func<string, CancellationToken, Task> send, CancellationToken cancellation)
    {
        using var stream = new FragmentStream(send);
        await JsonSerializer.SerializeAsync(stream, request, type, cancellation);
        await stream.SendAsync(cancellation);
    }

    private sealed class FragmentStream(Func<string, CancellationToken, Task> send) : Stream
    {
        private readonly byte[] buffer = new byte[FragmentBytes];
        private int used;
        private int encoded;
        public override async ValueTask WriteAsync(ReadOnlyMemory<byte> input, CancellationToken cancellationToken = default)
        {
            encoded = checked(encoded + input.Length);
            if (encoded > MaximumEncodedBytes) throw new JsonException("The worksheet input exceeds worker memory capacity.");
            while (!input.IsEmpty)
            {
                var count = Math.Min(input.Length, buffer.Length - used);
                input[..count].CopyTo(buffer.AsMemory(used));
                used += count;
                input = input[count..];
                if (used == buffer.Length) await SendAsync(cancellationToken);
            }
        }
        internal async Task SendAsync(CancellationToken cancellation)
        {
            cancellation.ThrowIfCancellationRequested();
            if (used == 0) return;
            await send(Convert.ToBase64String(buffer, 0, used), cancellation);
            used = 0;
        }
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    internal static OutputDocument Compute(GeeWorkerRequest request, Action? prepared = null)
    {
        GeeAnalysisOptions options;
        try { options = (GeeAnalysisOptions)request.Options.Bind().WithPrediction(RegressionWorkerPrediction.Bind(request.Prediction)); }
        catch (SpreadsheetInputValidationException ex) { return RegressionWorkerPrediction.Faults(AnalysisIds.Gee, ex.Report); }
        if (request.Model is null)
            return OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.Gee, request.Source, options));

        var preparation = GeeApplicationService.Prepare(request.Source, request.Model, options);
        prepared?.Invoke();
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

    internal static void ValidateRange(SpreadsheetRangeData source) => ValidateRanges(source, null);

    internal static void ValidateRanges(SpreadsheetRangeData source, SpreadsheetRangeData? prediction, SpreadsheetRangeData? third = null)
    {
        long remaining = WorkbookAdapter.SnapshotBytes;
        ValidateRange(source, ref remaining);
        if (prediction is not null) ValidateRange(prediction, ref remaining);
        if (third is not null) ValidateRange(third, ref remaining);
    }

    internal static void ValidateSimpleCorrespondenceRange(SpreadsheetRangeData source)
    {
        long remaining = WorkbookAdapter.SnapshotBytes;
        var budget = new CorrespondenceSnapshotBudget(source.RowCount, (long)source.RowCount * source.ColumnCount);
        if (!budget.Fits) throw new JsonException("Invalid range dimensions or worksheet snapshot too large.");
        ValidateRange(source, ref remaining, budget);
    }

    private static void ValidateRange(SpreadsheetRangeData source, ref long remaining, CorrespondenceSnapshotBudget? budget = null)
    {
        // Check Excel geometry separately from the detached snapshot and wire budgets.
        // Both sender and receiver enforce the same limits, regardless of the user option.
        if (source is null || source.RowCount < 1 || source.ColumnCount < 1 ||
            source.StartRow < 0 || source.StartColumn < 0 ||
            (long)Math.Max(1, source.StartRow) + source.RowCount - 1 > SpreadsheetRangeAddress.ExcelMaxRows ||
            (long)Math.Max(1, source.StartColumn) + source.ColumnCount - 1 > SpreadsheetRangeAddress.ExcelMaxColumns ||
            (long)source.RowCount * source.ColumnCount > remaining / WorkbookAdapter.SnapshotCellBytes ||
            source.Rows?.Count != source.RowCount)
            throw new JsonException("Invalid range dimensions or worksheet snapshot too large.");

        foreach (var row in source.Rows)
        {
            if (row?.Count != source.ColumnCount)
                throw new JsonException("The worksheet snapshot is not rectangular.");
            foreach (var cell in row)
            {
                if (cell is null || (budget is not null
                    ? !budget.Admit(cell)
                    : (remaining -= WorkbookAdapter.SnapshotCellCost(cell)) < 0))
                    throw new JsonException("Invalid cell or worksheet snapshot too large.");
            }
        }
    }

    private sealed class Binary64(bool parseContiguousNumbers) : JsonConverter<double>
    {
        public override double Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
        {
            // The multivariate worksheet can carry many binary64 values. Most tokens
            // are entirely in one fragment and can avoid allocating a UTF-16 string.
            if (parseContiguousNumbers && reader.TokenType == JsonTokenType.String &&
                !reader.ValueIsEscaped && !reader.HasValueSequence && reader.ValueSpan.Length == 16 &&
                Utf8Parser.TryParse(reader.ValueSpan, out ulong raw, out var consumed, 'X') && consumed == 16)
                return BitConverter.Int64BitsToDouble(unchecked((long)raw));
            var text = reader.GetString();
            if (text is null || text.Length != 16 || !long.TryParse(text, NumberStyles.AllowHexSpecifier,
                CultureInfo.InvariantCulture, out long bits)) throw new JsonException();
            return BitConverter.Int64BitsToDouble(bits);
        }

        public override void Write(Utf8JsonWriter writer, double value, JsonSerializerOptions options) =>
            writer.WriteStringValue(BitConverter.DoubleToInt64Bits(value).ToString("x16", CultureInfo.InvariantCulture));
    }

    private sealed class Utf16Text(bool shareGeneralFormat) : JsonConverter<string>
    {
        public override string Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
        {
            if (shareGeneralFormat && reader.TokenType == JsonTokenType.String &&
                reader.ValueTextEquals("RwBlAG4AZQByAGEAbAA="u8)) return CorrespondenceSnapshotBudget.General;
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
