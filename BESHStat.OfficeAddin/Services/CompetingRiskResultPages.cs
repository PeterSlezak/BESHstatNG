using System.Buffers;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Security.Cryptography;
using System.Text;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

// Each payload is a bounded PortableOutputCodec document. The receiver builds the
// typed report incrementally and checks the final receipt before exposing it.
internal static class CompetingRiskResultPages
{
    internal const int MaximumPages = 1024;
    internal const int MaximumQueuedCharacters = 64 * 1024 * 1024;
    internal const string GeeReceiptId = "gee-worker-result-receipt";
    internal const string WorksheetReceiptId = "worksheet-worker-result-receipt";
    private const int TargetValues = 4096;
    private const int TargetCharacters = 1 << 20;
    private const long WorksheetResultBytes = 128L * 1024 * 1024;
    private const int StoredCellBytes = 64;
    // Keep the entire KW family through transport. The host still applies the
    // ordinary worksheet staging and user output limits to the visible prefix.
    private const int KruskalRetainedCells = 3_000_000;
    private const long KruskalRetainedBytes = 384L * 1024 * 1024;
    private static int RetainedCells(string? workflow) => workflow == KruskalWallisWorkerContract.Workflow
        ? KruskalRetainedCells : OfficeOutputPlanAdapter.MaximumPreparedCells;
    private static long RetainedBytes(string? workflow) => workflow == KruskalWallisWorkerContract.Workflow
        ? KruskalRetainedBytes : WorksheetResultBytes;
    private const string Prefix = "competing-risk-fragment-v1/";
    private static readonly CompetingRiskPageJson Json = new(new JsonSerializerOptions
        { UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow, AllowDuplicateProperties = false,
            RespectRequiredConstructorParameters = true, MaxDepth = 8 });

    private sealed record Source(OutputArtifact Artifact, ResultTableOutputModel? Model, TableSchema? Table);
    private sealed record Slice(int Artifact, int Row, int Column, int Rows, int Columns);

    internal static void Send(OutputDocument output, string receiptId, Action<int, int, string> publish)
    {
        foreach (var (sequence, total, page) in Encode(output, receiptId)) publish(sequence, total, page);
    }

    internal static IEnumerable<(int Sequence, int Total, string Document)> Encode(OutputDocument output, string receiptId,
        CorrespondenceTransferTiming? timing = null, bool browserDigest = false)
    {
        if (output.Artifacts.LastOrDefault() is not OutputDiagnosticArtifact receipt || receipt.Id != receiptId || !ValidReceipt(receipt))
            throw new ArgumentException("Missing final competing-risk receipt.");
        if (receiptId == WorksheetReceiptId && output.Artifacts.OfType<OutputTableArtifact>().Any(table => table.IsCompact))
        {
            foreach (var page in CorrespondenceResultPages.Encode(output, receipt, timing, browserDigest)) yield return page;
            yield break;
        }
        if (receipt.Code == "basic-regression") PortableOutputCodec.ValidateRegressionDiagnosticOutput(output);
        var sources = output.Artifacts.Select(artifact =>
        {
            if (artifact is not OutputTableArtifact table) return new Source(artifact, null, null);
            var model = table.Model;
            return new Source(artifact, model, new(model.RowCount, model.ColumnCount,
                model.TitleRows, model.HeaderTopRows, model.HeaderLeftColumns, model.FooterRows,
                model.IsResultTable, model.PvalueColumns.ToArray()));
        }).ToArray();
        if (sources.Length > ArtifactLimit(receipt.Code) || sources.Sum(source => source.Table is { } table ? (long)table.Rows * table.Columns : 0)
            > RetainedCells(receipt.Code))
            throw new ArgumentException("Competing-risk result exceeds the retained report staging budget.");
        var worksheetReply = receiptId == WorksheetReceiptId;
        var fragments = new List<Slice>();
        var remaining = RetainedBytes(receipt.Code);
        for (int ordinal = 0; ordinal < sources.Length; ordinal++)
        {
            if (sources[ordinal].Model is not { } model)
            {
                fragments.Add(new(ordinal, 0, 0, 0, 0));
                continue;
            }

            var width = model.ColumnCount;
            if (width < 1 || model.RowCount < 1) throw new ArgumentException("Empty competing-risk table.");
            var cells = checked(model.RowCount * width);
            if (worksheetReply && (remaining -= (long)StoredCellBytes * cells) < 0)
                throw new ArgumentException("The worksheet result exceeds the retained data resource limit.");
            for (int offset = 0; offset < cells;)
            {
                if (fragments.Count == MaximumPages) throw new ArgumentException("Competing-risk result exceeds the fragment budget.");
                var row = offset / width;
                var column = offset % width;
                var maximum = Math.Min(TargetValues, column == 0 ? cells - offset : width - column);
                int count = 0, characters = 0;
                for (; count < maximum; count++)
                {
                    var position = offset + count;
                    var value = model.Values[position / width, position % width];
                    var length = value is string text ? text.Length : 0;
                    if (length > 32767) throw new ArgumentException("A result cell exceeds Excel's text limit.");
                    characters += 128 + length * 4;
                    if (characters > TargetCharacters) break;
                }
                var rows = Math.Max(1, count / width);
                var columns = count >= width ? width : count;
                fragments.Add(new(ordinal, row, column, rows, columns));
                if (worksheetReply)
                    for (int r = 0; r < rows; r++)
                        for (int c = 0; c < columns; c++)
                            if (model.Values[row + r, column + c] is string text && (remaining -= 2L * text.Length) < 0)
                                throw new ArgumentException("The worksheet result exceeds the retained data resource limit.");
                offset += rows * columns;
            }
        }
        if (fragments.Count > MaximumPages) throw new ArgumentException("Competing-risk result exceeds the fragment budget.");

        long charactersSent = 0;
        for (int sequence = 0; sequence < fragments.Count; sequence++)
        {
            var slice = fragments[sequence];
            var source = sources[slice.Artifact];
            var artifact = source.Model is null ? source.Artifact : Split(source, slice);
            var fragment = new OutputDocument([artifact]);
            var payload = receipt.Code == "basic-regression"
                ? PortableOutputCodec.WriteWorksheetPage(fragment) : PortableOutputCodec.WriteDocument(fragment);
            if (worksheetReply && source.Model is null && (remaining -= 4L * payload.Length) < 0)
                throw new ArgumentException("The worksheet result exceeds the retained data resource limit.");
            var header = new CompetingRiskPage(receipt.Message, receipt.Code, sequence, fragments.Count, slice.Artifact,
                source.Artifact.Id, slice.Row, slice.Column, source.Table,
                receiptId == WorksheetReceiptId ? PayloadDigest(payload) : null);
            var page = Prefix + JsonSerializer.Serialize(header, Json.CompetingRiskPage) + "\n" + payload;
            charactersSent += page.Length;
            if (page.Length > PortableOutputCodec.MaximumCharacters || !worksheetReply && charactersSent > MaximumQueuedCharacters)
                throw new ArgumentException("Competing-risk result exceeds the transport character budget.");
            yield return (sequence, fragments.Count, page);
        }
    }

    private static OutputTableArtifact Split(Source source, Slice slice)
    {
        var model = source.Model!;
        var values = new object?[slice.Rows, slice.Columns];
        for (int row = 0; row < slice.Rows; row++)
            for (int column = 0; column < slice.Columns; column++)
                values[row, column] = model.Values[slice.Row + row, slice.Column + column];

        var roles = model.PvalueCells.Select(cell => new ResultTableCellAddress(
            cell.BodyRow + model.TitleRows + model.HeaderTopRows - slice.Row,
            cell.BodyColumn + model.HeaderLeftColumns - slice.Column)).Where(cell =>
                cell.BodyRow >= 1 && cell.BodyRow <= slice.Rows && cell.BodyColumn >= 1 && cell.BodyColumn <= slice.Columns);
        return new(source.Artifact.Id, new ResultTableOutputModel(values, pvalueCells: roles), source.Artifact.Caption);
    }

    internal static OutputDocument Read(string[] pages, string receiptId)
    {
        if (pages.Length is < 1 or > MaximumPages ||
            pages.Any(page => page is null || page.Length is < 1 or > PortableOutputCodec.MaximumCharacters) ||
            pages.Sum(page => (long)page.Length) > MaximumQueuedCharacters)
            throw new FormatException("Invalid competing-risk result page budget.");
        return ReadAsync(pages.Length, index => ValueTask.FromResult(pages[index]), receiptId).GetAwaiter().GetResult();
    }

    internal static async Task<OutputDocument> ReadAsync(int count, Func<int, ValueTask<string>> take, string receiptId,
        string? operation = null, Action? verifiedProgress = null, string? workflow = null, string? reportProfile = null,
        Action<int>? correspondenceTransferStarted = null, CorrespondenceTransferTiming? timing = null, bool browserVerifiedDigest = false)
    {
        if (count is < 1 or > MaximumPages) throw Invalid();
        try
        {
            var first = await take(0);
            var header = ReadPageHeader(first, out _);
            ValueTask<string> Read(int index) => index == 0 ? ValueTask.FromResult(first) : take(index);
            if (header.Profile is not null)
            {
                if (receiptId != WorksheetReceiptId || workflow != MultivariateWorkerContract.Workflow ||
                    !Guid.TryParseExact(operation, "N", out _) || header.Profile != reportProfile ||
                    reportProfile is not (CorrespondenceResultPages.Simple or CorrespondenceResultPages.Indicator))
                    throw Invalid();
                return await CorrespondenceResultPages.ReadAsync(count, Read, operation, reportProfile, verifiedProgress,
                    correspondenceTransferStarted, timing, browserVerifiedDigest);
            }
            return await JoinAsync(count, Read, receiptId, operation, verifiedProgress, workflow);
        }
        catch (Exception ex) when (ex is JsonException or ArgumentException or OverflowException)
        { throw new FormatException("Invalid competing-risk result fragments.", ex); }
    }

    private static async Task<OutputDocument> JoinAsync(int count, Func<int, ValueTask<string>> take, string receiptId, string? operation,
        Action? verifiedProgress, string? workflow)
    {
        var worksheetReply = receiptId == WorksheetReceiptId;
        if (worksheetReply && (workflow is null || operation is null || !WorksheetWorkerRequest.Supports(workflow)))
            throw Invalid();
        var artifacts = new List<OutputArtifact>();
        var ids = new HashSet<string>(StringComparer.Ordinal);
        CompetingRiskPage? parent = null, first = null;
        object?[,]? values = null;
        string? caption = null;
        var roles = new List<ResultTableCellAddress>();
        int offset = 0;
        long stagedCells = 0, characters = 0;
        var remaining = RetainedBytes(workflow);
        for (int sequence = 0; sequence < count; sequence++)
        {
            var page = await take(sequence);
            if (page is null || page.Length is < 1 or > PortableOutputCodec.MaximumCharacters ||
                !worksheetReply && (characters += page.Length) > MaximumQueuedCharacters) throw Invalid();
            var (header, payload) = ReadPage(page);
            if (header.Profile is not null || header.Rows != 0 || header.Columns != 0 || header.Caption is not null ||
                header.Sequence != sequence || header.Total != count ||
                header.Ordinal != artifacts.Count || header.Ordinal >= ArtifactLimit(header.Method) || !Guid.TryParseExact(header.Run, "N", out _) ||
                (operation is not null && header.Run != operation) ||
                (worksheetReply ? header.Method != workflow :
                    receiptId == GeeReceiptId ? header.Method != AnalysisIds.Gee || header.Run != operation :
                    header.Method is not (AnalysisIds.AalenJohansen or AnalysisIds.FineGray)))
                throw Invalid();
            first ??= header;
            if (first.Run != header.Run || first.Method != header.Method) throw Invalid();
            if (worksheetReply && !string.Equals(header.Digest, PayloadDigest(payload), StringComparison.Ordinal))
                throw Invalid();
            var decoded = workflow == "basic-regression"
                ? PortableOutputCodec.ReadWorksheetPage(payload) : PortableOutputCodec.ReadDocument(payload);
            if (decoded.Artifacts.Count != 1 || decoded.Artifacts[0].Id != header.Id) throw Invalid();
            var artifact = decoded.Artifacts[0];
            if (artifact is not OutputTableArtifact)
            {
                if (worksheetReply && (remaining -= 4L * payload.Length) < 0) throw Invalid();
                if (parent is not null || header.Table is not null || header.Row != 0 || header.Column != 0 ||
                    !ids.Add(artifact.Id) || (artifact.Id == receiptId &&
                        (artifact is not OutputDiagnosticArtifact diagnostic || sequence != count - 1 ||
                            diagnostic.Message != first.Run || diagnostic.Code != first.Method)) ||
                    (!worksheetReply && receiptId != GeeReceiptId && artifact is not OutputDiagnosticArtifact &&
                        !CompetingRiskWorkerContract.IsCurvePlot(artifact, header.Method)))
                    throw Invalid();
                artifacts.Add(artifact);
                verifiedProgress?.Invoke();
                continue;
            }

            if (artifact is not OutputTableArtifact fragment || header.Table is not { } schema ||
                schema.Rows is < 1 or > 1048576 || schema.Columns is < 1 or > 16384 ||
                schema.Titles < 0 || schema.Headers < 0 || schema.Footers < 0 ||
                (long)schema.Titles + schema.Headers + schema.Footers > schema.Rows ||
                schema.Left < 0 || schema.Left > schema.Columns || schema.ProbabilityColumns is null)
                throw Invalid();
            if (parent is null)
            {
                stagedCells += (long)schema.Rows * schema.Columns;
                if (stagedCells > RetainedCells(workflow) || !ids.Add(header.Id) ||
                    worksheetReply && (remaining -= (long)StoredCellBytes * schema.Rows * schema.Columns) < 0 ||
                    schema.ProbabilityColumns.Any(column => column < 1 || column > schema.Columns - schema.Left) ||
                    schema.ProbabilityColumns.Distinct().Count() != schema.ProbabilityColumns.Length)
                    throw Invalid();
                parent = header;
                caption = artifact.Caption;
                values = new object?[schema.Rows, schema.Columns];
                roles.Clear();
                offset = 0;
            }
            else if (parent.Id != header.Id || caption != artifact.Caption ||
                !SameSchema(parent.Table!, schema)) throw Invalid();

            var piece = fragment.Model;
            if (header.Row != offset / schema.Columns || header.Column != offset % schema.Columns ||
                piece.RowCount < 1 || piece.RowCount > schema.Rows - header.Row ||
                piece.ColumnCount < 1 || piece.ColumnCount > schema.Columns - header.Column ||
                (piece.RowCount > 1 && (header.Column != 0 || piece.ColumnCount != schema.Columns)) ||
                (long)piece.RowCount * piece.ColumnCount > TargetValues ||
                piece.TitleRows != 0 || piece.HeaderTopRows != 0 || piece.HeaderLeftColumns != 0 ||
                piece.FooterRows != 0 || !piece.IsResultTable || piece.PvalueColumns.Count != 0)
                throw Invalid();
            foreach (var role in piece.PvalueCells)
            {
                int row = header.Row + role.BodyRow - schema.Titles - schema.Headers;
                int column = header.Column + role.BodyColumn - schema.Left;
                if (role.BodyRow < 1 || role.BodyRow > piece.RowCount || role.BodyColumn < 1 || role.BodyColumn > piece.ColumnCount ||
                    row < 1 || row > schema.Rows - schema.Titles - schema.Headers - schema.Footers ||
                    column < 1 || column > schema.Columns - schema.Left) throw Invalid();
                roles.Add(new(row, column));
            }
            for (int row = 0; row < piece.RowCount; row++)
                for (int column = 0; column < piece.ColumnCount; column++)
                {
                    var value = piece.Values[row, column];
                    if (worksheetReply && value is string text && (remaining -= 2L * text.Length) < 0) throw Invalid();
                    values![header.Row + row, header.Column + column] = value;
                }
            offset += piece.RowCount * piece.ColumnCount;
            if (offset == schema.Rows * schema.Columns)
            {
                artifacts.Add(new OutputTableArtifact(header.Id, new ResultTableOutputModel(values, schema.Headers,
                    schema.Left, schema.Footers, schema.ProbabilityColumns, schema.Titles, schema.Results, roles), caption));
                parent = null;
                values = null;
            }
            verifiedProgress?.Invoke();
        }
        if (parent is not null || artifacts.LastOrDefault()?.Id != receiptId) throw Invalid();
        if (worksheetReply || receiptId == GeeReceiptId) artifacts.RemoveAt(artifacts.Count - 1);
        var result = new OutputDocument(artifacts);
        if (workflow == "basic-regression")
        {
            try { PortableOutputCodec.ValidateRegressionDiagnosticOutput(result); }
            catch (ArgumentException) { throw Invalid(); }
        }
        return result;
    }

    private static bool ValidReceipt(OutputDiagnosticArtifact receipt) =>
        Guid.TryParseExact(receipt.Message, "N", out _) &&
        (receipt.Id == WorksheetReceiptId ? WorksheetWorkerRequest.Supports(receipt.Code) :
            receipt.Id == GeeReceiptId ? receipt.Code == AnalysisIds.Gee :
            receipt.Code is AnalysisIds.AalenJohansen or AnalysisIds.FineGray);

    private static int ArtifactLimit(string method) =>
        method == AnalysisIds.Gee ? 64 : WorksheetWorkerRequest.Supports(method) ? 65 : 24;

    internal static bool SameSchema(TableSchema left, TableSchema right) =>
        left.Rows == right.Rows && left.Columns == right.Columns && left.Titles == right.Titles &&
        left.Headers == right.Headers && left.Left == right.Left && left.Footers == right.Footers &&
        left.Results == right.Results && left.ProbabilityColumns.SequenceEqual(right.ProbabilityColumns);

    private static FormatException Invalid() => new("Incomplete or inconsistent competing-risk result fragments.");

    internal static (CompetingRiskPage Header, string Payload) ReadPage(string? page)
    {
        var header = ReadPageHeader(page, out int payloadStart);
        return (header, page![payloadStart..]);
    }

    internal static CompetingRiskPage ReadPageHeader(string? page, out int payloadStart)
    {
        if (page is null || page.Length is < 1 or > PortableOutputCodec.MaximumCharacters) throw Invalid();
        var lineEnd = page.IndexOf('\n');
        if (!page.StartsWith(Prefix, StringComparison.Ordinal) || lineEnd <= Prefix.Length || lineEnd > 4096) throw Invalid();
        var header = JsonSerializer.Deserialize(page.AsSpan(Prefix.Length, lineEnd - Prefix.Length), Json.CompetingRiskPage);
        payloadStart = lineEnd + 1;
        return header ?? throw Invalid();
    }

    internal static string WritePage(CompetingRiskPage header, string payload)
    {
        var line = Prefix + JsonSerializer.Serialize(header, Json.CompetingRiskPage);
        if (line.Length > 4096 || (long)line.Length + 1 + payload.Length > PortableOutputCodec.MaximumCharacters) throw Invalid();
        return line + "\n" + payload;
    }

    internal static string PayloadDigest(string payload) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(payload)));

    internal static string PayloadDigest(ReadOnlySpan<char> payload)
    {
        int length = Encoding.UTF8.GetByteCount(payload);
        var rented = ArrayPool<byte>.Shared.Rent(length);
        var encoded = rented.AsSpan(0, length);
        try
        {
            Encoding.UTF8.GetBytes(payload, encoded);
            Span<byte> digest = stackalloc byte[32];
            SHA256.HashData(encoded, digest);
            return Convert.ToHexString(digest);
        }
        finally
        {
            encoded.Clear();
            ArrayPool<byte>.Shared.Return(rented);
        }
    }
}

internal sealed record TableSchema(int Rows, int Columns, int Titles, int Headers, int Left,
    int Footers, bool Results, int[] ProbabilityColumns);
internal sealed record CompetingRiskPage(string Run, string Method, int Sequence, int Total, int Ordinal,
    string Id, int Row, int Column, TableSchema? Table, [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Digest = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Profile = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] int Rows = 0,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] int Columns = 0,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Caption = null);

[JsonSerializable(typeof(CompetingRiskPage))]
internal partial class CompetingRiskPageJson : JsonSerializerContext;

