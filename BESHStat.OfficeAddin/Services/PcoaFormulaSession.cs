using System.Diagnostics;
using System.Runtime.InteropServices.JavaScript;
using System.Runtime.Versioning;
using System.Text.Json;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal sealed class PcoaFormulaSession
{
    internal const int MaximumPacketCharacters = 8 * 1024 * 1024;
    private readonly PcoaHandleStore handles;
    private readonly Func<long> clock;
    private readonly string scope = Guid.NewGuid().ToString("N");
    private readonly Dictionary<string, Offer> offers = new(StringComparer.Ordinal);
    private sealed record Offer(string Key, PcoaAnalysisResult Model, long Created);
    private const int MaximumOffers = 16;

    internal PcoaFormulaSession(Func<long>? clock = null)
    {
        this.clock = clock ?? Stopwatch.GetTimestamp;
        handles = new PcoaHandleStore(this.clock);
    }

    private void PruneOffers()
    {
        long now = clock();
        foreach (var item in offers.Where(item => now - item.Value.Created >= 60L * Stopwatch.Frequency).ToArray())
            offers.Remove(item.Key);
    }

    internal bool Accept(string id, string key)
    {
        PruneOffers();
        if (!offers.TryGetValue(id, out var offer) || !string.Equals(key, offer.Key, StringComparison.Ordinal))
            return false;
        offers.Remove(id);
        handles.PublishReserved(scope, offer.Key, offer.Model);
        return true;
    }

    internal void Cancel(string id) => offers.Remove(id);

    internal string Dispatch(string packet, string? id = null)
    {
        if (packet.Length is 0 or > MaximumPacketCharacters) return Error("#VALUE!");
        try
        {
            using var json = JsonDocument.Parse(packet, new JsonDocumentOptions { MaxDepth = 8 });
            var request = json.RootElement;
            if (request.ValueKind != JsonValueKind.Object || !request.TryGetProperty("version", out var version) ||
                !version.TryGetInt32(out int major) || major != 1 ||
                !request.TryGetProperty("operation", out var name) || name.ValueKind != JsonValueKind.String ||
                !request.TryGetProperty("args", out var args) || args.ValueKind != JsonValueKind.Array)
                return Error("#VALUE!");
            JsonElement Arg(int index) => index < args.GetArrayLength() ? args[index] : default;
            var operation = name.GetString();
            var inputLimit = Limit(request, "inputLimit", PreferenceSnapshot.OfficeInputDefault);
            var outputLimit = Limit(request, "outputLimit", PreferenceSnapshot.PortableOutputDefault);
            if (operation is "fit" or "scores-direct")
            {
                if (args.GetArrayLength() is < 1 or > 12) return Error("#VALUE!");
                if (operation == "fit")
                {
                    if (string.IsNullOrEmpty(id) || id.Length > 40) return Error("#VALUE!");
                    PruneOffers();
                    if (offers.ContainsKey(id) || offers.Count >= MaximumOffers) return Error("#N/A");
                }
                var options = PcoaWorksheetContract.ReadOptions(Cell(Arg(1)), Cell(Arg(2)), Cell(Arg(3)),
                    Cell(Arg(4)), Cell(Arg(5)), Cell(Arg(6)), Cell(Arg(9)), Cell(Arg(10)), Cell(Arg(11)));
                if (RangeCells(Arg(0)) + RangeCells(Arg(7)) + RangeCells(Arg(8)) > inputLimit)
                    return Error("#NUM!");
                var data = ReadBlock(Arg(0), 70000, (rows, columns) => PcoaApplicationService.CheckSelection(rows, columns, options));
                var model = PcoaApplicationService.Fit(data, options, OptionalBlock(Arg(7), 128), OptionalBlock(Arg(8), 128), formulaIds: true);
                if (operation == "scores-direct")
                    return Spill(PcoaWorksheetContract.Project(model, "scores", maximumCells: outputLimit), outputLimit);
                var offer = PcoaHandleStore.ReserveKey();
                offers.Add(id!, new(offer, model, clock()));
                return JsonSerializer.Serialize(new { version = 1, offer });
            }
            if (operation is "discard" && args.GetArrayLength() == 1 && Arg(0).ValueKind == JsonValueKind.String)
            {
                handles.Invalidate(scope, Arg(0).GetString());
                return JsonSerializer.Serialize(new { version = 1, discarded = true });
            }
            var argumentCount = operation switch {
                "summary" or "pairs" => 1,
                "eigen" => 2,
                "scores" or "matrix" or "vectors" => 3,
                _ => 0
            };
            if (argumentCount == 0 || args.GetArrayLength() is 0 || args.GetArrayLength() > argumentCount)
                return Error("#VALUE!");
            var handle = Cell(Arg(0));
            var existing = handles.Read(scope, handle.Kind == SpreadsheetCellKind.Text ? handle.TextValue : null);
            if (existing is null) return Error("#N/A");
            var choice = operation == "vectors" ? null : Cell(Arg(1));
            if (operation == "vectors" && RangeCells(Arg(1)) > inputLimit) return Error("#NUM!");
            var descriptors = operation == "vectors" ? OptionalBlock(Arg(1), 66048) : null;
            return Spill(PcoaWorksheetContract.Project(existing, operation, choice, Cell(Arg(2)), descriptors, maximumCells: outputLimit), outputLimit);
        }
        catch (NativeCellError error) { return Error(error.Code); }
        catch (ArithmeticException) { return Error("#NUM!"); }
        catch (Exception error) when (error is JsonException or ArgumentException or InvalidOperationException or FormatException)
        {
            return Error("#VALUE!");
        }
    }

    private static string Error(string code) => JsonSerializer.Serialize(new { version = 1, error = code });

    private static long Limit(JsonElement request, string property, long fallback) =>
        request.TryGetProperty(property, out var supplied) && supplied.TryGetInt64(out long value) &&
        value is > 0 and <= 17179869184L ? value : fallback;

    private static long RangeCells(JsonElement range) =>
        range.ValueKind == JsonValueKind.Array && range.GetArrayLength() > 0 && range[0].ValueKind == JsonValueKind.Array
        ? (long)range.GetArrayLength() * range[0].GetArrayLength()
        : 0L;

    private static string Spill(object[,] grid, long outputLimit)
    {
        if (grid.LongLength > outputLimit) return Error("#NUM!");
        long characters = 32 + (long)grid.GetLength(0) * 2;
        var encoded = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var value in grid)
        {
            if (value is string text)
            {
                if (!encoded.TryGetValue(text, out int size))
                {
                    size = JsonEncodedText.Encode(text).EncodedUtf8Bytes.Length;
                    encoded.Add(text, size);
                }
                characters += size + 3;
            }
            else characters += 32;
            if (characters > MaximumPacketCharacters) return Error("#NUM!");
        }
        var rows = new object?[grid.GetLength(0)][];
        for (int i = 0; i < rows.Length; i++)
        {
            rows[i] = new object?[grid.GetLength(1)];
            for (int j = 0; j < rows[i].Length; j++) rows[i][j] = grid[i, j] ?? "";
        }
        var packet = JsonSerializer.Serialize(new { version = 1, value = rows });
        return packet.Length > MaximumPacketCharacters ? Error("#NUM!") : packet;
    }

    private static SpreadsheetRangeData? OptionalBlock(JsonElement input, int maximum)
    {
        if (input.ValueKind is JsonValueKind.Undefined or JsonValueKind.Null) return null;
        if (input.ValueKind == JsonValueKind.Array && input.GetArrayLength() == 1 &&
            input[0].ValueKind == JsonValueKind.Array && input[0].GetArrayLength() == 1 &&
            (input[0][0].ValueKind == JsonValueKind.Null ||
             input[0][0].ValueKind == JsonValueKind.String && input[0][0].GetString() == ""))
            return null;
        return ReadBlock(input, maximum);
    }

    private static SpreadsheetRangeData ReadBlock(JsonElement input, int maximum, Action<int,int>? check = null)
    {
        if (input.ValueKind != JsonValueKind.Array || input.GetArrayLength() == 0 ||
            input[0].ValueKind != JsonValueKind.Array)
            throw new ArgumentException("Expected a rectangular worksheet matrix.");
        var rows = input.GetArrayLength();
        var columns = input[0].GetArrayLength();
        if (columns == 0 || (long)rows * columns > maximum)
            throw new ArgumentException("The selected matrix exceeds capacity.");
        check?.Invoke(rows, columns);
        var result = new SpreadsheetRangeData { RowCount = rows, ColumnCount = columns };
        foreach (var row in input.EnumerateArray())
        {
            if (row.ValueKind != JsonValueKind.Array || row.GetArrayLength() != columns)
                throw new ArgumentException("Expected a rectangular worksheet matrix.");
            var values = new List<SpreadsheetCellValue>(columns);
            foreach (var cell in row.EnumerateArray()) values.Add(Cell(cell));
            result.Rows.Add(values);
        }
        return result;
    }

    private static SpreadsheetCellValue Cell(JsonElement cell) => cell.ValueKind switch
    {
        JsonValueKind.Undefined or JsonValueKind.Null => SpreadsheetCellValue.BlankCell(),
        JsonValueKind.Number => SpreadsheetCellValue.NumberCell(cell.GetDouble()),
        JsonValueKind.String => SpreadsheetCellValue.TextCell(cell.GetString()),
        JsonValueKind.False => SpreadsheetCellValue.BooleanCell(false),
        JsonValueKind.True => SpreadsheetCellValue.BooleanCell(true),
        JsonValueKind.Object when cell.TryGetProperty("excelError", out var code) &&
            code.ValueKind == JsonValueKind.String && IsNativeError(code.GetString()) => throw new NativeCellError(code.GetString()!),
        _ => throw new ArgumentException("Expected a typed worksheet scalar.")
    };

    private static bool IsNativeError(string? code) =>
        code is "#REF!" or "#VALUE!" or "#NUM!" or "#N/A" or "#DIV/0!" or "#NULL!" or "#NAME?";

    private sealed class NativeCellError(string code) : Exception
    {
        internal string Code { get; } = code;
    }
}

[SupportedOSPlatform("browser")]
internal static partial class PcoaFormulaWorkerEntry
{
    private static readonly PcoaFormulaSession Session = new();

    [JSExport]
    internal static string Dispatch(string packet, string id) => Session.Dispatch(packet, id);

    [JSExport]
    internal static bool Accept(string id, string key) => Session.Accept(id, key);

    [JSExport]
    internal static void Cancel(string id) => Session.Cancel(id);
}
