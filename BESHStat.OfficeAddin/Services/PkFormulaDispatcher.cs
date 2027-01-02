using System.Runtime.InteropServices.JavaScript;
using System.Runtime.Versioning;
using System.Text;
using System.Text.Json;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.Nca;

namespace BESHStat.OfficeAddin.Services;

[SupportedOSPlatform("browser")]
internal static partial class PkFormulaEntry
{
    private static readonly PkFormulaDispatcher Dispatcher = new();

    [JSExport]
    internal static string BuildIdentity() => GeeWorkerEntry.BuildIdentity();

    [JSExport]
    internal static string Dispatch(string wire) => Dispatcher.Dispatch(wire);
}

/// <summary>One instance per formula worker. The browser bridge verifies the Office runtime and supplies its scope.</summary>
internal sealed class PkFormulaDispatcher
{
    internal const int Version = 1;
    internal const int SpillSchemaVersion = 1;
    internal const int MaxWireBytes = 24 * 1024 * 1024;
    internal const int MaxOutputCells = OfficeOutputPlanAdapter.MaximumPreparedCells;
    internal const int MaxInputCells = InputSizeLimits.OfficeSnapshotBytes / InputSizeLimits.OfficeSnapshotCellBytes;
    private readonly NcaFormulaStore store = new();

    internal string Dispatch(string wire)
    {
        if (wire.Length > MaxWireBytes || Encoding.UTF8.GetByteCount(wire) > MaxWireBytes)
            return string.Empty;
        string? workbook = null;
        string? producer = null;
        try
        {
            using var json = JsonDocument.Parse(wire, new JsonDocumentOptions { MaxDepth = 8 });
            var request = json.RootElement;
            if (request.ValueKind != JsonValueKind.Object || !request.TryGetProperty("version", out var version) ||
                !version.TryGetInt32(out int received) || received != Version)
                return string.Empty;
            workbook = Scope(request);
            string? operation = Text(request, "operation");
            bool isProducer = operation == "PKNCA" && workbook != null;
            if (isProducer)
                producer = Text(request, "producer", 160);
            if (operation is null)
                return string.Empty;
            string? rejected = Text(request, "rejected");
            if (rejected is "#VALUE!" or "#NUM!" or "#N/A")
            {
                if (isProducer && producer != null) store.InvalidateProducer(workbook!, producer);
                return Error(rejected);
            }
            if (!request.TryGetProperty("args", out var arguments) || arguments.ValueKind != JsonValueKind.Array ||
                arguments.GetArrayLength() > 16)
                throw new JsonException();
            var limits = ReadLimits(request);
            long inputLimit = Math.Min(limits.Input.Maximum!.Value, MaxInputCells);
            long outputLimit = Math.Min(limits.Output.Maximum!.Value, MaxOutputCells);
            var budget = new Budget(inputLimit);
            var args = arguments.EnumerateArray().Select(arg => DecodeArgument(arg, budget)).ToArray();
            var result = operation == NcaFormulaCatalog.ParametersId
                ? store.ReadParameterSpill(args, workbook, inputLimit, outputLimit)
                : store.Invoke(operation, args, workbook, producer, inputLimit, outputLimit);
            return result switch
            {
                SpreadsheetExcelErrorValue error => Error(error.Code, error.RawText, error.NativeCode),
                double number when double.IsFinite(number) => Write("number", number),
                string token => Write("handle", token),
                NcaParameterSpill spill when spill.Cells.Length <= outputLimit => WriteSpill(spill),
                _ => Error("#NUM!")
            };
        }
        catch (FormulaLimitException)
        {
            if (workbook != null && producer != null) store.InvalidateProducer(workbook, producer);
            return Error("#NUM!");
        }
        catch (Exception error) when (error is JsonException or InvalidOperationException or FormatException or ArgumentException)
        {
            if (workbook != null && producer != null) store.InvalidateProducer(workbook, producer);
            return Error("#VALUE!");
        }
    }

    private static WorksheetCellPolicy ReadLimits(JsonElement request)
    {
        var settings = new PreferenceData
        {
            WorksheetInputCells = Text(request, "inputCells"),
            WorksheetOutputCells = Text(request, "outputCells")
        };
        return WorksheetCellPolicy.Office(PreferenceSnapshot.Normalize(settings).Snapshot);
    }

    private static string? Text(JsonElement value, string name, int maximum = 64) =>
        value.TryGetProperty(name, out var item) && item.ValueKind == JsonValueKind.String &&
        item.GetString() is { Length: > 0 } text && text.Length <= maximum ? text : null;

    private static string? Scope(JsonElement request)
    {
        string? runtime = Text(request, "workbook");
        return Guid.TryParseExact(runtime, "N", out _) ? runtime : null;
    }

    private static object? DecodeArgument(JsonElement value, Budget budget)
    {
        if (value.ValueKind != JsonValueKind.Array)
            return DecodeCell(value, budget, topLevel: true);
        int height = value.GetArrayLength();
        if (height > MaxInputCells)
            throw new FormulaLimitException();
        int width = 0;
        if (height != 0 && value[0].ValueKind == JsonValueKind.Array)
            width = value[0].GetArrayLength();
        budget.Reserve((long)height * width);
        var cells = new object?[height, width];
        int rowIndex = 0;
        foreach (var row in value.EnumerateArray())
        {
            if (row.ValueKind != JsonValueKind.Array || row.GetArrayLength() != width)
                throw new JsonException();
            int columnIndex = 0;
            foreach (var cell in row.EnumerateArray())
                cells[rowIndex, columnIndex++] = DecodeCell(cell, budget, topLevel: false);
            rowIndex++;
        }
        return cells;
    }

    private static object? DecodeCell(JsonElement cell, Budget budget, bool topLevel)
    {
        switch (cell.ValueKind)
        {
            case JsonValueKind.Null:
                return topLevel ? null : SpreadsheetCellValue.BlankCell();
            case JsonValueKind.Number:
                if (!cell.TryGetDouble(out double value) || !double.IsFinite(value))
                    throw new FormulaLimitException();
                return value;
            case JsonValueKind.True:
                return true;
            case JsonValueKind.False:
                return false;
            case JsonValueKind.String:
                string text = cell.GetString()!;
                budget.ChargeText(text.Length);
                return text;
            case JsonValueKind.Object:
                string? kind = Text(cell, "kind");
                switch (kind)
                {
                    case "blank":
                        return SpreadsheetCellValue.BlankCell();
                    case "invalid":
                        return new object();
                    case "nonfinite":
                        return double.NaN;
                    case "error":
                        string raw = Text(cell, "raw") ?? "";
                        string native = Text(cell, "native") ?? "";
                        budget.ChargeText(raw.Length + native.Length);
                        return new SpreadsheetExcelErrorValue(raw, native);
                    default:
                        throw new JsonException();
                }
            default:
                throw new JsonException();
        }
    }

    private static object?[][] Rows(object[,] matrix)
    {
        var rows = new object?[matrix.GetLength(0)][];
        for (int row = 0; row < rows.Length; row++)
        {
            rows[row] = new object?[matrix.GetLength(1)];
            for (int column = 0; column < rows[row].Length; column++)
                rows[row][column] = matrix[row, column];
        }
        return rows;
    }

    private static string Write<T>(string kind, T value) => JsonSerializer.Serialize(new { version = Version, kind, value });

    private static string WriteSpill(NcaParameterSpill spill) => JsonSerializer.Serialize(new
    {
        version = Version,
        kind = "matrix",
        spillSchema = SpillSchemaVersion,
        profile = new { route = spill.Route.ToString().ToUpperInvariant(), partial = spill.HasPartial, cutoff = spill.HasCutoff },
        value = Rows(spill.Cells)
    });

    private static string Error(string code, string raw = "", string native = "") =>
        JsonSerializer.Serialize(new { version = Version, kind = "error", code, raw, native });

    private sealed class FormulaLimitException : Exception;

    private sealed class Budget(long positions)
    {
        private long cellsLeft = positions;
        private long bytesLeft = InputSizeLimits.OfficeSnapshotBytes;

        internal void Reserve(long cells)
        {
            cellsLeft -= cells;
            bytesLeft -= cells * InputSizeLimits.OfficeSnapshotCellBytes;
            Check();
        }

        internal void ChargeText(int characters)
        {
            bytesLeft -= 2L * characters;
            Check();
        }

        private void Check()
        {
            if (cellsLeft < 0 || bytesLeft < 0)
                throw new FormulaLimitException();
        }
    }
}
