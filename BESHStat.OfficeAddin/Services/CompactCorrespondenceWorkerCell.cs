using System.Buffers.Text;
using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

// Only simple CA sends the short form. Ordinary worker cells remain readable
// with the same converters, including exact UTF-16 and signed binary64.
internal sealed class CompactCorrespondenceWorkerCell : JsonConverter<SpreadsheetCellValue>
{
    private static readonly CorrespondenceCellJson Ordinary =
        new(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));

    public override SpreadsheetCellValue Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
    {
        if (reader.TokenType == JsonTokenType.StartObject)
            return JsonSerializer.Deserialize(ref reader, Ordinary.SpreadsheetCellValue) ?? throw new JsonException();
        if (reader.TokenType != JsonTokenType.String || reader.HasValueSequence || reader.ValueIsEscaped ||
            reader.ValueSpan.Length != 16 ||
            !Utf8Parser.TryParse(reader.ValueSpan, out ulong bits, out var consumed, 'X') || consumed != 16)
            throw new JsonException("Invalid correspondence cell.");
        var value = BitConverter.Int64BitsToDouble(unchecked((long)bits));
        if (!double.IsFinite(value)) throw new JsonException("Invalid correspondence cell.");
        var cell = SpreadsheetCellValue.NumberCell(value);
        cell.NumberFormat = CorrespondenceSnapshotBudget.General;
        return cell;
    }

    public override void Write(Utf8JsonWriter writer, SpreadsheetCellValue value, JsonSerializerOptions options)
    {
        if (value.Kind != SpreadsheetCellKind.Number || !double.IsFinite(value.NumberValue) ||
            value.TextValue != "" || value.BooleanValue || value.NativeErrorCode != "" ||
            value.NumberFormat != CorrespondenceSnapshotBudget.General)
        {
            JsonSerializer.Serialize(writer, value, Ordinary.SpreadsheetCellValue);
            return;
        }
        Span<char> token = stackalloc char[16];
        if (!BitConverter.DoubleToInt64Bits(value.NumberValue).TryFormat(token, out var length,
            "x16", CultureInfo.InvariantCulture) || length != token.Length)
            throw new JsonException("Invalid correspondence cell.");
        writer.WriteStringValue(token);
    }
}

[JsonSerializable(typeof(SpreadsheetCellValue))]
internal partial class CorrespondenceCellJson : JsonSerializerContext;
