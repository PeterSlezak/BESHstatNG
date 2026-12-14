using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>One read and source lease for two explicitly ordered physical references.</summary>
public interface IPairedSourceHost
{
    Task<PairedSourceReply?> ReadPairedSourcesAsync(IReadOnlyList<PairedSourceReference> sources, CancellationToken token);
}

public sealed record PairedSourceReference(SpreadsheetRangeReference Reference, string Handle);

public sealed class PairedSourceReply
{
    [JsonRequired] public string? Code { get; set; }
    public string? SourceToken { get; set; }
    public string? SessionIdentity { get; set; }
    public string? WorkbookIdentity { get; set; }
    public List<PairedSourcePart>? Parts { get; set; }
}

public sealed class PairedSourcePart
{
    [JsonRequired] public RangeMetadata? Metadata { get; set; }
    [JsonRequired] public List<List<CellReply>>? Rows { get; set; }
}

internal static class PairedSourceRead
{
    internal static bool Aligned(SpreadsheetRangeReference first, SpreadsheetRangeReference second) =>
        first.StartColumn != second.StartColumn &&
        string.Equals(first.WorksheetName, second.WorksheetName, StringComparison.OrdinalIgnoreCase) &&
        (first.WorksheetId.Length == 0 || second.WorksheetId.Length == 0 || first.WorksheetId == second.WorksheetId) &&
        Math.Max(first.StartRow, second.StartRow) <=
            Math.Min(first.StartRow + first.RowCount - 1, second.StartRow + second.RowCount - 1);

    internal static SpreadsheetRangeData[] Decode(PairedSourceReply reply, IReadOnlyList<PairedSourceReference> expected)
    {
        if (!WorkbookAdapter.Bounded(reply.SourceToken, 1024) ||
            !WorkbookAdapter.Bounded(reply.SessionIdentity, 1024) ||
            !WorkbookAdapter.Bounded(reply.WorkbookIdentity, 1024) || reply.Parts is not { Count: 2 })
            throw new InvalidDataException("A verified paired source lease is required.");
        var parsed = new SpreadsheetRangeData[2];
        for (int role = 0; role < parsed.Length; role++)
        {
            var part = reply.Parts[role];
            var reference = expected[role].Reference;
            if (part?.Rows is not { } rows) throw new InvalidDataException("The read did not return source rows.");
            WorkbookAdapter.ValidateMetadata(part.Metadata);
            var metadata = part.Metadata!;
            if (metadata.WorksheetId != reference.WorksheetId || metadata.WorksheetName != reference.WorksheetName ||
                metadata.Address != reference.Address || metadata.RowCount != reference.RowCount || metadata.ColumnCount != 1 ||
                rows.Count != metadata.RowCount || rows.Any(row => row is not { Count: 1 }))
                throw new InvalidDataException("The read did not return the resolved physical source.");
            parsed[role] = new SpreadsheetRangeData {
                WorkbookId = reply.WorkbookIdentity!, SelectionRevision = reply.SourceToken!,
                WorksheetId = metadata.WorksheetId!, WorksheetName = metadata.WorksheetName!, Address = metadata.Address!,
                StartRow = metadata.StartRow, StartColumn = metadata.StartColumn, RowCount = metadata.RowCount, ColumnCount = 1,
                Rows = rows.Select(row => new List<SpreadsheetCellValue> { Copy(row[0]) }).ToList()
            };
        }
        return parsed;
    }

    private static SpreadsheetCellValue Copy(CellReply cell)
    {
        var result = WorkbookAdapter.CopyCell(cell);
        if (cell.NegativeZero)
        {
            if (cell.Kind != SpreadsheetCellKind.Number || cell.NumberValue != 0)
                throw new InvalidDataException("A signed zero must be a numeric zero.");
            result.NumberValue = BitConverter.Int64BitsToDouble(long.MinValue);
        }
        return result;
    }
}
