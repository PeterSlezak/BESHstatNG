using System.Text.RegularExpressions;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class LinearModelTrainingAreas
{
    internal const int MaximumAreas = 64;

    internal static SpreadsheetRangeReference[] Parse(string text, string? defaultWorksheet)
    {
        if (text.Length > 1024 || text.Any(char.IsControl)) throw new ArgumentException();
        // Tokenize only area delimiters outside quoted worksheet names. The shared
        // reference parser still interprets each worksheet qualifier and cell address.
        var parts = Regex.Matches(text, @"(?:'(?:(?:'')|[^'])*'|[^',])+").Select(match => match.Value.Trim()).ToArray();
        if (parts.Length is < 1 or > MaximumAreas ||
            !string.Equals(string.Join(",", parts), text.ReplaceOutsideAreaWhitespace(), StringComparison.Ordinal))
            throw new ArgumentException("Enter a comma-separated selection of worksheet areas.");
        var sheet = defaultWorksheet;
        var areas = new List<SpreadsheetRangeReference>();
        foreach (var part in parts)
        {
            var reference = part.LastIndexOf('!') >= 0
                ? RangeReferenceState.Parse(part, false)
                : SpreadsheetRangeReference.FromAddress(part, sheet ?? throw new ArgumentException("Choose the worksheet for the training selection."));
            sheet = reference.WorksheetName;
            areas.Add(reference);
        }
        var first = areas[0];
        if (areas.Any(area => !string.Equals(area.WorksheetName, first.WorksheetName, StringComparison.OrdinalIgnoreCase) ||
                            area.StartRow != first.StartRow || area.RowCount != first.RowCount ||
                            area.WorkbookName.Length != 0 || area.WorkbookId.Length != 0 || RangeReferenceState.WholeColumns(area)))
            throw new ArgumentException("Select areas on the same worksheet with the same first and last row, including their headings.");
        var strips = new List<SpreadsheetRangeReference>();
        var next = 0;
        var begin = 0;
        foreach (var area in areas.OrderBy(area => area.StartColumn))
        {
            if (next != 0 && area.StartColumn > next)
            {
                Append();
                next = 0;
            }
            if (next == 0) begin = area.StartColumn;
            next = Math.Max(next, area.StartColumn + area.ColumnCount);
        }
        Append();
        return strips.ToArray();

        void Append() => strips.Add(Rectangle(first.WorksheetName, first.StartRow, begin, first.RowCount, next - begin));
    }

    private static string ReplaceOutsideAreaWhitespace(this string input) =>
        Regex.Replace(input.Trim(), @"('(?:(?:'')|[^'])*')|\s*,\s*", match => match.Groups[1].Success ? match.Value : ",");

    private static SpreadsheetRangeReference Rectangle(string sheet, int row, int column, int rows, int columns) =>
        SpreadsheetRangeReference.FromAddress(
            $"{SpreadsheetRangeAddress.ColumnLetters(column)}{row}:{SpreadsheetRangeAddress.ColumnLetters(column + columns - 1)}{row + rows - 1}", sheet);

    internal static SpreadsheetRangeData Assemble(IReadOnlyList<PhysicalSource> parts)
    {
        var first = parts[0].Snapshot;
        var originals = parts.SelectMany(part => Enumerable.Range(part.Snapshot.StartColumn, part.Snapshot.ColumnCount)).ToArray();
        if (parts.Any(part => part.Snapshot.WorksheetId != first.WorksheetId || part.Snapshot.WorkbookId != first.WorkbookId ||
                             part.Snapshot.WorksheetName != first.WorksheetName || part.Snapshot.DateSystem != first.DateSystem ||
                             part.Snapshot.StartRow != first.StartRow || part.Snapshot.RowCount != first.RowCount) ||
            !originals.SequenceEqual(originals.Distinct().Order()))
            throw new ArgumentException("The selected worksheet areas no longer align by physical row and column.");
        // The detached matrix uses dense transport coordinates. Only the LM
        // compiler reads its physical column map. Source checks pin the real areas.
        var packed = Rectangle(first.WorksheetName, first.StartRow, 1, first.RowCount, originals.Length);
        return new SpreadsheetRangeData
        {
            WorkbookName = first.WorkbookName, WorkbookId = first.WorkbookId, WorksheetName = first.WorksheetName,
            WorksheetId = first.WorksheetId, DateSystem = first.DateSystem, Address = packed.Address,
            StartRow = first.StartRow, StartColumn = 1, RowCount = first.RowCount, ColumnCount = originals.Length,
            LinearModelPhysicalColumns = originals,
            Rows = Enumerable.Range(0, first.RowCount).Select(row =>
                parts.SelectMany(part => part.Snapshot.Rows[row]).ToList()).ToList()
        };
    }
}
