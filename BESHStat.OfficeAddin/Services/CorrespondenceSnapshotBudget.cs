using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

// An exact General format is retained as a single shared string. Each compact numeric
// cell keeps its typed object and row slot. No arbitrary worksheet text is interned.
internal sealed class CorrespondenceSnapshotBudget(int rows, long positions)
{
    internal const string General = "General";
    internal const int MaximumSourceTiles = 512;

    // 96 bytes cover the cell (three string references, Double, Int32, Boolean,
    // alignment and object header), its list slot, and alignment/growth overhead on
    // both x64 and WASM. Each row also reserves its list/array headers and outer slot.
    private const int SharedNumericBytes = 96;
    private const int RowBytes = 96;
    // At most a 4 MiB transfer is in flight. Reserve for native, JS and managed
    // representations, including the fallback mixed-cell response.
    private const int TransferBytes = 4 * 1024 * 1024;
    // At most 512 small witness records, with room for their managed and native
    // representations and one serialized transfer of their coordinates/digests.
    private const int SourceWitnessBytes = 512 * 1024;
    internal static readonly InputSizeLimits TransferLimits = new(maxRangeCells: 4000,
        maxTotalCells: 4000, maxEstimatedBytes: TransferBytes);

    private long remaining = WorkbookAdapter.SnapshotBytes - 3L * TransferBytes - SourceWitnessBytes -
        (long)rows * RowBytes - positions * SharedNumericBytes;

    internal bool Fits => remaining >= 0;

    internal static void ShareGeneralFormat(SpreadsheetCellValue cell)
    {
        if (cell.Kind == SpreadsheetCellKind.Number && cell.NumberFormat == General)
            cell.NumberFormat = General;
    }

    internal bool Admit(SpreadsheetCellValue cell)
    {
        var cost = cell.Kind == SpreadsheetCellKind.Number && cell.TextValue == string.Empty &&
            string.IsNullOrEmpty(cell.NativeErrorCode) && ReferenceEquals(cell.NumberFormat, General)
                ? SharedNumericBytes : WorkbookAdapter.SnapshotCellCost(cell);
        remaining -= cost - SharedNumericBytes;
        return Fits;
    }
}
