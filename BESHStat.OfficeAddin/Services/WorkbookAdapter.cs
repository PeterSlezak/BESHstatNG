using BESHStat.OfficeAddin.Infrastructure;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

// Pane-scoped service, operation-owned budgets/leases. Readiness is borrowed,
// never disposed here. No cancellation returns a partially copied snapshot.
public sealed class WorkbookAdapter : IWorkbookAdapter
{
    private readonly CancellationTokenSource lifetime = new();
    private readonly CancellationToken lifetimeToken;
    private readonly IOfficeHostReadiness readiness;
    private readonly IWorkbookTransport transport;
    private readonly WorkbookDiagnostics? diagnostics;
    private readonly OfficePreferenceSession? preferences;
    private readonly SemaphoreSlim operation = new(1, 1);
    private bool disposed;
    public WorkbookAdapter(IOfficeHostReadiness readiness, IWorkbookTransport transport, WorkbookDiagnostics? diagnostics = null,
        OfficePreferenceSession? preferences = null)
    {
        this.readiness = readiness;
        this.transport = transport;
        this.diagnostics = diagnostics;
        this.preferences = preferences;
        lifetimeToken = lifetime.Token;
    }
    private static readonly HashSet<string> SafeCodes = ["office.unavailable", "office.unsupported-api", "office.unsupported-host",
        "office.timeout", "office.initialization-failed", "user.cancelled", "user.input-invalid", "user.document-changed", "host.busy",
        "input.range-cells", "input.total-cells", "input.estimated-bytes", "input.time-budget", "input.dimensions", "input.invalid-selection", "input.preview-stale",
        "host.operation-failed", "host.invalid-response", "host.interop-import-failed", "host.interop-create-failed", "host.interop-invoke-failed"];
    private static string Safe(string? code) => code is not null && SafeCodes.Contains(code) ? code : "host.invalid-response";

    public async Task<WorkbookResult<HostCapabilitySnapshot>> GetCapabilitiesAsync(CancellationToken cancellationToken = default)
    {
        if (disposed || cancellationToken.IsCancellationRequested) return new("user.cancelled");
        using var bound = CancellationTokenSource.CreateLinkedTokenSource(lifetimeToken, cancellationToken);
        bound.CancelAfter(TimeSpan.FromSeconds(12));
        try
        {
            var status = await readiness.InitializeAsync(bound.Token).WaitAsync(bound.Token);
            if (disposed || cancellationToken.IsCancellationRequested) return new("user.cancelled");
            if (!status.IsExcel || status.Code != "office.excel-ready") return new(Safe(status.Code));
            return new("workbook.ok", new HostCapabilitySnapshot { Host = "OfficeJs", Platform = status.Platform,
                IsExcel = true, IsSpreadsheetHost = true, Capabilities = [HostCapabilityIds.ReadSelectedRange] });
        }
        catch (OperationCanceledException) { return new(cancellationToken.IsCancellationRequested || lifetimeToken.IsCancellationRequested ? "user.cancelled" : "office.timeout"); }
        catch (Exception) { return new("host.operation-failed"); }
    }

    public async Task<WorkbookResult<SelectedRangeMetadata>> InspectSelectionAsync(CancellationToken cancellationToken = default)
    {
        var result = await AcquireAsync(null, new InputSizeLimits(), true, cancellationToken);
        return result.Succeeded ? new("workbook.ok", new(result.Value!.RowCount, result.Value.ColumnCount, result.Value.ToReference())) : new(result.Code);
    }
    public Task<WorkbookResult<SpreadsheetRangeData>> ReadSelectionAsync(InputSizeLimits? limits = null, CancellationToken cancellationToken = default)
        => ReadUsingAppliedLimitAsync(null, limits, cancellationToken);
    public Task<WorkbookResult<SpreadsheetRangeData>> ReadRangeAsync(SpreadsheetRangeReference reference, InputSizeLimits? limits = null, CancellationToken cancellationToken = default)
        => reference is null ? Task.FromResult(new WorkbookResult<SpreadsheetRangeData>("user.input-invalid")) : ReadUsingAppliedLimitAsync(reference, limits, cancellationToken);

    internal async Task<WorkbookResult<SpreadsheetRangeData>> ReadForOperationAsync(SpreadsheetRangeReference? reference,
        WorksheetCellAllowance allowance, CancellationToken cancellation, Action? verified = null)
    {
        if (transport is not IRangeCaptureHost capture)
            return new("range.capture-unavailable");
        var revision = preferences?.InputRevision;
        try
        {
            if (reference is null || RangeReferenceState.WholeColumns(reference) || string.IsNullOrEmpty(reference.WorksheetId))
            {
                var resolved = reference is null ? await capture.CaptureSelectionAsync(false, cancellation)
                    : await capture.ResolveReferenceAsync(reference, null, cancellation);
                if (resolved is not { Code: "workbook.ok", Reference: { } shape }) return new(Safe(resolved?.Code));
                reference = shape;
            }
            if (revision != preferences?.InputRevision) return new("user.document-changed");
            return await CaptureWorksheetPrefixAsync(reference, allowance, cancellation, tileVerified: verified,
                current: () => revision == preferences?.InputRevision);
        }
        catch (WorkbookTransportException error) { return new(Safe(error.Message)); }
    }

    private async Task<WorkbookResult<SpreadsheetRangeData>> ReadUsingAppliedLimitAsync(SpreadsheetRangeReference? reference,
        InputSizeLimits? transferLimits, CancellationToken cancellation)
    {
        var maximum = WorksheetCellPolicy.Office(preferences?.Effective ?? PreferenceSnapshot.Defaults()).Input.Maximum!.Value;
        var revision = preferences?.InputRevision;
        if (reference is null)
        {
            var selection = await AcquireAsync(null, transferLimits ?? new(), false, cancellation, maximum);
            if (revision != preferences?.InputRevision) return new("user.document-changed");
            if (transport is not IRangeCaptureHost ||
                selection.Code is not ("input.range-cells" or "input.total-cells" or "input.estimated-bytes"))
                return selection;
        }
        if (transport is IRangeCaptureHost capture &&
            (reference is null || RangeReferenceState.WholeColumns(reference) || string.IsNullOrEmpty(reference.WorksheetId)))
        {
            try
            {
                var resolved = reference is null
                    ? await capture.CaptureSelectionAsync(false, cancellation)
                    : await capture.ResolveReferenceAsync(reference, null, cancellation);
                if (resolved is not { Code: "workbook.ok", Reference: { } shape }) return new(Safe(resolved?.Code));
                reference = shape;
            }
            catch (OperationCanceledException) { return new("user.cancelled"); }
            catch (WorkbookTransportException error) { return new(Safe(error.Message)); }
        }
        if (reference is null) return new("user.input-invalid");
        if (reference.RowCount < 1 || reference.ColumnCount < 1) return new("user.input-invalid");
        var prefix = new WorksheetCellPrefix(reference.RowCount, reference.ColumnCount, maximum);
        if (transferLimits is not null && prefix.Retained > transferLimits.MaxTotalCells)
            return new("input.total-cells");
        var limit = transferLimits ?? new InputSizeLimits();
        var result = !prefix.WasTruncated && (transferLimits is not null || prefix.Retained <= limit.MaxRangeCells)
            ? await AcquireAsync(reference, limit, false, cancellation, maximum)
            : await ReadWorksheetPrefixAsync(reference, prefix, cancellation, transferLimits: limit);
        if (revision != preferences?.InputRevision) return new("user.document-changed");
        return result with { InputExtract = prefix.WasTruncated ? prefix : null };
    }

    // The detached snapshot has one managed cell object, a row-list slot, and text
    // references per cell. Charge at least 128 bytes per cell plus string payloads.
    // The old 1024-byte transport estimate still applies to each bounded ReadRange.
    internal const int SnapshotBytes = InputSizeLimits.OfficeSnapshotBytes;
    internal const int SnapshotCellBytes = InputSizeLimits.OfficeSnapshotCellBytes;
    internal const int MaximumInteractiveSnapshotCells = SnapshotBytes / SnapshotCellBytes;

    internal static long SnapshotCellCost(SpreadsheetCellValue cell) => InputSizeLimits.OfficeSnapshotCellCost(cell);

    internal async Task<WorkbookResult<SpreadsheetRangeData>> CaptureWorksheetPrefixAsync(SpreadsheetRangeReference reference,
        WorksheetCellAllowance allowance, CancellationToken cancellation, Action<SpreadsheetRangeData>? retainPartialRow = null,
        Action? tileVerified = null, InputSizeLimits? transferLimits = null, Func<bool>? current = null)
    {
        var reservation = allowance.BeginAcquisition();
        // A host operation and its range leases are bound to one Office document.
        // The shipping transport supplies a stable worksheet ID for explicit ranges.
        var prefix = reservation.AdmitRectangle("active-document", reference.WorksheetId, reference.RowCount,
            Enumerable.Range(reference.StartColumn, reference.ColumnCount).ToArray(),
            Enumerable.Repeat(reference.StartRow, reference.ColumnCount).ToArray());
        var acquisition = await ReadWorksheetPrefixAsync(reference, prefix, cancellation, retainPartialRow, tileVerified, transferLimits);
        cancellation.ThrowIfCancellationRequested();
        if (current?.Invoke() == false) return new("user.document-changed");
        if (acquisition.Succeeded) allowance.CommitAcquisition(reservation);
        return acquisition with { InputExtract = prefix };
    }


    internal Task<WorkbookResult<SpreadsheetRangeData>> ReadWorksheetPrefixAsync(SpreadsheetRangeReference reference,
        WorksheetCellPrefix prefix, CancellationToken cancellation, Action<SpreadsheetRangeData>? retainPartialRow = null,
        Action? tileVerified = null, InputSizeLimits? transferLimits = null) =>
        ReadWorksheetPrefixCoreAsync(reference, prefix, cancellation, retainPartialRow, tileVerified, transferLimits, false);

    internal Task<WorkbookResult<SpreadsheetRangeData>> ReadSimpleCorrespondencePrefixAsync(SpreadsheetRangeReference reference,
        WorksheetCellPrefix prefix, CancellationToken cancellation) =>
        ReadWorksheetPrefixCoreAsync(reference, prefix, cancellation, null, null, CorrespondenceSnapshotBudget.TransferLimits, true);

    private async Task<WorkbookResult<SpreadsheetRangeData>> ReadWorksheetPrefixCoreAsync(SpreadsheetRangeReference reference,
        WorksheetCellPrefix prefix, CancellationToken cancellation, Action<SpreadsheetRangeData>? retainPartialRow,
        Action? tileVerified, InputSizeLimits? transferLimits, bool compactCorrespondence)
    {
        if (reference.RowCount != prefix.RequestedRows || reference.ColumnCount != prefix.RequestedColumns)
            return new("user.input-invalid");
        if (prefix.Retained > MaximumInteractiveSnapshotCells) return new("input.estimated-bytes");
        var budget = compactCorrespondence ? new CorrespondenceSnapshotBudget(prefix.CompleteRows, prefix.Retained) : null;
        if (budget is { Fits: false }) return new("input.estimated-bytes");
        var sourceTiles = compactCorrespondence && transport is WorkbookTransport ? new List<CorrespondenceSourceTile>() : null;
        var limits = transferLimits ?? new InputSizeLimits();
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
        // The entire snapshot remains bounded even if every native transfer makes progress.
        deadline.CancelAfter(TimeSpan.FromSeconds(120));
        var width = (int)Math.Min(reference.ColumnCount, limits.MaxRangeCells);
        var height = (int)limits.MaxRangeCells / width;
        SpreadsheetRangeData? snapshot = null;
        long estimatedBytes = 0;
        async Task<WorkbookResult<SpreadsheetRangeData>> Read(int rowOffset, int columnOffset, int rows, int columns)
        {
            var first = SpreadsheetRangeAddress.ColumnLetters(reference.StartColumn + columnOffset);
            var last = SpreadsheetRangeAddress.ColumnLetters(reference.StartColumn + columnOffset + columns - 1);
            var row = reference.StartRow + rowOffset;
            var tile = SpreadsheetRangeReference.FromAddress($"{first}{row}:{last}{row + rows - 1}", reference.WorksheetName);
            tile.WorksheetId = reference.WorksheetId;
            var result = await AcquireAsync(tile, limits, false, deadline.Token, compactCorrespondence: compactCorrespondence);
            if (result.Succeeded)
            {
                var part = result.Value!;
                if (part.StartRow != row || part.StartColumn != tile.StartColumn || part.RowCount != rows || part.ColumnCount != columns)
                    return new("host.invalid-response");
                if (sourceTiles is not null)
                {
                    if (result.CorrespondenceSourceTiles is not { Count: > 0 } observed)
                        return new("host.invalid-response");
                    if (sourceTiles.Count + observed.Count > CorrespondenceSnapshotBudget.MaximumSourceTiles)
                        return new("input.estimated-bytes");
                    sourceTiles.AddRange(observed);
                }
                foreach (var cells in part.Rows)
                {
                    cancellation.ThrowIfCancellationRequested();
                    foreach (var cell in cells)
                    {
                        if (budget is not null)
                        {
                            if (!budget.Admit(cell)) return new("input.estimated-bytes");
                        }
                        else if ((estimatedBytes += SnapshotCellCost(cell)) > SnapshotBytes)
                            return new("input.estimated-bytes");
                    }
                }
                tileVerified?.Invoke();
            }
            return deadline.IsCancellationRequested && !cancellation.IsCancellationRequested
                ? new("input.time-budget") : result;
        }
        for (int offset = 0; offset < prefix.CompleteRows; offset += height)
        {
            int rows = Math.Min(height, prefix.CompleteRows - offset);
            for (int col = 0; col < reference.ColumnCount; col += width)
            {
                cancellation.ThrowIfCancellationRequested();
                var result = await Read(offset, col, rows, Math.Min(width, reference.ColumnCount - col));
                if (!result.Succeeded) return result;
                if (snapshot is null) snapshot = result.Value!;
                else if (col == 0) snapshot.Rows.AddRange(result.Value!.Rows);
                else
                    for (int row = 0; row < rows; row++)
                        snapshot.Rows[offset + row].AddRange(result.Value!.Rows[row]);
            }
        }
        for (int column = 0; column < prefix.PartialColumns; column += width)
        {
            var partial = await Read(prefix.CompleteRows, column, 1, Math.Min(width, prefix.PartialColumns - column));
            if (!partial.Succeeded) return partial;
            retainPartialRow?.Invoke(partial.Value!);
        }
        if (snapshot is null) return new("input.validation-failed");
        snapshot.RowCount = prefix.CompleteRows;
        snapshot.ColumnCount = reference.ColumnCount;
        snapshot.Address = $"{SpreadsheetRangeAddress.ColumnLetters(snapshot.StartColumn)}{snapshot.StartRow}:" +
            $"{SpreadsheetRangeAddress.ColumnLetters(snapshot.StartColumn + snapshot.ColumnCount - 1)}{snapshot.StartRow + snapshot.RowCount - 1}";
        return new("workbook.ok", snapshot) { CorrespondenceSourceTiles = sourceTiles };
    }

    internal async Task<WorkbookResult<IReadOnlyList<SpreadsheetRangeData>>> ReadWorksheetColumnsAsync(
        IReadOnlyList<SpreadsheetRangeReference> references, WorksheetColumnReadPlan prefix, CancellationToken cancellation)
    {
        if (prefix.Retained > MaximumInteractiveSnapshotCells) return new("input.estimated-bytes");
        var parts = new List<SpreadsheetRangeData>();
        long bytes = 0;
        foreach (var span in prefix.Transfers)
        {
            cancellation.ThrowIfCancellationRequested();
            var column = SpreadsheetRangeAddress.ColumnLetters(span.Column);
            var shape = SpreadsheetRangeReference.FromAddress($"{column}{span.FirstRow}:{column}{span.FirstRow + span.Rows - 1}", span.SheetName);
            shape.WorksheetId = span.SheetId;
            var acquired = await ReadWorksheetPrefixAsync(shape, new(span.Rows, 1, null), cancellation);
            if (!acquired.Succeeded) return new(acquired.Code);
            bytes += acquired.Value!.Rows.Sum(row => SnapshotCellCost(row[0]));
            if (bytes > SnapshotBytes) return new("input.estimated-bytes");
            parts.Add(acquired.Value!);
        }
        if (prefix.RoleRows.Any(rows => rows == 0)) return new("input.validation-failed");
        var roles = new List<SpreadsheetRangeData>();
        for (int i = 0; i < references.Count; i++)
        {
            var reference = references[i];
            int rows = prefix.RoleRows[i];
            var part = parts.First(candidate => candidate.WorksheetId == reference.WorksheetId &&
                candidate.WorksheetName == reference.WorksheetName && candidate.StartColumn == reference.StartColumn &&
                candidate.StartRow <= reference.StartRow &&
                candidate.StartRow + candidate.RowCount >= reference.StartRow + rows);
            var column = SpreadsheetRangeAddress.ColumnLetters(reference.StartColumn);
            roles.Add(new SpreadsheetRangeData
            {
                WorksheetId = part.WorksheetId, WorksheetName = part.WorksheetName, StartRow = reference.StartRow,
                StartColumn = part.StartColumn, RowCount = rows, ColumnCount = 1,
                Address = $"{column}{reference.StartRow}:{column}{reference.StartRow + rows - 1}",
                Rows = part.Rows.GetRange(reference.StartRow - part.StartRow, rows)
            });
        }
        return new("workbook.ok", roles.AsReadOnly());
    }

    // Prediction ranges are bounded by their method before entering here. Use the
    // earlier detached acquisition to reuse physical cells in an overlapping role.
    internal async Task<(WorkbookResult<SpreadsheetRangeData> Capture, WorksheetCellPrefix Prefix, long Reused)>
        ReadWorksheetProfileAsync(SpreadsheetRangeReference reference, SpreadsheetRangeData training, long remaining,
                                  CancellationToken cancellation, IReadOnlyList<SpreadsheetRangeData>? retainedTrainingFragments = null)
    {
        var known = new[] { training }.Concat(retainedTrainingFragments ?? []).Where(part =>
            !string.IsNullOrEmpty(reference.WorksheetId) && reference.WorksheetId == part.WorksheetId &&
            reference.WorksheetName == part.WorksheetName && reference.WorkbookId == part.WorkbookId &&
            reference.WorkbookName == part.WorkbookName && reference.StartRow < part.StartRow + part.RowCount &&
            part.StartRow < reference.StartRow + reference.RowCount && reference.StartColumn < part.StartColumn + part.ColumnCount &&
            part.StartColumn < reference.StartColumn + reference.ColumnCount).ToArray();
        if (known.Length == 0)
        {
            var separate = new WorksheetCellPrefix(reference.RowCount, reference.ColumnCount, remaining);
            return (await ReadWorksheetPrefixAsync(reference, separate, cancellation), separate, 0);
        }

        long admitted = 0, reused = 0;
        SpreadsheetRangeData? SourceOf(int row, int column) => known.FirstOrDefault(part =>
            row >= part.StartRow && row < part.StartRow + part.RowCount &&
            column >= part.StartColumn && column < part.StartColumn + part.ColumnCount);
        var portions = new List<(int Row, int Column, int Width)>();
        for (int row = reference.StartRow; row < reference.StartRow + reference.RowCount; row++)
        {
            cancellation.ThrowIfCancellationRequested();
            int newStart = 0;
            bool cutoff = false;
            int column;
            for (column = reference.StartColumn; column < reference.StartColumn + reference.ColumnCount; column++)
            {
                if (SourceOf(row, column) is not null)
                {
                    if (newStart != 0) portions.Add((row, newStart, column - newStart));
                    newStart = 0;
                    reused++;
                }
                else
                {
                    if (remaining == 0) { cutoff = true; break; }
                    remaining--;
                    if (newStart == 0) newStart = column;
                }
                admitted++;
            }
            if (newStart != 0) portions.Add((row, newStart, column - newStart));
            if (cutoff) break;
        }
        var prefix = new WorksheetCellPrefix(reference.RowCount, reference.ColumnCount, admitted);
        var snapshot = new SpreadsheetRangeData
        {
            WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName,
            WorkbookId = training.WorkbookId, WorkbookName = training.WorkbookName,
            StartRow = reference.StartRow, StartColumn = reference.StartColumn,
            ColumnCount = reference.ColumnCount, RowCount = prefix.CompleteRows,
            Address = RectangleAddress(reference.StartRow, reference.StartColumn, prefix.CompleteRows, reference.ColumnCount),
            DateSystem = training.DateSystem, DateSerialOrigin = training.DateSerialOrigin
        };
        for (int row = 0; row < prefix.CompleteRows; row++)
        {
            var values = new List<SpreadsheetCellValue>(reference.ColumnCount);
            for (int column = 0; column < reference.ColumnCount; column++)
            {
                var previous = SourceOf(reference.StartRow + row, reference.StartColumn + column);
                values.Add(previous is null ? null! :
                    previous.Rows[reference.StartRow + row - previous.StartRow][reference.StartColumn + column - previous.StartColumn]);
            }
            snapshot.Rows.Add(values);
        }
        foreach (var group in portions.GroupBy(part => (part.Column, part.Width)))
        {
            var rows = group.Select(part => part.Row).ToArray();
            for (int start = 0; start < rows.Length;)
            {
                int end = start + 1;
                while (end < rows.Length && rows[end] == rows[end - 1] + 1) end++;
                int height = end - start;
                var part = SpreadsheetRangeReference.FromAddress(RectangleAddress(rows[start], group.Key.Column, height, group.Key.Width),
                    reference.WorksheetName);
                part.WorksheetId = reference.WorksheetId;
                var read = await ReadWorksheetPrefixAsync(part, new(height, part.ColumnCount, null), cancellation);
                if (!read.Succeeded) return (read, prefix, reused);
                for (int y = 0; y < height && part.StartRow + y < reference.StartRow + prefix.CompleteRows; y++)
                    for (int x = 0; x < part.ColumnCount; x++)
                        snapshot.Rows[part.StartRow + y - reference.StartRow][part.StartColumn + x - reference.StartColumn] = read.Value!.Rows[y][x];
                start = end;
            }
        }
        return (snapshot.RowCount == 0 ? new("input.validation-failed") : new("workbook.ok", snapshot), prefix, reused);
    }

    private static string RectangleAddress(int row, int column, int rows, int columns) =>
        rows < 1 ? string.Empty : $"{SpreadsheetRangeAddress.ColumnLetters(column)}{row}:" +
            $"{SpreadsheetRangeAddress.ColumnLetters(column + columns - 1)}{row + rows - 1}";

    private static void ValidatePolicy(InputSizeLimits limits)
    {
        var cap = new InputSizeLimits();
        if (limits.MaxRangeCells > cap.MaxRangeCells || limits.MaxTotalCells > cap.MaxTotalCells || limits.MaxRanges > cap.MaxRanges ||
            limits.MaxChunkCells > cap.MaxChunkCells || limits.MaxEstimatedBytes > cap.MaxEstimatedBytes || limits.EstimatedBytesPerCell != cap.EstimatedBytesPerCell ||
            limits.TimeBudgetMilliseconds > cap.TimeBudgetMilliseconds) throw new ArgumentException();
    }
    private static SpreadsheetRangeReference CopyReference(SpreadsheetRangeReference reference)
    {
        if (reference.AddressDialect != SpreadsheetAddressDialect.ExcelA1 || !Bounded(reference.WorksheetId, 1024) ||
            !Bounded(reference.WorksheetName, 256) || reference.Address is null || reference.Address.Length > 40 ||
            !string.IsNullOrEmpty(reference.WorkbookId) || !string.IsNullOrEmpty(reference.WorkbookName) ||
            !string.IsNullOrEmpty(reference.SelectionId) || !string.IsNullOrEmpty(reference.SelectionRevision)) throw new ArgumentException();
        var copy = SpreadsheetRangeReference.FromAddress(reference.Address, reference.WorksheetName);
        if (copy.StartRow != reference.StartRow || copy.StartColumn != reference.StartColumn || copy.RowCount != reference.RowCount || copy.ColumnCount != reference.ColumnCount)
            throw new ArgumentException();
        copy.WorksheetId = reference.WorksheetId;
        return copy;
    }
    internal static void ValidateMetadata(RangeMetadata? metadata)
    {
        if (metadata is null || !Bounded(metadata.WorksheetId, 1024) || !Bounded(metadata.WorksheetName, 256) || metadata.Address is null || metadata.Address.Length > 40)
            throw new InvalidDataException();
        var parsed = SpreadsheetRangeAddress.Parse(metadata.Address, metadata.WorksheetName);
        if (parsed.WorkbookName.Length != 0 || parsed.Address != metadata.Address || parsed.StartRow != metadata.StartRow ||
            parsed.StartColumn != metadata.StartColumn || parsed.RowCount != metadata.RowCount || parsed.ColumnCount != metadata.ColumnCount) throw new InvalidDataException();
    }
    internal static bool Bounded(string? text, int maximum) => !string.IsNullOrWhiteSpace(text) && text.Length <= maximum && !text.Any(char.IsControl);
    private static DocumentLifecycleSnapshot Snapshot(RangeMetadata metadata, string id) => new("", metadata.WorksheetId!, metadata.WorksheetName!,
        new OutputRectangle(metadata.StartRow, metadata.StartColumn, metadata.StartRow + metadata.RowCount - 1, metadata.StartColumn + metadata.ColumnCount - 1), contextIdentity: id);
    private static void CheckReply(ReadReply? reply)
    {
        if (reply?.Code != "workbook.ok") throw new WorkbookTransportException(Safe(reply?.Code));
        try { ValidateMetadata(reply.Metadata); } catch (Exception) { throw new InvalidDataException(); }
    }
    internal static SpreadsheetCellValue CopyCell(CellReply? cell)
    {
        if (cell is null || !Enum.IsDefined(cell.Kind) || !double.IsFinite(cell.NumberValue) || cell.TextValue is null ||
            cell.TextValue.Length > 32767 || cell.NumberFormat is null || cell.NumberFormat.Length > 32767 ||
            cell.NativeErrorCode is null || cell.NativeErrorCode.Length != 0 ||
            (cell.Kind != SpreadsheetCellKind.Number && cell.NumberValue != 0) ||
            (cell.Kind is not (SpreadsheetCellKind.Text or SpreadsheetCellKind.CellError) && cell.TextValue.Length != 0) ||
            (cell.Kind != SpreadsheetCellKind.Bool && cell.BooleanValue) ||
            (cell.NegativeZero && (cell.Kind != SpreadsheetCellKind.Number || cell.NumberValue != 0))) throw new InvalidDataException();
        return new SpreadsheetCellValue { Kind = cell.Kind,
            NumberValue = cell.NegativeZero ? BitConverter.Int64BitsToDouble(long.MinValue) : cell.NumberValue, TextValue = cell.TextValue,
            BooleanValue = cell.BooleanValue, NumberFormat = cell.NumberFormat, NativeErrorCode = cell.NativeErrorCode };
    }

    private static SpreadsheetCellValue CompactGeneralNumber(double number)
    {
        if (!double.IsFinite(number)) throw new InvalidDataException();
        var cell = SpreadsheetCellValue.NumberCell(number);
        cell.NumberFormat = CorrespondenceSnapshotBudget.General;
        return cell;
    }

    private async Task<WorkbookResult<SpreadsheetRangeData>> AcquireAsync(SpreadsheetRangeReference? reference, InputSizeLimits limits, bool metadataOnly,
        CancellationToken cancellationToken, long? logicalMaximum = null, bool compactCorrespondence = false)
    {
        if (disposed || cancellationToken.IsCancellationRequested) return new("user.cancelled");
        if (!await operation.WaitAsync(0)) return new("host.busy");
        if (disposed) { operation.Release(); return new("user.cancelled"); }
        var id = Guid.NewGuid().ToString("N"); // operation handle, never a workbook/selection identity
        using var bound = CancellationTokenSource.CreateLinkedTokenSource(lifetimeToken, cancellationToken);
        bound.CancelAfter(TimeSpan.FromMilliseconds(limits.TimeBudgetMilliseconds));
        diagnostics?.Record(metadataOnly ? "cs.metadata-started" : "cs.read-started");
        try
        {
            ValidatePolicy(limits);
            reference = reference is null ? null : CopyReference(reference);
            var budget = new InputAcquisitionBudget(limits, bound.Token);
            diagnostics?.Record("cs.capabilities-started");
            var host = await GetCapabilitiesAsync(bound.Token);
            diagnostics?.Record("cs.capabilities-completed");
            budget.Checkpoint();
            if (!host.Succeeded) return new(host.Code);
            diagnostics?.Record("cs.begin-started");
            var begin = await transport.BeginReadAsync(id, limits, reference, metadataOnly, bound.Token).WaitAsync(bound.Token);
            diagnostics?.Record("cs.begin-completed");
            CheckReply(begin);
            var received = begin!.Metadata!;
            var meta = new RangeMetadata { WorksheetId = received.WorksheetId, WorksheetName = received.WorksheetName, Address = received.Address,
                StartRow = received.StartRow, StartColumn = received.StartColumn, RowCount = received.RowCount, ColumnCount = received.ColumnCount };
            budget.AddRange(meta.RowCount, meta.ColumnCount);
            if (!metadataOnly && logicalMaximum.HasValue && (long)meta.RowCount * meta.ColumnCount > logicalMaximum.Value)
                return new("input.total-cells");
            if (reference is not null && (reference.WorksheetId != meta.WorksheetId || reference.WorksheetName != meta.WorksheetName || reference.Address != meta.Address))
                return new("user.document-changed");
            using var lease = new DocumentLifecycleLease(Snapshot(meta, id));
            var rows = new List<List<SpreadsheetCellValue>>();
            var sourceTiles = compactCorrespondence && transport is WorkbookTransport ? new List<CorrespondenceSourceTile>() : null;
            double actualEstimate = 0;
            if (!metadataOnly)
            {
                for (int r = 0; r < meta.RowCount; r++) rows.Add(Enumerable.Repeat<SpreadsheetCellValue>(null!, meta.ColumnCount).ToList());
                int row = 0, col = 0;
                while (row < meta.RowCount)
                {
                    budget.Checkpoint();
                    diagnostics?.Record("cs.tile-started");
                    var reading = compactCorrespondence && transport is WorkbookTransport office
                        ? office.ReadNextCorrespondenceAsync(id, bound.Token)
                        : transport.ReadNextAsync(id, bound.Token);
                    var chunk = await reading.WaitAsync(bound.Token);
                    diagnostics?.Record("cs.tile-completed");
                    CheckReply(chunk);
                    lease.EnsureCurrent(Snapshot(chunk!.Metadata!, id));
                    int width = Math.Min(meta.ColumnCount, limits.MaxChunkCells);
                    int height = Math.Max(1, limits.MaxChunkCells / width);
                    int tileRows = Math.Min(height, meta.RowCount - row), tileCols = Math.Min(width, meta.ColumnCount - col);
                    if (chunk.RowOffset != row || chunk.ColumnOffset != col)
                        throw new InvalidDataException();
                    if (sourceTiles is not null)
                    {
                        if (chunk.CorrespondenceDigest is not { Length: 64 } digest ||
                            !digest.All(c => c is >= '0' and <= '9' or >= 'a' and <= 'f'))
                            throw new InvalidDataException();
                        sourceTiles.Add(new(meta.StartRow + row, meta.StartColumn + col, tileRows, tileCols, digest));
                    }
                    var numbers = chunk.GeneralNumbers;
                    if (numbers is not null)
                    {
                        if (!compactCorrespondence || chunk.Rows is not null || numbers.Length != tileRows * tileCols)
                            throw new InvalidDataException();
                    }
                    else if (chunk.Rows?.Count != tileRows || chunk.Rows.Any(cells => cells is null || cells.Count != tileCols))
                        throw new InvalidDataException();

                    for (int r = 0; r < tileRows; r++)
                        for (int c = 0; c < tileCols; c++)
                        {
                            var cell = numbers is null
                                ? CopyCell(chunk.Rows![r][c])
                                : CompactGeneralNumber(numbers[r * tileCols + c]);
                            if (compactCorrespondence) CorrespondenceSnapshotBudget.ShareGeneralFormat(cell);
                            actualEstimate += limits.EstimatedBytesPerCell + 2d * (cell.TextValue.Length + cell.NumberFormat.Length);
                            if (actualEstimate > limits.MaxEstimatedBytes) return new("input.estimated-bytes");
                            rows[row + r][col + c] = cell;
                        }
                    col += width;
                    if (col >= meta.ColumnCount) { col = 0; row += height; }
                    if (chunk.Done != (row >= meta.RowCount)) throw new InvalidDataException();
                }
            }
            diagnostics?.Record("cs.finish-started");
            var finish = await transport.FinishReadAsync(id, bound.Token).WaitAsync(bound.Token);
            diagnostics?.Record("cs.finish-completed");
            CheckReply(finish);
            lease.EnsureCurrent(Snapshot(finish!.Metadata!, id));
            budget.Checkpoint();
            lease.MarkInputCopied();
            diagnostics?.Record("cs.read-completed");
            return new("workbook.ok", new SpreadsheetRangeData { WorksheetId = meta.WorksheetId, WorksheetName = meta.WorksheetName,
                Address = meta.Address, StartRow = meta.StartRow, StartColumn = meta.StartColumn, RowCount = meta.RowCount, ColumnCount = meta.ColumnCount,
                Rows = rows, SelectionId = "", SelectionRevision = "" }) { CorrespondenceSourceTiles = sourceTiles };
        }
        catch (OperationCanceledException)
        {
            var cancelled = cancellationToken.IsCancellationRequested || lifetimeToken.IsCancellationRequested;
            diagnostics?.Record(cancelled ? "cs.cancelled" : "cs.timeout");
            return new(cancelled ? "user.cancelled" : "input.time-budget");
        }
        catch (DocumentLifecycleException) { return new("user.document-changed"); }
        catch (SpreadsheetInputValidationException ex)
        {
            var code = Safe(ex.Report.Issues[0].Code);
            diagnostics?.Record(code == "input.time-budget" ? "cs.timeout" : "cs.read-rejected");
            return new(code);
        }
        catch (WorkbookTransportException ex)
        {
            diagnostics?.Record(ex.Code == "input.time-budget" ? "cs.js-timeout-received" : "cs.read-rejected");
            return new(Safe(ex.Code));
        }
        catch (ArgumentException) { return new("user.input-invalid"); }
        catch (Exception) { return new("host.invalid-response"); }
        finally
        {
            diagnostics?.Record("cs.cleanup-started");
            try { await transport.CancelAsync(id).WaitAsync(TimeSpan.FromSeconds(2)); } catch (Exception) { }
            diagnostics?.Record("cs.cleanup-completed");
            operation.Release();
        }
    }

    public async Task<WriteResult> WriteAsync(OfficeOutputPlan plan, WriteIntent intent, WriteConsent? consent = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(intent);
        // The production transport is fail-closed. This typed seam also projects
        // fake transport outcomes without losing completion/mutation precedence.
        if (disposed || cancellationToken.IsCancellationRequested) return Rejected(intent, UserFaultCodes.Cancelled);
        if (!await operation.WaitAsync(0)) return Rejected(intent, WriteCodes.Rejected);
        if (disposed) { operation.Release(); return Rejected(intent, UserFaultCodes.Cancelled); }
        using var bound = CancellationTokenSource.CreateLinkedTokenSource(lifetimeToken, cancellationToken);
        bound.CancelAfter(TimeSpan.FromSeconds(30));
        var invoked = false;
        try
        {
            if (plan is null || plan.Target.Destination != (int)intent.Destination || plan.Target.WorksheetName != intent.WorksheetName ||
                plan.Target.StartRow != intent.StartRow || plan.Target.StartColumn != intent.StartColumn) return Rejected(intent, WriteCodes.Rejected);
            static bool SameBounds(OutputRectangle expected, WriteRegion region) =>
                region.MayMutate && region.Bounds is { } actual &&
                expected.Contains(actual) && actual.Contains(expected);
            var ordinalPlotSet = intent.Guards.Count == CategoricalWorksheetPlots.OrdinalKeys.Count &&
                intent.Regions.Skip(plan.Tables.Count).Select(region => region.ArtifactId)
                    .SequenceEqual(CategoricalWorksheetPlots.OrdinalKeys.Select(key => "plot-" + key));
            var correspondencePlotSet = intent.Guards.Count <= PortableWorksheetCharts.MaximumCorrespondencePlots &&
                intent.Regions.Skip(plan.Tables.Count).All(region => PortableWorksheetCharts.IsCorrespondencePlot(region.ArtifactId));
            var weightedLinearPlotSet = intent.Guards.Count == 4 &&
                intent.Regions.Skip(plan.Tables.Count).Select(region => region.ArtifactId).SequenceEqual(new[]
                {
                    "plot-regression-observed-fitted", "plot-regression-residual-fitted",
                    "plot-regression-weighted-residual-fitted", "plot-regression-influence"
                });
            var pcoaPlotSet = intent.Guards.Count == 4 && plan.Tables.Any(table => table.ArtifactId == PcoaReport.SummaryId) &&
                intent.Regions.Skip(plan.Tables.Count).Select(region => region.ArtifactId)
                    .SequenceEqual(new[] { PcoaReport.MapId, "pcoa-scree", "pcoa-cumulative", PcoaReport.ShepardId });
            var manovaPlotSet = transport is WorkbookTransport concrete && concrete.HasPreparedManovaCharts(plan, intent);
            if (plan.Tables.Count + intent.Guards.Count != intent.Regions.Count ||
                (intent.Guards.Count > BlockedWorksheetPlots.MaximumPlots && !ordinalPlotSet && !correspondencePlotSet && !weightedLinearPlotSet && !pcoaPlotSet && !manovaPlotSet) ||
                intent.Reservations.Count != 0 ||
                plan.Tables.Where((table, index) => intent.Regions[index].ArtifactId != table.ArtifactId ||
                    !SameBounds(table.Bounds, intent.Regions[index])).Any() ||
                intent.Guards.Where((bounds, index) => !SameBounds(bounds, intent.Regions[plan.Tables.Count + index])).Any())
                return Rejected(intent, WriteCodes.Rejected);
            var host = await GetCapabilitiesAsync(bound.Token);
            if (!host.Succeeded) return Rejected(intent, UserFaultCodes.HostUnavailable);
            if (intent.Destination == SpreadsheetOutputDestination.NewWorkbook) return Rejected(intent, CapabilityPreflightCodes.UnsupportedDestination);
            invoked = true;
            var reply = await transport.WriteAsync(plan, intent, consent, bound.Token).WaitAsync(bound.Token);
            if (reply is null || reply.Code is not ("output.completed" or "output.cancelled" or "output.rejected" or "output.destination-unsupported" or
                "output.occupancy-unverified" or "output.confirmation-required" or "output.consent-stale" or "output.mutation-uncertain" or "output.host-failed" or
                "output.target-unwritable" or "output.target-merged" or "output.target-invalid" or "output.chart-placement-unavailable" or "output.sheet-name-collision" or
                "output.resource-limit"))
                return Uncertain(intent);
            if ((reply.State == OutputWriteState.Completed && reply.Code != WriteCodes.Completed) ||
                (reply.State == OutputWriteState.CancelledByUser && reply.Code != WriteCodes.Cancelled) ||
                (reply.State == OutputWriteState.PartiallyWritten && reply.Code != WriteCodes.MutationUncertain) ||
                (reply.State == OutputWriteState.FailedBeforeWrite && reply.Code != WriteCodes.Failed) ||
                (reply.State == OutputWriteState.RejectedBeforeWrite && reply.Code is "output.completed" or "output.cancelled" or "output.mutation-uncertain"))
                return Uncertain(intent);
            return new WriteResult(reply.State, reply.Code, "Output transport result. No rollback is available.", intent,
                reply.MutationMayHaveOccurred, reply.ConfirmedWrittenIds, reply.ConfirmationRequired, reply.OverwriteApproved);
        }
        catch (WorkbookTransportException ex) when (ex.Code is "host.interop-import-failed" or "host.interop-create-failed")
        { return new(OutputWriteState.FailedBeforeWrite, WriteCodes.Failed, "Output transport was unavailable before writing.", intent, false); }
        catch (Exception) { return invoked ? Uncertain(intent) : Rejected(intent, WriteCodes.Rejected); }
        finally { operation.Release(); }
    }
    private static WriteResult Rejected(WriteIntent intent, string code) => new(OutputWriteState.RejectedBeforeWrite, code, "Output is unavailable or rejected before writing.", intent, false);
    private static WriteResult Uncertain(WriteIntent intent) => new(OutputWriteState.PartiallyWritten, WriteCodes.MutationUncertain, "Output completion could not be verified. No rollback was attempted.", intent, true);

    public async ValueTask DisposeAsync()
    {
        if (disposed) return;
        disposed = true;
        lifetime.Cancel();
        await operation.WaitAsync();
        try { await transport.DisposeAsync().AsTask().WaitAsync(TimeSpan.FromSeconds(2)); }
        catch (Exception) { }
        finally { operation.Release(); lifetime.Dispose(); }
    }
}
