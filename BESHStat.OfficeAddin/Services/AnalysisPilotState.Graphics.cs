using System.Text.Json;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private GraphicsInput? graphicsInput;
    private OutputDocument? graphicsValidationDocument;
    private bool graphicsConsentWasValidation;
    internal GraphicsDraft? Graphics => draft as GraphicsDraft;
    private RangeReferenceState[] graphicsExtraReferences = [];
    internal RangeReferenceState[] GraphicsReferences =>
        [InputReference, CategoryReference, ValueReference, TestSdReference, PredictionReference, .. graphicsExtraReferences];
    private string GraphicsCulture => strings?.Culture.TwoLetterISOLanguageName == "sk" ? "sk" : "en";
    internal string? GraphicsFault => Graphics is null ? null : result?.Faults.FirstOrDefault(issue => issue.Code == Code)?.Message;

    private void InitGraphics()
    {
        if (Graphics is not { } graphics) return;
        graphics.ViewChanged += GraphicsViewChanged;
        graphicsExtraReferences = Enumerable.Range(5, Math.Max(0, graphics.Profile.Ranges.Length - 5))
            .Select(_ =>
            {
                var reference = new RangeReferenceState(host as IRangeCaptureHost, false, Invalidate, WaitForRetirementsAsync);
                reference.Changed += ReferenceChanged;
                return reference;
            }).ToArray();
    }

    private void GraphicsViewChanged()
    {
        AllowChartImage = false;
        CurveAppearanceChanged();
    }

    private void InvalidateGraphics()
    {
        graphicsInput = null;
        graphicsValidationDocument = null;
        graphicsConsentWasValidation = false;
    }

    private sealed record GraphicsRole(int Index, int Group, SpreadsheetRangeReference Reference, string Handle,
        SpreadsheetRangeReference Original);

    private async Task AcquireGraphicsAsync(GraphicsDraft options, CancellationToken token, long version)
    {
        InvalidateGraphics();
        if (workbook is not WorkbookAdapter adapter || host is not IWorksheetPrefixSourceHost prefixHost)
        { Code = "office.unsupported-api"; return; }

        var preferenceRevision = preferenceSession?.InputRevision ?? 0;
        var references = GraphicsReferences;
        var roles = new List<GraphicsRole>();
        var jitter = options.Method == AnalysisIds.JitterPlot;
        var jitterById = jitter && options.Get("grouping") == "id";
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        for (var index = 0; index < options.Profile.Ranges.Length; index++)
        {
            var role = options.Profile.Ranges[index];
            var reference = references[index];
            if (jitter && index == 1 && !jitterById) continue;
            if (role.Optional && !jitterById && reference.Text.Length == 0) continue;
            InputRole = GraphicsCulture == "sk" ? role.Slovak : role.English;
            var reply = await reference.ResolveAsync(token);
            if (!Accept(version, token)) return;
            if (reply?.Reference is not { } shape || string.IsNullOrEmpty(reply.Handle) ||
                string.IsNullOrEmpty(shape.WorksheetId))
            { Code = "graphics.reference"; return; }
            if ((role.SingleColumn || jitterById) && shape.ColumnCount != 1)
            { Code = "graphics.shape"; return; }
            if (reply.OriginalReference is { } original && RangeReferenceState.WholeColumns(original))
                InputNotices = InputNotices.Append(new("input.columns-narrowed", InputRole, shape.RowCount, 0)).ToArray();
            roles.Add(new(index, role.AlignmentGroup, shape, reply.Handle, reply.OriginalReference ?? shape));
        }
        InputRole = null;
        if (roles.Count == 0) { Code = "graphics.reference"; return; }
        var first = roles[0].Reference;
        if (jitterById && (roles.Count != 2 || roles[0].Original.StartRow != roles[1].Original.StartRow ||
            roles[0].Original.RowCount != roles[1].Original.RowCount))
        { Code = "graphics.alignment"; return; }
        if (roles.Any(role => role.Reference.WorksheetId != first.WorksheetId || role.Reference.WorksheetName != first.WorksheetName))
        { Code = "graphics.alignment"; return; }

        var allowance = WorksheetPolicy.Input;
        var reservation = allowance.BeginAcquisition();
        var dumbbellOptions = options.Method == AnalysisIds.DumbbellPlot ? options.Capture(GraphicsCulture) : null;
        var rowsByGroup = new Dictionary<int, int>();
        var tiles = new List<(GraphicsRangeTile Tile, string Handle)>();
        foreach (var group in roles.GroupBy(role => role.Group))
        {
            var anchor = group.First().Reference;
            if (group.Any(role => role.Reference.StartRow != anchor.StartRow || role.Reference.RowCount != anchor.RowCount))
            { Code = "graphics.alignment"; return; }
            var columns = group.SelectMany(role => Enumerable.Range(role.Reference.StartColumn, role.Reference.ColumnCount))
                .Distinct().Order().ToArray();
            var starts = Enumerable.Repeat(anchor.StartRow, columns.Length).ToArray();
            var probe = reservation.BeginAcquisition();
            var prefix = probe.AdmitRectangle("active-document", first.WorksheetId, anchor.RowCount, columns, starts);
            var rows = prefix.CompleteRows;
            var headingRows = dumbbellOptions is null
                ? (jitter ? (options.Get("heading") == "Required" ? 1 : 0) : (options.Headings ? 1 : 0))
                : GraphicsBatch1012.DumbbellHeadingRows(dumbbellOptions, group.Key);
            if (rows <= headingRows) { Code = "graphics.no-data"; return; }
            reservation.AdmitRectangle("active-document", first.WorksheetId, rows, columns, starts);
            rowsByGroup.Add(group.Key, rows);
            if (rows < anchor.RowCount)
            {
                var addresses = string.Join(", ", group.Select(role => role.Reference.QualifiedAddress).Distinct());
                var notice = strings?.Format("GraphicsTruncated", addresses, rows, anchor.RowCount) ??
                    $"{addresses}: {rows} of {anchor.RowCount} aligned rows are available.";
                InputTruncationNotice = string.IsNullOrEmpty(InputTruncationNotice) ? notice : InputTruncationNotice + " " + notice;
            }
            foreach (var role in group)
            {
                var shape = role.Reference;
                IEnumerable<GraphicsRangeTile> missing = [new(shape.StartRow, shape.StartColumn, rows, shape.ColumnCount)];
                foreach (var (covered, _) in tiles) missing = missing.SelectMany(part => part.Without(covered)).ToArray();
                tiles.AddRange(missing.Select(part => (part, role.Handle)));
                if (tiles.Count > 64) { Code = "graphics.tile-limit"; return; }
            }
        }

        if (tiles.Sum(part => part.Tile.Positions) > WorkbookAdapter.MaximumInteractiveSnapshotCells ||
            roles.Sum(role => (long)rowsByGroup[role.Group] * role.Reference.ColumnCount) > WorkbookAdapter.MaximumInteractiveSnapshotCells)
        { Code = "input.estimated-bytes"; return; }

        var physical = new List<PhysicalSource>();
        var captures = new Dictionary<GraphicsRangeTile, SpreadsheetRangeData>();
        long remaining = WorkbookAdapter.SnapshotBytes;
        foreach (var (tile, handle) in tiles)
        {
            var shape = SpreadsheetRangeReference.FromAddress(tile.Address, first.WorksheetName);
            shape.WorksheetId = first.WorksheetId;
            var read = await adapter.ReadWorksheetPrefixAsync(shape, new(tile.Rows, tile.Columns, null), token);
            if (!Accept(version, token)) return;
            Code = Safe(read.Code);
            if (!read.Succeeded || read.Value is not { } snapshot) return;
            foreach (var row in snapshot.Rows)
            {
                token.ThrowIfCancellationRequested();
                foreach (var cell in row)
                    if ((remaining -= WorkbookAdapter.SnapshotCellCost(cell)) < 0)
                    { Code = "input.estimated-bytes"; return; }
            }
            captures.Add(tile, snapshot);
            physical.Add(new(snapshot, handle));
        }
        var pin = host is IGraphicsSourceHost graphicsHost
            ? await graphicsHost.PinGraphicsSourcesAsync(physical, token)
            : await prefixHost.PinWorksheetPrefixesAsync(physical, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || !WorkbookAdapter.Bounded(pin.SourceToken, 1024) ||
            !WorkbookAdapter.Bounded(pin.SessionIdentity, 1024) || !WorkbookAdapter.Bounded(pin.WorkbookIdentity, 1024)) return;

        var snapshots = new SpreadsheetRangeData?[options.Profile.Ranges.Length];
        foreach (var role in roles)
        {
            var shape = role.Reference;
            var area = new GraphicsRangeTile(shape.StartRow, shape.StartColumn, rowsByGroup[role.Group], shape.ColumnCount);
            var columns = new SpreadsheetCellValue[area.Rows, area.Columns];
            SpreadsheetRangeData? exemplar = null;
            foreach (var (tile, data) in captures)
            {
                if (tile.Intersection(area) is not { } common) continue;
                exemplar ??= data;
                for (var row = common.Row; row < common.EndRow; row++)
                {
                    token.ThrowIfCancellationRequested();
                    for (var column = common.Column; column < common.EndColumn; column++)
                        columns[row - area.Row, column - area.Column] = data.Rows[row - tile.Row][column - tile.Column];
                }
            }
            var projection = new SpreadsheetRangeData
            {
                WorkbookId = pin.WorkbookIdentity!, WorkbookName = pin.WorkbookDisplayName ?? "",
                WorksheetId = first.WorksheetId, WorksheetName = first.WorksheetName,
                SelectionRevision = pin.SourceToken, StartRow = area.Row, StartColumn = area.Column,
                RowCount = area.Rows, ColumnCount = area.Columns, Address = area.Address,
                DateSystem = exemplar!.DateSystem, DateSerialOrigin = exemplar.DateSerialOrigin
            };
            for (var row = 0; row < area.Rows; row++)
            {
                var cells = new List<SpreadsheetCellValue>(area.Columns);
                for (var col = 0; col < area.Columns; col++) cells.Add(columns[row, col]);
                projection.Rows.Add(cells);
            }
            snapshots[role.Index] = projection;
        }

        allowance.CommitAcquisition(reservation);
        graphicsInput = new(snapshots);
        source = snapshots.First(snapshot => snapshot is not null);
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = options.Revision;
        sourcePreferenceRevision = preferenceRevision;
        SetDefaultOutput(source!);
        ShowMultivariateValidation(snapshots.OfType<SpreadsheetRangeData>().ToArray(), new SpreadsheetValidationReport([]));
        ShowPreview = validationRequested;
        if (InputTruncationNotice is not null)
        {
            graphicsConsentWasValidation = validationRequested;
            pendingInputConsent = graphicsInput;
            Code = "input.truncation-confirmation-required";
        }
    }

    private async Task<OutputDocument?> ComputeGraphicsAsync(GraphicsInput input, GraphicsOptions options, CancellationToken token, long version)
    {
        if (geeBackground is not GeeBackgroundExecution { UsesWorker: true } worker)
        {
            if (!OperatingSystem.IsBrowser())
                return await Task.Run(() => GraphicsWorkerContract.Compute(descriptor.Id, input, options, token), token);
            Code = WorkerStatus("gee.worker.startup"); return null;
        }
        WorksheetWorkerRequest request;
        try { request = GraphicsWorkerContract.Prepare(descriptor.Id, input, options); }
        catch (JsonException) { Code = WorkerStatus("gee.worker.input-budget"); return null; }
        void Progress() => StartWorkerDeadline(version, token);
        Progress();
        var response = await worker.RunWorksheetAsync(request, token, Progress);
        if (!Accept(version, token)) return null;
        pending?.CancelAfter(TimeSpan.FromSeconds(30));
        if (response.Document is null) Code = WorkerStatus(response.Code);
        return response.Document;
    }

    private async Task ValidateGraphicsAsync(GraphicsDraft options, CancellationToken token, long version)
    {
        if (!Current || RequiresInputConsent || graphicsInput is not { } input || !await CheckPreparedSourceAsync(token, version)) return;
        SetStage(ExecutionStage.Validation);
        var output = await ComputeGraphicsAsync(input, options.Capture(GraphicsCulture), token, version);
        if (output is null || !Accept(version, token) || !await CheckPreparedSourceAsync(token, version)) return;
        graphicsValidationDocument = output;
        var issues = output.Artifacts.OfType<OutputDiagnosticArtifact>().Select(issue => new SpreadsheetValidationIssue(issue.Code,
            issue.Severity == OutputDiagnosticSeverity.Fault ? SpreadsheetValidationSeverity.Error : SpreadsheetValidationSeverity.Warning,
            issue.Message, issue.FieldPath));
        ShowMultivariateValidation(input.Ranges.OfType<SpreadsheetRangeData>().ToArray(), new SpreadsheetValidationReport(issues));
        Code = Preview?.Valid == true ? "workbook.ok" : "input.validation-failed";
    }
}

internal readonly record struct GraphicsRangeTile(int Row, int Column, int Rows, int Columns)
{
    internal int EndRow => Row + Rows;
    internal int EndColumn => Column + Columns;
    internal long Positions => (long)Rows * Columns;
    internal string Address => $"{SpreadsheetRangeAddress.ColumnLetters(Column)}{Row}:" +
        $"{SpreadsheetRangeAddress.ColumnLetters(EndColumn - 1)}{EndRow - 1}";

    internal GraphicsRangeTile? Intersection(GraphicsRangeTile other)
    {
        var top = Math.Max(Row, other.Row);
        var left = Math.Max(Column, other.Column);
        var bottom = Math.Min(EndRow, other.EndRow);
        var right = Math.Min(EndColumn, other.EndColumn);
        return top < bottom && left < right ? new(top, left, bottom - top, right - left) : null;
    }

    internal IEnumerable<GraphicsRangeTile> Without(GraphicsRangeTile other)
    {
        if (Intersection(other) is not { } overlap) { yield return this; yield break; }
        if (Row < overlap.Row) yield return new(Row, Column, overlap.Row - Row, Columns);
        if (overlap.EndRow < EndRow) yield return new(overlap.EndRow, Column, EndRow - overlap.EndRow, Columns);
        if (Column < overlap.Column) yield return new(overlap.Row, Column, overlap.Rows, overlap.Column - Column);
        if (overlap.EndColumn < EndColumn) yield return new(overlap.Row, overlap.EndColumn, overlap.Rows, EndColumn - overlap.EndColumn);
    }
}
