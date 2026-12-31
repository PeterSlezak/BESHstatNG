using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private LinearModelObservationWeights? retainedLinearWeights;

    private OutputDocument LinearObservationProjection(OutputDocument report)
    {
        if (draft is not LinearModelOptionDraft linear || retainedLinearWeights is null) return report;
        var artifacts = report.Artifacts.Where(artifact => artifact.Id != LinearModelObservationWeights.TableId);
        if (linear.OutputObservationWeights)
        {
            var tables = artifacts.ToList();
            var diagnostic = tables.FindIndex(artifact => artifact.Id is "table-regression-diagnostic-rows" or "table-regression-new-predictions" ||
                artifact.Kind != OutputArtifactKind.Table);
            tables.Insert(diagnostic < 0 ? tables.Count : diagnostic, retainedLinearWeights.ToTable());
            return new OutputDocument(tables);
        }
        return new OutputDocument(artifacts);
    }

    private void ProjectLinearObservationWeights()
    {
        if (disposed || document is null || retainedLinearWeights is null || !Current) return;
        document = LinearObservationProjection(document);
        UpdateTablePreviews();
        DestinationEdited();
    }

    private async Task<bool> TryAcquireAlignedAreasAsync(LinearModelOptionDraft? options,
        ILinearRangeCaptureHost linearHost, WorkbookAdapter adapter, bool allowSelection, bool reviewOnly,
        CancellationToken token, long version)
    {
        if (host is not IRangeCaptureHost rangeHost) return false;
        var prior = InputReference.CapturedTrainingAreas;
        var text = InputReference.Text;
        if (prior is null && text.Length != 0)
        {
            try { RangeReferenceState.Parse(text, false); return false; }
            catch (ArgumentException) { if (!text.Contains(',')) return false; }
        }
        if (prior is null && text.Length == 0 && !allowSelection) return false;
        await host.InvalidateAsync();
        if (!Accept(version, token)) return true;

        string? defaultSheet = null;
        if (text.Length == 0)
        {
            var captured = await linearHost.CaptureLinearSelectionAsync(false, token);
            if (!Accept(version, token)) return true;
            if (captured?.Code != "workbook.ok") { Code = Safe(captured?.Code); return true; }
            if (captured.Areas is not { Length: > 1 })
            {
                if (captured.Reference is not null) InputReference.RememberSelection(captured);
                return false;
            }
            prior = captured;
            text = string.Join(",", captured.Areas.Select(area => area.Reference!.QualifiedAddress));
        }
        else if (!text.Contains('!') || text.IndexOf('!') > text.IndexOf(','))
        {
            var active = await linearHost.CaptureLinearSelectionAsync(true, token);
            if (!Accept(version, token)) return true;
            if (active?.Reference is not { } sheet) { Code = Safe(active?.Code); return true; }
            defaultSheet = sheet.WorksheetName;
        }

        SpreadsheetRangeReference[] shapes;
        try { shapes = LinearModelTrainingAreas.Parse(text, defaultSheet); }
        catch (ArgumentException) { Code = "input.linear-area-alignment"; return true; }

        var captures = new List<RangeCaptureReply>(shapes.Length);
        foreach (var shape in shapes)
        {
            var saved = prior?.Areas?.SingleOrDefault(item => item.Reference?.QualifiedAddress == shape.QualifiedAddress);
            var captured = await rangeHost.ResolveReferenceAsync(shape, saved?.Handle, token);
            if (!Accept(version, token)) return true;
            if (captured?.Code != "workbook.ok" || captured.Reference is null || string.IsNullOrEmpty(captured.Handle))
            { Code = Safe(captured?.Code); return true; }
            captures.Add(captured);
        }

        var first = captures[0].Reference!;
        var columns = captures.SelectMany(item => Enumerable.Range(item.Reference!.StartColumn, item.Reference.ColumnCount)).ToArray();
        if (captures.Any(item => item.Reference!.WorksheetId != first.WorksheetId ||
                                 item.Reference.StartRow != first.StartRow || item.Reference.RowCount != first.RowCount))
        { Code = "input.linear-area-alignment"; return true; }
        var allowance = WorksheetPolicy.Input;
        var reservation = allowance.BeginAcquisition();
        var prefix = reservation.AdmitRectangle("active-document", first.WorksheetId, first.RowCount, columns,
            Enumerable.Repeat(first.StartRow, columns.Length).ToArray());
        if (prefix.CompleteRows < (Header == SpreadsheetHeaderMode.None ? 1 : 2)) { Code = "input.total-cells"; return true; }
        if (prefix.WasTruncated)
        {
            var addresses = string.Join(", ", captures.Select(item => item.Reference!.QualifiedAddress));
            var completeCells = (long)prefix.CompleteRows * columns.Length;
            InputTruncationNotice = strings?.Format("InputTruncated", addresses, completeCells, prefix.Requested,
                prefix.Requested - completeCells, prefix.CompleteRows, prefix.PartialColumns > 0 ? 1 : 0) ??
                new WorksheetCellPrefix(first.RowCount, columns.Length, completeCells).Describe(addresses);
        }

        long bytesLeft = WorkbookAdapter.SnapshotBytes;
        var parts = new List<PhysicalSource>(captures.Count);
        foreach (var capture in captures)
        {
            var shape = capture.Reference!;
            var retained = new WorksheetCellPrefix(shape.RowCount, shape.ColumnCount, (long)prefix.CompleteRows * shape.ColumnCount);
            var acquired = await adapter.ReadWorksheetPrefixAsync(shape, retained, token);
            if (!Accept(version, token)) return true;
            Code = Safe(acquired.Code);
            if (!acquired.Succeeded) return true;
            bytesLeft -= acquired.Value!.Rows.SelectMany(row => row).Sum(WorkbookAdapter.SnapshotCellCost);
            if (bytesLeft < 0) { Code = "input.estimated-bytes"; return true; }
            parts.Add(new(acquired.Value, capture.Handle!));
        }

        SpreadsheetRangeData assembled;
        try { assembled = LinearModelTrainingAreas.Assemble(parts); }
        catch (ArgumentException) { Code = "input.linear-area-alignment"; return true; }
        if (prefix.PartialColumns > 0)
        {
            reservation = allowance.BeginAcquisition();
            reservation.AdmitRectangle("active-document", first.WorksheetId, prefix.CompleteRows, columns,
                Enumerable.Repeat(first.StartRow, columns.Length).ToArray());
        }
        allowance.CommitAcquisition(reservation);
        if (captures.Count > 1)
            InputReference.RememberTrainingAreas(new() { Code = "workbook.ok", Handle = captures[0].Handle,
                Reference = captures[0].Reference, Areas = captures.ToArray() });
        else InputReference.FromSnapshot(parts[0].Snapshot, captures[0].Handle, captures[0].OriginalReference);

        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return true;
        if (options is not null)
        {
            await ValidateRegressionCaptureAsync(options, new(assembled, ""), null, preferenceSession?.InputRevision ?? 0,
                token, version, remainingInput: allowance.Remaining, retainedTrainingFragments: parts.Select(part => part.Snapshot).ToArray(),
                linearParts: parts);
        }
        else
        {
            var revision = preferenceSession?.InputRevision ?? 0;
            var pin = await linearHost.PinLinearTrainingAreasAsync(parts, token);
            if (!Accept(version, token)) return true;
            await CaptureColumnRoleAsync(new(assembled, ""), null, revision, token, version, reviewOnly, pin, pinnedAreas: true);
        }
        return true;
    }
}
