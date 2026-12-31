using System.Text.Json;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private SankeyWorksheetInput? sankeyInput;
    public SankeyDraft? Sankey => draft as SankeyDraft;
    internal string? SankeyFault => Sankey is null ? null : result?.Faults.FirstOrDefault(issue => issue.Code == Code)?.Message;

    private async Task AcquireSankeyAsync(SankeyDraft options, CancellationToken token, long version)
    {
        sankeyInput = null;
        if (workbook is not WorkbookAdapter adapter || host is not IWorksheetPrefixSourceHost prefixHost)
        { Code = "office.unsupported-api"; return; }
        if (options.LinkMode && (TestSdReference.Text.Length == 0) != (PredictionReference.Text.Length == 0))
        { Code = "sankey.stage-pair"; return; }
        var roles = new List<(RangeReferenceState State, string Label)> { (InputReference, options.LinkMode ? "SankeySource" : "SankeyStages") };
        if (options.LinkMode) roles.Add((CategoryReference, "SankeyTarget"));
        if (ValueReference.Text.Length > 0) roles.Add((ValueReference, "SankeyWeight"));
        if (options.LinkMode && TestSdReference.Text.Length > 0)
        {
            roles.Add((TestSdReference, "SankeySourceStage"));
            roles.Add((PredictionReference, "SankeyTargetStage"));
        }
        var preferenceRevision = preferenceSession?.InputRevision ?? 0;
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        var resolved = new Dictionary<RangeReferenceState, PairedSourceReference>();
        foreach (var (reference, label) in roles)
        {
            InputRole = strings?[label] ?? label;
            var reply = await reference.ResolveAsync(token);
            if (!Accept(version, token)) return;
            if (reply?.Reference is not { } shape || string.IsNullOrEmpty(reply.Handle))
            { Code = "sankey.reference"; return; }
            if ((!options.LinkMode && reference == InputReference) ? shape.ColumnCount < 2 : shape.ColumnCount != 1)
            { Code = "sankey.shape"; return; }
            if (reply.OriginalReference is { } original && RangeReferenceState.WholeColumns(original))
                InputNotices = InputNotices.Append(new("input.columns-narrowed", InputRole, shape.RowCount, 0)).ToArray();
            resolved.Add(reference, new(shape, reply.Handle));
        }
        InputRole = null;
        var first = resolved[InputReference].Reference;
        if (resolved.Values.Any(item => item.Reference.WorksheetId != first.WorksheetId ||
            item.Reference.WorksheetName != first.WorksheetName || item.Reference.StartRow != first.StartRow ||
            item.Reference.RowCount != first.RowCount))
        { Code = "sankey.alignment"; return; }

        // The only wide range is the initial stage block. A role inside it (or
        // another role's column) uses the already captured physical column.
        var columns = new HashSet<int>();
        var parts = new List<PairedSourceReference>();
        foreach (var (reference, _) in roles)
        {
            var part = resolved[reference];
            if (columns.Contains(part.Reference.StartColumn)) continue;
            parts.Add(part);
            columns.UnionWith(Enumerable.Range(part.Reference.StartColumn, part.Reference.ColumnCount));
        }
        var allowance = WorksheetPolicy.Input;
        var reservation = allowance.BeginAcquisition();
        var admitted = reservation.AdmitRectangle("active-document", first.WorksheetId, first.RowCount,
            columns.Order().ToArray(), Enumerable.Repeat(first.StartRow, columns.Count).ToArray());
        var rows = admitted.CompleteRows;
        if (admitted.WasTruncated)
        {
            var addresses = string.Join(", ", parts.Select(part => part.Reference.QualifiedAddress));
            InputTruncationNotice = strings?.Format("SankeyTruncated", addresses, rows, first.RowCount, first.StartRow)
                ?? $"Only the first {rows} of {first.RowCount} aligned worksheet rows are available for this flow.";
        }
        if (rows <= (options.Headings ? 1 : 0)) { Code = "sankey.no-data"; return; }
        if ((long)rows * columns.Count > WorkbookAdapter.MaximumInteractiveSnapshotCells)
        { Code = "input.estimated-bytes"; return; }

        // Reserve only aligned complete rows, including when a partial row fits the allowance.
        reservation = allowance.BeginAcquisition();
        reservation.AdmitRectangle("active-document", first.WorksheetId, rows,
            columns.Order().ToArray(), Enumerable.Repeat(first.StartRow, columns.Count).ToArray());
        long remainingBytes = WorkbookAdapter.SnapshotBytes;
        var physical = new List<PhysicalSource>();
        foreach (var part in parts)
        {
            var shape = part.Reference;
            var limit = new WorksheetCellPrefix(shape.RowCount, shape.ColumnCount, (long)rows * shape.ColumnCount);
            var reply = await adapter.ReadWorksheetPrefixAsync(shape, limit, token);
            if (!Accept(version, token)) return;
            Code = Safe(reply.Code);
            if (!reply.Succeeded || reply.Value is not { } snapshot) return;
            foreach (var row in snapshot.Rows)
            {
                token.ThrowIfCancellationRequested();
                foreach (var cell in row)
                    if ((remainingBytes -= WorkbookAdapter.SnapshotCellCost(cell)) < 0)
                    { Code = "input.estimated-bytes"; return; }
            }
            physical.Add(new(snapshot, part.Handle));
        }
        var pin = await prefixHost.PinWorksheetPrefixesAsync(physical, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || !WorkbookAdapter.Bounded(pin.SourceToken, 1024) ||
            !WorkbookAdapter.Bounded(pin.SessionIdentity, 1024) || !WorkbookAdapter.Bounded(pin.WorkbookIdentity, 1024)) return;
        allowance.CommitAcquisition(reservation);
        var snapshots = physical.Select(part => part.Snapshot).ToArray();
        foreach (var snapshot in snapshots)
        {
            snapshot.WorkbookId = pin.WorkbookIdentity!;
            snapshot.WorkbookName = pin.WorkbookDisplayName ?? snapshot.WorkbookName;
            snapshot.SelectionRevision = pin.SourceToken!;
        }
        int Column(RangeReferenceState role) => resolved.TryGetValue(role, out var item) ? item.Reference.StartColumn : 0;
        sankeyInput = new(snapshots, first.StartColumn, options.LinkMode ? 0 : first.ColumnCount, Column(CategoryReference),
            Column(ValueReference), Column(TestSdReference), Column(PredictionReference));
        source = snapshots[0];
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = options.Revision;
        sourcePreferenceRevision = preferenceRevision;
        SetDefaultOutput(source);
        ShowMultivariateValidation(snapshots, new SpreadsheetValidationReport([]));
        ShowPreview = validationRequested;
        if (admitted.WasTruncated)
        {
            pendingInputConsent = sankeyInput;
            Code = "input.truncation-confirmation-required";
        }
    }

    private async Task<OutputDocument?> ComputeSankeyAsync(SankeyWorksheetInput input, SankeyWorksheetOptions options,
        CancellationToken token, long version)
    {
        if (geeBackground is not GeeBackgroundExecution { UsesWorker: true } worker)
        {
            if (!OperatingSystem.IsBrowser()) return await Task.Run(() => SankeyWorkerContract.Compute(input, options, token), token);
            Code = WorkerStatus("gee.worker.startup");
            return null;
        }
        WorksheetWorkerRequest request;
        try { request = SankeyWorkerContract.Prepare(input, options); }
        catch (JsonException) { Code = WorkerStatus("gee.worker.input-budget"); return null; }
        void Progress() => StartWorkerDeadline(version, token);
        Progress();
        var response = await worker.RunWorksheetAsync(request, token, Progress);
        if (!Accept(version, token)) return null;
        pending?.CancelAfter(TimeSpan.FromSeconds(30));
        if (response.Document is null) Code = WorkerStatus(response.Code);
        return response.Document;
    }

    private async Task ValidateSankeyAsync(SankeyDraft options, CancellationToken token, long version)
    {
        if (!Current || RequiresInputConsent || sankeyInput is not { } context || !await CheckPreparedSourceAsync(token, version)) return;
        SetStage(ExecutionStage.Validation);
        var output = await ComputeSankeyAsync(context, options.Capture(strings?.Culture.TwoLetterISOLanguageName ?? "en"), token, version);
        if (output is null || !Accept(version, token) || !await CheckPreparedSourceAsync(token, version)) return;
        var issues = output.Artifacts.OfType<OutputDiagnosticArtifact>().Select(issue => new SpreadsheetValidationIssue(issue.Code,
            issue.Severity == OutputDiagnosticSeverity.Fault ? SpreadsheetValidationSeverity.Error : SpreadsheetValidationSeverity.Warning,
            issue.Message, issue.FieldPath));
        ShowMultivariateValidation(context.Ranges, new SpreadsheetValidationReport(issues));
        if (Preview?.Valid == true) Code = "workbook.ok";
    }
}
