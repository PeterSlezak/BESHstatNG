using BESHStatNG.Core.parametric;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private SpreadsheetAnalysisInput? multivariateInput;
    public bool IsPca => draft is PcaOptionDraft;
    public bool IsHotelling => draft is HotellingOptionDraft;
    public bool IsCorrespondence => draft is CorrespondenceOptionDraft;
    public bool IsMultipleCorrespondence => draft is CorrespondenceOptionDraft { Multiple: true };
    public bool IsMultivariate => IsPca || IsHotelling || IsCorrespondence;
    public bool HotellingNullRange => draft is HotellingOptionDraft { Mode: HotellingMeanTestMode.OneSample };
    public bool HotellingPaired => draft is HotellingOptionDraft { Mode: HotellingMeanTestMode.Paired };
    public int PcaAxisX { get; private set; } = 1;
    public int PcaAxisY { get; private set; } = 2;
    public int PcaComponentCount => IsPca && document?.Artifacts.OfType<OutputTableArtifact>()
        .Any(table => table.Id == PcaReport.ScoreTableId) == true ? PcaReport.RetainedComponentCount(document) : 0;
    public string? MultivariateFaultMessage => IsMultivariate ? result?.Faults.FirstOrDefault()?.Message : null;

    private void ClearMultivariate()
    {
        multivariateInput = null;
        PcaAxisX = 1;
        PcaAxisY = 2;
    }

    public Task SetPcaAxesAsync(int x, int y) => Operation(async (token, version) =>
    {
        var count = PcaComponentCount;
        if (!Current || document is null || x < 1 || y < 1 || x > count || y > count || x == y) return;
        if (x == PcaAxisX && y == PcaAxisY) return;
        if (!await CheckPreparedSourceAsync(token, version)) return;
        document = PcaReport.ReprojectPlots(document, x, y, token);
        PcaAxisX = x;
        PcaAxisY = y;
        portablePreviews.Clear();
        DestinationEdited();
        Code = "analysis.completed";
    });

    private async Task AcquireMultivariateAsync(bool allowSelection, CancellationToken token, long version)
    {
        var acquisitionPreferenceRevision = preferenceSession?.InputRevision ?? 0;
        var roles = IsHotelling ? new[] { FirstPairedReference, SecondPairedReference } : [InputReference];
        var captures = new RangeCaptureReply?[roles.Length];
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        for (int i = 0; i < roles.Length; i++)
        {
            var role = roles[i];
            if (role.Text.Length > 0) captures[i] = await role.ResolveAsync(token);
            else if (!IsHotelling && allowSelection && host is IRangeCaptureHost rangeHost)
                captures[i] = await rangeHost.CaptureSelectionAsync(false, token);
            else if (IsHotelling) { Code = "input.invalid-reference"; return; }
            if (!Accept(version, token)) return;
            if ((role.Text.Length > 0 || captures[i] is not null) && captures[i]?.Reference is null)
            { Code = Safe(captures[i]?.Code ?? role.Code); return; }
            if (captures[i] is { Reference: { } shape, OriginalReference: { } original } && RangeReferenceState.WholeColumns(original))
                InputNotices = InputNotices.Append(new("input.columns-narrowed", shape.QualifiedAddress, shape.RowCount, 0)).ToArray();
        }

        IReadOnlyList<SpreadsheetRangeData>? snapshots;
        if (IsHotelling)
        {
            if (workbook is not WorkbookAdapter adapter || host is not IWorksheetPrefixSourceHost)
            { Code = "office.unsupported-api"; return; }
            snapshots = await AcquireHotellingMatricesAsync(adapter, captures.Select(c => c!.Reference!).ToArray(), token, version);
        }
        else
        {
            var shape = captures[0]?.Reference;
            var acquired = shape is not null && workbook is WorkbookAdapter adapter
                ? await adapter.CaptureWorksheetPrefixAsync(shape, WorksheetPolicy.Input, token)
                : await ReadWorkbookInputAsync(shape, token, version);
            if (!Accept(version, token)) return;
            Code = Safe(acquired.Code);
            if (acquired.InputExtract is { WasTruncated: true } prefix)
            {
                if (shape is not null) InputTruncationNotice = InputLimitMessage(shape, prefix);
                if (IsCorrespondence && !IsMultipleCorrespondence)
                {
                    Code = "multivariate.ca.input-truncated";
                    return;
                }
            }
            snapshots = acquired.Succeeded ? [acquired.Value!] : null;
        }
        if (!Accept(version, token) || snapshots is null) return;

        var primary = snapshots[0];
        SpreadsheetAnalysisInput input = IsHotelling ? new SpreadsheetRangeSetData { Ranges = snapshots.ToList() } : primary;
        SetStage(ExecutionStage.Acquisition);
        PilotReply? pin;
        if (host is IWorksheetPrefixSourceHost prefixHost && captures.All(c => !string.IsNullOrEmpty(c?.Handle)))
            pin = await prefixHost.PinWorksheetPrefixesAsync(
                snapshots.Select((snapshot, i) => new PhysicalSource(snapshot, captures[i]!.Handle!)).ToArray(), token);
        else if (!IsHotelling && captures[0]?.Handle is { Length: > 0 } handle && host is IRangeCaptureHost singleHost)
            pin = await singleHost.PinReferenceSourceAsync(primary, handle, token);
        else if (!IsHotelling) pin = await host.PinSourceAsync(primary, token);
        else { Code = "office.unsupported-api"; return; }
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrEmpty(pin.SourceToken) || string.IsNullOrEmpty(pin.SessionIdentity)) return;
        foreach (var snapshot in snapshots)
        {
            snapshot.WorkbookId = pin.WorkbookIdentity ?? snapshot.WorkbookId;
            snapshot.SelectionRevision = pin.SourceToken;
            if (!IsHotelling && pin.WorkbookDisplayName is { } displayName) snapshot.WorkbookName = displayName;
        }
        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return;
        var options = draft.SnapshotForInput(Orientation, Header);
        var validation = options switch
        {
            PcaAnalysisOptions pca => PcaApplicationService.Validate(primary, pca, token),
            CorrespondenceAnalysisOptions correspondence => CorrespondenceApplicationService.Validate(primary, correspondence, token),
            HotellingAnalysisOptions hotelling => HotellingApplicationService.Validate((SpreadsheetRangeSetData)input, hotelling, token),
            _ => throw new InvalidOperationException("Expected multivariate analysis options.")
        };
        ShowMultivariateValidation(snapshots, validation);
        if (!validation.IsValid)
        {
            await host.InvalidateAsync();
            return;
        }
        SetDefaultOutput(primary);
        source = primary;
        multivariateInput = input;
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = draft.Revision;
        sourcePreferenceRevision = acquisitionPreferenceRevision;
        if (!IsHotelling && captures[0] is { } captured) InputReference.RememberSelection(captured);
        else if (!IsHotelling && InputTruncationNotice is null) InputReference.FromSnapshot(primary);
    }

    private void ShowMultivariateValidation(IReadOnlyList<SpreadsheetRangeData> snapshots, SpreadsheetValidationReport validation)
    {
        var issues = validation.Issues.Select(issue => new InputIssue(issue.Code, issue.FieldPath,
            issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn, issue.Severity) { Message = issue.Message }).ToArray();
        var counts = snapshots.SelectMany(s => s.Rows).SelectMany(r => r).GroupBy(cell => cell.Kind)
            .ToDictionary(g => g.Key, g => g.Count());
        Preview = new(snapshots[0].RowCount, snapshots[0].ColumnCount,
            counts.GetValueOrDefault(SpreadsheetCellKind.Number), counts.GetValueOrDefault(SpreadsheetCellKind.Blank),
            counts.GetValueOrDefault(SpreadsheetCellKind.Text), counts.GetValueOrDefault(SpreadsheetCellKind.Bool),
            counts.GetValueOrDefault(SpreadsheetCellKind.CellError), [], issues, validation.IsValid)
        {
            Matrices = snapshots.Select(s => new MatrixInputPreview(s.QualifiedAddress, s.RowCount, s.ColumnCount)).ToArray()
        };
        ShowPreview = true;
        if (!validation.IsValid) Code = "input.validation-failed";
    }

    private async Task<IReadOnlyList<SpreadsheetRangeData>?> AcquireHotellingMatricesAsync(WorkbookAdapter adapter,
        SpreadsheetRangeReference[] shapes, CancellationToken token, long version)
    {
        var first = shapes[0];
        var second = shapes[1];
        if (first.ColumnCount != second.ColumnCount || HotellingNullRange && second.RowCount != 1)
        { Code = "multivariate.hotelling.shape"; return null; }
        if (first.WorksheetId != second.WorksheetId || first.WorksheetName != second.WorksheetName ||
            HotellingPaired && (Math.Max(first.StartRow, second.StartRow) >= Math.Min(
                first.StartRow + first.RowCount, second.StartRow + second.RowCount)))
        { Code = "multivariate.hotelling.alignment"; return null; }

        var columns = shapes.SelectMany(shape => Enumerable.Range(shape.StartColumn, shape.ColumnCount).Select(column =>
        {
            var letter = SpreadsheetRangeAddress.ColumnLetters(column);
            var reference = SpreadsheetRangeReference.FromAddress($"{letter}{shape.StartRow}:{letter}{shape.StartRow + shape.RowCount - 1}", shape.WorksheetName);
            reference.WorksheetId = shape.WorksheetId;
            reference.WorkbookId = "active-document";
            return reference;
        })).ToArray();
        var allowance = WorksheetPolicy.Input;
        var reservation = allowance.BeginAcquisition();
        var plan = new WorksheetColumnReadPlan(columns, reservation.Remaining!.Value, !HotellingPaired, reservation);
        var width = first.ColumnCount;
        int firstRows = plan.RoleRows.Take(width).Min();
        int secondRows = plan.RoleRows.Skip(width).Min();
        var acquired = await adapter.ReadWorksheetColumnsAsync(columns, plan, token);
        if (!Accept(version, token)) return null;
        Code = Safe(acquired.Code);
        if (plan.Retained < plan.Requested)
        {
            var addresses = string.Join(", ", shapes.Select(s => s.QualifiedAddress));
            InputTruncationNotice = strings?.Format("MultivariateInputTruncated", addresses, plan.Retained, plan.Requested, firstRows, secondRows) ??
                $"Input truncated in {addresses}. Read {plan.Retained} of {plan.Requested} cells. The retained ranges contain {firstRows} and {secondRows} complete physical rows.";
        }
        if (!acquired.Succeeded || firstRows == 0 || secondRows == 0) return null;
        allowance.CommitAcquisition(reservation);
        return new[] { Matrix(first, 0, firstRows), Matrix(second, width, secondRows) };

        SpreadsheetRangeData Matrix(SpreadsheetRangeReference shape, int start, int rows)
        {
            var parts = acquired.Value!.Skip(start).Take(width).ToArray();
            return new SpreadsheetRangeData
            {
                WorksheetId = shape.WorksheetId, WorksheetName = shape.WorksheetName,
                StartRow = shape.StartRow, StartColumn = shape.StartColumn, RowCount = rows, ColumnCount = width,
                Address = $"{SpreadsheetRangeAddress.ColumnLetters(shape.StartColumn)}{shape.StartRow}:" +
                    $"{SpreadsheetRangeAddress.ColumnLetters(shape.StartColumn + width - 1)}{shape.StartRow + rows - 1}",
                Rows = Enumerable.Range(0, rows).Select(row => parts.Select(part => part.Rows[row][0]).ToList()).ToList()
            };
        }
    }

    private async Task<OutputDocument?> RunMultivariateAsync(SpreadsheetAnalysisInput input, SpreadsheetAnalysisOptions options,
        CancellationToken token, long version)
    {
        if (geeBackground is not GeeBackgroundExecution { UsesWorker: true } worker)
        {
            if (!OperatingSystem.IsBrowser()) return MultivariateWorkerContract.Run(descriptor.Id, input, options, token);
            Code = WorkerStatus("gee.worker.startup");
            return null;
        }
        void Progress() => StartWorkerDeadline(version, token);
        WorksheetWorkerRequest request;
        try { request = MultivariateWorkerContract.Prepare(input, options); }
        catch (System.Text.Json.JsonException) { Code = WorkerStatus("gee.worker.input-budget"); return null; }
        Progress();
        var background = await worker.RunWorksheetAsync(request, token, Progress);
        if (!Accept(version, token)) return null;
        pending?.CancelAfter(TimeSpan.FromSeconds(30));
        if (background.Document is null) Code = WorkerStatus(background.Code);
        return background.Document;
    }
}
