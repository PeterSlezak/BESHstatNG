using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
#if DEBUG
    internal Func<WorksheetWorkerRequest, CancellationToken, Task<GeeBackgroundResult>>? ControlledPcoaWorker { get; set; }
#endif

    public int PcoaAxisCount => IsPcoa && document?.Artifacts.OfType<OutputPlotArtifact>().Any(plot => plot.Id == PcoaReport.MapId) == true
        ? (document.Artifacts.OfType<OutputTableArtifact>().FirstOrDefault(t => t.Id == PcoaReport.ScoresId)?.ColumnCount ?? 1) - 1
        : 0;
    public int PcoaAxisX { get; private set; } = 1;
    public int PcoaAxisY { get; private set; } = 2;

    public Task SetPcoaAxesAsync(int x, int y) => Operation(async (token, version) =>
    {
        if (!Current || document is null || x < 1 || y < 1 || x == y || x > PcoaAxisCount || y > PcoaAxisCount)
            return;
        if (!await CheckPreparedSourceAsync(token, version)) return;
        var labels = ((PcoaAnalysisOptions)draft.Snapshot()).ShowLabels;
        document = PcoaReport.ReprojectMap(document, x, y, labels, token);
        PcoaAxisX = x;
        PcoaAxisY = y;
        portablePreviews.Clear();
        DestinationEdited();
        Code = "analysis.completed";
    });

    private async Task AcquirePcoaRangesAsync(bool allowSelection, CancellationToken token, long version)
    {
        if (workbook is not WorkbookAdapter adapter || host is not IWorksheetPrefixSourceHost prefixHost ||
            host is not IRangeCaptureHost rangeHost) return;
        var acquisitionPreferenceRevision = preferenceSession?.InputRevision ?? 0;
        var options = (PcoaAnalysisOptions)draft.Snapshot();
        var roles = new[] { InputReference, CategoryReference, ValueReference, TestSdReference };
        var captures = new RangeCaptureReply?[roles.Length];
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        for (int i = 0; i < roles.Length; i++)
        {
            if (roles[i].Text.Length > 0) captures[i] = await roles[i].ResolveAsync(token);
            else if (i == 0 && allowSelection) captures[0] = await rangeHost.CaptureSelectionAsync(false, token);
            else if (i > 0) continue;
            if (!Accept(version, token)) return;
            if (captures[i]?.Reference is null || string.IsNullOrEmpty(captures[i]?.Handle))
            { Code = Safe(captures[i]?.Code ?? "input.invalid-reference"); return; }
        }

        int objects;
        var first = captures[0]!.Reference!;
        var pcoaDraft = (PcoaOptionDraft)draft;
        foreach (var role in Enum.GetValues<PcoaRole>())
        {
            if (pcoaDraft.RoleError(role, first.ColumnCount) is null) continue;
            Code = $"pcoa.role-{role.ToString().ToLowerInvariant()}";
            return;
        }
        try { objects = PcoaApplicationService.CheckSelection(first.RowCount, first.ColumnCount, options); }
        catch (ArgumentException) { Code = "pcoa.shape"; return; }
        bool IsVector(SpreadsheetRangeReference? shape) => shape is null ||
            shape.RowCount == 1 && shape.ColumnCount == objects || shape.ColumnCount == 1 && shape.RowCount == objects;
        if (!IsVector(captures[1]?.Reference) || !IsVector(captures[2]?.Reference) ||
            captures[3]?.Reference is { } descriptors &&
            (descriptors.RowCount != objects + (options.DescriptorHeaders ? 1 : 0) ||
             descriptors.ColumnCount > PcoaDistances.MaximumFeatures))
        { Code = "pcoa.shape"; return; }

        var allowance = WorksheetPolicy.Input;
        var reservation = allowance.BeginAcquisition();
        foreach (var capture in captures)
        {
            if (capture?.Reference is not { } shape) continue;
            var admitted = reservation.AdmitRectangle("active-document", shape.WorksheetId, shape.RowCount,
                Enumerable.Range(shape.StartColumn, shape.ColumnCount).ToArray(),
                Enumerable.Repeat(shape.StartRow, shape.ColumnCount).ToArray());
            if (admitted.WasTruncated) { Code = "pcoa.shape"; return; }
        }
        var snapshots = new SpreadsheetRangeData?[roles.Length];
        var physical = new List<PhysicalSource>();
        var bytesLeft = (long)WorkbookAdapter.SnapshotBytes;
        for (int i = 0; i < captures.Length; i++)
        {
            if (captures[i]?.Reference is not { } shape) continue;
            var prefix = new WorksheetCellPrefix(shape.RowCount, shape.ColumnCount, (long)shape.RowCount * shape.ColumnCount);
            var received = await adapter.ReadWorksheetPrefixAsync(shape, prefix, token);
            if (!Accept(version, token)) return;
            Code = Safe(received.Code);
            if (!received.Succeeded || received.Value is null) return;
            var snapshot = received.Value;
            bytesLeft -= snapshot.Rows.SelectMany(row => row).Sum(WorkbookAdapter.SnapshotCellCost);
            if (bytesLeft < 0) { Code = "input.estimated-bytes"; return; }
            snapshots[i] = snapshot;
            physical.Add(new(snapshot, captures[i]!.Handle!));
        }

        var pin = await prefixHost.PinWorksheetPrefixesAsync(physical, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrEmpty(pin.SourceToken) || string.IsNullOrEmpty(pin.SessionIdentity)) return;
        var retained = snapshots.OfType<SpreadsheetRangeData>().ToArray();
        foreach (var part in retained)
        {
            part.WorkbookId = pin.WorkbookIdentity ?? part.WorkbookId;
            part.SelectionRevision = pin.SourceToken;
            if (pin.WorkbookDisplayName is { } name) part.WorkbookName = name;
        }

        var primary = snapshots[0]!;
        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return;
        var validation = PcoaApplicationService.ValidateShape(primary, options);
        ShowMultivariateValidation(retained, validation);
        if (!validation.IsValid) { await host.InvalidateAsync(); return; }
        allowance.CommitAcquisition(reservation);
        SetDefaultOutput(primary);
        source = primary;
        multivariateInput = new PcoaRangeInputs { Data = primary, Labels = snapshots[1], Weights = snapshots[2], Descriptors = snapshots[3] };
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = draft.Revision;
        sourcePreferenceRevision = acquisitionPreferenceRevision;
        for (int i = 0; i < roles.Length; i++)
            if (captures[i] is { } capture) roles[i].RememberSelection(capture);
    }
}
