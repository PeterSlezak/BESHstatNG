using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private sealed record CorrespondenceWriteTarget(string WorksheetName, string WorksheetIdentity, int Row, int Column);
    private sealed record CorrespondenceContinuation(long Start, CorrespondenceWriteTarget Target);

    private string? correspondenceTableId;
    private string? correspondenceOutputPlot;
    private long correspondenceOutputStart;
    private CorrespondenceWriteTarget? correspondenceOutputTarget;
    private CorrespondenceContinuation? correspondenceContinuation;
    private WorksheetOutputPrefix? correspondencePlannedWindow;

    public string? CorrespondenceFitIdentity { get; private set; }
    public int CorrespondenceFitInvocations { get; private set; }
    public bool HasBoundedCorrespondenceReport => IsCorrespondence &&
        document?.Artifacts.OfType<OutputTableArtifact>().Any(table => table.IsCompact) == true;
    public IReadOnlyList<OutputTableArtifact> CorrespondenceTables => IsCorrespondence
        ? document?.Artifacts.OfType<OutputTableArtifact>().Where(table => table.RowCount > 0 && table.ColumnCount > 0).ToArray() ?? []
        : [];
    public OutputTableArtifact? CorrespondenceTable => CorrespondenceTables.FirstOrDefault(table => table.Id == correspondenceTableId)
        ?? CorrespondenceTables.FirstOrDefault();
    public string? CorrespondenceOutputPlot => correspondenceOutputPlot;
    public bool CanAdvanceCorrespondenceOutput => HasBoundedCorrespondenceReport && CanStartOperation && Current &&
        correspondenceOutputPlot is null && correspondenceContinuation is not null;

    public void SelectCorrespondenceTable(string? id)
    {
        if (!HasBoundedCorrespondenceReport || Busy || !CorrespondenceTables.Any(table => table.Id == id)) return;
        correspondenceTableId = id;
        Changed?.Invoke();
    }

    public void SelectCorrespondenceOutputPlot(string? id)
    {
        if (!HasBoundedCorrespondenceReport || Busy || Destination != SpreadsheetOutputDestination.NewWorksheet ||
            id is not null && !Plots.Any(plot => plot.Id == id && PortableWorksheetCharts.Supports(plot)) ||
            id == correspondenceOutputPlot) return;
        correspondenceOutputPlot = id;
        DestinationEdited();
    }

    public void AdvanceCorrespondenceOutput()
    {
        if (!CanAdvanceCorrespondenceOutput || correspondenceContinuation is not { } next) return;
        var target = next.Target;
        var address = SpreadsheetRangeReference.FromAddress(
            $"{SpreadsheetRangeAddress.ColumnLetters(target.Column)}{target.Row}", target.WorksheetName).QualifiedAddress;
        SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, address, NewSheetName);
        correspondenceOutputStart = next.Start;
        correspondenceOutputTarget = target;
        correspondenceContinuation = null;
        DestinationEdited();
    }

    private void ResetCorrespondenceOutputPosition()
    {
        correspondenceOutputStart = 0;
        correspondenceOutputTarget = null;
        correspondenceContinuation = null;
        correspondenceOutputPlot = null;
    }

    private async Task RememberCorrespondenceContinuationAsync(WorksheetOutputPrefix window, WriteIntent writtenIntent,
        CancellationToken token, long version)
    {
        if (correspondenceOutputPlot is not null) return;
        correspondenceContinuation = null;
        if (window.NextPosition >= window.Requested) return;
        var identity = writtenIntent.WorksheetIdentity;
        if (writtenIntent.Destination == SpreadsheetOutputDestination.NewWorksheet)
        {
            if (host is not IRangeCaptureHost rangeHost) return;
            var address = $"{SpreadsheetRangeAddress.ColumnLetters(writtenIntent.StartColumn)}{writtenIntent.StartRow}";
            var reference = SpreadsheetRangeReference.FromAddress(address, writtenIntent.WorksheetName);
            var observed = await rangeHost.ResolveReferenceAsync(reference, null, token);
            if (!VersionsCurrent(version) || token.IsCancellationRequested || observed?.Code != "workbook.ok" ||
                observed.Reference is not { } resolved || resolved.WorksheetName != writtenIntent.WorksheetName ||
                resolved.StartRow != writtenIntent.StartRow || resolved.StartColumn != writtenIntent.StartColumn) return;
            identity = resolved.WorksheetId;
        }
        if (!string.IsNullOrEmpty(identity))
            correspondenceContinuation = new(window.NextPosition, new(writtenIntent.WorksheetName, identity,
                writtenIntent.StartRow, writtenIntent.StartColumn));
    }
}
