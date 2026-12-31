using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private readonly ManovaWorkerSession managedManova = new();
    private string? manovaFitIdentity;
    private string? manovaWritingPlan;
    private bool recoveryDeclined;
    public bool CanCheckManovaRecovery => !disposed && RequiresRecovery && IsManova &&
        manovaFitIdentity is not null && sourceToken is not null &&
        WriteOutcome is { } previous && host is WorkbookTransport concrete && concrete.CanReconcileManova(previous);
    public bool ManovaRecoveryDeclined => recoveryDeclined;
    public void DeclineManovaRecovery()
    {
        if (Busy || !CanCheckManovaRecovery) return;
        recoveryDeclined = true;
        Changed?.Invoke();
    }

    public Task CheckManovaRecoveryAsync()
    {
        if (!CanCheckManovaRecovery || WriteOutcome is not { } previous || host is not WorkbookTransport concrete)
            return Task.CompletedTask;
        var sourceId = sourceToken!;
        var fit = manovaFitIdentity;
        recoveryDeclined = false;
        return Operation(async (token, version) =>
        {
            SetStage(ExecutionStage.Output);
            var code = await concrete.ReconcileManovaAsync(previous, sourceId, token);
            if (!VersionsCurrent(version) || token.IsCancellationRequested) return;
            if (code == "output.manova-recovery-verified" && fit == manovaFitIdentity &&
                sourceToken == sourceId && ReferenceEquals(previous, WriteOutcome))
            {
                requiresRecovery = false;
                ClearOutput();
                Code = code;
            }
            else
            {
                if (code is "input.preview-stale" or "user.document-changed") Invalidate();
                Code = code is "host.busy" or "output.manova-recovery-conflict" or "input.preview-stale" or "user.document-changed"
                    ? code : "output.manova-recovery-conflict";
            }
        });
    }
    private string? manovaSourceBinding;
    public bool IsManova => draft is ManovaOptionDraft;
    public bool UsesColumnRoleReview => IsAncova || IsManova;

    private bool InvalidateManovaProjection()
    {
        if (disposed || writing || source is null || draft is not ManovaOptionDraft manova ||
            manovaSourceBinding != manova.Binding(Header)) return false;
        generation++;
        pending?.Cancel();
        sourceRevision = draft.Revision;
        result = null;
        document = writtenDocument = null;
        Tables = [];
        ClearOutput();
        Code = draft.IsValid ? "workbook.ok" : "input.validation-failed";
        QueueRetirement(outputOnly: true);
        Changed?.Invoke();
        return true;
    }

    private async Task<OutputDocument?> ExecuteManovaAsync(SpreadsheetRangeData input, ManovaOptions options, bool validateOnly,
        CancellationToken token, long version)
    {
        var existing = manovaFitIdentity;
        var id = existing ?? Guid.NewGuid().ToString("N");
        var snapshot = validateOnly || existing is null ? input : null;
        OutputDocument? report;
        if (geeBackground is not GeeBackgroundExecution { UsesWorker: true } worker)
        {
            if (OperatingSystem.IsBrowser())
            {
                Code = WorkerStatus("gee.worker.startup");
                return null;
            }
            report = await Task.Run(() => managedManova.Run(snapshot, options, validateOnly, id, token), token);
        }
        else
        {
            void Progress() => StartWorkerDeadline(version, token, true);
            WorksheetWorkerRequest request;
            try { request = ManovaWorkerContract.Prepare(snapshot, options, validateOnly, id); }
            catch (System.Text.Json.JsonException) { Code = WorkerStatus("gee.worker.input-budget"); return null; }
            Progress();
            var background = await worker.RunWorksheetAsync(request, token, Progress);
            if (!Accept(version, token)) return null;
            pending?.CancelAfter(TimeSpan.FromSeconds(30));
            report = background.Document;
            if (report is null)
            {
                manovaFitIdentity = null;
                Code = WorkerStatus(background.Code);
                return null;
            }
        }
        if (!Accept(version, token)) return null;
        if (!validateOnly)
        {
            var faults = report.Artifacts.OfType<OutputDiagnosticArtifact>()
                .Where(note => note.Severity == OutputDiagnosticSeverity.Fault).ToArray();
            manovaFitIdentity = faults.Length == 0 ? id
                : existing is not null && faults.All(note => note.Code == "manova.planned") ? existing : null;
        }
        return report;
    }
}
