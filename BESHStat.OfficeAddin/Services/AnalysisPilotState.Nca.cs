using System.Text.Json;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    public NcaDraft? Nca => draft as NcaDraft;
    private OutputDocument? ncaValidation;
    private bool ncaValidatedForRun;
    public bool CanValidateNca => Nca is not null && CanStartOperation && Supported &&
        (InputReference.Text.Length == 0 || InputReference.IsValid);
    private bool CanRunNca => Nca is not null && CanStartOperation && Current && ncaValidatedForRun;
    internal OutputDocument? NcaValidation => ncaValidation;

    private void ClearNcaValidation()
    {
        ncaValidation = null;
        ncaValidatedForRun = false;
    }

    private async Task ValidateNcaAsync(NcaDraft options, CancellationToken token, long version)
    {
        if (Picking || !Supported) { Code = "analysis.invalid-request"; return; }
        source = null;
        sourceToken = session = null;
        writtenDocument = document = null;
        result = null;
        Tables = [];
        Preview = null;
        ClearNcaValidation();
        ClearOutput();
        if (workbook is not WorkbookAdapter adapter || host is not IRangeCaptureHost rangeHost)
        { Code = "office.unsupported-api"; return; }
        SetStage(ExecutionStage.Acquisition);
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        var reply = InputReference.Text.Length == 0
            ? await rangeHost.CaptureSelectionAsync(false, token)
            : await InputReference.ResolveAsync(token);
        if (!Accept(version, token)) return;
        if (reply is not { Reference: { } reference, Handle.Length: > 0, Code: "workbook.ok" })
        {
            Code = reply is null ? "nca.reference" : Safe(reply.Code);
            return;
        }
        if (reply.OriginalReference is not null || RangeReferenceState.WholeColumns(reference))
        { Code = "nca.explicit-range"; return; }
        if (reference.WorksheetId.Length == 0 || reply.Areas is { Length: > 1 })
        { Code = "nca.reference"; return; }
        var config = options.Capture();
        if (!NcaWorkerContract.MapValid(config.Columns, reference.ColumnCount, config.Analysis.Keyed, config.Analysis.ManualTerminal))
        { Code = "nca.roles"; return; }
        // Refuse the full selection above the user allowance before reading any cells.
        var requested = (long)reference.RowCount * reference.ColumnCount;
        if (requested > WorksheetPolicy.Input.Remaining)
        { Code = "nca.incomplete"; return; }
        InputReference.RememberSelection(reply);
        var capture = await adapter.CaptureWorksheetPrefixAsync(reference, WorksheetPolicy.Input, token,
            tileVerified: () => { if (Accept(version, token)) pending?.CancelAfter(TimeSpan.FromSeconds(30)); },
            current: () => VersionsCurrent(version));
        if (!Accept(version, token)) return;
        if (capture.InputExtract?.WasTruncated == true)
        { Code = "nca.incomplete"; return; }
        if (!capture.Succeeded || capture.Value is not { } snapshot)
        { Code = Safe(capture.Code); return; }
        if (snapshot.RowCount != reference.RowCount || snapshot.ColumnCount != reference.ColumnCount ||
            snapshot.StartRow != reference.StartRow || snapshot.StartColumn != reference.StartColumn ||
            snapshot.WorksheetId != reference.WorksheetId || snapshot.WorksheetName != reference.WorksheetName ||
            snapshot.Rows.Count != snapshot.RowCount || snapshot.Rows.Any(row => row?.Count != snapshot.ColumnCount))
        { Code = "nca.incomplete"; return; }
        var pin = await rangeHost.PinReferenceSourceAsync(snapshot, reply.Handle, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin is not { Code: "workbook.ok", SourceToken.Length: > 0, SessionIdentity.Length: > 0 })
        { if (Code == "workbook.ok") Code = "host.invalid-response"; return; }
        snapshot.WorkbookId = pin.WorkbookIdentity ?? snapshot.WorkbookId;
        snapshot.SelectionRevision = pin.SourceToken;
        source = snapshot;
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = options.Revision;
        sourcePreferenceRevision = preferenceSession?.InputRevision ?? 0;
        SetDefaultOutput(snapshot);
        SetStage(ExecutionStage.Validation);
        var output = await ExecuteNcaAsync(snapshot, config, true, token, version);
        if (!Accept(version, token) || output is null || !await CheckPreparedSourceAsync(token, version)) return;
        try { (ncaValidation, ncaValidatedForRun) = NcaWorkerContract.ReadValidation(output); }
        catch (FormatException) { Code = WorkerStatus("gee.worker.protocol"); return; }
        Code = ncaValidatedForRun ? "nca.validated" : "nca.ineligible";
    }

    private async Task RunNcaAsync(NcaDraft options, CancellationToken token, long version)
    {
        await EnsureDiagnosticRunAsync();
        if (!Accept(version, token)) return;
        if (!Current || !ncaValidatedForRun || source is not { } snapshot)
        { Code = "nca.validation-required"; return; }
        if (!await CheckPreparedSourceAsync(token, version)) return;
        SetStage(ExecutionStage.Analysis);
        await ReportAsync("diagnostic.stage.entered", "analysis");
        var output = await ExecuteNcaAsync(snapshot, options.Capture(), false, token, version);
        if (!Accept(version, token) || output is null || !await CheckPreparedSourceAsync(token, version)) return;
        ClearOutput();
        writtenDocument = null;
        runAlpha = options.ValidatedAlpha;
        runPortableErrors = false;
        document = output;
        result = ResultFromWorker(output);
        UpdateTablePreviews();
        Code = result.Faults.Count == 0 ? "analysis.completed" : result.Faults[0].Code;
    }

    private async Task<OutputDocument?> ExecuteNcaAsync(SpreadsheetRangeData snapshot, NcaOfficeOptions config,
        bool validateOnly, CancellationToken token, long version)
    {
        var request = NcaWorkerContract.Capture(snapshot, config, validateOnly, strings?.Culture.TwoLetterISOLanguageName == "sk");
        if (geeBackground is not GeeBackgroundExecution { UsesWorker: true } worker)
        {
            if (!OperatingSystem.IsBrowser())
                return await Task.Run(() => NcaWorkerContract.Compute(request, token), token);
            Code = WorkerStatus("gee.worker.startup");
            return null;
        }
        void Progress() => StartWorkerDeadline(version, token);
        WorksheetWorkerRequest prepared;
        try { prepared = NcaWorkerContract.Prepare(request); }
        catch (JsonException) { Code = WorkerStatus("gee.worker.input-budget"); return null; }
        Progress();
        var response = await worker.RunWorksheetAsync(prepared, token, Progress);
        if (!Accept(version, token)) return null;
        pending?.CancelAfter(TimeSpan.FromSeconds(30));
        if (response.Document is null) Code = WorkerStatus(response.Code);
        return response.Document;
    }
}
