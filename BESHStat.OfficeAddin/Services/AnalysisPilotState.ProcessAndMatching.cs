using System.Text.Json;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    public bool IsProcessOrMatching => draft is SpcOptionDraft or PsmOptionDraft;
    public string? ProcessOrMatchingFault => IsProcessOrMatching ? result?.Faults.FirstOrDefault(issue => issue.Code == Code)?.Message : null;

    private async Task CaptureProcessOrMatchingAsync(PhysicalSource physical, RangeCaptureReply? resolved,
        long preferenceRevision, CancellationToken token, long version)
    {
        var snapshot = physical.Snapshot;
        if (InputTruncationNotice is not null || (long)snapshot.RowCount * snapshot.ColumnCount > WorksheetPolicy.Input.Maximum ||
            resolved?.Reference is { } shape && (snapshot.RowCount != shape.RowCount || snapshot.ColumnCount != shape.ColumnCount))
        {
            Code = "input.process-matching-complete-range";
            return;
        }

        var pin = host is IWorksheetPrefixSourceHost prefixHost && physical.Handle.Length > 0
            ? await prefixHost.PinWorksheetPrefixesAsync([physical], token)
            : host is IRangeCaptureHost rangeHost && physical.Handle.Length > 0
                ? await rangeHost.PinReferenceSourceAsync(snapshot, physical.Handle, token)
                : await host.PinSourceAsync(snapshot, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrEmpty(pin.SourceToken) || string.IsNullOrEmpty(pin.SessionIdentity)) return;

        snapshot.WorkbookId = pin.WorkbookIdentity ?? snapshot.WorkbookId;
        snapshot.WorkbookName = pin.WorkbookDisplayName ?? snapshot.WorkbookName;
        snapshot.SelectionRevision = pin.SourceToken;
        source = snapshot;
        if (draft is PsmOptionDraft psm)
            psm.CaptureReferenceLevels(snapshot, Header == SpreadsheetHeaderMode.Required,
                strings?.Culture ?? System.Globalization.CultureInfo.InvariantCulture);
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = draft.Revision;
        sourcePreferenceRevision = preferenceRevision;
        InputRole = null;
        if (resolved is not null) InputReference.RememberSelection(resolved);
        else InputReference.FromSnapshot(snapshot);
        SetDefaultOutput(snapshot);
        ShowMultivariateValidation([snapshot], new SpreadsheetValidationReport([]));
        ShowPreview = validationRequested;
    }

    private SpreadsheetAnalysisOptions CaptureProcessOrMatchingOptions()
    {
        var header = Header == SpreadsheetHeaderMode.Required;
        var culture = strings?.Culture.TwoLetterISOLanguageName ?? "en";
        return draft switch
        {
            SpcOptionDraft spc => spc.Capture(header, culture),
            PsmOptionDraft psm => psm.Capture(header, culture),
            _ => throw new InvalidOperationException("Unknown worksheet options.")
        };
    }

    private async Task ValidateProcessOrMatchingAsync(SpreadsheetRangeData input, CancellationToken token, long version)
    {
        if (!await CheckPreparedSourceAsync(token, version)) return;
        SetStage(ExecutionStage.Validation);
        var validation = await RunProcessOrMatchingAsync(input, CaptureProcessOrMatchingOptions(), token, version, validateOnly: true);
        if (!Accept(version, token) || validation is null || !await CheckPreparedSourceAsync(token, version)) return;
        var issues = validation.Artifacts.OfType<OutputDiagnosticArtifact>().Select(issue => new SpreadsheetValidationIssue(
            issue.Code, issue.Severity == OutputDiagnosticSeverity.Fault ? SpreadsheetValidationSeverity.Error : SpreadsheetValidationSeverity.Warning,
            issue.Message, issue.FieldPath));
        ShowMultivariateValidation([input], new SpreadsheetValidationReport(issues));
        Code = Preview?.Valid == true ? "workbook.ok" : "input.validation-failed";
    }

    private async Task<OutputDocument?> RunProcessOrMatchingAsync(SpreadsheetRangeData input, SpreadsheetAnalysisOptions options,
        CancellationToken token, long version, bool validateOnly = false)
    {
        if (geeBackground is not GeeBackgroundExecution { UsesWorker: true } worker)
        {
            if (!OperatingSystem.IsBrowser())
                return await Task.Run(() => options switch
                {
                    SpcWorksheetOptions spc => SpcWorkerContract.Compute(new(1, descriptor.Id, input, spc, validateOnly), token),
                    PsmAnalysisOptions psm => PsmWorkerContract.Compute(new(1, input, psm, validateOnly), token),
                    _ => throw new InvalidOperationException("Unknown worksheet options.")
                }, token);
            Code = WorkerStatus("gee.worker.startup");
            return null;
        }

        WorksheetWorkerRequest request;
        try
        {
            request = options switch
            {
                SpcWorksheetOptions spc => SpcWorkerContract.Prepare(descriptor.Id, input, spc, validateOnly),
                PsmAnalysisOptions psm => PsmWorkerContract.Prepare(input, psm, validateOnly),
                _ => throw new InvalidOperationException("Unknown worksheet options.")
            };
        }
        catch (JsonException)
        {
            Code = WorkerStatus("gee.worker.input-budget");
            return null;
        }
        void Progress() => StartWorkerDeadline(version, token);
        Progress();
        var background = await worker.RunWorksheetAsync(request, token, Progress);
        if (!Accept(version, token)) return null;
        pending?.CancelAfter(TimeSpan.FromSeconds(30));
        if (background.Document is null) Code = WorkerStatus(background.Code);
        return background.Document;
    }
}
