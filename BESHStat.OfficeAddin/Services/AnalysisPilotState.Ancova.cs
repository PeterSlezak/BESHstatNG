using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private bool ancovaConsentIsReview;
    public bool IsAncova => draft is AncovaOptionDraft;
    public IReadOnlyList<OutputTableArtifact>? AncovaReview { get; private set; }

    private string AncovaReportCulture => strings?.Culture.Name ?? "en-US";

    private async Task CaptureColumnRoleAsync(PhysicalSource physical, RangeCaptureReply? resolved,
        long preferenceRevision, CancellationToken token, long version, bool reviewOnly,
        PilotReply? pinned = null, bool pinnedAreas = false)
    {
        var snapshot = physical.Snapshot;
        var pin = pinnedAreas ? pinned : physical.Handle.Length > 0 && host is IRangeCaptureHost rangeHost
            ? await rangeHost.PinReferenceSourceAsync(snapshot, physical.Handle, token)
            : await host.PinSourceAsync(snapshot, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrEmpty(pin.SourceToken) || string.IsNullOrEmpty(pin.SessionIdentity)) return;
        snapshot.WorkbookId = pin.WorkbookIdentity ?? snapshot.WorkbookId;
        snapshot.SelectionRevision = pin.SourceToken;
        var culture = strings?.DetectedCulture ?? CultureInfo.GetCultureInfo("en-US");
        bool chosen;
        if (draft is ManovaOptionDraft manova)
        {
            manova.Discover(snapshot, Header, culture);
            manovaSourceBinding = manova.Binding(Header);
            manovaFitIdentity = null;
            chosen = manova.RolesChosen;
        }
        else
        {
            var ancova = (AncovaOptionDraft)draft;
            ancova.Discover(snapshot, Header, culture);
            chosen = ancova.RolesChosen;
        }
        source = snapshot;
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = draft.Revision;
        sourcePreferenceRevision = preferenceRevision;
        InputRole = null;
        if (resolved is not null) InputReference.RememberSelection(resolved);
        else if (!pinnedAreas && InputTruncationNotice is null) InputReference.FromSnapshot(snapshot, pin.SourceToken);
        SetDefaultOutput(snapshot);
        if (!chosen)
        {
            Code = IsManova ? "manova.roles" : "ancova.roles";
            return;
        }
        if (InputTruncationNotice is not null)
        {
            pendingInputConsent = snapshot;
            ancovaConsentIsReview = reviewOnly;
            Code = "input.truncation-confirmation-required";
            SetStage(ExecutionStage.Confirmation);
            return;
        }
        await ValidateColumnRoleAsync(snapshot, token, version);
    }

    private async Task ValidateColumnRoleAsync(SpreadsheetRangeData snapshot, CancellationToken token, long version)
    {
        if (!await CheckPreparedSourceAsync(token, version)) return;
        SetStage(ExecutionStage.Validation);
        var report = draft is ManovaOptionDraft manova
            ? await ExecuteManovaAsync(snapshot, manova.Capture(Header, AncovaReportCulture), true, token, version)
            : await ExecuteAncovaAsync(snapshot, ((AncovaOptionDraft)draft).Capture(Header, AncovaReportCulture), true, token, version);
        if (!Accept(version, token) || report is null || !await CheckPreparedSourceAsync(token, version)) return;
        AncovaReview = report.Artifacts.OfType<OutputTableArtifact>().ToArray();
        var validation = new SpreadsheetValidationReport(report.Artifacts.OfType<OutputDiagnosticArtifact>().Select(issue =>
            new SpreadsheetValidationIssue(issue.Code,
                issue.Severity == OutputDiagnosticSeverity.Fault ? SpreadsheetValidationSeverity.Error : SpreadsheetValidationSeverity.Warning,
                issue.Message, issue.FieldPath)));
        Code = validation.IsValid ? "workbook.ok" : "input.validation-failed";
        ShowMultivariateValidation([snapshot], validation);
    }

    private async Task<OutputDocument?> ExecuteAncovaAsync(SpreadsheetRangeData input, AncovaOptions options, bool validateOnly,
        CancellationToken token, long version)
    {
        // The worker envelope uses finite JSON numbers. Use the same portable
        // validation for rejected reference text before constructing the envelope.
        if (options.Reference.Any(value => value.HasValue && !double.IsFinite(value.Value)))
            return new OutputDocument([new OutputDiagnosticArtifact("ancova-reference-error", OutputDiagnosticSeverity.Fault,
                "ancova.reference", strings?["ancova.reference"] ?? "Enter a finite covariate reference or leave the field blank.", "options.reference")]);
        if (geeBackground is not GeeBackgroundExecution { UsesWorker: true } worker)
        {
            if (!OperatingSystem.IsBrowser())
                return await Task.Run(() => AncovaWorkerContract.Run(input, options, validateOnly, token), token);
            Code = WorkerStatus("gee.worker.startup");
            return null;
        }
        void Progress() => StartWorkerDeadline(version, token);
        WorksheetWorkerRequest request;
        try { request = AncovaWorkerContract.Prepare(input, options, validateOnly); }
        catch (System.Text.Json.JsonException) { Code = WorkerStatus("gee.worker.input-budget"); return null; }
        Progress();
        var background = await worker.RunWorksheetAsync(request, token, Progress);
        if (!Accept(version, token)) return null;
        pending?.CancelAfter(TimeSpan.FromSeconds(30));
        if (background.Document is null) Code = WorkerStatus(background.Code);
        return background.Document;
    }
}
