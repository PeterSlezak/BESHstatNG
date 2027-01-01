using System.Text.Json;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private PolarWorksheetInput? polarInput;
    private bool polarConsentWasValidation;
    public PolarDraft? Polar => draft as PolarDraft;
    private bool UsesAlignedChartInput => Sankey is not null || Polar is not null || Graphics is not null;

    internal string? PolarFault => Polar is null ? null :
        result?.Faults.FirstOrDefault(issue => issue.Code == Code)?.Message;

    private async Task AcquirePolarAsync(PolarDraft options, CancellationToken token, long version)
    {
        polarInput = null;
        if (workbook is not WorkbookAdapter || host is not IWorksheetPrefixSourceHost)
        { Code = "office.unsupported-api"; return; }
        var roles = new List<(RangeReferenceState Reference, string Label)>
            { (InputReference, "PolarRadius"), (CategoryReference, "PolarAngle") };
        if (ValueReference.Text.Length > 0) roles.Add((ValueReference, "PolarGroup"));
        var preferenceRevision = preferenceSession?.InputRevision ?? 0;
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        var resolved = new List<PairedSourceReference>(roles.Count);
        foreach (var (reference, label) in roles)
        {
            InputRole = strings?[label] ?? label;
            var reply = await reference.ResolveAsync(token);
            if (!Accept(version, token)) return;
            if (reply?.Reference is not { } shape || string.IsNullOrEmpty(reply.Handle))
            { Code = "polar.reference"; return; }
            if (shape.ColumnCount != 1 || string.IsNullOrEmpty(shape.WorksheetId))
            { Code = "polar.shape"; return; }
            if (reply.OriginalReference is { } original && RangeReferenceState.WholeColumns(original))
                InputNotices = InputNotices.Append(new("input.columns-narrowed", InputRole, shape.RowCount, 0)).ToArray();
            resolved.Add(new(shape, reply.Handle));
        }
        InputRole = null;
        var first = resolved[0].Reference;
        if (resolved.Any(item => item.Reference.WorksheetId != first.WorksheetId ||
            item.Reference.WorksheetName != first.WorksheetName || item.Reference.StartRow != first.StartRow ||
            item.Reference.RowCount != first.RowCount))
        { Code = "polar.alignment"; return; }

        var physical = resolved.DistinctBy(item => item.Reference.StartColumn).ToArray();
        var maximum = WorksheetPolicy.Input.Remaining ?? long.MaxValue;
        var wholeRows = Math.Min((long)first.RowCount, maximum / physical.Length);
        if (wholeRows <= (options.Headings ? 1 : 0)) { Code = "polar.no-data"; return; }
        if (wholeRows < first.RowCount)
        {
            var addresses = string.Join(", ", physical.Select(part => part.Reference.QualifiedAddress));
            InputTruncationNotice = strings?.Format("PolarTruncated", addresses, wholeRows, first.RowCount)
                ?? $"Only the first {wholeRows} of {first.RowCount} aligned rows are available.";
            // Make the last incomplete row ineligible for acquisition while retaining the original range lease.
            physical = physical.Select(part =>
            {
                var column = SpreadsheetRangeAddress.ColumnLetters(part.Reference.StartColumn);
                var shape = SpreadsheetRangeReference.FromAddress(
                    $"{column}{first.StartRow}:{column}{first.StartRow + wholeRows - 1}", first.WorksheetName);
                shape.WorksheetId = first.WorksheetId;
                return new PairedSourceReference(shape, part.Handle);
            }).ToArray();
        }

        var retained = await AcquireRolePrefixesAsync(physical, true, wholeRows * physical.Length, token, version);
        if (retained is null || !Accept(version, token)) return;
        var (snapshots, pin) = retained.Value;
        polarInput = new(snapshots.ToArray(), first.StartColumn, resolved[1].Reference.StartColumn,
            resolved.Count == 3 ? resolved[2].Reference.StartColumn : 0);
        source = snapshots[0];
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = options.Revision;
        sourcePreferenceRevision = preferenceRevision;
        SetDefaultOutput(source);
        ShowMultivariateValidation(snapshots, new SpreadsheetValidationReport([]));
        ShowPreview = validationRequested;
        if (wholeRows < first.RowCount)
        {
            polarConsentWasValidation = validationRequested;
            pendingInputConsent = polarInput;
            Code = "input.truncation-confirmation-required";
        }
    }

    private async Task<OutputDocument?> ComputePolarAsync(PolarWorksheetInput input, PolarWorksheetOptions options,
        CancellationToken token, long version)
    {
        if (geeBackground is not GeeBackgroundExecution { UsesWorker: true } worker)
        {
            if (!OperatingSystem.IsBrowser()) return await Task.Run(() => PolarWorkerContract.Compute(input, options, token), token);
            Code = WorkerStatus("gee.worker.startup");
            return null;
        }
        WorksheetWorkerRequest request;
        try { request = PolarWorkerContract.Prepare(input, options); }
        catch (JsonException) { Code = WorkerStatus("gee.worker.input-budget"); return null; }
        void Progress() => StartWorkerDeadline(version, token);
        Progress();
        var response = await worker.RunWorksheetAsync(request, token, Progress);
        if (!Accept(version, token)) return null;
        pending?.CancelAfter(TimeSpan.FromSeconds(30));
        if (response.Document is null) Code = WorkerStatus(response.Code);
        return response.Document;
    }

    private async Task ValidatePolarAsync(PolarDraft options, CancellationToken token, long version)
    {
        if (!Current || RequiresInputConsent || polarInput is not { } input || !await CheckPreparedSourceAsync(token, version)) return;
        if (!options.IsValid) { Code = "analysis.invalid-request"; return; }
        SetStage(ExecutionStage.Validation);
        var output = await ComputePolarAsync(input, options.Capture(strings?.Culture.TwoLetterISOLanguageName ?? "en"), token, version);
        if (output is null || !Accept(version, token) || !await CheckPreparedSourceAsync(token, version)) return;
        var issues = output.Artifacts.OfType<OutputDiagnosticArtifact>().Select(issue => new SpreadsheetValidationIssue(issue.Code,
            issue.Severity == OutputDiagnosticSeverity.Fault ? SpreadsheetValidationSeverity.Error : SpreadsheetValidationSeverity.Warning,
            issue.Message, issue.FieldPath));
        ShowMultivariateValidation(input.Ranges, new SpreadsheetValidationReport(issues));
        Code = Preview?.Valid == true ? "workbook.ok" : "input.validation-failed";
    }
}
