using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private (string Workbook, string Sheet, int Row, int Column, int Rows, int Columns)? discriminantPriorSource;
    public bool IsMultivariateInputReview => descriptor.Availability == AnalysisAvailability.InputReviewInCommon;
    public bool CanValidateMultivariateInput => IsMultivariateInputReview && CanStartOperation &&
        !RequiresInputConsent && Supported && HasInputDraft;
    public FactorInputValidation? FactorInputSummary { get; private set; }
    public DiscriminantInputReview? DiscriminantInputSummary { get; private set; }
    internal SpreadsheetRangeData? ReviewedMultivariateSource =>
        FactorInputSummary is not null || DiscriminantInputSummary is not null ? source : null;

    private async Task AcquireMultivariateInputReviewAsync(bool allowSelection, CancellationToken token, long version)
    {
        var inputPreferenceRevision = preferenceSession?.InputRevision ?? 0;
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        var capture = InputReference.Text.Length != 0
            ? await InputReference.ResolveAsync(token)
            : allowSelection && host is IRangeCaptureHost rangeHost
                ? await rangeHost.CaptureSelectionAsync(false, token) : null;
        if (!Accept(version, token)) return;
        if (capture?.Reference is null && (capture is not null || InputReference.Text.Length != 0 || !allowSelection))
        {
            Code = Safe(capture?.Code ?? "input.invalid-reference");
            return;
        }
        var shape = capture?.Reference;
        var acquired = shape is not null && workbook is WorkbookAdapter adapter
            ? await ReadCompleteReviewRowsAsync(adapter, shape, token)
            : await ReadWorkbookInputAsync(shape, token, version);
        if (!Accept(version, token)) return;
        Code = Safe(acquired.Code);
        if (shape is not null && acquired.InputExtract is { WasTruncated: true } prefix)
            InputTruncationNotice = InputLimitMessage(shape, prefix);
        if (!acquired.Succeeded) return;
        var snapshot = acquired.Value!;
        var pin = host is IWorksheetPrefixSourceHost prefixHost && capture?.Handle is { Length: > 0 } handle
            ? await prefixHost.PinWorksheetPrefixesAsync([new PhysicalSource(snapshot, handle)], token)
            : host is IRangeCaptureHost singleHost && capture?.Handle is { Length: > 0 } singleHandle
                ? await singleHost.PinReferenceSourceAsync(snapshot, singleHandle, token)
                : await host.PinSourceAsync(snapshot, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrEmpty(pin.SourceToken) || string.IsNullOrEmpty(pin.SessionIdentity)) return;
        snapshot.WorkbookId = pin.WorkbookIdentity ?? snapshot.WorkbookId;
        snapshot.SelectionRevision = pin.SourceToken;
        if (pin.WorkbookDisplayName is { } displayName) snapshot.WorkbookName = displayName;
        if (draft is DiscriminantInputOptionDraft discriminant)
        {
            var physical = (snapshot.WorkbookId, snapshot.WorksheetId, snapshot.StartRow, snapshot.StartColumn,
                shape?.RowCount ?? snapshot.RowCount, snapshot.ColumnCount);
            if (discriminantPriorSource is { } previous && previous != physical) discriminant.InvalidateInput();
            discriminantPriorSource = physical;
        }
        source = snapshot;
        multivariateInput = snapshot;
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = draft.Revision;
        sourcePreferenceRevision = inputPreferenceRevision;
        if (capture is not null) InputReference.RememberSelection(capture);
        else if (InputTruncationNotice is null) InputReference.FromSnapshot(snapshot);

        if (InputTruncationNotice is not null)
        {
            if (!await CheckPreparedSourceAsync(token, version)) return;
            pendingInputConsent = snapshot;
            Code = "input.truncation-confirmation-required";
            SetStage(ExecutionStage.Confirmation);
            return;
        }
        await ReviewMultivariateInputAsync(snapshot, token, version);
    }

    private async Task<WorkbookResult<SpreadsheetRangeData>> ReadCompleteReviewRowsAsync(
        WorkbookAdapter adapter, SpreadsheetRangeReference shape, CancellationToken token)
    {
        var allowance = WorksheetPolicy.Input;
        var reservation = allowance.BeginAcquisition();
        var prefix = new WorksheetCellPrefix(shape.RowCount, shape.ColumnCount, reservation.Remaining);
        var complete = new WorksheetCellPrefix(shape.RowCount, shape.ColumnCount, (long)prefix.CompleteRows * shape.ColumnCount);
        if (complete.CompleteRows == 0) return new("input.validation-failed") { InputExtract = complete };
        reservation.AdmitRectangle("active-document", shape.WorksheetId, complete.CompleteRows,
            Enumerable.Range(shape.StartColumn, shape.ColumnCount).ToArray(),
            Enumerable.Repeat(shape.StartRow, shape.ColumnCount).ToArray());
        var acquired = await adapter.ReadWorksheetPrefixAsync(shape, complete, token);
        if (acquired.Succeeded) allowance.CommitAcquisition(reservation);
        return acquired with { InputExtract = complete };
    }

    private async Task ReviewMultivariateInputAsync(SpreadsheetRangeData snapshot, CancellationToken token, long version)
    {
        if (!Current || !await CheckPreparedSourceAsync(token, version)) return;
        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return;
        var options = draft.SnapshotForInput(Orientation, Header);
        FactorInputValidation? factor = null;
        DiscriminantInputReview? discriminant = null;
        if (options is FactorInputAnalysisOptions factorOptions)
            factor = FactorInputApplicationService.Validate(snapshot, factorOptions, token);
        else if (options is DiscriminantInputAnalysisOptions discriminantOptions)
        {
            discriminantOptions.ConfiguredSeed = (preferenceSession?.Effective ?? preferences).DefaultRandomSeed;
            discriminant = DiscriminantInputApplicationService.Prepare(snapshot, discriminantOptions, token);
        }
        else throw new InvalidOperationException("Expected factor or discriminant input options.");

        if (!await CheckPreparedSourceAsync(token, version)) return;
        var validation = factor?.Validation ?? discriminant!.Validation;
        ShowMultivariateValidation([snapshot], validation);
        if (!validation.IsValid) return;
        FactorInputSummary = factor;
        DiscriminantInputSummary = discriminant;
        Code = "workbook.ok";
    }
}
