using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private (string Workbook, string Sheet, int Row, int Column, int Rows, int Columns)? discriminantPriorSource;
    private bool reducedInputIsReview;
    private int reviewedRequestedRows, reviewedRequestedColumns;
    public bool IsMultivariateInputReview => descriptor.Availability == AnalysisAvailability.InputReviewInCommon;
    public bool HasMultivariateInputReview => IsFactor || IsDiscriminant || IsMultivariateInputReview;
    public bool CanValidateMultivariateInput => HasMultivariateInputReview && CanStartOperation &&
        !RequiresInputConsent && Supported && HasInputDraft;
    public FactorInputValidation? FactorInputSummary { get; private set; }
    public DiscriminantInputReview? DiscriminantInputSummary { get; private set; }
    internal SpreadsheetRangeData? ReviewedMultivariateSource =>
        FactorInputSummary is not null || DiscriminantInputSummary is not null ? source : null;

    private async Task AcquireFactorOrDiscriminantAsync(bool allowSelection, bool reviewOnly, CancellationToken token, long version)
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
            ? await ReadCompleteMultivariateRowsAsync(adapter, shape, token)
            : await ReadWorkbookInputAsync(shape, token, version);
        if (!Accept(version, token)) return;
        Code = Safe(acquired.Code);
        if (shape is not null && acquired.InputExtract is { WasTruncated: true } shapedPrefix)
            InputTruncationNotice = InputLimitMessage(shape, shapedPrefix);
        if (!acquired.Succeeded) return;
        var snapshot = acquired.Value!;
        if (acquired.InputExtract is { WasTruncated: true } prefix)
        {
            // Both fits require complete physical rows, including on the fallback read.
            if (prefix.CompleteRows != snapshot.RowCount || snapshot.ColumnCount != prefix.RequestedColumns)
            {
                Code = "input.validation-failed";
                return;
            }
            if (shape is null) InputTruncationNotice = InputLimitMessage(snapshot.ToReference(), prefix);
        }
        reviewedRequestedRows = acquired.InputExtract?.RequestedRows ?? shape?.RowCount ?? snapshot.RowCount;
        reviewedRequestedColumns = acquired.InputExtract?.RequestedColumns ?? shape?.ColumnCount ?? snapshot.ColumnCount;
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
                reviewedRequestedRows, reviewedRequestedColumns);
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

        if ((reviewOnly || IsDiscriminant) && InputTruncationNotice is not null)
        {
            if (!await CheckPreparedSourceAsync(token, version)) return;
            pendingInputConsent = snapshot;
            reducedInputIsReview = reviewOnly;
            Code = "input.truncation-confirmation-required";
            SetStage(ExecutionStage.Confirmation);
            return;
        }
        await ValidateFactorOrDiscriminantAsync(snapshot, reviewOnly, token, version);
        if (!reviewOnly && Accept(version, token) && Preview?.Valid == true) SetDefaultOutput(snapshot);
    }

    private async Task<WorkbookResult<SpreadsheetRangeData>> ReadCompleteMultivariateRowsAsync(
        WorkbookAdapter adapter, SpreadsheetRangeReference shape, CancellationToken token)
    {
        var allowance = WorksheetPolicy.Input;
        var reservation = allowance.BeginAcquisition();
        var prefix = new WorksheetCellPrefix(shape.RowCount, shape.ColumnCount, reservation.Remaining);
        var complete = new WorksheetCellPrefix(shape.RowCount, shape.ColumnCount, (long)prefix.CompleteRows * shape.ColumnCount);
        if (complete.CompleteRows == 0) return new("input.validation-failed") { InputExtract = complete };
        if (IsDiscriminant && (long)complete.CompleteRows * shape.ColumnCount > DiscriminantApplicationService.MaximumAdmittedPositions)
            return new("discriminant.capacity-input");
        reservation.AdmitRectangle("active-document", shape.WorksheetId, complete.CompleteRows,
            Enumerable.Range(shape.StartColumn, shape.ColumnCount).ToArray(),
            Enumerable.Repeat(shape.StartRow, shape.ColumnCount).ToArray());
        var acquired = await adapter.ReadWorksheetPrefixAsync(shape, complete, token);
        if (acquired.Succeeded) allowance.CommitAcquisition(reservation);
        return acquired with { InputExtract = complete };
    }

    private async Task ValidateFactorOrDiscriminantAsync(SpreadsheetRangeData snapshot, bool showSummary,
        CancellationToken token, long version)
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
        FactorInputSummary = showSummary ? factor : null;
        DiscriminantInputSummary = showSummary ? discriminant : null;
        if (!showSummary || document is null) Code = "workbook.ok";
    }
}
