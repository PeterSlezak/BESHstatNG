using BESHStatNG.Core.parametric;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed partial class AnalysisPilotState
{
    private SpreadsheetAnalysisInput? multivariateInput;
    private int requestedClusterRows;
    private CorrespondenceInputDiagnostic? correspondenceInputDiagnostic;
    public bool IsPca => draft is PcaOptionDraft;
    public bool IsPcoa => draft is PcoaOptionDraft;
    public bool IsFactor => draft is FactorInputOptionDraft;
    public bool IsDiscriminant => draft is DiscriminantInputOptionDraft;
    public bool IsHotelling => draft is HotellingOptionDraft;
    public bool IsCorrespondence => draft is CorrespondenceOptionDraft;
    public bool IsMultipleCorrespondence => draft is CorrespondenceOptionDraft { Multiple: true };
    public bool IsMultivariate => IsPca || IsPcoa || HasMultivariateInputReview || IsHotelling || IsCorrespondence || IsClustering;
    public bool HotellingNullRange => draft is HotellingOptionDraft { Mode: HotellingMeanTestMode.OneSample };
    public bool HotellingPaired => draft is HotellingOptionDraft { Mode: HotellingMeanTestMode.Paired };
    public int PcaAxisX { get; private set; } = 1;
    public int PcaAxisY { get; private set; } = 2;
    public double? PcaBiplotScaling { get; private set; }
    public int PcaComponentCount => IsPca && document?.Artifacts.OfType<OutputTableArtifact>()
        .Any(table => table.Id == PcaReport.ScoreTableId) == true ? PcaReport.RetainedComponentCount(document) : 0;
    public string? MultivariateFaultMessage => IsMultivariate ? result?.Faults.FirstOrDefault()?.Message : null;

    private void ClearMultivariate()
    {
        multivariateInput = null;
        FactorInputSummary = null;
        DiscriminantInputSummary = null;
        reducedInputIsReview = false;
        reviewedRequestedRows = reviewedRequestedColumns = 0;
        requestedClusterRows = 0;
        correspondenceInputDiagnostic = null;
        correspondenceTableId = null;
        CorrespondenceFitIdentity = null;
        ResetCorrespondenceOutputPosition();
        PcoaAxisX = 1;
        PcoaAxisY = 2;
        PcaAxisX = 1;
        PcaAxisY = 2;
        PcaBiplotScaling = null;
    }

    public Task SetPcaAxesAsync(int x, int y) => SetPcaViewAsync(x, y, PcaBiplotScaling);

    public Task SetPcaBiplotAsync(double? scaling) => SetPcaViewAsync(PcaAxisX, PcaAxisY, scaling);

    private Task SetPcaViewAsync(int x, int y, double? scaling) => Operation(async (token, version) =>
    {
        var count = PcaComponentCount;
        if (!Current || document is null || x < 1 || y < 1 || x > count || y > count || x == y) return;
        if (x == PcaAxisX && y == PcaAxisY && scaling == PcaBiplotScaling) return;
        if (!await CheckPreparedSourceAsync(token, version)) return;
        document = PcaReport.ReprojectPlots(document, x, y, scaling, token);
        PcaBiplotScaling = scaling;
        PcaAxisX = x;
        PcaAxisY = y;
        portablePreviews.Clear();
        DestinationEdited();
        Code = "analysis.completed";
    });

    private async Task AcquireMultivariateAsync(bool allowSelection, bool reviewMultivariate, CancellationToken token, long version)
    {
        if (IsPcoa && workbook is WorkbookAdapter && host is IWorksheetPrefixSourceHost)
        {
            await AcquirePcoaRangesAsync(allowSelection, token, version);
            return;
        }
        if (HasMultivariateInputReview)
        {
            await AcquireFactorOrDiscriminantAsync(allowSelection, IsMultivariateInputReview || reviewMultivariate, token, version);
            return;
        }
        if (IsClustering)
        {
            await AcquireClusteringAsync(allowSelection, token, version);
            return;
        }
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
        IReadOnlyList<CorrespondenceSourceTile>? correspondenceTiles = null;
        if (IsHotelling)
        {
            if (workbook is not WorkbookAdapter adapter || host is not IWorksheetPrefixSourceHost)
            { Code = "office.unsupported-api"; return; }
            snapshots = await AcquireHotellingMatricesAsync(adapter, captures.Select(c => c!.Reference!).ToArray(), token, version);
        }
        else
        {
            var shape = captures[0]?.Reference;
            WorkbookResult<SpreadsheetRangeData> acquired;
            if (shape is not null && workbook is WorkbookAdapter adapter)
            {
                if (draft is CorrespondenceOptionDraft correspondence)
                {
                    var allowance = WorksheetPolicy.Input;
                    var (readPrefix, refusal) = PlanCorrespondenceCapture(shape.RowCount, shape.ColumnCount,
                        allowance.Remaining, correspondence.Multiple, correspondence.RowLabels);
                    correspondenceInputDiagnostic = new(shape.RowCount, shape.ColumnCount,
                        allowance.Remaining, readPrefix.Retained, correspondence.RowLabels && !correspondence.Multiple);
                    if (refusal is not null) { Code = refusal; return; }
                    WorkbookTransport? correspondenceHost = !correspondence.Multiple ? host as WorkbookTransport : null;
                    if (correspondenceHost is not null && captures[0]?.Handle is { Length: > 0 } sourceHandle)
                    {
                        var monitoring = await correspondenceHost.BeginCorrespondenceCaptureAsync(shape, sourceHandle, token);
                        if (!Accept(version, token)) return;
                        if (monitoring?.Code != "workbook.ok") { Code = Safe(monitoring?.Code); return; }
                    }
                    acquired = correspondence.Multiple
                        ? await adapter.ReadWorksheetPrefixAsync(shape, readPrefix, token)
                        : await adapter.ReadSimpleCorrespondencePrefixAsync(shape, readPrefix, token);
                    if (!Accept(version, token)) return;
                    if (acquired.Succeeded)
                    {
                        allowance.Consume(readPrefix.Retained);
                        correspondenceTiles = acquired.CorrespondenceSourceTiles;
                        correspondenceInputDiagnostic = correspondenceInputDiagnostic with { Captured = true };
                    }
                    else if (correspondenceHost is not null)
                    {
                        await host.InvalidateAsync();
                        if (!Accept(version, token)) return;
                    }
                    acquired = acquired with { InputExtract = readPrefix };
                }
                else
                {
                    if (draft is PcoaOptionDraft pcoa)
                    {
                        try { PcoaApplicationService.CheckSelection(shape.RowCount, shape.ColumnCount, (PcoaAnalysisOptions)pcoa.Snapshot()); }
                        catch (ArgumentException) { Code = "pcoa.shape"; return; }
                        if (WorksheetPolicy.Input.Remaining is long maximum && (long)shape.RowCount * shape.ColumnCount > maximum)
                        { Code = "pcoa.shape"; return; }
                    }
                    acquired = await adapter.CaptureWorksheetPrefixAsync(shape, WorksheetPolicy.Input, token);
                }
            }
            else acquired = await ReadWorkbookInputAsync(shape, token, version);
            if (!Accept(version, token)) return;
            Code = Safe(acquired.Code);
            if (acquired.InputExtract is { WasTruncated: true } prefix)
            {
                if (shape is not null) InputTruncationNotice = InputLimitMessage(shape, prefix);
                if (IsPcoa) { Code = "pcoa.shape"; return; }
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
        if (correspondenceTiles is not null && host is WorkbookTransport officeHost &&
            captures[0]?.Handle is { Length: > 0 } correspondenceHandle)
            pin = await officeHost.PinCorrespondenceSourceAsync(primary, correspondenceHandle, correspondenceTiles, token);
        else if (host is IWorksheetPrefixSourceHost prefixHost && captures.All(c => !string.IsNullOrEmpty(c?.Handle)))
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
            PcoaAnalysisOptions pcoa => PcoaApplicationService.ValidateShape(primary, pcoa),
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
        int numbers = 0, blanks = 0, texts = 0, booleans = 0, errors = 0;
        foreach (var snapshot in snapshots)
            foreach (var row in snapshot.Rows)
                foreach (var cell in row)
                    switch (cell.Kind)
                    {
                        case SpreadsheetCellKind.Number: numbers++; break;
                        case SpreadsheetCellKind.Blank: blanks++; break;
                        case SpreadsheetCellKind.Text: texts++; break;
                        case SpreadsheetCellKind.Bool: booleans++; break;
                        case SpreadsheetCellKind.CellError: errors++; break;
                    }
        Preview = new(snapshots[0].RowCount, snapshots[0].ColumnCount,
            numbers, blanks, texts, booleans, errors, [], issues, validation.IsValid)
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

    public bool IsClustering => draft is ClusteringOptionDraft;
    public bool ClusterLabels => draft is ClusteringOptionDraft { Labels: true };
    public bool ClusterCenters => draft is ClusteringOptionDraft { UsesCenters: true };

    private async Task AcquireClusteringAsync(bool allowSelection, CancellationToken token, long version)
    {
        if (workbook is not WorkbookAdapter adapter || host is not IWorksheetPrefixSourceHost prefixHost)
        { Code = "office.unsupported-api"; return; }

        var acquisitionPreferenceRevision = preferenceSession?.InputRevision ?? 0;
        var options = (ClusteringAnalysisOptions)draft.SnapshotForInput(Orientation, Header);
        var roles = new List<RangeReferenceState> { InputReference };
        if (options.HasLabels) roles.Add(FirstPairedReference);
        if (options.UsesCenters) roles.Add(SecondPairedReference);
        var captures = new List<RangeCaptureReply>();
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        for (int i = 0; i < roles.Count; i++)
        {
            var role = roles[i];
            var captured = role.Text.Length != 0
                ? await role.ResolveAsync(token)
                : i == 0 && allowSelection && host is IRangeCaptureHost rangeHost
                    ? await rangeHost.CaptureSelectionAsync(false, token) : null;
            if (!Accept(version, token)) return;
            if (captured?.Reference is null || string.IsNullOrEmpty(captured.Handle))
            {
                Code = captured is not null ? Safe(captured.Code) :
                    i == 0 ? "input.invalid-reference" : options.HasLabels && i == 1 ? "clustering.labels-shape" : "clustering.centers-shape";
                return;
            }
            captures.Add(captured);
        }

        var sourceShape = captures[0].Reference!;
        var labels = options.HasLabels ? captures[1].Reference : null;
        var centers = options.UsesCenters ? captures[^1].Reference : null;
        var headerRows = Header == SpreadsheetHeaderMode.Required ? 1 : 0;
        var observationRows = sourceShape.RowCount - headerRows;
        if (observationRows < 1) { Code = "clustering.sample"; return; }
        if (labels is not null && (labels.RowCount != observationRows || labels.ColumnCount != 1 ||
            labels.StartRow != sourceShape.StartRow + headerRows || labels.WorksheetId != sourceShape.WorksheetId))
        { Code = "clustering.labels-shape"; return; }

        var featureCount = options.Variables?.Length ?? sourceShape.ColumnCount;
        if (options.Variables?.Any(index => index >= sourceShape.ColumnCount) == true)
        { Code = "clustering.variables"; return; }
        if (centers is not null && (centers.RowCount != options.Clusters || centers.ColumnCount != featureCount))
        { Code = "clustering.centers-shape"; return; }

        var allowance = WorksheetPolicy.Input;
        var reservation = allowance.BeginAcquisition();
        const string activeDocument = "active-document";
        if (centers is not null)
        {
            var required = reservation.AdmitRectangle(activeDocument, centers.WorksheetId, centers.RowCount,
                Enumerable.Range(centers.StartColumn, centers.ColumnCount).ToArray(),
                Enumerable.Repeat(centers.StartRow, centers.ColumnCount).ToArray());
            if (required.WasTruncated) { Code = "clustering.centers-budget"; return; }
        }
        // The header, when present, has no corresponding label. Charge it once
        // before admitting complete feature+label rows with the shared interval ledger.
        var featureColumns = Enumerable.Range(sourceShape.StartColumn, sourceShape.ColumnCount).ToArray();
        if (headerRows != 0 && reservation.AdmitRectangle(activeDocument, sourceShape.WorksheetId, 1, featureColumns,
            Enumerable.Repeat(sourceShape.StartRow, featureColumns.Length).ToArray()).WasTruncated)
        { Code = "clustering.input-budget"; return; }
        var keys = featureColumns.Select(column => Tuple.Create(activeDocument, sourceShape.WorksheetId, column)).ToList();
        if (labels is not null) keys.Add(Tuple.Create(activeDocument, labels.WorksheetId, labels.StartColumn));
        var admitted = reservation.AdmitColumnRoles(observationRows, keys,
            Enumerable.Repeat(sourceShape.StartRow + headerRows, keys.Count).ToArray());
        if (admitted.CompleteRows == 0) { Code = "clustering.input-budget"; return; }
        if (admitted.WasTruncated)
        {
            InputTruncationNotice = strings?.Format("ClusterInputTruncated", admitted.CompleteRows, observationRows) ??
                $"Input retained {admitted.CompleteRows} of {observationRows} complete observations. Raise Input and reacquire to include more.";
        }
        var counts = roles.Select((_, index) => index == 0 ? admitted.CompleteRows + headerRows :
            options.HasLabels && index == 1 ? admitted.CompleteRows : centers!.RowCount).ToArray();
        var snapshots = new List<SpreadsheetRangeData>();
        long bytesLeft = WorkbookAdapter.SnapshotBytes;
        for (int i = 0; i < captures.Count; i++)
        {
            var shape = captures[i].Reference!;
            var prefix = new WorksheetCellPrefix(shape.RowCount, shape.ColumnCount, (long)counts[i] * shape.ColumnCount);
            var reply = await adapter.ReadWorksheetPrefixAsync(shape, prefix, token);
            if (!Accept(version, token)) return;
            Code = Safe(reply.Code);
            if (!reply.Succeeded) return;
            var snapshot = reply.Value!;
            bytesLeft -= snapshot.Rows.SelectMany(row => row).Sum(WorkbookAdapter.SnapshotCellCost);
            if (bytesLeft < 0) { Code = "input.estimated-bytes"; return; }
            snapshots.Add(snapshot);
        }

        var pin = await prefixHost.PinWorksheetPrefixesAsync(
            snapshots.Select((part, i) => new PhysicalSource(part, captures[i].Handle!)).ToArray(), token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrEmpty(pin.SourceToken) || string.IsNullOrEmpty(pin.SessionIdentity)) return;
        foreach (var snapshot in snapshots)
        {
            snapshot.WorkbookId = pin.WorkbookIdentity ?? snapshot.WorkbookId;
            snapshot.SelectionRevision = pin.SourceToken;
            if (pin.WorkbookDisplayName is { } displayName) snapshot.WorkbookName = displayName;
        }
        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return;
        var input = new SpreadsheetRangeSetData { Ranges = snapshots };
        var validation = ClusteringApplicationService.Validate(input, options, token);
        ShowMultivariateValidation(snapshots, validation);
        if (!validation.IsValid)
        {
            await host.InvalidateAsync();
            return;
        }
        allowance.CommitAcquisition(reservation);
        requestedClusterRows = observationRows;
        var primary = snapshots[0];
        SetDefaultOutput(primary);
        source = primary;
        multivariateInput = input;
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = draft.Revision;
        sourcePreferenceRevision = acquisitionPreferenceRevision;
        InputReference.RememberSelection(captures[0]);
    }

    internal static (WorksheetCellPrefix Prefix, string? Refusal) PlanCorrespondenceCapture(
        int rows, int columns, long? input, bool multiple, bool rowLabels)
    {
        var prefix = new WorksheetCellPrefix(rows, columns, input);
        if (!multiple && prefix.WasTruncated) return (prefix, "multivariate.ca.input-truncated");
        var complete = (long)prefix.CompleteRows * columns;
        if (multiple && complete == 0) return (prefix, "mca.input-budget");
        if (complete > CorrespondenceApplicationService.MaximumInputPositions)
            return (prefix, "correspondence.source-capacity");
        if (columns - (!multiple && rowLabels ? 1 : 0) > CorrespondenceApplicationService.MaximumFitColumns)
            return (prefix, "correspondence.column-capacity");
        return (prefix.PartialColumns == 0 ? prefix : new WorksheetCellPrefix(rows, columns, complete), null);
    }

    private async Task<OutputDocument?> RunMultivariateAsync(SpreadsheetAnalysisInput input, SpreadsheetAnalysisOptions options,
        CancellationToken token, long version)
    {
        if (options is FactorInputAnalysisOptions factor)
        {
            FactorInputSummary = null;
            factor.RequestedRows = reviewedRequestedRows;
            factor.RequestedColumns = reviewedRequestedColumns;
        }
        if (options is DiscriminantInputAnalysisOptions discriminant)
        {
            DiscriminantInputSummary = null;
            discriminant.RequestedRows = reviewedRequestedRows;
            discriminant.RequestedColumns = reviewedRequestedColumns;
            discriminant.ConfiguredSeed = (preferenceSession?.Effective ?? preferences).DefaultRandomSeed;
        }
        if (options is ClusteringAnalysisOptions clustering)
        {
            clustering.RequestedObservationRows = requestedClusterRows;
            if (clustering.Seed == int.MinValue)
                clustering.Seed = (preferenceSession?.Effective ?? preferences).DefaultRandomSeed;
        }
#if DEBUG
        if (IsPcoa && ControlledPcoaWorker is { } controlled)
        {
            var reply = await controlled(MultivariateWorkerContract.Prepare(input, options), token);
            return Accept(version, token) ? reply.Document : null;
        }
#endif
        if (geeBackground is not GeeBackgroundExecution { UsesWorker: true } worker)
        {
            if (!OperatingSystem.IsBrowser())
            {
                if (IsCorrespondence)
                {
                    CorrespondenceFitInvocations++;
                    CorrespondenceFitIdentity = Guid.NewGuid().ToString("N");
                }
                return MultivariateWorkerContract.Run(descriptor.Id, input, options, token);
            }
            Code = WorkerStatus("gee.worker.startup");
            return null;
        }
        void Progress() => StartWorkerDeadline(version, token);
        WorksheetWorkerRequest request;
        try { request = MultivariateWorkerContract.Prepare(input, options); }
        catch (System.Text.Json.JsonException) { Code = WorkerStatus("gee.worker.input-budget"); return null; }
        Progress();
        if (IsCorrespondence) CorrespondenceFitInvocations++;
        var background = await worker.RunWorksheetAsync(request, token, Progress,
            beginCorrespondenceTransfer);
        if (!Accept(version, token)) return null;
        pending?.CancelAfter(TimeSpan.FromSeconds(30));
        if (background.Document is null) Code = WorkerStatus(background.Code);
        else if (IsCorrespondence) CorrespondenceFitIdentity = background.FitIdentity;
        return background.Document;
    }
}
