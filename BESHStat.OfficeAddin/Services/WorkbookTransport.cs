using BESHStatNG.Excel.Common;
using Microsoft.JSInterop;

namespace BESHStat.OfficeAddin.Services;

public sealed class WorkbookTransportException(string code) : Exception(code)
{
    public string Code { get; } = code;
}

public sealed class WorkbookTransport(IJSRuntime js, WorkbookDiagnostics? diagnostics = null) : IWorkbookTransport, IPilotHost, IPilotPlotHost, IRangeCaptureHost, ICompositeSourceHost, IIndependentSourceHost, IPairedSourceHost, IAgreementSourceHost, IPilotSafetyHost, IWorksheetNameHost, IWorksheetDiscoveryHost, IEnteredCategoricalSourceHost, IScalarPlacementHost, IRegressionSourceHost, IWorksheetPrefixSourceHost, IGraphicsSourceHost, ILinearRangeCaptureHost, IPilotDisclosureHost, IOfficeChartHost
{
    private IJSObjectReference? module, adapter;
    private readonly object gate = new();
    private Task<IJSObjectReference>? initialization;
    private Task retirement = Task.CompletedTask;
    private bool disposed;
    private string? activeSourceToken;
    private long sourceGeneration;
    private DotNetObjectReference<WorkbookTransport>? callback;
    private WriteIntent? pendingManovaRecovery;
    private WriteResult? recoverableManovaWrite;
    public bool RequiresRecovery { get; private set; }
    public WriteResult? LastWriteOutcome { get; private set; }
    public void RecordWriteOutcome(WriteResult outcome)
    {
        var partial = outcome.State == OutputWriteState.PartiallyWritten && outcome.MutationMayHaveOccurred;
        if (partial)
        {
            recoverableManovaWrite = !RequiresRecovery && ReferenceEquals(pendingManovaRecovery, outcome.Intent) ? outcome : null;
            RequiresRecovery = true;
        }
        pendingManovaRecovery = null;
        LastWriteOutcome = outcome;
    }

    internal bool CanReconcileManova(WriteResult outcome) =>
        RequiresRecovery && ReferenceEquals(recoverableManovaWrite, outcome);

    private sealed class ManovaRecoveryReply
    {
        public string? Code { get; set; }
        public string? RecoveryAttempt { get; set; }
    }

    internal async Task<string> ReconcileManovaAsync(WriteResult outcome, string sourceToken, CancellationToken token)
    {
        if (!CanReconcileManova(outcome)) return "output.manova-recovery-conflict";
        var version = sourceGeneration;
        var reply = await InvokeAsync<ManovaRecoveryReply>("reconcileManovaWrite", token, outcome.Intent.PlanIdentity, sourceToken);
        if (reply is not { Code: "output.manova-recovery-verified" }) return reply?.Code ?? "output.manova-recovery-conflict";
        if (!CanReconcileManova(outcome) || sourceGeneration != version || disposed ||
            reply.RecoveryAttempt != outcome.Intent.PlanIdentity || token.IsCancellationRequested)
            return "output.manova-recovery-conflict";
        activeSourceToken = sourceToken;
        recoverableManovaWrite = null;
        RequiresRecovery = false;
        return reply.Code;
    }

    internal async Task CancelManovaWriteAsync(string planIdentity)
    {
        try
        {
            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(5));
            await InvokeAsync<PilotReply>("cancelManovaWrite", timeout.Token, planIdentity);
        }
        catch (Exception) { /* Keep awaiting the original native write outcome. */ }
    }
    public event Action? Invalidated;
    public event Action<RangeCaptureReply>? RangeCaptured;
    public event Action<string, string>? WorksheetsInvalidated;
    [JSInvokable] public void WorksheetCatalogInvalidated(string owner, string code) { if (!disposed) WorksheetsInvalidated?.Invoke(owner, code == "user.document-changed" ? code : "spec.source-stale"); }
    [JSInvokable] public void SourceInvalidated(string sourceToken) { if (!disposed && !string.IsNullOrEmpty(activeSourceToken) && activeSourceToken == sourceToken) Invalidated?.Invoke(); }
    [JSInvokable] public void RangeCapturedCallback(RangeCaptureReply reply) { if (!disposed) RangeCaptured?.Invoke(reply); }

    private Task<IJSObjectReference> GetAsync(CancellationToken token)
    {
        lock (gate)
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            if (initialization is { IsCompleted: true, IsCompletedSuccessfully: false }) initialization = null;
            return initialization ??= InitializeAsync(token);
        }
    }

    private async Task<IJSObjectReference> InitializeAsync(CancellationToken token)
    {
        var stage = "host.interop-import-failed";
        IJSObjectReference? acquiredModule = null, acquiredAdapter = null;
        var retained = false;
        try
        {
            diagnostics?.Record("cs.import-started");
            acquiredModule = await js.InvokeAsync<IJSObjectReference>("import", token, "./js/workbookAdapter.mjs");
            token.ThrowIfCancellationRequested();
            diagnostics?.Record("cs.import-completed");
            stage = "host.interop-create-failed";
            diagnostics?.Record("cs.create-started");
            acquiredAdapter = await acquiredModule.InvokeAsync<IJSObjectReference>("create", token, diagnostics?.Enabled == true);
            token.ThrowIfCancellationRequested();
            diagnostics?.Record("cs.create-completed");
            lock (gate)
            {
                ObjectDisposedException.ThrowIf(disposed, this);
                module = acquiredModule;
                adapter = acquiredAdapter;
                retained = true;
            }
            return acquiredAdapter;
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception)
        {
            diagnostics?.Record(stage == "host.interop-import-failed" ? "cs.import-failed" : "cs.create-failed");
            throw new WorkbookTransportException(stage);
        }
        finally { if (!retained) await ReleaseAsync(acquiredModule, acquiredAdapter); }
    }

    private async Task<T?> InvokeAsync<T>(string method, CancellationToken token, params object?[] arguments) where T : class
    {
        Task observed;
        do { lock (gate) observed = retirement; await observed.WaitAsync(token); }
        while (!ReferenceEquals(observed, retirement));
        var target = await GetAsync(token);
        try { return await target.InvokeAsync<T?>(method, token, arguments); }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex) when (typeof(T) == typeof(PilotReply) &&
            (method is "prepareOutput" or "finishOutputPlan") &&
            (ex is System.Text.Json.JsonException or ArgumentException))
        {
            throw new WorkbookTransportException("host.invalid-response");
        }
        catch (Exception) { diagnostics?.Record("cs.invoke-failed"); throw new WorkbookTransportException("host.interop-invoke-failed"); }
    }

    public Task<ReadReply?> BeginReadAsync(string id, InputSizeLimits limits, SpreadsheetRangeReference? reference, bool metadataOnly, CancellationToken token)
        => InvokeAsync<ReadReply>("beginRead", token, id, limits, reference, metadataOnly);
    public Task<WorksheetCatalogReply?> GetWorksheetsAsync(string owner, CancellationToken token) =>
        InvokeAsync<WorksheetCatalogReply>("getWorksheets", token, owner, callback ??= DotNetObjectReference.Create(this));
    public Task<WorksheetBoundsReply?> GetWorksheetBoundsAsync(string owner, string documentIdentity, string worksheetId, CancellationToken token) =>
        InvokeAsync<WorksheetBoundsReply>("getWorksheetBounds", token, owner, documentIdentity, worksheetId);
    public async Task StopWorksheetDiscoveryAsync(string owner)
    {
        if (adapter is null || disposed) return;
        using var bound = new CancellationTokenSource(TimeSpan.FromSeconds(6));
        try { await adapter.InvokeVoidAsync("stopWorksheetDiscovery", bound.Token, owner); }
        catch (Exception) { /* The component has already unsubscribed; late owner callbacks stay inert. */ }
    }
    public Task<ReadReply?> ReadNextAsync(string id, CancellationToken token) => InvokeAsync<ReadReply>("readNext", token, id);
    internal Task<ReadReply?> ReadNextCorrespondenceAsync(string id, CancellationToken token) =>
        InvokeAsync<ReadReply>("readNext", token, id, true);
    public Task<ReadReply?> FinishReadAsync(string id, CancellationToken token) => InvokeAsync<ReadReply>("finishRead", token, id);
    private (string Plan, bool? Saved)? disclosureReceipt;
    private (OfficeOutputPlan Plan, WriteIntent Intent)? preparedManovaCharts;

    internal bool HasPreparedManovaCharts(OfficeOutputPlan plan, WriteIntent intent) =>
        preparedManovaCharts is { } prepared && ReferenceEquals(prepared.Plan, plan) &&
        ReferenceEquals(prepared.Intent, intent);

    public bool? DisclosureSavedFor(string planIdentity) =>
        disclosureReceipt is { } receipt && receipt.Plan == planIdentity ? receipt.Saved : null;

    public async Task<WriteReply?> WriteAsync(OfficeOutputPlan plan, WriteIntent intent, WriteConsent? consent, CancellationToken token)
    {
        disclosureReceipt = null;
        var manovaPrepared = HasPreparedManovaCharts(plan, intent);
        preparedManovaCharts = null;
        pendingManovaRecovery = null;
        activeSourceToken = null;
        sourceGeneration++;
        var reply = UseOutputFragments(plan)
            ? await TransferOutputAsync<WriteReply>("write", plan, intent, null, [], null, consent, token)
            : await InvokeAsync<WriteReply>("write", token, plan, intent, consent);
        if (reply is { Code: "output.completed", State: OutputWriteState.Completed })
            disclosureReceipt = (intent.PlanIdentity, reply.DisclosureSaved);
        if (manovaPrepared && reply is { Code: "output.mutation-uncertain", MutationMayHaveOccurred: true,
            State: OutputWriteState.PartiallyWritten } && reply.RecoveryAttempt == intent.PlanIdentity)
            pendingManovaRecovery = intent;
        return reply;
    }
    public Task<PilotReply?> PinSourceAsync(SpreadsheetRangeData snapshot, CancellationToken token)
        => PinAsync(snapshot, null, token);
    public Task<PilotReply?> PinReferenceSourceAsync(SpreadsheetRangeData snapshot, string handle, CancellationToken token)
        => PinAsync(snapshot, handle, token);
    public Task<EnteredCategoricalSourceReply?> PinEnteredCategoricalSourceAsync(CancellationToken token)
        => PinEnteredPlacementAsync("pinEnteredCategoricalSource", token);
    public Task<ScalarWorkbookReply?> GetScalarWorkbookContextAsync(CancellationToken token)
        => InvokeAsync<ScalarWorkbookReply>("scalarWorkbookContext", token);
    public Task<EnteredCategoricalSourceReply?> PinScalarPlacementAsync(string documentIdentity, CancellationToken token)
        => PinEnteredPlacementAsync("pinScalarPlacement", token, documentIdentity);
    private async Task<EnteredCategoricalSourceReply?> PinEnteredPlacementAsync(string operation, CancellationToken token, string? documentIdentity = null)
    {
        activeSourceToken = null;
        var version = ++sourceGeneration;
        var receiver = callback ??= DotNetObjectReference.Create(this);
        var reply = await (documentIdentity is null
            ? InvokeAsync<EnteredCategoricalSourceReply>(operation, token, receiver)
            : InvokeAsync<EnteredCategoricalSourceReply>(operation, token, documentIdentity, receiver));
        if (!disposed && version == sourceGeneration && !token.IsCancellationRequested && reply?.Code == "workbook.ok") activeSourceToken = reply.SourceToken;
        return reply;
    }
    public Task<PilotReply?> PinSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token) =>
        PinSourcePartsAsync("pinSources", sources, token);

    public Task<PilotReply?> PinWorksheetPrefixesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token) =>
        PinSourcePartsAsync("pinWorksheetPrefixes", sources, token);

    Task<PilotReply?> IGraphicsSourceHost.PinGraphicsSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token) =>
        PinSourcePartsAsync("pinGraphicsSources", sources, token);

    internal Task<PilotReply?> BeginCorrespondenceCaptureAsync(SpreadsheetRangeReference reference, string handle, CancellationToken token) =>
        InvokeAsync<PilotReply>("beginCorrespondenceCapture", token, reference, handle);

    internal async Task<PilotReply?> PinCorrespondenceSourceAsync(SpreadsheetRangeData snapshot, string handle,
        IReadOnlyList<CorrespondenceSourceTile> tiles, CancellationToken token)
    {
        activeSourceToken = null;
        var version = ++sourceGeneration;
        var metadata = new RangeMetadata { WorksheetId = snapshot.WorksheetId, WorksheetName = snapshot.WorksheetName,
            Address = snapshot.Address, StartRow = snapshot.StartRow, StartColumn = snapshot.StartColumn,
            RowCount = snapshot.RowCount, ColumnCount = snapshot.ColumnCount };
        var reply = await InvokeAsync<PilotReply>("pinCorrespondenceSource", token, metadata, handle, tiles,
            callback ??= DotNetObjectReference.Create(this));
        if (!disposed && version == sourceGeneration && !token.IsCancellationRequested && reply?.Code == "workbook.ok")
            activeSourceToken = reply.SourceToken;
        return reply;
    }

    public Task<PilotReply?> PinRegressionSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token) =>
        PinSourcePartsAsync("pinRegressionSources", sources, token);

    private async Task<PilotReply?> PinSourcePartsAsync(string method, IReadOnlyList<PhysicalSource> sources, CancellationToken token)
    {
        activeSourceToken = null;
        var version = ++sourceGeneration;
        var reply = await InvokeAsync<PilotReply>(method, token, sources, callback ??= DotNetObjectReference.Create(this));
        if (!disposed && version == sourceGeneration && !token.IsCancellationRequested && reply?.Code == "workbook.ok") activeSourceToken = reply.SourceToken;
        return reply;
    }
    public async Task<PilotReply?> PinIndependentSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token)
    {
        activeSourceToken = null;
        var version = ++sourceGeneration;
        var reply = await InvokeAsync<PilotReply>("pinIndependentSources", token, sources, callback ??= DotNetObjectReference.Create(this));
        if (!disposed && version == sourceGeneration && !token.IsCancellationRequested && reply?.Code == "workbook.ok") activeSourceToken = reply.SourceToken;
        return reply;
    }
    public Task<PairedSourceReply?> ReadPairedSourcesAsync(IReadOnlyList<PairedSourceReference> sources, CancellationToken token) =>
        ReadPhysicalSourcesAsync("readPairedSources", sources, token);

    public Task<PairedSourceReply?> ReadAgreementSourcesAsync(IReadOnlyList<PairedSourceReference> sources, bool paired, CancellationToken token) =>
        ReadPhysicalSourcesAsync("readAgreementSources", sources, token, paired);

    private async Task<PairedSourceReply?> ReadPhysicalSourcesAsync(string operation,
        IReadOnlyList<PairedSourceReference> sources, CancellationToken token, bool? agreementPairs = null)
    {
        activeSourceToken = null;
        var version = ++sourceGeneration;
        var receiver = callback ??= DotNetObjectReference.Create(this);
        var reply = await (agreementPairs.HasValue
            ? InvokeAsync<PairedSourceReply>(operation, token, sources, agreementPairs.Value, receiver)
            : InvokeAsync<PairedSourceReply>(operation, token, sources, receiver));
        if (!disposed && version == sourceGeneration && !token.IsCancellationRequested && reply?.Code == "workbook.ok") activeSourceToken = reply.SourceToken;
        return reply;
    }
    private async Task<PilotReply?> PinAsync(SpreadsheetRangeData snapshot, string? handle, CancellationToken token)
    {
        activeSourceToken = null;
        var version = ++sourceGeneration;
        var reply = await InvokeAsync<PilotReply>("pinSource", token, snapshot, callback ??= DotNetObjectReference.Create(this), handle);
        if (!disposed && version == sourceGeneration && !token.IsCancellationRequested && reply?.Code == "workbook.ok") activeSourceToken = reply.SourceToken;
        return reply;
    }
    public Task<RangeCaptureReply?> ResolveReferenceAsync(SpreadsheetRangeReference reference, string? handle, CancellationToken token)
        => InvokeAsync<RangeCaptureReply>("resolveReference", token, reference, handle);
    public Task<RangeCaptureReply?> CaptureSelectionAsync(bool singleCell, CancellationToken token)
        => InvokeAsync<RangeCaptureReply>("captureSelection", token, singleCell);
    public Task<PilotReply?> PinLinearTrainingAreasAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token) =>
        PinSourcePartsAsync("pinLinearTrainingAreas", sources, token);
    public Task<RangeCaptureReply?> CaptureLinearSelectionAsync(bool sheetOnly, CancellationToken token)
        => InvokeAsync<RangeCaptureReply>("captureLinearSelection", token, sheetOnly);
    public Task<RangeCaptureReply?> BeginLinearCaptureAsync(string owner, CancellationToken token)
        => InvokeAsync<RangeCaptureReply>("beginCapture", token, owner, false, callback ??= DotNetObjectReference.Create(this), true);
    public Task<RangeCaptureReply?> BeginCaptureAsync(string owner, bool output, CancellationToken token)
        => InvokeAsync<RangeCaptureReply>("beginCapture", token, owner, output, callback ??= DotNetObjectReference.Create(this));
    public Task<RangeCaptureReply?> EndCaptureAsync(string owner, bool cancel, CancellationToken token)
        => InvokeAsync<RangeCaptureReply>("endCapture", token, owner, cancel);
    public async Task<PilotReply?> CheckSourceAsync(string sourceToken, CancellationToken token)
    {
        var version = sourceGeneration;
        var reply = await InvokeAsync<PilotReply>("checkSource", token, sourceToken);
        if (!disposed && version == sourceGeneration && !token.IsCancellationRequested && reply?.Code == "workbook.ok") activeSourceToken = sourceToken;
        return reply;
    }
    public Task<PilotReply?> PrepareOutputAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken, CancellationToken token)
        => PrepareOutputCoreAsync(plan, intent, sourceToken, [], null, token);
    public Task<PilotReply?> PrepareOutputWithDisclosureAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken,
        IReadOnlyList<WorksheetPlot> plots, string disclosure, CancellationToken token)
        => PrepareOutputCoreAsync(plan, intent, sourceToken, plots, disclosure, token);

    public Task<PilotReply?> PreparePlotOutputAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken,
        IReadOnlyList<WorksheetPlot> plots, CancellationToken token)
        => PrepareOutputCoreAsync(plan, intent, sourceToken, plots, null, token);

    public Task<OfficeChartProbe?> ProbeChartsAsync(string sourceToken, SpreadsheetOutputDestination destination,
        string worksheetId, CancellationToken token) =>
        InvokeAsync<OfficeChartProbe>("probeCharts", token, sourceToken, (int)destination, worksheetId);

    private static bool UseOutputFragments(OfficeOutputPlan plan) => plan.Tables.Sum(table => (long)table.Cells.Count) > 160000 ||
        plan.Tables.SelectMany(table => table.Cells).Sum(cell => (long)(cell.Value.TextValue?.Length ?? 0)) > 2 * 1024 * 1024;

    private async Task<PilotReply?> PrepareOutputCoreAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken,
        IReadOnlyList<WorksheetPlot> plots, string? disclosure, CancellationToken token)
    {
        preparedManovaCharts = null;
        var reply = UseOutputFragments(plan)
            ? await TransferOutputAsync<PilotReply>("prepare", plan, intent, sourceToken, plots, disclosure, null, token)
            : await InvokeAsync<PilotReply>("prepareOutput", token, plan, intent, sourceToken, plots, disclosure);
        if (!disposed && !token.IsCancellationRequested && reply?.Code == "workbook.ok" &&
            plots.Count == intent.Guards.Count && plots.Count > BlockedWorksheetPlots.MaximumPlots &&
            plots.All(plot => plot.ManovaReport && plot.ArtifactScoped) &&
            PortableWorksheetCharts.HasManovaReportTables(plan))
            preparedManovaCharts = (plan, intent);
        return reply;
    }

    private async Task<T?> TransferOutputAsync<T>(string method, OfficeOutputPlan plan, WriteIntent intent, string? sourceToken,
        IReadOnlyList<WorksheetPlot> plots, string? disclosure, WriteConsent? consent, CancellationToken token) where T : class
    {
        var id = Guid.NewGuid().ToString("N");
        var header = new
        {
            plan.SchemaVersion, plan.Target, plan.ArtifactCount, plan.SourceTableCount, plan.TableCount, plan.UsedBounds,
            plan.PvalueNumberFormat,
            Tables = plan.Tables.Select(table => new
            {
                table.ArtifactId, table.DocumentIndex, table.TableOrdinal, table.Bounds, table.RowCount, table.ColumnCount, table.AutoFit
            }).ToArray()
        };
        T Reject(string code) => (T)(object)(method == "prepare"
            ? new PilotReply { Code = code }
            : new WriteReply { Code = code, State = OutputWriteState.RejectedBeforeWrite });
        try
        {
            var began = await InvokeAsync<PilotReply>("beginOutputPlan", token, id, method, header, intent, sourceToken, plots, disclosure, consent);
            if (began?.Code != "workbook.ok") return Reject(began?.Code ?? "host.invalid-response");
            for (int ordinal = 0; ordinal < plan.Tables.Count; ordinal++)
            {
                var cells = plan.Tables[ordinal].Cells;
                for (int offset = 0; offset < cells.Count;)
                {
                    var page = new List<OfficeOutputCell>();
                    long bytes = 0;
                    while (page.Count < 500 && offset + page.Count < cells.Count)
                    {
                        var cell = cells[offset + page.Count];
                        bytes += 512 + 12L * ((cell.Value.TextValue?.Length ?? 0) + cell.NumberFormat.Length);
                        if (page.Count > 0 && bytes > 1024 * 1024) break;
                        page.Add(cell);
                    }
                    var next = await InvokeAsync<PilotReply>("appendOutputPlan", token, id, ordinal, offset, page);
                    if (next?.Code != "workbook.ok") return Reject(next?.Code ?? "host.invalid-response");
                    offset += page.Count;
                }
            }
            return await InvokeAsync<T>("finishOutputPlan", token, id, method);
        }
        finally
        {
            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(2));
            if (adapter is not null)
                try { await adapter.InvokeVoidAsync("abortOutputPlan", timeout.Token, id); }
                catch (Exception ex) when (ex is JSException or OperationCanceledException or ObjectDisposedException) { }
        }
    }
    public async Task<WorksheetNameReply?> ResolveNewWorksheetNameAsync(string requestedName, string sourceToken, CancellationToken token)
    {
        var reply = await InvokeAsync<WorksheetNameReply>("resolveNewWorksheetName", token, requestedName, sourceToken);
        // Existing opt-in bounded memory sink receives only the allowlisted code, never sheet names.
        try { if (reply?.WarningCode == "output.sheet-name-adjusted") diagnostics?.Record(reply.WarningCode); }
        catch (Exception) { /* Diagnostics cannot change allocation or write outcomes. */ }
        return reply;
    }
    public Task InvalidateAsync()
    {
        activeSourceToken = null;
        sourceGeneration++;
        return QueueRetirement("invalidate");
    }
    public Task InvalidateOutputAsync()
    {
        preparedManovaCharts = null;
        return QueueRetirement("clearOutput");
    }
    private Task QueueRetirement(string method)
    {
        lock (gate)
        {
            if (adapter is null || disposed) return Task.CompletedTask; // No initialization/read on navigation.
            return retirement = RetireAfterAsync(retirement, adapter, method);
        }
    }
    private static async Task RetireAfterAsync(Task previous, IJSObjectReference target, string method)
    {
        await previous;
        using var bound = new CancellationTokenSource(TimeSpan.FromSeconds(2));
        try { await target.InvokeVoidAsync(method, bound.Token); } catch (Exception) { }
    }

    public async Task CancelAsync(string id)
    {
        if (adapter is null) return;
        using var bound = new CancellationTokenSource(TimeSpan.FromSeconds(2));
        try { await adapter.InvokeVoidAsync("cancel", bound.Token, id); } catch (Exception) { }
    }

    public async ValueTask DisposeAsync()
    {
        Task<IJSObjectReference>? pending;
        lock (gate)
        {
            if (disposed) return;
            disposed = true;
            pending = initialization;
        }
        using var bound = new CancellationTokenSource(TimeSpan.FromSeconds(2));
        if (pending is not null) try { await pending.WaitAsync(bound.Token); } catch (Exception) { }
        await ReleaseAsync(module, adapter);
        callback?.Dispose(); callback = null; Invalidated = null; RangeCaptured = null; WorksheetsInvalidated = null;
    }

    private static async Task ReleaseAsync(IJSObjectReference? acquiredModule, IJSObjectReference? acquiredAdapter)
    {
        using var bound = new CancellationTokenSource(TimeSpan.FromSeconds(2));
        if (acquiredAdapter is not null)
        {
            try { await acquiredAdapter.InvokeVoidAsync("dispose", bound.Token); } catch (Exception) { }
            try { await acquiredAdapter.DisposeAsync().AsTask().WaitAsync(bound.Token); } catch (Exception) { }
        }
        if (acquiredModule is not null)
            try { await acquiredModule.DisposeAsync().AsTask().WaitAsync(bound.Token); } catch (Exception) { }
    }
}
