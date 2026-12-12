using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public enum ScalarPlanningStatus { DraftChanged, Busy, Ready, Invalid, Cancelled, DocumentChanged, Disposed }

/// <summary>Scoped engineering calculation over scalar intent and the effective preference generation.</summary>
public sealed class SampleSizePlanningState : IAsyncDisposable
{
    private readonly OfficePreferenceSession preferences;
    private readonly IPilotHost host;
    private readonly IDisposable preferenceParticipation;
    private readonly CancellationTokenSource lifetime = new();
    private CancellationTokenSource? pending;
    private Task<bool> operation = Task.FromResult(false);
    private long generation;
    private long observedPreferenceRevision;
    private bool disposed;

    public SampleSizeScalarDraft Draft { get; } = new(SampleSizePlanningMethod.PairedTTest);
    public SampleSizePreparedResult? Prepared { get; private set; }
    public SpreadsheetValidationReport? Validation { get; private set; }
    public ScalarPlanningStatus Status { get; private set; } = ScalarPlanningStatus.DraftChanged;
    public bool Busy { get; private set; }
    public long PreparedPreferenceRevision { get; private set; } = -1;
    public long PreparedDraftRevision { get; private set; } = -1;
    public event Action? Changed;

    public SampleSizePlanningState(OfficePreferenceSession preferences, IPilotHost host)
    {
        this.preferences = preferences;
        this.host = host;
        observedPreferenceRevision = preferences.Revision;
        preferenceParticipation = preferences.Participate(() => !Busy, RetirePreferencesAsync);
        preferences.Changed += PreferencesChanged;
        host.Invalidated += DocumentChanged;
        Draft.Changed += DraftChanged;
    }

    public Task<bool> PrepareAsync(CancellationToken cancellation = default)
    {
        if (disposed || Busy || preferences.Applying) return Task.FromResult(false);
        operation = PrepareCoreAsync(cancellation);
        return operation;
    }

    private async Task<bool> PrepareCoreAsync(CancellationToken cancellation)
    {
        using var bound = CancellationTokenSource.CreateLinkedTokenSource(lifetime.Token, cancellation);
        var version = generation;
        var revision = Draft.Revision;
        pending = bound;
        ClearPrepared();
        Busy = true;
        Status = ScalarPlanningStatus.Busy;
        Notify();
        try
        {
            await preferences.InitializeAsync().WaitAsync(bound.Token);
            if (!Current(version, revision)) return false;
            var preferenceRevision = preferences.Revision;
            var compiled = Draft.Compile(preferences.Effective.DefaultAlpha);
            if (!compiled.Success)
            {
                Validation = compiled.Validation;
                Status = ScalarPlanningStatus.Invalid;
                return false;
            }
            // Yield once so cancellation or a draft/document edit can retire a queued calculation.
            await Task.Yield();
            bound.Token.ThrowIfCancellationRequested();
            if (!Current(version, revision) || preferenceRevision != preferences.Revision) return false;
            var prepared = SampleSizeScalarExecution.Prepare(compiled.Request, bound.Token);
            bound.Token.ThrowIfCancellationRequested();
            if (!Current(version, revision) || preferenceRevision != preferences.Revision) return false;
            Validation = prepared.Validation;
            if (!prepared.Success)
            {
                Status = ScalarPlanningStatus.Invalid;
                return false;
            }
            Prepared = prepared.Data;
            PreparedPreferenceRevision = preferenceRevision;
            PreparedDraftRevision = revision;
            Status = ScalarPlanningStatus.Ready;
            return true;
        }
        catch (OperationCanceledException)
        {
            if (!disposed && generation == version) Status = ScalarPlanningStatus.Cancelled;
            return false;
        }
        finally
        {
            if (ReferenceEquals(pending, bound)) pending = null;
            Busy = false;
            Notify();
        }
    }

    private bool Current(long version, long revision) =>
        !disposed && generation == version && Draft.Revision == revision && !preferences.Applying;

    private void ClearPrepared()
    {
        Prepared = null;
        Validation = null;
        PreparedPreferenceRevision = -1;
        PreparedDraftRevision = -1;
    }

    private void Retire(ScalarPlanningStatus status)
    {
        if (disposed) return;
        generation++;
        pending?.Cancel();
        ClearPrepared();
        Status = status;
        Notify();
    }

    private void DraftChanged(object? sender, EventArgs args) => Retire(ScalarPlanningStatus.DraftChanged);
    public void Cancel() => Retire(ScalarPlanningStatus.Cancelled);
    public void DocumentChanged() => Retire(ScalarPlanningStatus.DocumentChanged);
    private Task RetirePreferencesAsync()
    {
        Retire(ScalarPlanningStatus.DraftChanged);
        return Task.CompletedTask;
    }
    private void PreferencesChanged()
    {
        if (preferences.Revision == observedPreferenceRevision) return;
        observedPreferenceRevision = preferences.Revision;
        Retire(ScalarPlanningStatus.DraftChanged);
    }
    private void Notify()
    {
        if (!disposed) Changed?.Invoke();
    }

    public async ValueTask DisposeAsync()
    {
        if (disposed) return;
        disposed = true;
        generation++;
        pending?.Cancel();
        lifetime.Cancel();
        preferenceParticipation.Dispose();
        preferences.Changed -= PreferencesChanged;
        host.Invalidated -= DocumentChanged;
        Draft.Changed -= DraftChanged;
        ClearPrepared();
        Status = ScalarPlanningStatus.Disposed;
        Changed = null;
        await operation;
        lifetime.Dispose();
    }
}
