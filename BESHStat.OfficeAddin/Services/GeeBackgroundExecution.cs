using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;
using Microsoft.JSInterop;

namespace BESHStat.OfficeAddin.Services;

public interface IGeeBackgroundExecution
{
    bool UsesWorker { get; }
    Task<GeeBackgroundResult> RunAsync(string snapshot, CancellationToken cancellation);
    Task<GeeBackgroundResult> RunCategoricalLogitAsync(string snapshot, CancellationToken cancellation) =>
        Task.FromResult(new GeeBackgroundResult("gee.worker.startup"));
    Task<GeeBackgroundResult> RunBasicRegressionAsync(string snapshot, CancellationToken cancellation) =>
        Task.FromResult(new GeeBackgroundResult("gee.worker.startup"));
    Task<GeeBackgroundResult> RunNormalityAsync(string snapshot, CancellationToken cancellation) =>
        Task.FromResult(new GeeBackgroundResult("gee.worker.startup"));
    Task<GeeBackgroundResult> RunBlockedAsync(string snapshot, CancellationToken cancellation) =>
        Task.FromResult(new GeeBackgroundResult("gee.worker.startup"));
    Task<GeeBackgroundResult> RunSurvivalAsync(string snapshot, CancellationToken cancellation) =>
        Task.FromResult(new GeeBackgroundResult("gee.worker.startup"));
    Task<GeeBackgroundResult> RunCompetingRiskAsync(string snapshot, CancellationToken cancellation) =>
        Task.FromResult(new GeeBackgroundResult("gee.worker.startup"));
    Task<GeeBackgroundResult> RunCoxAsync(string snapshot, CancellationToken cancellation) =>
        Task.FromResult(new GeeBackgroundResult("gee.worker.startup"));
    Task<GeeBackgroundResult> RunMmrmAsync(string snapshot, CancellationToken cancellation) =>
        Task.FromResult(new GeeBackgroundResult("gee.worker.startup"));
    Task<GeeBackgroundResult> RunLmmAsync(string snapshot, CancellationToken cancellation) =>
        Task.FromResult(new GeeBackgroundResult("gee.worker.startup"));
}

public sealed record GeeBackgroundResult(string Code, OutputDocument? Document = null);

internal sealed class GeeBackgroundExecution(IServiceProvider services) : IGeeBackgroundExecution, IAsyncDisposable
{
    private Task<IJSObjectReference>? import;
    private string? currentId;
    private bool disposed;

    public bool UsesWorker => OperatingSystem.IsBrowser();

    public Task<GeeBackgroundResult> RunAsync(string snapshot, CancellationToken cancellation) => RunWorkerAsync(snapshot, "gee", cancellation);

    public Task<GeeBackgroundResult> RunCategoricalLogitAsync(string snapshot, CancellationToken cancellation) =>
        RunWorkerAsync(snapshot, "categorical-logit", cancellation);
    public Task<GeeBackgroundResult> RunBasicRegressionAsync(string snapshot, CancellationToken cancellation) =>
        RunWorkerAsync(snapshot, "basic-regression", cancellation);
    public Task<GeeBackgroundResult> RunNormalityAsync(string snapshot, CancellationToken cancellation) =>
        RunWorkerAsync(snapshot, "normality", cancellation);
    public Task<GeeBackgroundResult> RunBlockedAsync(string snapshot, CancellationToken cancellation) =>
        RunWorkerAsync(snapshot, "blocked", cancellation);
    public Task<GeeBackgroundResult> RunSurvivalAsync(string snapshot, CancellationToken cancellation) =>
        RunWorkerAsync(snapshot, "survival", cancellation);
    public Task<GeeBackgroundResult> RunCompetingRiskAsync(string snapshot, CancellationToken cancellation) =>
        RunWorkerAsync(snapshot, "competing-risk", cancellation);

    public Task<GeeBackgroundResult> RunCoxAsync(string snapshot, CancellationToken cancellation) =>
        RunWorkerAsync(snapshot, "cox", cancellation);
    public Task<GeeBackgroundResult> RunMmrmAsync(string snapshot, CancellationToken cancellation) =>
        RunWorkerAsync(snapshot, "mmrm", cancellation);
    public Task<GeeBackgroundResult> RunLmmAsync(string snapshot, CancellationToken cancellation) =>
        RunWorkerAsync(snapshot, "lmm", cancellation);

    private async Task<GeeBackgroundResult> RunWorkerAsync(string snapshot, string workflow, CancellationToken cancellation)
    {
        if (disposed || !OperatingSystem.IsBrowser()) return new("gee.worker.startup");
        var id = Guid.NewGuid().ToString("N");
        IJSObjectReference module;
        try
        {
            var pending = import ??= ((IJSRuntime)services.GetService(typeof(IJSRuntime))!)
                .InvokeAsync<IJSObjectReference>("import", "./js/geeBackground.mjs").AsTask();
            try { module = await pending.WaitAsync(cancellation); }
            finally { if (pending.IsFaulted || pending.IsCanceled) import = null; }
        }
        catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { throw; }
        catch (Exception) { return new("gee.worker.startup"); }

        cancellation.ThrowIfCancellationRequested();
        if (disposed) return new("gee.worker.startup");
        if (currentId is not null) return new("gee.worker.busy");
        currentId = id;
        try
        {
            // Start is dispatched before attaching cancellation. A concurrent cancellation is
            // observed by WaitAsync and finally revokes this exact worker even during bootstrap.
            var active = module.InvokeAsync<Reply>("start", id, GeeWorkerEntry.BuildIdentity(), snapshot, workflow).AsTask();
            var reply = await active.WaitAsync(cancellation);
            cancellation.ThrowIfCancellationRequested();
            if (reply is { Code: "gee.worker.ok", Document: { } wire })
            {
                try
                {
                    var document = PortableOutputCodec.ReadDocument(wire);
                    if (!reply.Fitted && !(workflow == "competing-risk" && reply.Projected) && document.Artifacts.Any(a => a is OutputTableArtifact) &&
                        (workflow != "cox" || !CoxWorkerContract.IsPreflightDocument(document)))
                        return new("gee.worker.protocol");
                    return new(reply.Code, document);
                }
                catch (FormatException) { return new("gee.worker.protocol"); }
            }
            return new(reply?.Code switch
            {
                "gee.worker.startup" or "gee.worker.version" or "gee.worker.execution" or "gee.worker.timeout"
                    or "gee.worker.protocol" or "gee.worker.busy" => reply.Code,
                _ => "gee.worker.protocol"
            });
        }
        catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { throw; }
        catch (Exception) { return new("gee.worker.execution"); }
        finally
        {
            await CancelWorkerAsync(module, id);
            if (currentId == id) currentId = null;
        }
    }

    private static async Task CancelWorkerAsync(IJSObjectReference module, string id)
    {
        try { await module.InvokeVoidAsync("cancel", id); }
        catch (JSException) { }
        catch (ObjectDisposedException) { }
    }

    public async ValueTask DisposeAsync()
    {
        disposed = true;
        if (import is null) return;
        try
        {
            var module = await import;
            if (currentId is { } id) await CancelWorkerAsync(module, id);
            await module.InvokeVoidAsync("releaseCompetingRisk");
            await module.DisposeAsync();
        }
        catch (JSException) { }
    }

    private sealed record Reply([property: JsonPropertyName("code")] string Code,
        [property: JsonPropertyName("document")] string? Document,
        [property: JsonPropertyName("fitted")] bool Fitted,
        [property: JsonPropertyName("projected")] bool Projected);
}
