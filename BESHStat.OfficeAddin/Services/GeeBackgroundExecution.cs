using System.Diagnostics;
using System.Runtime.InteropServices.JavaScript;
using System.Text.Json.Serialization;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.JSInterop;
using JSException = Microsoft.JSInterop.JSException;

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

public sealed record GeeBackgroundResult(string Code, OutputDocument? Document = null)
{
    public string? FitIdentity { get; init; }
}

internal sealed partial class GeeBackgroundExecution(IServiceProvider services) : IGeeBackgroundExecution, IAsyncDisposable
{
    private const string CorrespondenceInteropModule = "beshstat.correspondence.transfer";
    private Task<IJSObjectReference>? import;
    private string? currentId;
    private bool correspondenceInteropReady;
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

    internal Task<GeeBackgroundResult> RunGeeRequestAsync(GeeWorkerRequest request, CancellationToken cancellation, Action verifiedProgress)
        => RunWorkerAsync(null, "gee", cancellation, request, verifiedProgress);

    internal Task<GeeBackgroundResult> RunCompetingRiskWithProgressAsync(CompetingRiskWorkerRequest request,
        CancellationToken cancellation, Action verifiedProgress)
        => RunWorkerAsync(null, "competing-risk", cancellation, verifiedProgress: verifiedProgress, competingRisk: request);

    internal Task<GeeBackgroundResult> RunWorksheetAsync(WorksheetWorkerRequest request,
        CancellationToken cancellation, Action verifiedProgress, Action<int>? correspondenceTransferStarted = null) =>
        RunWorkerAsync(null, request.Workflow, cancellation, verifiedProgress: verifiedProgress, worksheet: request,
            correspondenceTransferStarted: correspondenceTransferStarted);

    private async Task<GeeBackgroundResult> RunWorkerAsync(string? snapshot, string workflow, CancellationToken cancellation,
        GeeWorkerRequest? geeRequest = null, Action? verifiedProgress = null, CompetingRiskWorkerRequest? competingRisk = null,
        WorksheetWorkerRequest? worksheet = null, Action<int>? correspondenceTransferStarted = null)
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
            Reply? reply;
            if (geeRequest is null && competingRisk is null && worksheet is null)
            {
                var active = module.InvokeAsync<Reply>("start", id, GeeWorkerEntry.BuildIdentity(), snapshot, workflow,
                    workflow == "competing-risk").AsTask();
                if (verifiedProgress is not null)
                    await ObserveProgressAsync(module, active, id, verifiedProgress, cancellation);
                reply = await active.WaitAsync(cancellation);
            }
            else
            {
                var ready = await module.InvokeAsync<Reply>("beginGeeInput", cancellation, id, GeeWorkerEntry.BuildIdentity(), workflow);
                if (ready?.Code != "gee.worker.ready") return new(WorkerFailure(ready));
                var sequence = 0;
                verifiedProgress?.Invoke();
                async Task Send(string page, CancellationToken token)
                {
                    var accepted = await module.InvokeAsync<Reply>("appendGeeInput", token, id, sequence, page);
                    if (accepted?.Code != "gee.worker.ready") throw new WorkerFragmentException(WorkerFailure(accepted));
                    sequence++;
                    verifiedProgress?.Invoke();
                }
                if (competingRisk is not null) await CompetingRiskWorkerContract.SendFragmentsAsync(competingRisk, Send, cancellation);
                else if (worksheet is not null) await worksheet.SendAsync(Send, cancellation);
                else await GeeWorkerContract.SendFragmentsAsync(geeRequest!, Send, cancellation);
                var active = module.InvokeAsync<Reply>("finishGeeInput", cancellation, id, sequence).AsTask();
                if (verifiedProgress is not null)
                    await ObserveProgressAsync(module, active, id, verifiedProgress, cancellation);
                reply = await active;
            }
            cancellation.ThrowIfCancellationRequested();
            if (reply is { Code: "gee.worker.ok" })
            {
                CorrespondenceTransferTiming? timing = null;
                try
                {
                    bool compactCorrespondence = worksheet?.ReportProfile is CorrespondenceResultPages.Simple or CorrespondenceResultPages.Indicator;
                    if (compactCorrespondence && !correspondenceInteropReady)
                    {
                        await JSHost.ImportAsync(CorrespondenceInteropModule, CorrespondenceModuleUrl(), cancellation);
                        correspondenceInteropReady = true;
                    }
                    if (compactCorrespondence && CorrespondenceTransferTimingEnabled()) timing = new();
                    async ValueTask<string> TakePage(int index)
                    {
                        if (worksheet is null)
                            return await module.InvokeAsync<string>("takeResultPage", cancellation, id, index) ?? throw new FormatException();
                        if (compactCorrespondence)
                        {
                            long start = timing is null ? 0 : Stopwatch.GetTimestamp();
                            var result = await TakeCorrespondenceResultPage(id, index).WaitAsync(cancellation);
                            if (timing is not null) timing.PullTicks += Stopwatch.GetTimestamp() - start;
                            if (string.IsNullOrEmpty(result)) throw new FormatException();
                            if (result[0] == '\0') throw new WorkerFragmentException(WorkerFailure(result[1..]));
                            return result;
                        }
                        var page = await module.InvokeAsync<Reply>("takeWorksheetResultPage", cancellation, id, index);
                        if (page?.Code != "gee.worker.ok") throw new WorkerFragmentException(WorkerFailure(page));
                        return page.Document ?? throw new FormatException();
                    }
                    var document = workflow == "competing-risk"
                        ? await CompetingRiskWorkerContract.ReadResultPagesAsync(reply.PageCount, TakePage, competingRisk?.RunId, verifiedProgress)
                        : geeRequest is not null
                            ? await CompetingRiskResultPages.ReadAsync(reply.PageCount, TakePage, CompetingRiskResultPages.GeeReceiptId, id, verifiedProgress)
                            : worksheet is not null
                                ? await CompetingRiskResultPages.ReadAsync(reply.PageCount, TakePage,
                                    CompetingRiskResultPages.WorksheetReceiptId, id, verifiedProgress, workflow, worksheet.ReportProfile,
                                    correspondenceTransferStarted, timing, browserVerifiedDigest: compactCorrespondence)
                            : PortableOutputCodec.ReadDocument(reply.Document ?? throw new FormatException());
                    if (workflow != NcaWorkerContract.Workflow &&
                        !reply.Fitted && !((workflow is "competing-risk" or ManovaWorkerContract.Workflow) && reply.Projected) && document.Artifacts.Any(a => a is OutputTableArtifact) &&
                        (workflow != "cox" || !CoxWorkerContract.IsPreflightDocument(document)))
                        return new("gee.worker.protocol");
                    return new(reply.Code, document) { FitIdentity = reply.Fitted ? id : null };
                }
                catch (FormatException) { return new("gee.worker.protocol"); }
                finally
                {
                    if (timing is not null) PublishCorrespondenceTransferTiming(id, timing.ToJson());
                }
            }
            return new(WorkerFailure(reply));
        }
        catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { throw; }
        catch (WorkerFragmentException ex) { return new(ex.Message); }
        catch (System.Text.Json.JsonException) when (geeRequest is not null || competingRisk is not null || worksheet is not null)
        { return new("gee.worker.input-budget"); }
        catch (Exception) { return new("gee.worker.execution"); }
        finally
        {
            await CancelWorkerAsync(module, id);
            if (currentId == id) currentId = null;
        }
    }

    private static async Task ObserveProgressAsync(IJSObjectReference module, Task active, string id, Action verifiedProgress,
        CancellationToken cancellation)
    {
        var observed = 0;
        using var sample = new PeriodicTimer(TimeSpan.FromMilliseconds(250));
        while (!active.IsCompleted)
        {
            var tick = sample.WaitForNextTickAsync(cancellation).AsTask();
            if (await Task.WhenAny(active, tick) == active) return;
            await tick;
            var progress = await module.InvokeAsync<int>("progress", cancellation, id);
            if (progress <= observed) continue;
            observed = progress;
            verifiedProgress();
        }
    }

    private string CorrespondenceModuleUrl() =>
        ((NavigationManager)services.GetService(typeof(NavigationManager))!).ToAbsoluteUri("js/geeBackground.mjs").AbsoluteUri;

    [JSImport("takeCorrespondenceResultPage", CorrespondenceInteropModule)]
    [return: JSMarshalAs<JSType.Promise<JSType.String>>]
    private static partial Task<string> TakeCorrespondenceResultPage(string id, int sequence);

    [JSImport("correspondenceTransferTimingEnabled", CorrespondenceInteropModule)]
    private static partial bool CorrespondenceTransferTimingEnabled();

    [JSImport("publishCorrespondenceTransferTiming", CorrespondenceInteropModule)]
    private static partial void PublishCorrespondenceTransferTiming(string id, string summary);

    private static string WorkerFailure(Reply? reply) => WorkerFailure(reply?.Code);

    private static string WorkerFailure(string? code) => code switch
    {
        "gee.worker.startup" or "gee.worker.version" or "gee.worker.execution" or "gee.worker.timeout"
            or "gee.worker.protocol" or "gee.worker.busy" => code,
        _ => "gee.worker.protocol"
    };

    private sealed class WorkerFragmentException(string code) : Exception(code);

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
            await module.InvokeVoidAsync("releaseManova");
            await module.DisposeAsync();
        }
        catch (JSException) { }
    }

    private sealed record Reply([property: JsonPropertyName("code")] string Code,
        [property: JsonPropertyName("document")] string? Document,
        [property: JsonPropertyName("fitted")] bool Fitted,
        [property: JsonPropertyName("projected")] bool Projected,
        [property: JsonPropertyName("pageCount")] int PageCount);
}
