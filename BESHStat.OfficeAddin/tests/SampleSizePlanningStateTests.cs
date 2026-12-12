using BESHStat.OfficeAddin.Infrastructure;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SampleSizePlanningStateTests
{
    private sealed class Ready : IOfficeHostReadiness
    {
        public int Calls;
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken = default, bool retry = false)
        {
            Calls++;
            return Task.FromResult(new HostStatus(HostState.Excel, "office.excel-ready"));
        }
        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }

    private sealed class NoWorksheetHost : IPilotHost, IWorkbookAdapter
    {
        public event Action? Invalidated;
        public int Calls;
        public void ChangeDocument() => Invalidated?.Invoke();
        private Task<T> Refuse<T>() { Calls++; throw new AssertFailedException("Scalar preparation called a worksheet API."); }
        public Task<PilotReply?> PinSourceAsync(SpreadsheetRangeData snapshot, CancellationToken token) => Refuse<PilotReply?>();
        public Task<PilotReply?> CheckSourceAsync(string sourceToken, CancellationToken token) => Refuse<PilotReply?>();
        public Task<PilotReply?> PrepareOutputAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken, CancellationToken token) => Refuse<PilotReply?>();
        public Task InvalidateAsync() => Refuse<object>();
        public Task InvalidateOutputAsync() => Refuse<object>();
        public Task<WorkbookResult<HostCapabilitySnapshot>> GetCapabilitiesAsync(CancellationToken cancellationToken = default) => Refuse<WorkbookResult<HostCapabilitySnapshot>>();
        public Task<WorkbookResult<SelectedRangeMetadata>> InspectSelectionAsync(CancellationToken cancellationToken = default) => Refuse<WorkbookResult<SelectedRangeMetadata>>();
        public Task<WorkbookResult<SpreadsheetRangeData>> ReadSelectionAsync(InputSizeLimits? limits = null, CancellationToken cancellationToken = default) => Refuse<WorkbookResult<SpreadsheetRangeData>>();
        public Task<WorkbookResult<SpreadsheetRangeData>> ReadRangeAsync(SpreadsheetRangeReference reference, InputSizeLimits? limits = null, CancellationToken cancellationToken = default) => Refuse<WorkbookResult<SpreadsheetRangeData>>();
        public Task<WriteResult> WriteAsync(OfficeOutputPlan plan, WriteIntent intent, WriteConsent? consent = null, CancellationToken cancellationToken = default) => Refuse<WriteResult>();
        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }

    private static ServiceProvider Services(NoWorksheetHost host, OfficePreferenceTests.Storage? storage = null)
    {
        var services = new ServiceCollection();
        services.AddSingleton<IPilotHost>(host);
        services.AddSingleton<IWorkbookAdapter>(host);
        services.AddSingleton<IOfficePreferenceStorage>(storage ?? new OfficePreferenceTests.Storage());
        services.AddOfficeFoundation().AddOfficeFoundation();
        Assert.AreEqual(1, services.Count(v => v.ServiceType == typeof(SampleSizePlanningState)));
        return services.BuildServiceProvider();
    }

    [TestMethod]
    public async Task ProductionCompositionPreparesAllVariantsWithoutAWorksheet()
    {
        var host = new NoWorksheetHost();
        await using var services = Services(host);
        var state = services.GetRequiredService<SampleSizePlanningState>();
        Assert.AreSame(state, services.GetRequiredService<SampleSizePlanningState>());
        foreach (var method in Enum.GetValues<SampleSizePlanningMethod>())
        {
            state.Draft.Reset(method);
            Assert.IsTrue(await state.PrepareAsync(), method.ToString());
            Assert.AreEqual(ScalarPlanningStatus.Ready, state.Status);
            Assert.AreEqual(method, state.Prepared!.Request.Method);
            Assert.AreEqual(state.Draft.Revision, state.PreparedDraftRevision);
            Assert.IsTrue(state.Prepared.NativeText.Contains("\r\n"));
        }
        Assert.AreEqual(0, host.Calls);
    }

    [TestMethod]
    public async Task ActualAppRetryAndDisposalRetireTheScopedScalarResult()
    {
        var host = new NoWorksheetHost();
        var readiness = new Ready();
        await using var services = AnalysisComponentTests.Services()
            .AddSingleton<IPilotHost>(host).AddSingleton<IWorkbookAdapter>(host)
            .AddSingleton<IOfficeHostReadiness>(readiness).BuildServiceProvider();
        var state = services.GetRequiredService<SampleSizePlanningState>();
        await using (var renderer = new AnalysisComponentTests.EventRenderer(services))
        {
            await renderer.Mount<App>();
            Assert.IsTrue(await state.PrepareAsync());
            await renderer.ClickText("Retry initialization");
            Assert.IsNull(state.Prepared);
            Assert.AreEqual(ScalarPlanningStatus.DocumentChanged, state.Status);
            Assert.AreEqual(2, readiness.Calls);
            Assert.IsTrue(await state.PrepareAsync());
        }
        Assert.IsNull(state.Prepared);
        Assert.AreEqual(ScalarPlanningStatus.Disposed, state.Status);
        Assert.AreEqual(0, host.Calls);
    }

    [DataTestMethod]
    [DataRow(UnexpectedNumericCellPolicy.Error)]
    [DataRow(UnexpectedNumericCellPolicy.Ignore)]
    [DataRow(UnexpectedNumericCellPolicy.Warn)]
    public async Task ScalarAdmissionRefusesInvalidRequiredValueInEveryObservationMode(UnexpectedNumericCellPolicy policy)
    {
        var host = new NoWorksheetHost();
        await using var services = Services(host);
        var state = services.GetRequiredService<SampleSizePlanningState>();
        var preferences = services.GetRequiredService<OfficePreferenceSession>();
        await preferences.InitializeAsync();
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, unexpectedCells: policy));
        Assert.IsTrue(await state.PrepareAsync());
        state.Draft.SetValue("sd", double.NaN);
        Assert.IsNull(state.Prepared);
        Assert.IsFalse(await state.PrepareAsync());
        Assert.AreEqual(ScalarPlanningStatus.Invalid, state.Status);
        Assert.IsTrue(state.Validation!.HasErrors);
        Assert.IsTrue(state.Validation.Issues.All(v => v.SelectedRow == 0 && v.SelectedColumn == 0 && v.WorksheetRow == 0 && v.WorksheetColumn == 0));
        state.Draft.Reset(SampleSizePlanningMethod.CoxEventCountBinaryCovariate);
        state.Draft.Omit("overallEventProportion");
        state.Draft.Omit("rSquaredWithOtherCovariates");
        Assert.IsTrue(await state.PrepareAsync());
        Assert.IsFalse(state.Prepared!.Request.Values.Single(v => v.Role == "overallEventProportion").IsProvided);
        Assert.IsFalse(state.Prepared.Request.Values.Single(v => v.Role == "rSquaredWithOtherCovariates").IsProvided);
        Assert.AreEqual(0, host.Calls);
    }

    [TestMethod]
    public async Task EffectiveAlphaAndExplicitAlphaFollowPreferenceRetirement()
    {
        var host = new NoWorksheetHost();
        var storage = new OfficePreferenceTests.Storage { Saved = OfficePreferenceTests.Snapshot(.01).ToData() };
        await using var services = Services(host, storage);
        var state = services.GetRequiredService<SampleSizePlanningState>();
        var preferences = services.GetRequiredService<OfficePreferenceSession>();
        Assert.IsTrue(await state.PrepareAsync());
        var first = state.Prepared!;
        Assert.AreEqual(.01, first.Request.Alpha);
        Assert.IsTrue(first.Request.AlphaWasDefaulted);
        Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(.1), sessionOnly: true));
        Assert.IsNull(state.Prepared);
        Assert.AreEqual(-1L, state.PreparedPreferenceRevision);
        Assert.IsTrue(await state.PrepareAsync());
        Assert.AreEqual(.1, state.Prepared!.Request.Alpha);
        Assert.AreEqual(.01, first.Request.Alpha);
        state.Draft.SetAlpha(.025);
        Assert.IsTrue(await state.PrepareAsync());
        Assert.IsFalse(state.Prepared!.Request.AlphaWasDefaulted);
        Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(.2), sessionOnly: true));
        Assert.IsNull(state.Prepared);
        Assert.IsTrue(await state.PrepareAsync());
        Assert.AreEqual(.025, state.Prepared!.Request.Alpha);
        Assert.AreEqual(preferences.Revision, state.PreparedPreferenceRevision);
        Assert.AreEqual(0, host.Calls);
    }

    [TestMethod]
    public async Task BusyPreparationRefusesPreferenceApplyAndCancellationPreventsPublication()
    {
        var host = new NoWorksheetHost();
        var storage = new OfficePreferenceTests.Storage();
        await using var services = Services(host, storage);
        var state = services.GetRequiredService<SampleSizePlanningState>();
        var preferences = services.GetRequiredService<OfficePreferenceSession>();
        await preferences.InitializeAsync();
        Task<bool>? save = null;
        state.Changed += () =>
        {
            if (state.Busy && save is null)
                save = preferences.SaveAsync(OfficePreferenceTests.Snapshot(.01), sessionOnly: true);
        };
        Assert.IsTrue(await state.PrepareAsync());
        Assert.IsNotNull(save);
        Assert.IsFalse(await save);
        Assert.AreEqual(0L, preferences.Revision);
        Assert.AreEqual(0, storage.Saves);
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.IsFalse(await state.PrepareAsync(cancelled.Token));
        Assert.IsNull(state.Prepared);
        Assert.AreEqual(ScalarPlanningStatus.Cancelled, state.Status);
        Assert.AreEqual(0, host.Calls);
    }

    [TestMethod]
    public async Task ModeEditsResetCancelAndDocumentEventsRetirePreparedResults()
    {
        var host = new NoWorksheetHost();
        await using var services = Services(host);
        var state = services.GetRequiredService<SampleSizePlanningState>();
        Assert.IsTrue(await state.PrepareAsync());
        var first = state.Prepared!;
        state.Draft.SetValue("diff", 2.5d);
        Assert.IsNull(state.Prepared);
        Assert.IsTrue(await state.PrepareAsync());
        Assert.AreNotEqual(first.NativeText, state.Prepared!.NativeText);
        state.Draft.Reset(SampleSizePlanningMethod.BlandAltmanLoASampleSize);
        Assert.IsNull(state.Prepared);
        Assert.IsTrue(await state.PrepareAsync());
        Assert.IsNull(state.Prepared!.Request.Beta);
        state.Cancel();
        Assert.IsNull(state.Prepared);
        Assert.AreEqual(ScalarPlanningStatus.Cancelled, state.Status);
        Assert.IsTrue(await state.PrepareAsync());
        host.ChangeDocument();
        Assert.IsNull(state.Prepared);
        Assert.AreEqual(ScalarPlanningStatus.DocumentChanged, state.Status);
        Assert.IsTrue(await state.PrepareAsync());
        state.DocumentChanged();
        Assert.IsNull(state.Prepared);
        Assert.AreEqual(0, host.Calls);
    }

    [DataTestMethod]
    [DataRow("edit")]
    [DataRow("mode")]
    [DataRow("cancel")]
    [DataRow("document")]
    [DataRow("dispose")]
    public async Task DelayedPreferenceLoadCannotPublishAfterRetirement(string action)
    {
        var host = new NoWorksheetHost();
        var storage = new OfficePreferenceTests.Storage { PendingLoad = new(TaskCreationOptions.RunContinuationsAsynchronously) };
        await using var services = Services(host, storage);
        var state = services.GetRequiredService<SampleSizePlanningState>();
        var preferences = services.GetRequiredService<OfficePreferenceSession>();
        var prepare = state.PrepareAsync();
        Assert.IsTrue(state.Busy);
        Assert.IsFalse(preferences.CanApply);
        Assert.IsFalse(await state.PrepareAsync());
        ValueTask disposal = ValueTask.CompletedTask;
        switch (action)
        {
            case "edit": state.Draft.SetValue("diff", 2d); break;
            case "mode": state.Draft.Reset(SampleSizePlanningMethod.BlandAltmanLoASampleSize); break;
            case "cancel": state.Cancel(); break;
            case "document": host.ChangeDocument(); break;
            case "dispose": disposal = state.DisposeAsync(); break;
        }
        storage.PendingLoad.SetResult(new PreferenceStorageReply { Status = "missing" });
        Assert.IsFalse(await prepare);
        await disposal;
        Assert.IsNull(state.Prepared);
        if (action == "dispose")
        {
            Assert.IsFalse(await state.PrepareAsync());
            Assert.AreEqual(ScalarPlanningStatus.Disposed, state.Status);
        }
        else Assert.IsTrue(await state.PrepareAsync());
        Assert.AreEqual(0, host.Calls);
    }
}
