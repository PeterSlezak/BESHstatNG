using BESHStat.OfficeAddin.Infrastructure;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CorrespondenceDiagnosticTests
{
    [DataTestMethod]
    [DataRow("en-US", "This correspondence input", "Increase Input")]
    [DataRow("sk-SK", "Vstup korešpondenčnej analýzy", "Zvýšte limit vstupu")]
    public async Task InputAllowanceAndSourceCeilingHaveDistinctActionsAndDisallowWriting(
        string locale, string structuralText, string allowanceText)
    {
        using var session = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "510000" }).Snapshot.ToData(),
            SavedForceEnglish = false
        }));
        using var text = new OfficeStrings(new OfficePreferenceTests.Browser(locale), session);
        await text.InitializeAsync();
        IAnalysisDescriptor descriptor = null!;
        Assert.IsTrue(AnalysisCatalog.TryGetById(AnalysisIds.CorrespondenceAnalysis, ref descriptor));
        var host = new AnalysisPilotTests.Host
        {
            Reference = SpreadsheetRangeReference.FromAddress("B12:IQ2012", "Input")
        };
        var transport = new NoNativeReads();
        await using var workbook = new WorkbookAdapter(new Readiness(), transport);
        var draft = new CorrespondenceOptionDraft(CorrespondenceAnalysisOptions.Defaults(false));
        await using var state = new AnalysisPilotState(descriptor!, draft, workbook, host, preferenceSession: session, strings: text);

        await state.AcquireAsync();

        Assert.AreEqual("correspondence.source-capacity", state.Code);
        StringAssert.Contains(state.CorrespondenceOperationNotice(text), structuralText);
        StringAssert.Contains(state.CorrespondenceOperationNotice(text), (500250).ToString("N0", text.Culture));
        StringAssert.Contains(state.CorrespondenceOperationNotice(text), (500000).ToString("N0", text.Culture));
        Assert.IsFalse(state.Current);
        Assert.IsFalse(state.CanRequestWrite);
        Assert.IsFalse(state.CanInspect);
        Assert.AreEqual(0, host.Pins);
        Assert.AreEqual(0, transport.Calls);

        host.Reference = SpreadsheetRangeReference.FromAddress("B12:JB2012", "Input");
        await state.AcquireAsync();

        Assert.AreEqual("multivariate.ca.input-truncated", state.Code);
        StringAssert.Contains(state.CorrespondenceOperationNotice(text), allowanceText);
        StringAssert.Contains(state.CorrespondenceOperationNotice(text), (510000).ToString("N0", text.Culture));
        Assert.IsFalse(state.CanRequestWrite);
        Assert.AreEqual(0, transport.Calls);
    }

    [DataTestMethod]
    [DataRow("en-US", "was captured", "could not be captured", "30 seconds", "still available", "fitted successfully")]
    [DataRow("sk-SK", "sa načítal", "sa nepodarilo načítať", "30 sekúnd", "stále dostupný", "Výpočet bol úspešný")]
    public async Task MemoryFitInactivityAndReportActionsIdentifyTheirStage(string locale, string verified, string refused,
        string inactivity, string retained, string reportPreparation)
    {
        using var session = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var text = new OfficeStrings(new OfficePreferenceTests.Browser(locale), session);
        await text.InitializeAsync();
        CorrespondenceInputDiagnostic input = new(2000, 250, 500000, 500000, false);
        var captureMessage = CorrespondenceDiagnosticText.Message("input.estimated-bytes", input, text);
        var verifyMessage = CorrespondenceDiagnosticText.Message("input.estimated-bytes", input with { Captured = true }, text);
        StringAssert.Contains(captureMessage, refused);
        StringAssert.Contains(verifyMessage, verified);
        StringAssert.Contains(captureMessage, "64 MiB");
        StringAssert.Contains(verifyMessage, "64 MiB");
        Assert.IsNotNull(CorrespondenceDiagnosticText.Message("input.preview-stale", input with { Captured = true }, text));
        Assert.IsNull(CorrespondenceDiagnosticText.Message("input.preview-stale", input, text));
        var idle = CorrespondenceDiagnosticText.Message("analysis.worker.timeout", input, text);
        var deadline = CorrespondenceDiagnosticText.Message("correspondence.transfer-deadline", input, text);
        var protocol = CorrespondenceDiagnosticText.Message("analysis.worker.protocol", input, text);
        StringAssert.Contains(idle, inactivity);
        StringAssert.Contains(deadline, locale == "sk-SK" ? "celkový časový limit" : "overall time limit");
        StringAssert.Contains(protocol, locale == "sk-SK" ? "nepodarilo overiť" : "could not be verified");
        Assert.IsFalse(deadline.Contains(inactivity, StringComparison.Ordinal));
        Assert.AreNotEqual(deadline, protocol);
        StringAssert.Contains(CorrespondenceDiagnosticText.Message("output.resource-limit", input, text), retained);
        StringAssert.Contains(CorrespondenceDiagnosticText.Message("multivariate.report-capacity", input, text), reportPreparation);
    }

    [TestMethod]
    public void CorrespondenceTransferHasFiniteSizeAwareCeiling()
    {
        Assert.AreEqual(TimeSpan.FromSeconds(62), AnalysisPilotState.CorrespondenceTransferCeiling(1));
        Assert.AreEqual(TimeSpan.FromSeconds(546), AnalysisPilotState.CorrespondenceTransferCeiling(243));
        Assert.AreEqual(TimeSpan.FromSeconds(1142), AnalysisPilotState.CorrespondenceTransferCeiling(541));
        Assert.AreEqual(TimeSpan.FromMinutes(20), AnalysisPilotState.CorrespondenceTransferCeiling(int.MaxValue));
        Assert.ThrowsException<ArgumentOutOfRangeException>(() => AnalysisPilotState.CorrespondenceTransferCeiling(0));
    }

    private sealed class Readiness : IOfficeHostReadiness
    {
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken = default, bool retry = false) =>
            Task.FromResult(new HostStatus(HostState.Excel, "office.excel-ready", "OfficeOnline"));
        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }

    private sealed class NoNativeReads : IWorkbookTransport
    {
        public int Calls { get; private set; }

        private Task<T?> Unexpected<T>() where T : class
        {
            Calls++;
            return Task.FromResult<T?>(null);
        }

        public Task<ReadReply?> BeginReadAsync(string operationId, InputSizeLimits limits,
            SpreadsheetRangeReference? reference, bool metadataOnly, CancellationToken cancellationToken) => Unexpected<ReadReply>();
        public Task<ReadReply?> ReadNextAsync(string operationId, CancellationToken cancellationToken) => Unexpected<ReadReply>();
        public Task<ReadReply?> FinishReadAsync(string operationId, CancellationToken cancellationToken) => Unexpected<ReadReply>();
        public Task<WriteReply?> WriteAsync(OfficeOutputPlan plan, WriteIntent intent, WriteConsent? consent,
            CancellationToken cancellationToken) => Unexpected<WriteReply>();
        public Task CancelAsync(string operationId) => Task.CompletedTask;
        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }
}
