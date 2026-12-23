using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CoxOfficeWorkflowTests
{
    [DataTestMethod]
    [DataRow("en-GB", "Cox proportional hazards")]
    [DataRow("sk-SK", "Coxov model proporcionálnych rizík")]
    public async Task CoxIsDiscoverableWithLocalizedFitControls(string locale, string title)
    {
        await using var services = AnalysisComponentTests.Services()
            .AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser(locale))
            .AddSingleton<IOfficePreferenceStorage>(new OfficePreferenceTests.Storage
            {
                Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
            }).BuildServiceProvider();
        await services.GetRequiredService<OfficeStrings>().InitializeAsync();
        await using var renderer = new AnalysisComponentTests.EventRenderer(services);
        await renderer.Mount<AnalysisShell>(ParameterView.FromDictionary(new Dictionary<string, object?>
        {
            [nameof(AnalysisShell.HostAvailable)] = true
        }));
        await renderer.Choose(AnalysisIds.CoxPh);
        Assert.AreEqual(title, renderer.Options("analysis-method").Single(option => option.Value == AnalysisIds.CoxPh).Label);
        Assert.IsTrue(renderer.Labelled("cox-ties"));
        Assert.IsTrue(renderer.Labelled("cox-variance"));
        Assert.IsTrue(renderer.Labelled("cox-alpha"));
        Assert.IsFalse(renderer.Has("id", "regression-prediction-reference"));
        Assert.IsFalse(renderer.Has("id", "linear-model-intercept"));
    }

    [TestMethod]
    public void DraftDefaultsResetAndUnsupportedExactChoicesAreExplicit()
    {
        using var draft = new CoxOptionDraft(CoxAnalysisOptions.Defaults());
        var defaults = (CoxAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(TieMethod.Breslow, defaults.Options.Ties);
        Assert.AreEqual(.05, defaults.Options.Alpha);
        Assert.AreEqual(50, defaults.Options.MaximumIterations);
        Assert.AreEqual(1e-6, defaults.Options.Epsilon);
        Assert.IsFalse(defaults.Model.IncludeIntercept);
        Assert.IsFalse(defaults.Options.PHScoreTest);
        draft.Covariance = true;
        draft.Residuals = true;
        draft.PHScoreTest = true;
        draft.RobustVariance = true;
        Assert.IsTrue(draft.PHScoreTest);
        draft.Ties = TieMethod.Exact;
        Assert.IsFalse(draft.RobustVariance);
        Assert.IsFalse(draft.Residuals);
        Assert.IsTrue(draft.PHScoreTest);
        Assert.IsTrue(((CoxAnalysisOptions)draft.Snapshot()).Options.PHScoreTest);
        Assert.IsTrue(draft.Covariance);
        draft.Starts = "1, 0.25";
        CollectionAssert.AreEqual(new[] { 1d, .25 }, ((CoxAnalysisOptions)draft.Snapshot()).Starts);
        draft.Starts = "Inf";
        Assert.IsFalse(draft.IsValid);
        draft.Reset();
        Assert.IsFalse(draft.PHScoreTest);
        Assert.AreEqual(TieMethod.Breslow, draft.Ties);
        Assert.IsTrue(draft.IsValid);
        Assert.AreEqual("", draft.Starts);
    }

    [DataTestMethod]
    [DataRow(TieMethod.Breslow, 2.0)]
    [DataRow(TieMethod.Efron, 2.0)]
    [DataRow(TieMethod.Exact, 3.0)]
    public void WorkerShapesUseTheSelectedTieLikelihood(TieMethod ties, double variance)
    {
        var source = SpecificationBuilderTests.Source(["Time", "Status", "X"], [1, 1, 0], [1, 1, 1], [2, 0, 0], [2, 0, 1]);
        var options = new CoxAnalysisOptions(new SpreadsheetModelParseOptions
        {
            IncludeIntercept = false, ResponseColumnIndex = 0, PredictorColumnIndices = [2]
        }, 1, -1, new CoxOptions { Ties = ties, ReturnCovariance = true });
        foreach (var shape in new[] { GeeWorkerShape.Range, GeeWorkerShape.Prepared })
        {
            var wire = CoxWorkerContract.Capture(source, options, shape);
            var request = CoxWorkerContract.Decode(wire);
            Assert.AreEqual(shape, request.Shape);
            var document = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(CoxWorkerContract.Compute(request)));
            Assert.AreEqual(0, document.Artifacts.OfType<OutputDiagnosticArtifact>().Count(item => item.Severity == OutputDiagnosticSeverity.Fault));
            Assert.AreEqual(0d, Cell(document, "coefficients", 1, 1), 1e-12);
            Assert.AreEqual(variance, Cell(document, "covariance", 1, 1), 1e-12);

            var packet = JsonNode.Parse(wire)!.AsObject();
            packet["Shape"] = 3;
            Assert.ThrowsException<JsonException>(() => CoxWorkerContract.Decode(packet.ToJsonString()));
        }
    }

    [TestMethod]
    public async Task DirectRunFreezesTheFitAndWriteRequiresFreshConsentAtEachDestination()
    {
        var source = Stratified();
        using var draft = new CoxOptionDraft(CoxAnalysisOptions.Defaults()) { Residuals = true, Covariance = true };
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var worker = new Worker();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.CoxPh), draft, workbook, host, geeBackground: worker);
        await state.AcquireSelectionAsync();
        Assert.AreEqual(4, draft.Columns.Count);
        StringAssert.Contains(state.InputReference.Text, source.Address);
        SetRoles(draft);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(1, worker.Calls);
        var completed = state.PreparedDocument!;
        Assert.AreEqual(Math.Log(2), Cell(completed, "coefficients", 1, 1), 5e-6);
        Assert.AreEqual(1.5, Cell(completed, "covariance", 1, 1), 5e-6);
        var residuals = Table(completed, "martingale");
        CollectionAssert.AreEqual(new[] { 4, 5, 6, 7, 8, 9 }, Enumerable.Range(1, 6)
            .Select(row => Convert.ToInt32(residuals.Values[row, 0])).Order().ToArray());

        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, $"'{source.WorksheetName}'!L1", "Results");
        await state.WriteResultsAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync(false);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteResultsAsync();
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "B7", "Results");
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreSame(completed, state.PreparedDocument);

        host.Occupancy = OutputOccupancy.Empty;
        await state.WriteResultsAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, worker.Calls);
        draft.Ties = TieMethod.Efron;
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
    }

    [TestMethod]
    public async Task InvalidStatusKeepsItsWorksheetCoordinatesAndNeverDispatches()
    {
        var source = Stratified();
        source.Rows[2][1] = SpreadsheetCellValue.NumberCell(.5);
        using var draft = new CoxOptionDraft(CoxAnalysisOptions.Defaults());
        var workbook = new AnalysisPilotTests.Workbook(source);
        var worker = new Worker();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.CoxPh), draft,
            workbook, new AnalysisPilotTests.Host(), geeBackground: worker);
        await SelectRoles(state, draft, source);
        await state.RunAsync();
        Assert.AreEqual("input.validation-failed", state.Code);
        var issue = state.Preview!.Issues.Single(item => item.Code == "cox.status");
        Assert.AreEqual(5, issue.WorksheetRow);
        Assert.AreEqual(3, issue.WorksheetColumn);
        Assert.AreEqual(0, worker.Calls);
        Assert.IsFalse(state.CanRequestWrite);
    }

    [TestMethod]
    public async Task NoEventsRetainsSampleReportAndBlocksWriting()
    {
        var source = Stratified();
        foreach (var row in source.Rows.Skip(1))
            row[1] = SpreadsheetCellValue.NumberCell(0);
        using var draft = new CoxOptionDraft(CoxAnalysisOptions.Defaults());
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.CoxPh), draft,
            workbook, host, geeBackground: new Worker());
        await SelectRoles(state, draft, source);
        await state.RunAsync();
        Assert.AreEqual(CoxAnalysisResult.UnsafeWriteCode, state.Code);
        Assert.IsNotNull(state.PreparedDocument);
        Assert.IsTrue(CoxWorkerContract.IsPreflightDocument(state.PreparedDocument));
        Assert.AreEqual("NoEvents", Table(state.PreparedDocument, "fit").Values[1, 1]);
        Assert.IsFalse(state.CanRequestWrite);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, workbook.Writes);
    }

    private static SpreadsheetRangeData Stratified() => SpecificationBuilderTests.Source(
        ["Time", "Status", "X", "Stratum"], [1, 1, 1, "A"], [2, 0, 0, "A"], [3, 1, 1, "B"], [4, 0, 0, "B"],
        [5, 1, 0, "C"], [6, 0, 1, "C"]);

    private static async Task SelectRoles(AnalysisPilotState state, CoxOptionDraft draft, SpreadsheetRangeData source)
    {
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        Assert.AreEqual(4, draft.Columns.Count);
        SetRoles(draft);
    }

    private static void SetRoles(CoxOptionDraft draft)
    {
        draft.Specification.Response = 0;
        draft.Status = 1;
        draft.Specification.SetPredictors([2]);
        draft.Stratum = 3;
    }

    private static ResultTableOutputModel Table(OutputDocument document, string name) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == "table-cox-" + name).Model;

    private static double Cell(OutputDocument document, string table, int row, int column) =>
        (double)Table(document, table).Values[row, column];

    private sealed class Worker : IGeeBackgroundExecution
    {
        public int Calls { get; private set; }
        public bool UsesWorker => true;
        public Task<GeeBackgroundResult> RunAsync(string snapshot, CancellationToken cancellation) =>
            throw new AssertFailedException("Cox entered a different worker workflow.");

        public Task<GeeBackgroundResult> RunCoxAsync(string snapshot, CancellationToken cancellation)
        {
            Calls++;
            var document = CoxWorkerContract.Compute(CoxWorkerContract.Decode(snapshot), cancellation);
            return Task.FromResult(new GeeBackgroundResult("gee.worker.ok", document));
        }
    }
}
