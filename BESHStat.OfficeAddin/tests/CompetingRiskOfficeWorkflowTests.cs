using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CompetingRiskOfficeWorkflowTests
{
    [TestMethod]
    public void StatusAssignmentsStayWithTheirPhysicalSourceAndEncoding()
    {
        using var draft = new CompetingRiskOptionDraft(CompetingRiskWorksheetOptions.Defaults(true));
        var first = SpecificationBuilderTests.Source(["Time", "Status", "ID"], [1, 0, "A"], [2, 1, "B"]);
        draft.DiscoverColumns(first, SpreadsheetHeaderMode.Required);
        draft.Time = 0;
        draft.Status = 1;
        draft.Subject = 2;
        draft.DiscoverStatuses();
        draft.SetMap(1, new("1", "Prior meaning", false, true));
        draft.AddCode();
        draft.SetMap(2, new("9", "Absent cause", false, false));
        draft.DiscoverStatuses();
        Assert.AreEqual("Prior meaning", draft.Map[1].Label);
        Assert.AreEqual("Absent cause", draft.Map[2].Label);
        var text = SpecificationBuilderTests.Source(["Time", "Status", "ID"], [1, "01", "A"], [2, "1", "B"]);
        draft.DiscoverColumns(text, SpreadsheetHeaderMode.Required);
        Assert.AreEqual(0, draft.Map.Count);
        Assert.IsTrue(draft.ReviewStatusMap);
        draft.DiscoverStatuses();
        Assert.IsFalse(draft.Numeric);
        CollectionAssert.AreEqual(new[] { "01", "1" }, draft.Map.Select(row => row.Code).ToArray());
        Assert.IsFalse(draft.Map.Any(row => row.Censor || row.Selected));
        draft.Numeric = true;
        Assert.AreEqual(0, draft.Map.Count);
        draft.DiscoverStatuses();
        text = SpecificationBuilderTests.Source(["Time", "Status", "ID"], [1, "01", "A"], [2, "1", "B"]);
        text.WorksheetId = "replacement";
        draft.DiscoverColumns(text, SpreadsheetHeaderMode.Required);
        Assert.AreEqual(-1, draft.Status);
        Assert.AreEqual(-1, draft.Subject);
        Assert.IsTrue(draft.ReviewColumnRoles);
        Assert.AreEqual(0, draft.Map.Count);
    }

    [TestMethod]
    public async Task AalenJohansenEditorRunConsentAndWritePreserveTheFullRiskProcess()
    {
        var source = SpecificationBuilderTests.Source(["ID", "Time", "Status"], ["S01", 0, 0],
            ["S02", 1, 1], ["S03", 1, 2], ["S04", 1, 0], ["S05", 2, 0], ["S06", 3, 1],
            ["S07", 3, 1], ["S08", 3, 2], ["S09", 4, 2], ["S10", 4, 0]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.AalenJohansen);
        using var draft = new CompetingRiskOptionDraft(CompetingRiskWorksheetOptions.Defaults(false));
        Assert.AreEqual("input units", draft.Unit);
        var worker = new Worker();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host, geeBackground: worker);
        await state.AcquireSelectionAsync();
        Assert.AreEqual(3, draft.Columns.Count);
        draft.Subject = 0;
        draft.Time = 1;
        draft.Status = 2;
        draft.DiscoverStatuses();
        Assert.AreEqual(3, draft.Map.Count);
        Assert.IsFalse(draft.Map.Any(code => code.Censor));
        draft.SetMap(0, new("0", "Censored", true, false));
        draft.SetMap(1, new("1", "Cause 1", false, true));
        draft.SetMap(2, new("2", "=Cause 2", false, false));
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var document = state.PreparedDocument!;
        var incidence = Table(document, "competing-risk-incidence");
        Assert.AreEqual(10, incidence.ColumnCount);
        var cells = incidence.Model.Values;
        CollectionAssert.AreEqual(new[] { 10, 9, 6, 5, 2 }, Enumerable.Range(1, 5).Select(i => Convert.ToInt32(cells[i, 2])).ToArray());
        Assert.AreEqual(7d / 45, Convert.ToDouble(cells[5, 6]), 1e-12);
        Assert.AreEqual(19d / 45, Convert.ToDouble(cells[5, 9]), 1e-12);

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
        Assert.AreSame(document, state.PreparedDocument);

        host.Occupancy = OutputOccupancy.Empty;
        await state.WriteResultsAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, worker.Calls);
        var written = workbook.Plan!.Tables.Single(table => table.ArtifactId == "competing-risk-incidence");
        Assert.AreEqual(19d / 45, written.Cells[5 * written.ColumnCount + 9].Value.NumberValue!.Value, 1e-12);
        draft.Unit = "hours";
        state.Reset();
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, draft.Map.Count);
        Assert.AreEqual("input units", draft.Unit);
    }

    [DataTestMethod]
    [DataRow(0.0, 1.4686269665968859)]
    [DataRow(200.0, 2.0275220056761980e40)]
    [DataRow(-200.0, 1.0637937151741223e-40)]
    public void FineGrayWorkerProtocolReusesFitForChangedProfiles(double shift, double cumulative)
    {
        var cache = new FineGrayProjectionCache();
        var request = Request(shift);
        var notes = new List<bool>();
        var first = Run(request, cache, notes);
        var beta = Math.Log(5 / Math.Sqrt(63));
        Assert.AreEqual(beta, Cell(first, "fine-gray-coefficients", 1, 1), 1e-10);
        Assert.AreEqual(Math.Exp(beta), Cell(first, "fine-gray-coefficients", 1, 2), 1e-10);
        Assert.AreEqual(1, Cell(first, "fine-gray-baseline", 1, 4) / (0.5313730334031141 * Math.Exp(-shift * beta)), 1e-9);
        Assert.AreEqual(1, Cell(first, "fine-gray-baseline", 2, 5) / cumulative, 1e-9);
        Assert.AreEqual(.7697586026125159, Cell(first, "fine-gray-predictions", 2, 3), 1e-12);
        Assert.AreEqual(.6035272747809773, Cell(first, "fine-gray-predictions", 5, 3), 1e-12);
        Assert.IsNull(Table(first, "fine-gray-predictions").Model.Values[3, 3]);
        var fit = cache.Model;
        var second = Run(request with { RunId = Guid.NewGuid().ToString("N"),
            Configuration = request.Configuration with { Horizons = [4] } }, cache, notes);
        Assert.AreSame(fit, cache.Model);
        CollectionAssert.AreEqual(new[] { false, true }, notes);
        Assert.AreEqual(3, Table(second, "fine-gray-predictions").RowCount);
        Assert.IsFalse(second.Artifacts.OfType<OutputTableArtifact>().Any(table => table.Model.PvalueColumns.Count != 0));
    }

    [DataTestMethod]
    [DataRow(2000.0)]
    [DataRow(-2000.0)]
    public void FineGrayUnrepresentableBaselineAndForgedResultFailClosed(double shift)
    {
        var request = Request(shift);
        var output = CompetingRiskWorkerContract.Compute(request, cache: new());
        Assert.ThrowsException<FormatException>(() =>
            CompetingRiskWorkerContract.ReadCompleted(output, AnalysisIds.AalenJohansen, request.RunId));
        Assert.ThrowsException<FormatException>(() =>
            CompetingRiskWorkerContract.ReadCompleted(output, AnalysisIds.FineGray, Guid.NewGuid().ToString("N")));
        var refusal = CompetingRiskWorkerContract.ReadCompleted(output, request.Method, request.RunId);
        Assert.IsFalse(refusal.Artifacts.OfType<OutputTableArtifact>().Any());
        StringAssert.Contains(refusal.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Message, "zero-design baseline");
    }

    [TestMethod]
    public void WorkerRejectsUnsupportedFieldsAndChecksCancellation()
    {
        var request = Request(0);
        var wire = CompetingRiskWorkerContract.Capture(request);
        var packet = JsonNode.Parse(wire)!.AsObject();
        packet["DelayedEntry"] = true;
        Assert.ThrowsException<JsonException>(() => CompetingRiskWorkerContract.Decode(packet.ToJsonString()));
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.ThrowsException<OperationCanceledException>(() => CompetingRiskWorkerContract.Compute(request, cancelled.Token));
    }

    private static CompetingRiskWorkerRequest Request(double shift)
    {
        var training = SpecificationBuilderTests.Source(["ID", "Time", "Status", "x"],
            ["A", 1, 2, 1 + shift], ["B", 2, 0, shift], ["C", 3, 1, shift],
            ["D", 3, 1, 1 + shift], ["E", 4, 1, shift], ["F", 4, 1, 1 + shift]);
        var profiles = SpecificationBuilderTests.Source(["Profile", "x"], ["P0", shift], ["P1", 1 + shift]);
        profiles.Address = "J10:K12";
        profiles.StartRow = 10;
        profiles.StartColumn = 10;
        CompetingRiskMapEntry[] map = [new(SpreadsheetCellValue.NumberCell(0), "Censor", true, false),
            new(SpreadsheetCellValue.NumberCell(1), "Target", false, true), new(SpreadsheetCellValue.NumberCell(2), "Other", false, false)];
        return new(GeeWorkerContract.Version, AnalysisIds.FineGray, Guid.NewGuid().ToString("N"), training,
            new(1, 2, 0, -1, SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip, "days",
                map, [3], [], [], [2, 4, 5]), profiles, Guid.NewGuid().ToString("N"));
    }

    private static OutputDocument Run(CompetingRiskWorkerRequest original, FineGrayProjectionCache cache, List<bool> notes)
    {
        var request = CompetingRiskWorkerContract.Decode(CompetingRiskWorkerContract.Capture(original));
        var response = CompetingRiskWorkerContract.Compute(request, cache: cache, started: notes.Add);
        return CompetingRiskWorkerContract.ReadCompleted(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(response)),
            request.Method, request.RunId, request.Profiles is not null);
    }
    private static OutputTableArtifact Table(OutputDocument document, string id) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(item => item.Id == id);
    private static double Cell(OutputDocument document, string id, int row, int column) =>
        Convert.ToDouble(Table(document, id).Model.Values[row, column]);

    private sealed class Worker : IGeeBackgroundExecution
    {
        public int Calls { get; private set; }
        public bool UsesWorker => true;
        public Task<GeeBackgroundResult> RunAsync(string snapshot, CancellationToken cancellation) => throw new AssertFailedException();
        public Task<GeeBackgroundResult> RunCompetingRiskAsync(string snapshot, CancellationToken cancellation)
        {
            Calls++;
            var request = CompetingRiskWorkerContract.Decode(snapshot);
            return Task.FromResult(new GeeBackgroundResult("gee.worker.ok", CompetingRiskWorkerContract.Compute(request, cancellation)));
        }
    }
}
