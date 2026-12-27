using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CompetingRiskOfficeWorkflowTests
{
    [TestMethod]
    public async Task WorksheetPagesValidateTypedCoverageBeforeExposingAnOlderWorkerResult()
    {
        const string run = "11111111111111111111111111111111";
        const string workflow = "cox";
        var cells = new object?[1600, 3];
        for (var row = 0; row < cells.GetLength(0); row++)
        {
            cells[row, 0] = row + 1;
            cells[row, 1] = row / 7.0;
            cells[row, 2] = row % 2 == 0 ? "=literal" : null;
        }
        var table = new OutputTableArtifact("typed-table", new ResultTableOutputModel(cells));
        var complete = new OutputDocument([table,
            new OutputDiagnosticArtifact(CompetingRiskResultPages.WorksheetReceiptId,
                OutputDiagnosticSeverity.Warning, workflow, run, "transport")]);
        var pages = CompetingRiskResultPages.Encode(complete, CompetingRiskResultPages.WorksheetReceiptId)
            .Select(page => page.Document).ToArray();
        Assert.IsTrue(pages.Length >= 3);
        var result = await CompetingRiskResultPages.ReadAsync(pages.Length,
            index => ValueTask.FromResult(pages[index]), CompetingRiskResultPages.WorksheetReceiptId, run, workflow: workflow);
        var output = ((OutputTableArtifact)result.Artifacts.Single()).Model.Values;
        Assert.AreEqual(1600, output.GetLength(0));
        Assert.AreEqual(1599 / 7.0, output[1599, 1]);
        Assert.AreEqual("=literal", output[1598, 2]);
        Assert.IsNull(output[1599, 2]);

        await Assert.ThrowsExceptionAsync<FormatException>(() =>
            CompetingRiskResultPages.ReadAsync(pages.Length,
                index => ValueTask.FromResult(index == 1 ? pages[0] : pages[index]),
                CompetingRiskResultPages.WorksheetReceiptId, run, workflow: workflow));
        var digestName = "\"Digest\":\"";
        var digestStart = pages[0].IndexOf(digestName, StringComparison.Ordinal) + digestName.Length;
        Assert.IsTrue(digestStart >= digestName.Length);
        var corrupted = pages[0][..digestStart] + (pages[0][digestStart] == '0' ? '1' : '0') + pages[0][(digestStart + 1)..];
        await Assert.ThrowsExceptionAsync<FormatException>(() =>
            CompetingRiskResultPages.ReadAsync(pages.Length,
                index => ValueTask.FromResult(index == 0 ? corrupted : pages[index]),
                CompetingRiskResultPages.WorksheetReceiptId, run, workflow: workflow));
    }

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
        var wald = Table(second, "fine-gray-coefficients").Model.PvalueCells.Single();
        Assert.AreEqual((1, 5), (wald.BodyRow, wald.BodyColumn));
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

    [TestMethod]
    public void WorkerRejectsIndefiniteFineGrayCovarianceWithMatchingStandardErrors()
    {
        var request = Request(0);
        var source = SpecificationBuilderTests.Source(new[] { new object[] { "ID", "Time", "Status", "x", "z" } }.Concat(
            Enumerable.Range(0, 62).Select(i => new object[] { $"S{i:D2}", i / 2 + 1,
                i % 7 == 0 ? 0 : i % 5 == 0 ? 2 : 1, (i * 13 % 19) / 19d, (i * 11 % 17) / 17d })).ToArray());
        request = request with { Source = source, Profiles = null,
            Configuration = request.Configuration with { Predictors = [3, 4], Horizons = null } };
        var original = CompetingRiskWorkerContract.Compute(request);
        void Validate(OutputDocument output) =>
            CompetingRiskWorkerContract.ReadCompleted(output, request.Method, request.RunId, confidence: 0.95);
        Validate(original);
        var covariance = Table(original, "fine-gray-coefficient-covariance");
        var coefficients = Table(original, "fine-gray-coefficients");
        OutputDocument Mutant(double cross)
        {
            var matrix = covariance.Model;
            var terms = coefficients.Model;
            matrix.Values[1, 1] = matrix.Values[2, 2] = 1d;
            matrix.Values[1, 2] = matrix.Values[2, 1] = cross;
            terms.Values[1, 3] = terms.Values[2, 3] = 1d;
            return new(original.Artifacts.Select(item => ReferenceEquals(item, covariance)
                ? new OutputTableArtifact(covariance.Id, matrix, covariance.Caption)
                : ReferenceEquals(item, coefficients) ? new OutputTableArtifact(coefficients.Id, terms, coefficients.Caption) : item));
        }
        Assert.ThrowsException<FormatException>(() => Validate(Mutant(2d)));
        Assert.ThrowsException<FormatException>(() => Validate(Mutant(1d)));
        Assert.ThrowsException<FormatException>(() => Validate(Mutant(1d - 1e-14)));
    }

    [TestMethod]
    public void WorkerRoundTripsAalenJohansenTableAboveOneLegacyEnvelope()
    {
        var request = AalenJohansenLargeRequest(7692);
        var result = CompetingRiskWorkerContract.Compute(request);
        Assert.AreEqual(100009L, (long)Table(result, "competing-risk-incidence").RowCount * 13);
        Assert.AreEqual(100116L, result.Artifacts.OfType<OutputTableArtifact>()
            .Sum(table => (long)table.RowCount * table.ColumnCount));
        var pages = CapturePages(result);
        var decoded = CompetingRiskWorkerContract.ReadCompleted(CompetingRiskWorkerContract.ReadResultPages(pages),
            request.Method, request.RunId, gray: true);
        foreach (var before in result.Artifacts.OfType<OutputTableArtifact>())
        {
            var after = Table(decoded, before.Id);
            Assert.AreEqual(before.RowCount, after.RowCount);
            Assert.AreEqual(before.ColumnCount, after.ColumnCount);
            CollectionAssert.AreEqual(before.Model.Values.Cast<object?>().ToArray(), after.Model.Values.Cast<object?>().ToArray());
            CollectionAssert.AreEqual(before.Model.PvalueCells.ToArray(), after.Model.PvalueCells.ToArray());
        }
    }

    [TestMethod]
    public void AalenJohansenChartRetainsObservedTiesAndCompetingCauseIdentities()
    {
        // The ten subjects in aalen-johansen-worked-data.csv.
        var source = SpecificationBuilderTests.Source(["ID", "Time", "Status"],
            ["S01", 0, 0], ["S02", 1, 1], ["S03", 1, 2], ["S04", 1, 0], ["S05", 2, 0],
            ["S06", 3, 1], ["S07", 3, 1], ["S08", 3, 2], ["S09", 4, 2], ["S10", 4, 0]);
        CompetingRiskMapEntry[] map = [new(SpreadsheetCellValue.NumberCell(0), "Censor", true, false),
            new(SpreadsheetCellValue.NumberCell(1), "=Relapse", false, true),
            new(SpreadsheetCellValue.NumberCell(2), "Úmrtie", false, true)];
        var request = new CompetingRiskWorkerRequest(GeeWorkerContract.Version, AnalysisIds.AalenJohansen,
            Guid.NewGuid().ToString("N"), source, new(1, 2, 0, -1, SpreadsheetHeaderMode.Required,
                SpreadsheetIncompleteObservationPolicy.Skip, "days", map, [], [], [], null, ObservedCif: true), null);
        var output = ReadCurveReply(request);
        var chart = ReadChart(output, "aalen-johansen-cif");
        Assert.AreEqual("days", chart.XAxis.Units);
        CollectionAssert.AreEqual(new[] { "group-1.cause-1", "group-1.cause-2" }, chart.Series.Select(s => s.Id).ToArray());
        CollectionAssert.AreEqual(new[] { "Pooled | =Relapse", "Pooled | Úmrtie" }, chart.Legend.Select(x => x.Text).ToArray());
        AssertCoordinates(chart.Series[0], [0, 1, 1, 3, 3, 4], [0, 0, 1d / 9, 1d / 9, 19d / 45, 19d / 45]);
        AssertCoordinates(chart.Series[1], [0, 1, 1, 3, 3, 4, 4], [0, 0, 1d / 9, 1d / 9, 12d / 45, 12d / 45, 19d / 45]);
        Assert.AreEqual(ChartSeriesRole.Observation, chart.Series[0].Role);
        Assert.AreEqual(0, chart.Dependencies.Count);
    }

    [TestMethod]
    public void FineGrayChartRetainsFullEventGridOnSparseReportAndProfilePermutation()
    {
        var request = Request(0);
        var profiles = SpecificationBuilderTests.Source(["Profile", "x"], ["=Ž", 0], ["=Ž", 1]);
        profiles.StartRow = 10;
        profiles.StartColumn = 10;
        profiles.Address = "J10:K12";
        request = request with { Profiles = profiles,
            Configuration = request.Configuration with { Horizons = [4], ObservedCif = true, PredictedCif = true } };
        var cache = new FineGrayProjectionCache();
        List<bool> reused = [];
        var output = ReadCurveReply(request, cache, reused.Add);
        var chart = ReadChart(output, "fine-gray-predicted-cif");
        Assert.AreEqual(3, Table(output, "fine-gray-predictions").RowCount);
        Assert.AreEqual(-0.462129450761666, Cell(output, "fine-gray-coefficients", 1, 1), 1e-12);
        CollectionAssert.AreEqual(new[] { "profile-row-11.cause-1", "profile-row-12.cause-1" }, chart.Series.Select(s => s.Id).ToArray());
        CollectionAssert.AreEqual(new[] { "=Ž | Target", "=Ž | Target" }, chart.Series.Select(s => s.Name).ToArray());
        Assert.AreEqual(ChartSeriesRole.Observation, ReadChart(output, "fine-gray-observed-cif").Series.Single().Role);
        Assert.AreEqual(ChartSeriesRole.Fit, chart.Series[0].Role);
        AssertCoordinates(chart.Series[0], [0, 3, 3, 4, 4], [0, 0, .412202650034952, .412202650034952, .7697586026125159]);
        AssertCoordinates(chart.Series[1], [0, 3, 3, 4, 4], [0, 0, .2844712846798426, .2844712846798426, .6035272747809773]);
        var dense = request with { RunId = Guid.NewGuid().ToString("N"),
            Configuration = request.Configuration with { Horizons = [2, 3, 4, 5] } };
        var denseOutput = ReadCurveReply(dense, cache, reused.Add);
        Assert.AreEqual(9, Table(denseOutput, "fine-gray-predictions").RowCount);
        var denseChart = ReadChart(denseOutput, chart.ArtifactId);
        for (var i = 0; i < chart.Series.Count; i++)
            AssertCoordinates(denseChart.Series[i], chart.Series[i].Points.Select(p => p.X!.Value).ToArray(),
                chart.Series[i].Points.Select(p => p.Y!.Value).ToArray());
        (profiles.Rows[1], profiles.Rows[2]) = (profiles.Rows[2], profiles.Rows[1]);
        var flipped = ReadChart(ReadCurveReply(dense with { RunId = Guid.NewGuid().ToString("N") }, cache, reused.Add), chart.ArtifactId);
        for (var i = 0; i < chart.Series.Count; i++)
            AssertCoordinates(flipped.Series[i], chart.Series[1 - i].Points.Select(p => p.X!.Value).ToArray(),
                chart.Series[1 - i].Points.Select(p => p.Y!.Value).ToArray());
        CollectionAssert.AreEqual(new[] { false, true, true }, reused.ToArray());
    }

    [TestMethod]
    public void FineGrayRetainsFlatTargetVerticesAndDisclosesUnavailableCurves()
    {
        var request = Request(0);
        var profiles = SpecificationBuilderTests.Source(["Profile", "x"], ["Extreme", -20]);
        request = request with { Profiles = profiles,
            Configuration = request.Configuration with { Horizons = [4], ObservedCif = true, PredictedCif = true } };
        var saturated = ReadChart(ReadCurveReply(request), "fine-gray-predicted-cif");
        AssertCoordinates(saturated.Series.Single(), [0, 3, 3, 4], [0, 0, 1, 1]);

        var underflow = request with { RunId = Guid.NewGuid().ToString("N"),
            Profiles = SpecificationBuilderTests.Source(["Profile", "x"], ["Extreme", 2000]) };
        var output = ReadCurveReply(underflow);
        var unavailable = ReadChart(output, "fine-gray-predicted-cif");
        Assert.AreEqual(ChartAvailability.ScientificUnavailable, unavailable.Availability);
        Assert.AreEqual(0, unavailable.Series.Count);
        Assert.IsNull(Table(output, "fine-gray-predictions").Model.Values[1, 3]);
        Assert.AreEqual(ChartAvailability.Available, ReadChart(output, "fine-gray-observed-cif").Availability);
    }

    [TestMethod]
    public void FineGrayPredictionsCrossFragmentBoundaryWithoutAnotherFit()
    {
        var request = Request(0);
        var rows = new[] { new object[] { "Profile", "x" } }.Concat(Enumerable.Range(0, 200)
            .Select(i => new object[] { $"P{i:D3}", i % 2 })).ToArray();
        var profiles = SpecificationBuilderTests.Source(rows);
        var horizons = Enumerable.Range(1, 100).Select(i => i / 25d).ToArray();
        request = request with { Profiles = profiles,
            Configuration = request.Configuration with { Horizons = horizons, PredictedCif = true } };
        List<bool> reused = [];
        var output = CompetingRiskWorkerContract.Compute(request, cache: new(), started: reused.Add);
        var pages = CapturePages(output);
        var result = CompetingRiskWorkerContract.ReadCompleted(CompetingRiskWorkerContract.ReadResultPages(pages),
            request.Method, request.RunId, profiles: true, predictedCif: true);
        var predictions = Table(result, "fine-gray-predictions");
        Assert.AreEqual(100005L, (long)predictions.RowCount * predictions.ColumnCount);
        Assert.AreEqual(0.7697586026125159, Cell(result, predictions.Id, 100, 3), 1e-12);
        Assert.AreEqual(0.6035272747809773, Cell(result, predictions.Id, 20000, 3), 1e-12);
        var chart = ReadChart(result, "fine-gray-predicted-cif");
        Assert.AreEqual(200, chart.Series.Count);
        Assert.IsTrue(chart.Series.All(s => s.Points.Count == 5));
        CollectionAssert.AreEqual(new[] { false }, reused);
    }

    [TestMethod]
    public void FragmentReaderRejectsLostReorderedForgedAndStalePages()
    {
        var request = AalenJohansenLargeRequest(7692);
        var pages = CapturePages(CompetingRiskWorkerContract.Compute(request));
        Assert.IsTrue(pages.Length > 24);
        void Reject(string[] forged) => Assert.ThrowsException<FormatException>(() =>
            CompetingRiskWorkerContract.ReadResultPages(forged));
        Reject(pages.Where((_, index) => index != 5).ToArray());
        var changed = pages.ToArray(); (changed[5], changed[6]) = (changed[6], changed[5]); Reject(changed);
        changed = pages.ToArray(); changed[6] = changed[5]; Reject(changed);
        changed = pages.ToArray(); changed[5] = changed[5].Replace(request.RunId, Guid.NewGuid().ToString("N")); Reject(changed);
        changed = pages.ToArray(); changed[5] = changed[5].Replace("\"Column\":0,", "\"Column\":1,"); Reject(changed);
    }

    [DataTestMethod]
    [DataRow("cause")]
    [DataRow("typed-group")]
    [DataRow("cohort-total")]
    [DataRow("tail")]
    public void GrayReceiptRejectsContradictoryAudits(string mutation)
    {
        var request = Request(0);
        request = request with { Configuration = request.Configuration with { Gray = true, ComparisonGroup = 3 } };
        var output = CompetingRiskWorkerContract.Compute(request);
        void Validate(OutputDocument document) => CompetingRiskWorkerContract.ReadCompleted(document, request.Method,
            request.RunId, profiles: true, gray: true);
        Validate(output);
        var artifact = Table(output, mutation is "cause" or "tail" ? "competing-risk-gray-tests" : "competing-risk-gray-groups");
        var model = artifact.Model;
        switch (mutation)
        {
            case "cause": model.Values[1, 0] = "Other"; break;
            case "typed-group": model.Values[1, 2] = "01234"; break;
            case "cohort-total": model.Values[1, 3] = 4; model.Values[1, 5] = 1; break;
            case "tail": model.Values[1, 4] = 0.7d; break;
        }
        var forged = new OutputDocument(output.Artifacts.Select(item => ReferenceEquals(item, artifact)
            ? new OutputTableArtifact(artifact.Id, model, artifact.Caption) : item));
        Assert.ThrowsException<FormatException>(() => Validate(forged));
    }

    private static string[] CapturePages(OutputDocument result)
    {
        var pages = new List<string>();
        CompetingRiskWorkerContract.SendResultPages(result, (sequence, total, page) =>
        {
            Assert.AreEqual(pages.Count, sequence);
            Assert.IsTrue(sequence < total);
            pages.Add(page);
        });
        return pages.ToArray();
    }

    private static OutputDocument ReadCurveReply(CompetingRiskWorkerRequest request, FineGrayProjectionCache? cache = null,
        Action<bool>? started = null)
    {
        var result = CompetingRiskWorkerContract.Compute(request, cache: cache, started: started);
        var pages = CompetingRiskWorkerContract.ReadResultPages(CapturePages(result));
        return CompetingRiskWorkerContract.ReadCompleted(pages, request.Method, request.RunId, profiles: request.Profiles is not null,
            observedCif: request.Configuration.ObservedCif, predictedCif: request.Configuration.PredictedCif);
    }

    private static ChartDescription ReadChart(OutputDocument document, string id) =>
        ChartDocumentProjection.Capture("competing-risk-test", document.Artifacts.OfType<OutputPlotArtifact>()
            .Where(item => item.Id == id)).Charts.Single();

    private static void AssertCoordinates(ChartSeries series, double[] x, double[] y)
    {
        Assert.AreEqual(ChartConnection.Straight, series.Connection);
        CollectionAssert.AreEqual(x, series.Points.Select(p => p.X!.Value).ToArray());
        Assert.AreEqual(y.Length, series.Points.Count);
        for (var i = 0; i < y.Length; i++) Assert.AreEqual(y[i], series.Points[i].Y!.Value, 1e-12);
    }

    private static CompetingRiskWorkerRequest AalenJohansenLargeRequest(int blocks)
    {
        var source = SpecificationBuilderTests.Source(new[] { new object[] { "Time", "Status", "Group" } }.Concat(
            Enumerable.Range(1, blocks).Select(i => new object[] { i, i % 3, i % 2 == 0 ? "A" : "B" })).ToArray());
        CompetingRiskMapEntry[] map = [new(SpreadsheetCellValue.NumberCell(0), "C", true, false),
            new(SpreadsheetCellValue.NumberCell(1), "A", false, true), new(SpreadsheetCellValue.NumberCell(2), "B", false, true)];
        return new(GeeWorkerContract.Version, AnalysisIds.AalenJohansen, Guid.NewGuid().ToString("N"), source,
            new(0, 1, -1, 2, SpreadsheetHeaderMode.Required, SpreadsheetIncompleteObservationPolicy.Skip, "days",
                map, [], [], [], null, true), null);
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

    [TestMethod]
    public void WaldConfidenceAndGrayProjectionReuseTrainingWithIndependentGroupRole()
    {
        var request = Request(0);
        var cache = new FineGrayProjectionCache();
        List<bool> reused = [];
        var original = Run(request, cache, reused);
        var settings = request.Configuration with { Gray = true, ComparisonGroup = 3, ConfidenceLevel = 0.99 };
        var modified = Run(request with { RunId = Guid.NewGuid().ToString("N"), Configuration = settings }, cache, reused);
        CollectionAssert.AreEqual(new[] { false, true }, reused);
        Assert.AreEqual(Cell(original, "fine-gray-coefficients", 1, 1), Cell(modified, "fine-gray-coefficients", 1, 1));
        Assert.AreEqual(0.5903687803734775, Cell(modified, "fine-gray-coefficients", 1, 3), 1e-12);
        Assert.AreEqual(-1.98281865514809, Cell(modified, "fine-gray-coefficients", 1, 6), 2e-10);
        Assert.AreEqual(0.489570810389151, Cell(modified, "competing-risk-gray-tests", 1, 4), 1e-12);
        var gray = Table(modified, "competing-risk-gray-tests").Model.PvalueCells.Single();
        Assert.AreEqual((1, 5), (gray.BodyRow, gray.BodyColumn));
    }

    [TestMethod]
    public void WorkerRejectsMissingShiftedDuplicateAndForgedProbabilityRoles()
    {
        var request = Request(0);
        OutputDocument Compute() => CompetingRiskWorkerContract.Compute(request, cache: new());
        void Check(OutputDocument output) => CompetingRiskWorkerContract.ReadCompleted(output, request.Method,
            request.RunId, profiles: true, confidence: request.Configuration.ConfidenceLevel);
        Check(Compute());
        foreach (var kind in new[] { "missing", "shifted", "duplicate", "forged" })
        {
            var output = Compute();
            var table = Table(output, kind == "forged" ? "fine-gray-predictions" : "fine-gray-coefficients");
            var model = table.Model;
            var roles = model.PvalueCells;
            switch (kind)
            {
                case "missing": roles.Clear(); break;
                case "shifted": roles[0] = new(1, 6); break;
                case "duplicate": roles.Add(roles[0]); break;
                case "forged": roles.Add(new(1, 3)); break;
            }
            var forged = new OutputDocument(output.Artifacts.Select(item => ReferenceEquals(item, table)
                ? new OutputTableArtifact(table.Id, model, table.Caption) : item));
            Assert.ThrowsException<FormatException>(() => Check(forged), kind);
        }
    }

    [TestMethod]
    public void WaldAndGrayFormattingUsesTheNumericTailAndTheSuppliedRunAlpha()
    {
        var request = Request(0);
        request = request with { Configuration = request.Configuration with { Gray = true, ComparisonGroup = 3 } };
        var document = Run(request, new(), []);
        var stored = PreferenceSnapshot.Defaults().ToData();
        stored.DefaultAlpha = 0.05;
        stored.PValues.DecimalPlaces = 3;
        var preferences = PreferenceSnapshot.Normalize(stored).Snapshot;
        var target = new SpreadsheetOutputTarget { StartRow = 10, StartColumn = 7 };
        foreach (var (table, column) in new[] { ("fine-gray-coefficients", 5), ("competing-risk-gray-tests", 4) })
        {
            double p = Cell(document, table, 1, column);
            foreach (var (alpha, significant) in new[] { (Math.BitDecrement(p), false), (p, true), (Math.BitIncrement(p), true) })
            {
                var plan = OutputPlanPresentation.Prepare(document, target, alpha, preferences);
                var probability = plan.Tables.Single(item => item.ArtifactId == table).Cells.Single(cell => cell.IsPValue);
                Assert.AreEqual((1, column), (probability.Row, probability.Column));
                Assert.AreEqual(p, probability.Value.NumberValue);
                Assert.AreEqual(significant, probability.IsSignificant);
                Assert.AreEqual(plan.PvalueNumberFormat, probability.NumberFormat);
                Assert.IsTrue(probability.NumberFormat.Contains("0.000", StringComparison.Ordinal));
            }
        }
    }

    [TestMethod]
    public void SubnormalPortableTailBecomesAnExplicitlyUnavailableWorksheetCell()
    {
        var source = new BESHStatNG.Core.ResultTableOutputModel(new object?[,] {
            { "Cause", "Cohort", "Chi-square", "df", "Unadjusted p", "Availability" },
            { "A", "Synthetic", 1474.0, 1, double.Epsilon, "Gray's K-sample test (rho = 0)" },
            { "B", "Synthetic", 1374.0, 1, 1e-300, "Gray's K-sample test (rho = 0)" },
            { "C", "Synthetic", null, null, null, "Zero target events." }
        }, headerTopRows: 1, pvalueCells: [new(1, 5), new(2, 5)]);
        var document = new OutputDocument([new OutputTableArtifact("competing-risk-gray-tests", source)]);
        var plan = OutputPlanPresentation.Prepare(document, new SpreadsheetOutputTarget(), 0.05, PreferenceSnapshot.Defaults(), false,
            out var prefix);
        Assert.AreEqual(double.Epsilon, Cell(document, "competing-risk-gray-tests", 1, 4));
        Assert.AreEqual(2, Table(document, "competing-risk-gray-tests").Model.PvalueCells.Count);
        Assert.IsTrue(prefix.SourceDocument.Artifacts.Any(item => item.Id == WorksheetOutputPrefix.UnrepresentableTailDiagnostic));
        var cells = plan.Tables.Single().Cells;
        var outside = cells.Single(cell => cell.Row == 1 && cell.Column == 4);
        Assert.AreEqual("blank", outside.Value.Kind);
        Assert.IsFalse(outside.IsPValue);
        var inside = cells.Single(cell => cell.IsPValue);
        Assert.AreEqual((2, 4), (inside.Row, inside.Column));
        Assert.AreEqual(1e-300, inside.Value.NumberValue);
    }

    private static OutputDocument Run(CompetingRiskWorkerRequest original, FineGrayProjectionCache cache, List<bool> notes)
    {
        var request = CompetingRiskWorkerContract.Decode(CompetingRiskWorkerContract.Capture(original));
        var response = CompetingRiskWorkerContract.Compute(request, cache: cache, started: notes.Add);
        return CompetingRiskWorkerContract.ReadCompleted(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(response)),
            request.Method, request.RunId, request.Profiles is not null, request.Configuration.Gray);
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
