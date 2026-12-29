using System.Buffers;
using System.Text;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class DiscriminantOfficeRunTests
{
    [TestMethod]
    [DataRow(false, 0d)]
    [DataRow(false, 1e9)]
    [DataRow(true, 0d)]
    public async Task ManagedWorkerPagesAndWorksheetPlanKeepDiscriminantClassScores(bool quadratic, double origin)
    {
        var source = Cases(quadratic, origin);
        var options = Options(quadratic);
        var input = MultivariateWorkerContract.Prepare(source, options);
        const string operation = "61b588a5e03047ca8993fa84a13ab31d";
        const string workflow = MultivariateWorkerContract.Workflow;
        const double tolerance = 2e-12;
        int fragments = 0;
        // The worksheet worker's managed entry points execute without JS
        // interop callbacks on the test runner.
#pragma warning disable CA1416
        await input.SendAsync((page, _) =>
        {
            Assert.IsTrue(GeeWorkerEntry.AppendGeeInput(fragments++, page));
            return Task.CompletedTask;
        }, default);
        int pages = GeeWorkerEntry.FinishWorksheetInput(fragments, operation, workflow);
        Assert.IsTrue(pages > 0);
        var document = await CompetingRiskResultPages.ReadAsync(pages,
            i => ValueTask.FromResult(GeeWorkerEntry.TakeWorksheetResultPage(i)),
            CompetingRiskResultPages.WorksheetReceiptId, operation, workflow: workflow);
        Assert.AreEqual("", GeeWorkerEntry.TakeWorksheetResultPage(0));
#pragma warning restore CA1416
        Assert.IsFalse(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Severity == OutputDiagnosticSeverity.Fault));
        var (target, plan, exact) = MixedChartPublicationTests.Output(document);
        Assert.IsNull(exact.FirstOmittedTable);
        Assert.AreSame(document, exact.SourceDocument);
        var boundary = WorksheetOutputPrefix.Create(document, target.ToTarget(), exact.Retained - 1);
        Assert.IsNotNull(boundary.FirstOmittedTable);
        Assert.AreEqual(exact.Retained - 1, boundary.Retained);
        Assert.IsNull(WorksheetOutputPrefix.Create(document, target.ToTarget(), exact.Retained).FirstOmittedTable);

        OfficeOutputValue Cell(string table, int row, int column) =>
            plan.Tables.Single(t => t.ArtifactId == table).Cells.Single(c => c.Row == row && c.Column == column).Value;
        var training = DiscriminantReport.TrainingCasesTableId;
        Assert.AreEqual(2d, Cell(training, 3, 0).NumberValue);
        Assert.AreEqual("A", Cell(training, 3, 3).TextValue);
        Assert.AreEqual(quadratic ? 2d / 3 : .5, Cell(training, 3, 4).NumberValue!.Value, tolerance);
        Assert.AreEqual(quadratic ? 1d / 3 : .5, Cell(training, 3, 6).NumberValue!.Value, tolerance);
        Assert.AreEqual(1d, Cell(training, 3, 7).NumberValue!.Value, tolerance);
        Assert.AreEqual(1d, Cell(training, 3, 8).NumberValue!.Value, tolerance);
        Assert.AreEqual("text", Cell(training, 3, 1).Kind);
        Assert.AreEqual("=1+1", Cell(training, 3, 1).TextValue);
        Assert.AreEqual("Discriminant control.xlsx", Cell("discriminant-source", 2, 1).TextValue);
        Assert.AreEqual("Input", Cell("discriminant-source", 3, 1).TextValue);
        Assert.AreEqual("B12:D18", Cell("discriminant-source", 4, 1).TextValue);

        var scores = DiscriminantReport.TrainingScoresTableId;
        Assert.AreEqual(14d, Cell(scores, 3, 1).NumberValue);
        if (origin == 0d)
        {
            Assert.AreEqual(-.5 - Math.Log(2), Cell(scores, 3, 3).NumberValue!.Value, tolerance);
            Assert.AreEqual(-.5 - Math.Log(quadratic ? 4 : 2), Cell(scores, 3, 4).NumberValue!.Value, tolerance);
        }
        else
        {
            Assert.AreEqual(.5, Cell(scores, 3, 3).NumberValue!.Value / (origin * origin), tolerance);
            Assert.AreEqual(.5, Cell(scores, 3, 4).NumberValue!.Value / (origin * origin), tolerance);
        }
        Assert.AreEqual(!quadratic, plan.Tables.Any(table => table.ArtifactId == DiscriminantReport.CanonicalScoresTableId));
        const string canonical = "discriminant-canonical-summary";
        Assert.AreEqual(!quadratic, plan.Tables.Any(table => table.ArtifactId == canonical));
        if (!quadratic)
        {
            Assert.AreEqual("A", Cell(training, 2, 3).TextValue);
            Assert.AreEqual(1 / (1 + Math.Exp(-4)), Cell(training, 2, 4).NumberValue!.Value, tolerance);
            Assert.AreEqual("B", Cell(training, 7, 3).TextValue);
            Assert.AreEqual(1 / (1 + Math.Exp(-4)), Cell(training, 7, 4).NumberValue!.Value, tolerance);
            Assert.AreEqual(1.5, Cell(canonical, 2, 1).NumberValue!.Value, tolerance);
            Assert.AreEqual(Math.Sqrt(3d / 5d), Cell(canonical, 2, 2).NumberValue!.Value, tolerance);
            Assert.AreEqual(1d, Cell(canonical, 2, 3).NumberValue!.Value, tolerance);
            Assert.AreEqual(2d / 5d, Cell(canonical, 2, 4).NumberValue!.Value, tolerance);
            var validation = DiscriminantReport.ValidationCasesTableId;
            Assert.AreEqual(.9828759666842724, Cell(validation, 2, 4).NumberValue!.Value, tolerance);
            Assert.AreEqual(2.7, Cell(validation, 2, 7).NumberValue!.Value, tolerance);
            Assert.AreEqual(10.8, Cell(validation, 2, 8).NumberValue!.Value, tolerance);
        }
    }

    [TestMethod]
    public void ManagedWorkerReportKeepsNearbyClassesDistinctWithDistantFirstClass()
    {
        var source = MixedChartPublicationTests.Worksheet(12, 2,
            [["Class", "X", "Label"], ["A", 999999999d, "A1"], ["A", 1000000000d, "A2"],
             ["A", 1000000001d, "A3"], ["B", -2d, "B1"], ["B", -1d, "B2"], ["B", 0d, "B3"],
             ["C", 0d, "C1"], ["C", 1d, "C2"], ["C", 2d, "C3"]]);
        source.WorkbookName = "DA4 control.xlsx";
        var options = new DiscriminantInputAnalysisOptions
        {
            GroupingColumnIndex = 0, LabelColumnIndex = 2,
            Model = new()
            {
                Method = DiscriminantAnalysisMethod.Linear, Priors = DiscriminantPriorMode.Equal,
                Regularization = 0, Validation = DiscriminantValidationMode.None
            }
        };
        var wire = MultivariateWorkerContract.Prepare(source, options).EncodeStandalone();
        var document = MultivariateWorkerContract.Compute(MultivariateWorkerContract.DecodeFragments(Utf8(wire)));
        Assert.IsFalse(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Severity == OutputDiagnosticSeverity.Fault));
        var (_, plan, prefix) = MixedChartPublicationTests.Output(document);
        Assert.IsNull(prefix.FirstOmittedTable);
        Assert.AreSame(document, prefix.SourceDocument);
        Assert.IsFalse(plan.Tables.Any(t => t.ArtifactId == DiscriminantReport.ValidationCasesTableId));

        OfficeOutputTable Table(string id) => plan.Tables.Single(t => t.ArtifactId == id);
        OfficeOutputValue Cell(OfficeOutputTable table, int row, int column) =>
            table.Cells.Single(c => c.Row == row && c.Column == column).Value;
        const double tolerance = 1e-12;
        var training = Table(DiscriminantReport.TrainingCasesTableId);
        Assert.AreEqual(11, training.RowCount);
        Assert.AreEqual(11, training.ColumnCount);
        CollectionAssert.AreEqual(new[] { "Posterior[A]", "Posterior[B]", "Posterior[C]", "Distance2[A]", "Distance2[B]", "Distance2[C]" },
            Enumerable.Range(5, 6).Select(column => Cell(training, 1, column).TextValue).ToArray());
        CollectionAssert.AreEqual(new[] { "A", "A", "A", "B", "B", "B", "B", "C", "C" },
            Enumerable.Range(2, 9).Select(row => Cell(training, row, 3).TextValue).ToArray());
        Assert.AreEqual(8d, Cell(training, 9, 0).NumberValue);
        Assert.AreEqual("C2", Cell(training, 9, 1).TextValue);
        Assert.AreEqual("C", Cell(training, 9, 2).TextValue);
        Assert.AreEqual(1d, Cell(training, 3, 4).NumberValue!.Value, tolerance);
        Assert.AreEqual(.11920292202211755, Cell(training, 6, 7).NumberValue!.Value, tolerance);
        Assert.AreEqual(.5, Cell(training, 7, 4).NumberValue!.Value, tolerance);
        Assert.AreEqual(.5, Cell(training, 7, 7).NumberValue!.Value, tolerance);
        Assert.IsTrue(Cell(training, 9, 5).NumberValue!.Value < tolerance);
        Assert.AreEqual(.11920292202211755, Cell(training, 9, 6).NumberValue!.Value, tolerance);
        Assert.AreEqual(.8807970779778823, Cell(training, 9, 7).NumberValue!.Value, tolerance);
        Assert.AreEqual(1d, Enumerable.Range(5, 3).Sum(column => Cell(training, 9, column).NumberValue!.Value), tolerance);
        Assert.AreEqual(.8807970779778823, Cell(training, 9, 4).NumberValue!.Value, tolerance);
        Assert.AreEqual("number", Cell(training, 9, 4).Kind);
        Assert.AreEqual("number", Cell(training, 9, 8).Kind);
        Assert.AreEqual(4d, Cell(training, 9, 9).NumberValue!.Value, tolerance);
        Assert.AreEqual(0d, Cell(training, 9, 10).NumberValue!.Value, tolerance);

        var confusion = Table("discriminant-training-confusion");
        CollectionAssert.AreEqual(new[] { "A", "B", "C" },
            Enumerable.Range(1, 3).Select(column => Cell(confusion, 1, column).TextValue).ToArray());
        CollectionAssert.AreEqual(new[] { "A", "B", "C" },
            Enumerable.Range(2, 3).Select(row => Cell(confusion, row, 0).TextValue).ToArray());
        CollectionAssert.AreEqual(new double?[] { 3, 0, 0, 0, 3, 0, 0, 1, 2 },
            Enumerable.Range(0, 9).Select(i => Cell(confusion, 2 + i / 3, 1 + i % 3).NumberValue).ToArray());
        var performance = Table(DiscriminantReport.PerformanceTableId);
        Assert.AreEqual(8d, Cell(performance, 2, 2).NumberValue!.Value, tolerance);
        Assert.AreEqual(8d / 9d, Cell(performance, 2, 4).NumberValue!.Value, tolerance);

        var scores = Table(DiscriminantReport.TrainingScoresTableId);
        Assert.AreEqual(20d, Cell(scores, 9, 1).NumberValue);
        Assert.AreEqual(-1.5 - Math.Log(3), Cell(scores, 9, 4).NumberValue!.Value, tolerance);
        Assert.AreEqual(.5 - Math.Log(3), Cell(scores, 9, 5).NumberValue!.Value, tolerance);
        var provenance = Table("discriminant-source");
        Assert.AreEqual("DA4 control.xlsx", Cell(provenance, 2, 1).TextValue);
        Assert.AreEqual("Input", Cell(provenance, 3, 1).TextValue);
        Assert.AreEqual("B12:D21", Cell(provenance, 4, 1).TextValue);
    }

    [TestMethod]
    public void WorkerRevalidatesTypedCollisionPriorIntentAndMethodIdentity()
    {
        var source = Cases(quadratic: false);
        var options = Options(quadratic: false);
        options.Model.Validation = DiscriminantValidationMode.None;
        options.Model.Priors = DiscriminantPriorMode.UserSpecified;
        options.UserPriors = MultivariateUserPriorIntent.FromEntries(["B", "1"], [3, 1]);
        source.Rows[1][0] = SpreadsheetCellValue.NumberCell(1);
        source.Rows[3][0] = SpreadsheetCellValue.TextCell("1");
        source.Rows[5][0] = SpreadsheetCellValue.TextCell("1");
        options.GroupingColumnIndex = 0;
        var wire = MultivariateWorkerContract.Prepare(source, options).EncodeStandalone();
        var decoded = MultivariateWorkerContract.DecodeFragments(Utf8(wire));
        CollectionAssert.AreEqual(new[] { "B", "1" }, decoded.Discriminant!.Priors!.Select(p => p.Key).ToArray());
        Assert.IsNull(decoded.Discriminant.ConfiguredSeed);
        string Fault(MultivariateWorkerRequest request) =>
            MultivariateWorkerContract.Compute(request).Artifacts.OfType<OutputDiagnosticArtifact>()
                .Single(item => item.Severity == OutputDiagnosticSeverity.Fault).Code;
        Assert.AreEqual("discriminant.class-collision", Fault(decoded));
        decoded.First.Rows[1][0] = SpreadsheetCellValue.TextCell("1");
        var fit = MultivariateWorkerContract.Compute(decoded);
        var training = fit.Artifacts.OfType<OutputTableArtifact>()
            .Single(t => t.Id == DiscriminantReport.TrainingCasesTableId).Model.Values;
        Assert.AreEqual("B", training[3, 3]);
        Assert.AreEqual(.75, Convert.ToDouble(training[3, 4]), 2e-12);
        Assert.ThrowsException<OperationCanceledException>(() => MultivariateWorkerContract.Compute(decoded, new(true)));
        var duplicate = decoded.Discriminant with { Priors = [new("B", 3), new("B", 1)] };
        Assert.AreEqual("discriminant.prior-duplicate", Fault(decoded with { Discriminant = duplicate }));
        var json = new MultivariateWorkerJson(GeeWorkerContract.WorkerJsonOptions(parseContiguousNumbers: true));
        void Reject(MultivariateWorkerRequest invalid) => Assert.ThrowsException<JsonException>(() =>
            MultivariateWorkerContract.DecodeFragments(Utf8(JsonSerializer.Serialize(invalid, json.MultivariateWorkerRequest))));
        Reject(decoded with { Discriminant = decoded.Discriminant with { MethodId = AnalysisIds.FactorAnalysis } });
        Reject(decoded with { Discriminant = decoded.Discriminant with { RequestedRows = 6 } });
        Reject(decoded with { Pca = new(true, MultivariatePcaRetention.Fixed, 1, 1, 80, -1, -1, null, false) });
    }

    [TestMethod]
    public async Task RetainsDiscriminantFitAfterOutputPrefixAndRepublishesWithoutReadingOrRefitting()
    {
        var source = Cases(quadratic: false, origin: 1e9);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Reference = source.ToReference() };
        var config = OfficePreferenceTests.Snapshot().ToData();
        config.WorksheetOutputCells = "15";
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage { Saved = config }));
        await preferences.InitializeAsync();
        using var draft = new DiscriminantInputOptionDraft(Options(quadratic: false));
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.DiscriminantAnalysis),
            draft, workbook, host, preferenceSession: preferences);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var fitted = state.PreparedDocument!;
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, workbook.Writes);
        host.Occupancy = OutputOccupancy.Occupied;
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "'Input'!J12", "Denied discriminant");
        await state.WriteResultsAsync();
        Assert.AreEqual(OutputOccupancy.Occupied, state.Inspection?.State);
        await state.WriteAsync(false);
        Assert.AreEqual("output.cancelled", state.Code);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreSame(fitted, state.PreparedDocument);

        host.Occupancy = OutputOccupancy.Empty;
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Short discriminant");
        await state.WriteResultsAsync();
        Assert.AreEqual(1, workbook.Writes, state.Code);
        Assert.IsNotNull(state.OutputTruncationNotice);
        Assert.AreEqual(15, workbook.Plan!.Tables.Sum(t => t.RowCount * t.ColumnCount));

        config.WorksheetOutputCells = "100000";
        Assert.IsTrue(await preferences.SaveAsync(PreferenceSnapshot.Normalize(config).Snapshot, sessionOnly: true));
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Full discriminant");
        await state.WriteResultsAsync();
        Assert.AreEqual(2, workbook.Writes, state.Code);
        Assert.IsNull(state.OutputTruncationNotice);
        Assert.IsTrue(workbook.Plan!.Tables.Any(t => t.ArtifactId == DiscriminantReport.ValidationScoresTableId));
        var canonical = workbook.Plan.Tables.Single(t => t.ArtifactId == "discriminant-canonical-summary");
        Assert.AreEqual(1.5, canonical.Cells.Single(c => c.Row == 2 && c.Column == 1).Value.NumberValue!.Value, 2e-12);
        var cases = workbook.Plan.Tables.Single(t => t.ArtifactId == DiscriminantReport.TrainingCasesTableId);
        Assert.AreEqual("B", cases.Cells.Single(c => c.Row == 7 && c.Column == 3).Value.TextValue);
        Assert.AreEqual(1 / (1 + Math.Exp(-4)),
            cases.Cells.Single(c => c.Row == 7 && c.Column == 4).Value.NumberValue!.Value, 2e-12);
        Assert.AreSame(fitted, state.PreparedDocument);
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(1, host.Pins);
    }

    internal static SpreadsheetRangeData Cases(bool quadratic, double origin = 0d)
    {
        var source = MixedChartPublicationTests.Worksheet(12, 2,
            [["Class", "Reading", "Label"], ["A", origin - 2, "=1+1"], ["B", origin, "=1+1"],
             ["A", origin - 1, "repeat"], ["B", origin + (quadratic ? 2 : 1), "repeat"],
             ["A", origin, "repeat"], ["B", origin + (quadratic ? 4 : 2), "repeat"]]);
        source.WorkbookName = "Discriminant control.xlsx";
        return source;
    }

    private static DiscriminantInputAnalysisOptions Options(bool quadratic) => new()
    {
        LabelColumnIndex = 2,
        Model = new()
        {
            Method = quadratic ? DiscriminantAnalysisMethod.Quadratic : DiscriminantAnalysisMethod.Linear,
            Priors = DiscriminantPriorMode.Equal, Regularization = 0,
            Validation = quadratic ? DiscriminantValidationMode.None : DiscriminantValidationMode.LeaveOneOut
        }
    };

    private static ReadOnlySequence<byte> Utf8(string wire) => new(Encoding.UTF8.GetBytes(wire));
}
