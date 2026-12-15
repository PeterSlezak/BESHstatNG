using System.Globalization;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SampleSizeOfficeWorkflowTests
{
    [DataTestMethod]
    [DataRow(AnalysisIds.SampleSizePairedTTest, SampleSizePlanningMethod.PairedTTest)]
    [DataRow(AnalysisIds.SampleSizeUnpairedTTest, SampleSizePlanningMethod.UnpairedTTest)]
    [DataRow(AnalysisIds.SampleSizeUnpairedTTest, SampleSizePlanningMethod.NonInferiorityUnpairedTTest)]
    [DataRow(AnalysisIds.SampleSizeUnpairedTTest, SampleSizePlanningMethod.EquivalenceUnpairedTTest)]
    [DataRow(AnalysisIds.SampleSizeSingleProportion, SampleSizePlanningMethod.SingleProportion)]
    [DataRow(AnalysisIds.SampleSizeIndependentProportions, SampleSizePlanningMethod.IndependentProportions)]
    [DataRow(AnalysisIds.SampleSizeIndependentProportions, SampleSizePlanningMethod.NonInferiorityIndependentProportions)]
    [DataRow(AnalysisIds.SampleSizeIndependentProportions, SampleSizePlanningMethod.EquivalenceIndependentProportions)]
    public async Task EachScalarVariantWritesOnlyAfterInspectWithoutReadingInput(string id, SampleSizePlanningMethod method)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = (SampleSizeOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.SelectMethod(method);
        var host = new ScalarHost();
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.RunAsync();
        Assert.AreEqual(0, host.ContextReads);
        await state.ValidateAsync();
        var request = state.ValidatedSampleSizeRequest;
        Assert.IsNotNull(request, state.Code);
        Assert.AreEqual(method, request.Method);
        Assert.AreEqual(.05, request.Alpha);
        Assert.AreEqual(.2, request.Beta);
        Assert.IsTrue(request.AlphaWasDefaulted && request.BetaWasDefaulted);
        Assert.AreEqual(1, host.ContextReads);
        Assert.IsTrue(state.CanRun);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreSame(request, state.ValidatedSampleSizeRequest);
        Assert.AreEqual(3, host.ContextReads);
        Assert.AreEqual(0, host.Placements);
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(0, state.Plots.Count);
        var wire = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        var newSheet = method is SampleSizePlanningMethod.EquivalenceUnpairedTTest or SampleSizePlanningMethod.EquivalenceIndependentProportions;
        if (newSheet) state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "B2", "Sample size");
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.AreEqual(OutputOccupancy.Empty, state.Inspection?.State, state.Code);
        Assert.AreEqual(1, host.Placements);
        Assert.AreEqual(1, host.Inspections);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsTrue(state.CanWrite);
        await state.WriteResultsAsync();
        Assert.AreEqual(WriteCodes.Completed, state.Code);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(newSheet ? "Sample size" : "Input", workbook.Intent!.WorksheetName);
        Assert.AreEqual(newSheet ? 2 : 10, workbook.Intent.StartColumn);
        var cells = workbook.Plan!.Tables.SelectMany(table => table.Cells).ToArray();
        Assert.IsFalse(cells.Any(cell => cell.IsPValue));
        AssertCounts(method, workbook.Plan);
        Assert.IsFalse(state.CanWrite);
        await state.WriteResultsAsync();
        Assert.AreEqual(1, workbook.Writes);
        Capture(method, wire, workbook);
    }

    // Frozen independent-reference defaults (alpha .05, power .80). Check exact written rows and integer allocation.
    private static void AssertCounts(SampleSizePlanningMethod method, OfficeOutputPlan plan)
    {
        var counts = plan.Tables.Last().Cells;
        double? Count(string title)
        {
            var label = counts.Single(cell => cell.Value.TextValue == title);
            return counts.Single(cell => cell.Row == label.Row && cell.Column == label.Column + 1).Value.NumberValue;
        }

        switch (method)
        {
            case SampleSizePlanningMethod.PairedTTest:
                Assert.AreEqual(34d, Count("Required complete pairs")); return;
            case SampleSizePlanningMethod.SingleProportion:
                Assert.AreEqual(197d, Count("Required subjects")); return;
            case SampleSizePlanningMethod.UnpairedTTest:
            case SampleSizePlanningMethod.NonInferiorityUnpairedTTest:
            case SampleSizePlanningMethod.EquivalenceUnpairedTTest:
                var required = method == SampleSizePlanningMethod.UnpairedTTest ? 64d : 51d;
                Assert.AreEqual(required, Count("Required control subjects"));
                Assert.AreEqual(required, Count("Required experimental subjects"));
                Assert.AreEqual(2 * required, Count("Required total"));
                return;
            default:
                var uncorrected = method == SampleSizePlanningMethod.IndependentProportions ? 388d : 287d;
                var corrected = method == SampleSizePlanningMethod.IndependentProportions ? 408d : 307d;
                Assert.AreEqual(uncorrected, Count("Without continuity correction · control subjects"));
                Assert.AreEqual(uncorrected, Count("Without continuity correction · experimental subjects"));
                Assert.AreEqual(2 * uncorrected, Count("Total without continuity correction"));
                Assert.AreEqual(corrected, Count("With continuity correction · control subjects"));
                Assert.AreEqual(corrected, Count("With continuity correction · experimental subjects"));
                Assert.AreEqual(2 * corrected, Count("Total with continuity correction"));
                return;
        }
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.SampleSizePairedTTest)]
    [DataRow(AnalysisIds.SampleSizeUnpairedTTest)]
    [DataRow(AnalysisIds.SampleSizeSingleProportion)]
    [DataRow(AnalysisIds.SampleSizeIndependentProportions)]
    public async Task ChangingDestinationThenParametersRetiresInspectedConsent(string id)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = (SampleSizeOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = new ScalarHost { Occupancy = OutputOccupancy.Occupied };
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection?.ConfirmationRequired);
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "L8", "");
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection?.ConfirmationRequired);
        await state.WriteAsync(false);
        Assert.AreEqual(OutputWriteState.CancelledByUser, state.WriteOutcome?.State);
        Assert.IsFalse(state.WriteOutcome!.MutationMayHaveOccurred);
        Assert.AreEqual(8, workbook.Intent!.StartRow);
        Assert.AreEqual(12, workbook.Intent.StartColumn);
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection?.ConfirmationRequired);
        draft.SetLocalizedBeta(".10", CultureInfo.InvariantCulture);
        Assert.IsNull(state.PreparedDocument);
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads);
    }

    [TestMethod]
    public async Task WorkbookSwitchCancellationAndPartialOutputCannotReuseEarlierConsent()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizePairedTTest);
        using var draft = (SampleSizeOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = new ScalarHost();
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        host.Document = "book-2";
        await state.RunAsync();
        Assert.AreEqual("user.document-changed", state.Code);
        Assert.IsNull(state.PreparedDocument);
        await state.ValidateAsync(); await state.RunAsync(); await state.InspectAsync();
        host.Document = "book-3";
        await state.WriteResultsAsync();
        Assert.AreEqual("output.consent-stale", state.Code);
        Assert.AreEqual(0, workbook.Writes);
        await state.ValidateAsync(); await state.RunAsync(); await state.InspectAsync();
        state.Cancel();
        Assert.IsNull(state.Inspection);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.ValidateAsync(); await state.RunAsync(); await state.InspectAsync();
        workbook.Uncertain = true;
        await state.WriteResultsAsync();
        Assert.AreEqual(OutputWriteState.PartiallyWritten, state.WriteOutcome?.State);
        Assert.IsTrue(state.RequiresRecovery);
        await state.WriteResultsAsync();
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads);
    }

    [TestMethod]
    public async Task UnsupportedTDegreesOfFreedomCannotLeaveAnEarlierResultWritable()
    {
        // Retain the held test identity and exercise a genuine capacity failure.
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizePairedTTest);
        using var draft = (SampleSizeOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = new ScalarHost();
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite);
        draft.SetField("diff", "0.000001", CultureInfo.InvariantCulture);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.IsTrue(state.FaultCodes.Contains("planning.overflow") ||
            state.ScalarIssues.Any(issue => issue.Code == "planning.overflow"), state.Code);
        Assert.AreEqual(0, state.Tables.Count);
        Assert.IsFalse(state.CanInspect || state.CanWrite);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow("paired-minimum", SampleSizePlanningMethod.PairedTTest, "1", "0.01", "1", 0, 2)]
    [DataRow("paired-refined", SampleSizePlanningMethod.PairedTTest, "5", "1", "1", 0, 3)]
    [DataRow("balanced-refined", SampleSizePlanningMethod.UnpairedTTest, "5", "1", "1", 3, 3)]
    [DataRow("unequal-refined", SampleSizePlanningMethod.UnpairedTTest, "5", "1", "2", 4, 2)]
    [DataRow("estimable-singleton", SampleSizePlanningMethod.UnpairedTTest, "500", "1", "2", 2, 1)]
    [DataRow("noninferiority-refined", SampleSizePlanningMethod.NonInferiorityUnpairedTTest, "0", "1", "1", 2, 2)]
    [DataRow("equivalence-refined", SampleSizePlanningMethod.EquivalenceUnpairedTTest, "0", "1", "1", 2, 2)]
    [DataRow("large-degrees", SampleSizePlanningMethod.UnpairedTTest, "0.000121", "1", "1", 1072178095, 1072178095)]
    public async Task CorrectedSizingSurvivesInspectionAndConsentedOutput(string name, SampleSizePlanningMethod method,
        string difference, string sd, string ratio, int controlCount, int experimentalOrPairedCount)
    {
        var paired = method == SampleSizePlanningMethod.PairedTTest;
        var descriptor = AnalysisCatalog.GetById(paired ? AnalysisIds.SampleSizePairedTTest : AnalysisIds.SampleSizeUnpairedTTest);
        using var draft = (SampleSizeOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.SelectMethod(method);
        var culture = CultureInfo.InvariantCulture;
        if (paired)
        {
            draft.SetField("diff", difference, culture);
            draft.SetField("sd", sd, culture);
        }
        else if (method == SampleSizePlanningMethod.UnpairedTTest)
        {
            draft.SetField("diff", difference, culture);
            draft.SetField("sdSuperiority", sd, culture);
            draft.SetField("kappaSuperiority", ratio, culture);
        }
        else
        {
            draft.SetField("expectedDifference", difference, culture);
            draft.SetField("marginAbsolute", "5", culture);
            draft.SetField("sd", sd, culture);
            draft.SetField("kappa", ratio, culture);
        }
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        var host = new ScalarHost();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var wire = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.AreEqual(OutputOccupancy.Empty, state.Inspection?.State, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteResultsAsync();
        Assert.AreEqual(WriteCodes.Completed, state.Code);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads);
        var counts = workbook.Plan!.Tables.Last().Cells;
        Assert.IsFalse(counts.Any(cell => cell.IsPValue));
        double? Count(string title)
        {
            var label = counts.Single(cell => cell.Value.TextValue == title);
            return counts.Single(cell => cell.Row == label.Row && cell.Column == label.Column + 1).Value.NumberValue;
        }

        if (paired)
            Assert.AreEqual((double)experimentalOrPairedCount, Count("Required complete pairs"));
        else
        {
            Assert.AreEqual((double)controlCount, Count("Required control subjects"));
            Assert.AreEqual((double)experimentalOrPairedCount, Count("Required experimental subjects"));
            Assert.AreEqual((double)controlCount + experimentalOrPairedCount, Count("Required total"));
        }
        if (Environment.GetEnvironmentVariable("BESHSTAT_SIZING_CORRECTIVE_JS") is { Length: > 0 } reciprocal)
        {
            var accepted = File.ReadAllText(Path.Combine(reciprocal, name + "-js-accepted.json"));
            Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(accepted)));
            foreach (var reason in new[] { "rejected", "cross-family", "nonfinite", "conflicting-variant", "deferred-variant" })
            {
                var rejected = File.ReadAllText(Path.Combine(reciprocal, $"{name}-js-{reason}.json"));
                Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(rejected), reason);
            }
            if (!paired)
            {
                var incompatible = File.ReadAllText(Path.Combine(reciprocal, name + "-js-wrong-allocation.json"));
                Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(incompatible));
            }
        }
        if (Environment.GetEnvironmentVariable("BESHSTAT_SIZING_CORRECTIVE_CAPTURES") is { Length: > 0 } directory)
        {
            Directory.CreateDirectory(directory);
            File.WriteAllText(Path.Combine(directory, name + ".json"),
                JsonSerializer.Serialize(new { method = method.ToString(), name, document = wire, plan = workbook.Plan, intent = workbook.Intent },
                    new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
        }
    }

    [TestMethod]
    public void ScalarFieldsPreserveExplicitZeroAndNativeDefaultsWithLocalizedEditing()
    {
        var english = CultureInfo.GetCultureInfo("en-US");
        var slovak = CultureInfo.GetCultureInfo("sk-SK");
        using var draft = new SampleSizeOptionDraft(SampleSizeFamily.UnpairedT);
        draft.FollowGlobalAlpha(.01);
        draft.SelectMethod(SampleSizePlanningMethod.NonInferiorityUnpairedTTest);
        draft.SetField("expectedDifference", "0", slovak);
        draft.SetField("marginAbsolute", "4,5", slovak);
        draft.SetField("kappa", "2,25", slovak);
        draft.SetLocalizedBeta("0,10", slovak);
        var request = draft.Compile().Request!;
        Assert.AreEqual(.01, request.Alpha);
        Assert.AreEqual(.1, request.Beta);
        Assert.AreEqual(.9, request.TargetPower);
        Assert.IsTrue(request.AlphaWasDefaulted);
        Assert.IsFalse(request.BetaWasDefaulted);
        Assert.AreEqual(0d, request.Values.Single(v => v.Role == "expectedDifference").Value);
        Assert.IsFalse(request.Values.Single(v => v.Role == "expectedDifference").WasDefaulted);
        Assert.AreEqual(4.5d, request.Values.Single(v => v.Role == "marginAbsolute").Value);
        Assert.AreEqual("2.25", draft.FieldText(draft.Schema.Fields.Single(f => f.Role == "kappa"), english));
        draft.SelectMethod(SampleSizePlanningMethod.EquivalenceUnpairedTTest);
        request = draft.Compile().Request!;
        Assert.AreEqual(5d, request.Values.Single(v => v.Role == "marginAbsolute").Value);
        Assert.AreEqual(2.25d, request.Values.Single(v => v.Role == "kappa").Value);
        draft.SetField("marginAbsolute", "", english);
        Assert.AreEqual("SizingRequired", draft.Compile().Validation.Issues.Single().Message);
        draft.SetField("marginAbsolute", "5%", english);
        Assert.AreEqual("SizingFiniteNumber", draft.Compile().Validation.Issues.Single().Message);
        draft.SetField("marginAbsolute", "1,5", english);
        Assert.IsNull(draft.Compile().Request);
        draft.Reset();
        Assert.AreEqual(SampleSizePlanningMethod.UnpairedTTest, draft.Method);
        request = draft.Compile().Request!;
        Assert.AreEqual(.01, request.Alpha);
        Assert.AreEqual(.2, request.Beta);
        Assert.IsTrue(request.Values.All(v => v.WasDefaulted));
        Assert.ThrowsException<ArgumentOutOfRangeException>(() => draft.SelectMethod(SampleSizePlanningMethod.LogRankSampleSize));
    }

    private static void Capture(SampleSizePlanningMethod method, string document, AnalysisPilotTests.Workbook workbook)
    {
        if (Environment.GetEnvironmentVariable("BESHSTAT_SIZING_JS_CAPTURES") is { Length: > 0 } reciprocal)
        {
            var accepted = File.ReadAllText(Path.Combine(reciprocal, method + "-js-accepted.json"));
            Assert.AreEqual(document, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(accepted)));
            foreach (var reason in new[] { "rejected", "cross-family", "nonfinite", "conflicting-variant", "deferred-variant" })
            {
                var rejected = File.ReadAllText(Path.Combine(reciprocal, $"{method}-js-{reason}.json"));
                Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(rejected), reason);
            }
        }
        var directory = Environment.GetEnvironmentVariable("BESHSTAT_SIZING_MANAGED_CAPTURES");
        if (string.IsNullOrEmpty(directory)) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, $"{method}.json"),
            JsonSerializer.Serialize(new { method = method.ToString(), document, plan = workbook.Plan, intent = workbook.Intent },
                new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
    }

    internal sealed class ScalarHost : IPilotHost, IScalarPlacementHost, IPilotSafetyHost, IWorksheetNameHost
    {
        private string? pinned;
        public event Action? Invalidated { add { } remove { } }
        public string Document = "book-1";
        public int ContextReads, Placements, Inspections;
        public OutputOccupancy Occupancy;
        public bool RequiresRecovery { get; private set; }
        public WriteResult? LastWriteOutcome { get; private set; }
        public void RecordWriteOutcome(WriteResult outcome)
        {
            LastWriteOutcome = outcome;
            RequiresRecovery |= outcome.State == OutputWriteState.PartiallyWritten && outcome.MutationMayHaveOccurred;
        }
        public Task<ScalarWorkbookReply?> GetScalarWorkbookContextAsync(CancellationToken token)
        {
            ContextReads++;
            return Task.FromResult<ScalarWorkbookReply?>(new("workbook.ok", Document));
        }
        public Task<EnteredCategoricalSourceReply?> PinScalarPlacementAsync(string documentIdentity, CancellationToken token)
        {
            Placements++;
            pinned = Document;
            return Task.FromResult<EnteredCategoricalSourceReply?>(documentIdentity == pinned
                ? new("workbook.ok", "scalar-placement", "scalar-placement", "sheet-1", "Input")
                : new("user.document-changed", null, null, null, null));
        }
        public Task<PilotReply?> PinSourceAsync(SpreadsheetRangeData snapshot, CancellationToken token) =>
            throw new AssertFailedException("Scalar validation and calculation must never pin an input range.");
        public Task<PilotReply?> CheckSourceAsync(string sourceToken, CancellationToken token) =>
            Task.FromResult<PilotReply?>(new() { Code = pinned == Document ? "workbook.ok" : "user.document-changed" });
        public Task<PilotReply?> PrepareOutputAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken, CancellationToken token)
        {
            Inspections++;
            Assert.AreEqual("scalar-placement", sourceToken);
            return Task.FromResult<PilotReply?>(new() { Code = "workbook.ok", State = Occupancy, ObservationIdentity = "occupancy",
                Facts = new() { WorkbookAvailable = true, IdentityUnambiguous = true, Writable = true, ProtectedSheet = false,
                    MergedConflict = false, WorksheetNameValid = true, SheetExists = intent.Destination == SpreadsheetOutputDestination.CurrentWorksheet,
                    CanCreateWorksheet = true, NewWorksheetNameCollision = false },
                OccupiedRegionIds = Occupancy == OutputOccupancy.Occupied ? [intent.Regions[0].ArtifactId] : [], HasValues = Occupancy == OutputOccupancy.Occupied });
        }
        public Task<WorksheetNameReply?> ResolveNewWorksheetNameAsync(string requestedName, string sourceToken, CancellationToken token) =>
            Task.FromResult<WorksheetNameReply?>(new() { Code = "workbook.ok", RequestedName = requestedName, ResolvedName = requestedName });
        public Task InvalidateAsync() { pinned = null; return Task.CompletedTask; }
        public Task InvalidateOutputAsync() => Task.CompletedTask;
    }
}
