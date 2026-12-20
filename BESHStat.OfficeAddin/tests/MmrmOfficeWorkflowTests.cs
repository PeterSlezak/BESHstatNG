using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class MmrmOfficeWorkflowTests
{
    [DataTestMethod]
    [DataRow("en-GB", "Mixed model for repeated measures (MMRM)")]
    [DataRow("sk-SK", "Zmiešaný model pre opakované merania (MMRM)")]
    public async Task EditorIsLocalizedAndDisplaysEffectiveMlKrChoice(string locale, string title)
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
        await renderer.Choose(AnalysisIds.Mmrm);
        Assert.AreEqual(title, renderer.Options("analysis-method").Single(option => option.Value == AnalysisIds.Mmrm).Label);
        Assert.AreEqual(9, renderer.Options("mmrm-covariance").Count);
        Assert.AreEqual(5, renderer.Options("mmrm-inference").Count);
        Assert.IsTrue(renderer.Labelled("mmrm-alpha"));
        Assert.IsFalse(renderer.Has("id", "regression-prediction-reference"));
        await renderer.Change("mmrm-fit-method", "ML");
        var message = renderer.Attribute("id", "mmrm-effective-fit", "text") as string;
        StringAssert.Contains(message, "REML");
        StringAssert.Contains(message, " ML");
    }

    [TestMethod]
    public void NativeDefaultsAndMlKrEffectiveChoiceSurviveTheSnapshot()
    {
        using var draft = new MmrmOptionDraft(MmrmAnalysisOptions.Defaults());
        var defaults = (MmrmAnalysisOptions)draft.Snapshot();
        Assert.AreEqual("Unstructured", defaults.Options.ResidualStructure);
        Assert.AreEqual("REML", defaults.Options.FitMethod);
        Assert.AreEqual("Kenward-Roger", defaults.Options.Inference);
        Assert.AreEqual("AI/Fisher scoring (default)", defaults.Options.Optimizer);
        Assert.AreEqual("Auto (analytic where available)", defaults.Options.Gradient);
        Assert.AreEqual(500, defaults.Options.MaximumIterations);
        Assert.AreEqual(1e-6, defaults.Options.Epsilon);
        Assert.AreEqual(.05, defaults.Report.Alpha);
        Assert.IsTrue(defaults.Options.FixedIntercept);
        draft.FitMethod = "ML";
        draft.Residuals = true;
        draft.SetAlpha(".10");
        var selected = (MmrmAnalysisOptions)draft.Snapshot();
        Assert.AreEqual("ML", selected.Options.FitMethod);
        Assert.AreEqual(.10, selected.Report.Alpha);
        Assert.AreEqual(MixedModelFitMethod.REML, draft.Effective.Decision.EffectiveMethod);
        Assert.IsTrue(draft.Effective.Decision.CoerceToReml);
        draft.Iterations = "0";
        Assert.IsFalse(draft.IsValid);
        draft.Reset();
        Assert.AreEqual("REML", draft.FitMethod);
        Assert.AreEqual("500", draft.Iterations);
        Assert.IsFalse(draft.Residuals);
        Assert.IsTrue(draft.IsValid);
    }

    [TestMethod]
    public void BothWorkerShapesFitTheSameVisitColumnUsedAsAFixedPredictor()
    {
        var source = Balanced();
        var report = MmrmAnalysisOptions.Defaults().Report;
        report.EstimatedMeans = false;
        report.Residuals = true;
        var options = new MmrmAnalysisOptions(new SpreadsheetModelParseOptions
        {
            ResponseColumnIndex = 0, PredictorColumnIndices = [2], IncludeIntercept = true
        }, 1, 2, new MixedModelWorkflowOptions { ResidualStructure = "Identity", Inference = "Residual DF" },
            report);
        foreach (var shape in new[] { GeeWorkerShape.Range, GeeWorkerShape.Prepared })
        {
            var wire = MmrmWorkerContract.Capture(source, options, shape);
            var request = MmrmWorkerContract.Decode(wire);
            Assert.AreEqual(shape, request.Shape);
            var document = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(MmrmWorkerContract.Compute(request)));
            Assert.IsFalse(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault));
            var coefficients = document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == "table-mmrm-fixed-effects").Model;
            Assert.AreEqual(10d, (double)coefficients.Values[2, 1], 1e-10);
            Assert.AreEqual(2d, (double)coefficients.Values[3, 1], 1e-10);
            var observations = document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == "table-mmrm-observations").Model;
            CollectionAssert.AreEqual(Enumerable.Range(4, source.RowCount - 1).ToArray(),
                Enumerable.Range(1, source.RowCount - 1).Select(row => Convert.ToInt32(observations.Values[row, 0])).Order().ToArray());
            var packet = JsonNode.Parse(wire)!.AsObject();
            packet["Shape"] = 3;
            Assert.ThrowsException<JsonException>(() => MmrmWorkerContract.Decode(packet.ToJsonString()));
        }
    }

    [TestMethod]
    public async Task DirectRunFreezesTheFitAndWriteRequiresFreshConsentAtEachDestination()
    {
        var source = Balanced();
        using var draft = new MmrmOptionDraft(MmrmAnalysisOptions.Defaults())
        {
            Covariance = "Identity", Inference = "Residual DF", EstimatedMeans = false
        };
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var worker = new Worker();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.Mmrm), draft, workbook, host, geeBackground: worker);
        await state.AcquireSelectionAsync();
        Assert.AreEqual(3, draft.Columns.Count);
        StringAssert.Contains(state.InputReference.Text, source.Address);
        SetRoles(draft);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(1, worker.Calls);
        var completed = state.PreparedDocument!;
        CollectionAssert.AreEqual(new[] { 0d, 1d, 2d }, state.ValidatedMmrm!.VisitLevels.ToArray());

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
        draft.Covariance = "Compound Symmetry";
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
    }

    [TestMethod]
    public async Task DirectedChoiceKeepsOneFitAndRejectsAnOlderFitIdentity()
    {
        var source = Balanced();
        using var draft = new MmrmOptionDraft(MmrmAnalysisOptions.Defaults())
        {
            Covariance = "Identity", Inference = "Residual DF", EstimatedMeans = true
        };
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Empty };
        var worker = new Worker();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.Mmrm), draft, workbook, host, geeBackground: worker);
        await state.AcquireSelectionAsync();
        SetRoles(draft);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var originalFit = state.FittedModelId!;
        var identity = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>()
            .Single(table => table.Id == "table-fitted-model-identity").Model.Values;
        Assert.AreEqual(originalFit, identity[1, 0]);
        Assert.IsFalse(string.IsNullOrWhiteSpace(identity[1, 4] as string));
        var choices = state.FittedArtifactChoices.Where(choice => choice.Kind == "VisitChange").ToArray();
        Assert.AreEqual(6, choices.Length);
        var forward = choices[0];
        var reverse = choices[1];
        Assert.IsNull(state.SelectedFittedTable);

        await state.SelectFittedArtifactAsync(originalFit, forward.Id);
        Assert.AreEqual(originalFit, state.FittedModelId);
        Assert.AreEqual(forward.Id, state.SelectedFittedTable!.Id);
        await state.WriteResultsAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        await state.SelectFittedArtifactAsync(originalFit, reverse.Id);
        Assert.AreEqual(reverse.Id, state.SelectedFittedTable!.Id);
        Assert.IsFalse(state.CanWrite);
        Assert.AreEqual(1, worker.Calls);
        Assert.AreEqual(0, workbook.Writes);

        draft.SetAlpha(".10");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreNotEqual(originalFit, state.FittedModelId);
        await state.SelectFittedArtifactAsync(originalFit, forward.Id);
        Assert.AreEqual("analysis.post-fit-stale", state.Code);
        Assert.IsNull(state.SelectedFittedTable);
        Assert.AreEqual(2, worker.Calls);
    }

    [TestMethod]
    public async Task DuplicateSubjectVisitNeverEntersTheWorker()
    {
        var source = Balanced();
        source.Rows[2][2] = source.Rows[1][2];
        using var draft = new MmrmOptionDraft(MmrmAnalysisOptions.Defaults());
        var worker = new Worker();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.Mmrm), draft,
            new AnalysisPilotTests.Workbook(source), new AnalysisPilotTests.Host(), geeBackground: worker);
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        SetRoles(draft);
        await state.RunAsync();
        Assert.AreEqual("input.validation-failed", state.Code);
        Assert.IsTrue(state.Preview!.Issues.Any(issue => issue.Code == "mmrm.duplicate-visit"));
        Assert.AreEqual(0, worker.Calls);
        Assert.IsFalse(state.CanRequestWrite);
    }

    private static SpreadsheetRangeData Balanced()
    {
        var rows = new List<object?[]> { new object?[] { "Outcome", "Subject", "Visit" } };
        double[] shifts = [-3, -2, -1, -.5, .5, 1, 2, 3];
        for (var subject = 0; subject < shifts.Length; subject++)
        {
            foreach (var visit in new[] { 2, 0, 1 })
                rows.Add([10 + 2 * visit + shifts[subject] * (1 + .2 * visit), $"S{subject + 1}", visit]);
        }
        return SpecificationBuilderTests.Source(rows.ToArray());
    }

    private static void SetRoles(MmrmOptionDraft draft)
    {
        draft.Specification.Response = 0;
        draft.Specification.Subject = 1;
        draft.Specification.Visit = 2;
        draft.Specification.SetPredictors([2]);
    }

    private sealed class Worker : IGeeBackgroundExecution
    {
        public int Calls { get; private set; }
        public bool UsesWorker => true;
        public Task<GeeBackgroundResult> RunAsync(string snapshot, CancellationToken cancellation) =>
            throw new AssertFailedException("MMRM entered a different worker workflow.");

        public Task<GeeBackgroundResult> RunMmrmAsync(string snapshot, CancellationToken cancellation)
        {
            Calls++;
            var document = MmrmWorkerContract.Compute(MmrmWorkerContract.Decode(snapshot), cancellation);
            return Task.FromResult(new GeeBackgroundResult("gee.worker.ok", document));
        }
    }
}
