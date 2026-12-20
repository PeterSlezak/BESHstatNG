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
public sealed class LmmOfficeWorkflowTests
{
    [DataTestMethod]
    [DataRow("en-GB", "Linear mixed model (LMM)", "LMM-specific Satterthwaite")]
    [DataRow("sk-SK", "Lineárny zmiešaný model (LMM)", "Satterthwaiteove a medzi-vnútorné")]
    public async Task EditorIsLocalizedAndDisclosesMlKrAndInferenceLimits(string locale, string title, string limit)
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

        await renderer.Choose(AnalysisIds.Lmm);
        Assert.AreEqual(title, renderer.Options("analysis-method").Single(option => option.Value == AnalysisIds.Lmm).Label);
        CollectionAssert.AreEqual(new[] { "Large-sample normal", "Residual DF", "Kenward-Roger" },
            renderer.Options("lmm-inference").Select(option => option.Value).ToArray());
        var inferenceLimit = renderer.Attribute("id", "lmm-inference-limit", "text") as string;
        StringAssert.Contains(inferenceLimit, limit);
        Assert.IsTrue(renderer.Labelled("lmm-alpha"));
        Assert.IsFalse(renderer.Has("id", "regression-prediction-reference"));

        await renderer.Change("lmm-fit-method", "ML");
        var disclosure = renderer.Attribute("id", "lmm-effective-fit", "text") as string;
        StringAssert.Contains(disclosure, "REML");
        StringAssert.Contains(disclosure, " ML");
    }

    [TestMethod]
    public void DefaultsAndResetRestoreTheNativeRandomInterceptModel()
    {
        using var draft = new LmmOptionDraft(LmmAnalysisOptions.Defaults());
        var defaults = (LmmAnalysisOptions)draft.Snapshot();
        Assert.AreEqual("Identity", defaults.Options.ResidualStructure);
        Assert.AreEqual("Random Intercept", defaults.Options.RandomStructure);
        Assert.AreEqual("REML", defaults.Options.FitMethod);
        Assert.AreEqual("Kenward-Roger", defaults.Options.Inference);
        Assert.AreEqual("AI/Fisher scoring (default)", defaults.Options.Optimizer);
        Assert.AreEqual("Auto (analytic where available)", defaults.Options.Gradient);
        Assert.AreEqual(500, defaults.Options.MaximumIterations);
        Assert.AreEqual(1e-6, defaults.Options.Epsilon);
        Assert.AreEqual(.05, defaults.Report.Alpha);
        Assert.IsNull(defaults.VisitColumn);
        Assert.IsTrue(defaults.Options.FixedIntercept && defaults.Options.RandomIntercept);
        Assert.IsTrue(defaults.Report.Residuals && defaults.Report.RandomCovariance && defaults.Report.ClassInformation);
        Assert.IsFalse(defaults.Report.ResidualCovariance || defaults.Report.RandomEffects);

        draft.FitMethod = "ML";
        draft.Specification.IncludeIntercept = false;
        draft.SetAlpha(".10");
        var selected = (LmmAnalysisOptions)draft.Snapshot();
        Assert.AreEqual("ML", selected.Options.FitMethod);
        Assert.AreEqual(.10, selected.Report.Alpha);
        Assert.AreEqual(MixedModelFitMethod.REML, draft.Effective.Decision.EffectiveMethod);
        Assert.IsTrue(draft.Effective.Decision.CoerceToReml);
        Assert.IsFalse(selected.Options.FixedIntercept);
        Assert.IsTrue(selected.Options.RandomIntercept);

        draft.RandomIntercept = false;
        Assert.IsFalse(draft.IsValid);
        draft.Reset();
        Assert.AreEqual("REML", draft.FitMethod);
        Assert.AreEqual("500", draft.Iterations);
        Assert.IsTrue(draft.Residuals && draft.RandomIntercept && draft.Specification.IncludeIntercept);
        Assert.IsTrue(draft.IsValid);
    }

    [TestMethod]
    public void BothWorkerShapesFitTheHandControlWithoutAVisitRole()
    {
        var source = Balanced();
        object?[]? reference = null;
        foreach (var shape in new[] { GeeWorkerShape.Range, GeeWorkerShape.Prepared })
        {
            var wire = LmmWorkerContract.Capture(source, Options("Large-sample normal"), shape);
            var request = LmmWorkerContract.Decode(wire);
            Assert.AreEqual(shape, request.Shape);
            Assert.IsNull(request.VisitColumn);
            var document = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(LmmWorkerContract.Compute(request)));
            Assert.IsFalse(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault));
            var coefficients = document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == "table-lmm-fixed-effects").Model;
            var firstBodyRow = coefficients.TitleRows + coefficients.HeaderTopRows;
            Assert.AreEqual(3d, Convert.ToDouble(coefficients.Values[firstBodyRow, 1]), 1e-8);
            Assert.AreEqual(2d, Convert.ToDouble(coefficients.Values[firstBodyRow + 1, 1]), 1e-8);
            var numbers = coefficients.Values.Cast<object?>().ToArray();
            if (reference is null) reference = numbers;
            else CollectionAssert.AreEqual(reference, numbers);
        }
    }

    [DataTestMethod]
    [DataRow("Satterthwaite")]
    [DataRow("Between-within DF")]
    [DataRow("Unknown")]
    public void UnsupportedInferenceNeverProducesTablesThroughEitherWorkerShape(string inference)
    {
        foreach (var shape in new[] { GeeWorkerShape.Range, GeeWorkerShape.Prepared })
        {
            var wire = LmmWorkerContract.Capture(Balanced(), Options(inference), shape);
            var document = LmmWorkerContract.Compute(LmmWorkerContract.Decode(wire));
            Assert.IsTrue(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item =>
                item.Severity == OutputDiagnosticSeverity.Fault && item.Code == "lmm.inference"));
            Assert.IsFalse(document.Artifacts.OfType<OutputTableArtifact>().Any());
        }
    }

    [TestMethod]
    public void MalformedWorkerEnvelopeCannotCoerceToAnotherShape()
    {
        var wire = LmmWorkerContract.Capture(Balanced(), Options("Residual DF"));
        var packet = JsonNode.Parse(wire)!.AsObject();
        var shape = packet["Shape"]!.GetValue<int>();
        packet["Shape"] = 3;
        Assert.ThrowsException<JsonException>(() => LmmWorkerContract.Decode(packet.ToJsonString()));
        packet["Shape"] = shape;
        packet.Remove("RandomTerms");
        Assert.ThrowsException<JsonException>(() => LmmWorkerContract.Decode(packet.ToJsonString()));
    }

    [TestMethod]
    public async Task DirectRunValidatesAndOneFitSupportsFreshConsentAtEachDestination()
    {
        var source = Balanced();
        using var draft = new LmmOptionDraft(LmmAnalysisOptions.Defaults()) { Inference = "Large-sample normal" };
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var worker = new Worker();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.Lmm), draft, workbook, host, geeBackground: worker);

        await state.AcquireSelectionAsync();
        Assert.AreEqual(3, draft.Columns.Count);
        StringAssert.Contains(state.InputReference.Text, source.Address);
        draft.Specification.Response = 0;
        draft.Specification.Subject = 1;
        draft.Specification.SetPredictors([2]);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(1, worker.Calls);
        Assert.AreEqual(4, state.ValidatedLmm!.Subjects.Count);
        var completed = state.PreparedDocument!;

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

        draft.Inference = "Residual DF";
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
    }

    private static LmmAnalysisOptions Options(string inference) => new(new SpreadsheetModelParseOptions
    {
        ResponseColumnIndex = 0, PredictorColumnIndices = [2], IncludeIntercept = true
    }, 1, null, new MixedModelWorkflowOptions { ResidualStructure = "Identity", Inference = inference });

    private static SpreadsheetRangeData Balanced() => SpecificationBuilderTests.Source(
        ["Outcome", "Subject", "Visit"],
        [1d, "S1", 0d], [4d, "S3", 0d], [2d, "S2", 0d], [8d, "S4", 1d],
        [2d, "S1", 1d], [5d, "S2", 1d], [5d, "S3", 1d], [5d, "S4", 0d]);

    private sealed class Worker : IGeeBackgroundExecution
    {
        public int Calls { get; private set; }
        public bool UsesWorker => true;
        public Task<GeeBackgroundResult> RunAsync(string snapshot, CancellationToken cancellation) =>
            throw new AssertFailedException("LMM entered a different worker workflow.");

        public Task<GeeBackgroundResult> RunLmmAsync(string snapshot, CancellationToken cancellation)
        {
            Calls++;
            var document = LmmWorkerContract.Compute(LmmWorkerContract.Decode(snapshot), cancellation);
            return Task.FromResult(new GeeBackgroundResult("gee.worker.ok", document));
        }
    }
}
