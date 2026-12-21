using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Components.OptionEditors;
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

    [TestMethod]
    public async Task AdvancedEditorRequiresAnExplicitFamilyAndResetRestoresSimpleRun()
    {
        await using var services = AnalysisComponentTests.Services().BuildServiceProvider();
        await using var renderer = new AnalysisComponentTests.EventRenderer(services);
        using var draft = new MmrmOptionDraft(MmrmAnalysisOptions.Defaults());
        var source = TwoArms();
        draft.Discover(source, SpreadsheetHeaderMode.Required,
            [new(0, "ID", 1), new(1, "Arm", 2), new(2, "Visit", 3), new(3, "Y", 4)]);
        SetTwoArmRoles(draft);
        draft.CaptureAxes(MmrmApplicationService.Prepare(source, (MmrmAnalysisOptions)draft.Snapshot()).Data);
        await renderer.Mount<MmrmEditor>(ParameterView.FromDictionary(new Dictionary<string, object?>
        {
            [nameof(MmrmEditor.Draft)] = draft
        }));

        await renderer.Change("mmrm-advanced", true);
        Assert.IsTrue(renderer.Labelled("mmrm-group"));
        Assert.AreEqual(true, renderer.Attribute("id", "mmrm-group-differences", "disabled"));
        await renderer.Change("mmrm-group", "1");
        Assert.AreEqual(true, renderer.Attribute("id", "mmrm-group-mode", "disabled"));
        Assert.AreEqual(MixedModelContrastSelection.None, ((MmrmAnalysisOptions)draft.Snapshot()).Report.Contrast);
        await renderer.Change("mmrm-difference-in-change", true);
        Assert.AreNotEqual(true, renderer.Attribute("id", "mmrm-group-mode", "disabled"));
        Assert.AreEqual(true, renderer.Attribute("id", "mmrm-direction", "disabled"));
        Assert.AreEqual(3, renderer.Options("mmrm-baseline").Count);
        await renderer.Change("mmrm-group-mode", "SelectedComparison");
        Assert.IsTrue(renderer.Labelled("mmrm-comparator"));
        Assert.AreNotEqual(true, renderer.Attribute("id", "mmrm-direction", "disabled"));
        Assert.AreEqual(2, renderer.Options("mmrm-comparator").Count);
        await renderer.Change("mmrm-post-hoc-grid", "ReferenceGrid");
        Assert.IsTrue(renderer.Labelled("mmrm-weighting"));
        Assert.IsTrue(renderer.Labelled("mmrm-covariates"));
        await renderer.Change("mmrm-inference", "Between-within DF");
        Assert.AreEqual(true, renderer.Attribute("id", "mmrm-multiplicity", "disabled"));

        draft.Reset();
        Assert.IsNull(((MmrmAnalysisOptions)draft.Snapshot()).PostHoc);
        Assert.AreEqual(-1, draft.GroupColumn);
        Assert.AreEqual(MixedModelContrastSelection.Pairwise, draft.GroupMode);
    }

    [TestMethod]
    public void AdvancedWorkerShapesCarryTypedSelectionsAndRejectAnUnknownAdjustment()
    {
        var source = TwoArms();
        using var draft = AdvancedDraft();
        var options = (MmrmAnalysisOptions)draft.Snapshot();
        foreach (var shape in new[] { GeeWorkerShape.Range, GeeWorkerShape.Prepared })
        {
            var fitId = Guid.NewGuid().ToString("N");
            var wire = MmrmWorkerContract.Capture(source, options, shape, fitId);
            var request = MmrmWorkerContract.Decode(wire);
            Assert.AreEqual(shape, request.Shape);
            Assert.AreEqual(1, request.PostHoc!.GroupColumn);
            Assert.AreEqual(0d, request.PostHoc.BaselineVisit);
            Assert.AreEqual(MixedModelMultiplicityAdjustment.Holm, request.Report.Multiplicity);
            var document = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(MmrmWorkerContract.Compute(request)));
            var receipt = FittedModelReceipt.Read(document, fitId, AnalysisIds.Mmrm, source, options.Report.Alpha)!;
            Assert.AreEqual("all-mmrm-families", receipt.DefaultChoice);
            var difference = receipt.Choices.Single(choice => choice.Kind == "DifferencesInChange");
            var table = receipt.Select(difference.Id).Artifacts.OfType<OutputTableArtifact>().Single(item => item.Id == difference.Id);
            var estimate = Enumerable.Range(0, table.ColumnCount).Single(column => Equals(table.Model.Values[0, column], "Estimate"));
            Assert.AreEqual(2d, Convert.ToDouble(table.Model.Values[1, estimate]), 1e-8);
            Assert.AreEqual(1, receipt.Select(difference.Id).Artifacts.Count(item => FittedModelReceipt.IsMmrmFamily(item.Id)));
            Assert.ThrowsException<ArgumentException>(() => receipt.Select("table-mmrm-advanced-other"));
            var packet = JsonNode.Parse(wire)!.AsObject();
            packet["Report"]!["Multiplicity"] = 91;
            Assert.ThrowsException<JsonException>(() => MmrmWorkerContract.Decode(packet.ToJsonString()));
        }
    }

    [TestMethod]
    public async Task AdvancedFamilySelectionUsesOneWorkerFitAndRetiresConsent()
    {
        var source = TwoArms();
        using var draft = new MmrmOptionDraft(MmrmAnalysisOptions.Defaults())
        {
            Inference = "Residual DF",
            Advanced = true
        };
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Empty };
        var worker = new Worker();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.Mmrm), draft, workbook, host, geeBackground: worker);
        await state.AcquireSelectionAsync();
        SetTwoArmRoles(draft);
        draft.GroupColumn = 1;
        draft.GroupDifferences = true;
        draft.Changes = true;
        draft.DifferencesInChange = true;
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var fit = state.FittedModelId!;
        Assert.AreEqual("all-mmrm-families", state.SelectedFittedArtifact);
        Assert.AreEqual(6, state.Tables.Count(table => FittedModelReceipt.IsMmrmFamily(table.Id)));
        await state.WriteResultsAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        var change = state.FittedArtifactChoices.Single(choice => choice.Kind == "DifferencesInChange");
        await state.SelectFittedArtifactAsync(fit, change.Id);
        Assert.AreEqual(1, state.Tables.Count(table => FittedModelReceipt.IsMmrmFamily(table.Id)));
        Assert.IsFalse(state.CanWrite);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteResultsAsync();
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, worker.Calls);

        draft.Baseline = 1;
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
        await state.SelectFittedArtifactAsync(fit, change.Id);
        Assert.AreEqual("analysis.post-fit-stale", state.Code);
        Assert.AreEqual(1, worker.Calls);
    }

    [TestMethod]
    public async Task ForgedFamilyResponseExposesNoWritableDocument()
    {
        var source = TwoArms();
        using var draft = new MmrmOptionDraft(MmrmAnalysisOptions.Defaults())
        {
            Inference = "Residual DF",
            Advanced = true
        };
        var workbook = new AnalysisPilotTests.Workbook(source);
        var worker = new Worker
        {
            Transform = output => new(output.Artifacts.Where(item => item.Id != "table-mmrm-advanced-group-difference"))
        };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.Mmrm), draft, workbook,
            new AnalysisPilotTests.Host(), geeBackground: worker);
        await state.AcquireSelectionAsync();
        SetTwoArmRoles(draft);
        draft.GroupColumn = 1;
        draft.GroupDifferences = true;
        await state.RunAsync();
        Assert.AreEqual("mmrm.worker.protocol", state.Code);
        Assert.IsNull(state.FittedModelId);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual(1, worker.Calls);
    }

    [DataTestMethod]
    [DataRow("Unstructured", "ML", "Satterthwaite", true, false, "mmrm.post-fit.incomplete-un-df")]
    [DataRow("AR(1)", "ML", "Satterthwaite", true, true, "mmrm.post-fit.incomplete-ar1-satterthwaite-df")]
    [DataRow("Unstructured", "ML", "Kenward-Roger", true, true, "")]
    [DataRow("Unstructured", "REML", "Satterthwaite", true, false, "")]
    [DataRow("AR(1)", "REML", "Satterthwaite", true, true, "")]
    [DataRow("Unstructured", "ML", "Satterthwaite", false, true, "")]
    [DataRow("AR(1)", "ML", "Satterthwaite", false, false, "")]
    public async Task AdvancedLikelihoodScopeSurvivesBothWorkerShapesAndConsentedWrite(
        string covariance, string likelihood, string inference, bool incomplete, bool referenceGrid, string hold)
    {
        var source = PublicationPanel(incomplete);
        using var draft = new MmrmOptionDraft(MmrmAnalysisOptions.Defaults())
        {
            Covariance = covariance, FitMethod = likelihood, Inference = inference, Advanced = true
        };
        var workbook = new AnalysisPilotTests.Workbook(source);
        bool forge = false;
        var worker = new Worker
        {
            Transform = document => !forge ? document : new OutputDocument(document.Artifacts.Select(artifact =>
            {
                if (artifact is not OutputTableArtifact table || artifact.Id != "table-mmrm-advanced-group-difference")
                    return artifact;
                var model = table.Model;
                model.Values[1, 13] = 0.125d;
                return new OutputTableArtifact(table.Id, model, table.Caption);
            }))
        };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.Mmrm), draft, workbook,
            new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Empty }, geeBackground: worker);
        await state.AcquireSelectionAsync();
        SetTwoArmRoles(draft);
        draft.GroupColumn = 1;
        draft.GroupDifferences = true;
        draft.Multiplicity = MixedModelMultiplicityAdjustment.Holm;
        draft.MeansMode = referenceGrid ? MixedModelMeansMode.ReferenceGrid : MixedModelMeansMode.ObservedDesign;
        var options = (MmrmAnalysisOptions)draft.Snapshot();
        foreach (var shape in new[] { GeeWorkerShape.Range, GeeWorkerShape.Prepared })
        {
            var request = MmrmWorkerContract.Decode(MmrmWorkerContract.Capture(source, options, shape));
            var document = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(MmrmWorkerContract.Compute(request)));
            var family = document.Artifacts.OfType<OutputTableArtifact>().Single(item => item.Id == "table-mmrm-advanced-group-difference");
            var issues = document.Artifacts.OfType<OutputDiagnosticArtifact>().ToArray();
            Assert.AreEqual(hold.Length != 0, issues.Any(issue => issue.Code == hold));
            if (inference == "Kenward-Roger" && likelihood == "ML")
                Assert.IsTrue(issues.Any(issue => issue.Code == "mmrm.fit.reml"));
            for (int row = 1; row < family.RowCount; row++)
            {
                var cells = family.Model.Values;
                Assert.IsInstanceOfType<double>(cells[row, 7]);
                Assert.IsInstanceOfType<double>(cells[row, 8]);
                Assert.AreEqual(hold.Length != 0 ? "InferenceUnavailable" : "Available", cells[row, 5]);
                if (hold.Length != 0)
                    for (int column = 9; column <= 16; column++)
                        Assert.IsNull(cells[row, column]);
                else
                    Assert.IsTrue(Convert.ToDouble(cells[row, 13]) > 0);
            }
        }

        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.CanRequestWrite);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteResultsAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, worker.Calls);
        if (hold.Length != 0)
        {
            forge = true;
            draft.MeansMode = referenceGrid ? MixedModelMeansMode.ObservedDesign : MixedModelMeansMode.ReferenceGrid;
            await state.RunAsync();
            Assert.AreEqual("mmrm.worker.protocol", state.Code);
            Assert.IsFalse(state.CanRequestWrite);
            await state.WriteAsync();
            Assert.AreEqual(1, workbook.Writes);
            Assert.AreEqual(2, worker.Calls);
        }
    }

    private static SpreadsheetRangeData PublicationPanel(bool incomplete)
    {
        var rows = new List<object?[]> { new object?[] { "ID", "Arm", "Visit", "Y" } };
        for (int subject = 1; subject <= 48; subject++)
        {
            for (int visit = 0; visit < 2; visit++)
            {
                if (incomplete && subject == 48 && visit == 1)
                    continue;
                int group = subject % 2;
                var y = 5 + 2 * visit + group * (1 + .6 * visit)
                    + Math.Sin(subject * 1.17) + Math.Cos(subject * (.32 + 1.53 * visit));
                rows.Add([$"S{subject}", group, visit, y]);
            }
        }
        return SpecificationBuilderTests.Source(rows.ToArray());
    }

    private static MmrmOptionDraft AdvancedDraft()
    {
        var source = TwoArms();
        var draft = new MmrmOptionDraft(MmrmAnalysisOptions.Defaults()) { Inference = "Residual DF", Advanced = true };
        draft.Discover(source, SpreadsheetHeaderMode.Required,
            [new(0, "ID", 1), new(1, "Arm", 2), new(2, "Visit", 3), new(3, "Y", 4)]);
        SetTwoArmRoles(draft);
        draft.GroupColumn = 1;
        draft.Baseline = 0;
        draft.Changes = draft.GroupDifferences = draft.DifferencesInChange = true;
        draft.Multiplicity = MixedModelMultiplicityAdjustment.Holm;
        return draft;
    }

    private static void SetTwoArmRoles(MmrmOptionDraft draft)
    {
        draft.Specification.Subject = 0;
        draft.Specification.Visit = 2;
        draft.Specification.Response = 3;
        draft.Specification.SetPredictors([1, 2]);
        draft.Specification.SetFactors([1, 2]);
        draft.Specification.AddTerm(new(SpecificationTermKind.Main, 1));
        draft.Specification.AddTerm(new(SpecificationTermKind.Main, 2));
        draft.Specification.AddTerm(new(SpecificationTermKind.Interaction, 1, 2));
    }

    private static SpreadsheetRangeData TwoArms() => SpecificationBuilderTests.Source(
        ["ID", "Arm", "Visit", "Y"],
        ["C1", "Control", 0, 1], ["C1", "Control", 1, 2],
        ["C2", "Control", 0, 2], ["C2", "Control", 1, 5],
        ["C3", "Control", 0, 4], ["C3", "Control", 1, 5],
        ["C4", "Control", 0, 5], ["C4", "Control", 1, 8],
        ["A1", "Active", 0, 2], ["A1", "Active", 1, 5],
        ["A2", "Active", 0, 3], ["A2", "Active", 1, 8],
        ["A3", "Active", 0, 5], ["A3", "Active", 1, 8],
        ["A4", "Active", 0, 6], ["A4", "Active", 1, 11]);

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
        public Func<OutputDocument, OutputDocument>? Transform { get; init; }
        public bool UsesWorker => true;
        public Task<GeeBackgroundResult> RunAsync(string snapshot, CancellationToken cancellation) =>
            throw new AssertFailedException("MMRM entered a different worker workflow.");

        public Task<GeeBackgroundResult> RunMmrmAsync(string snapshot, CancellationToken cancellation)
        {
            Calls++;
            var document = MmrmWorkerContract.Compute(MmrmWorkerContract.Decode(snapshot), cancellation);
            return Task.FromResult(new GeeBackgroundResult("gee.worker.ok", Transform?.Invoke(document) ?? document));
        }
    }
}
