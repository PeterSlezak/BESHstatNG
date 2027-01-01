using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Web;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using System.Net;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class RegressionDiagnosticWorkflowTests
{
    [TestMethod]
    public void OfficeDirectAndWorkerUseAuthoredTieOrderAndPrediction()
    {
        var rows = new List<object?[]> { new object?[] { "Y", "Z", "A", "B" } };
        for (int i = 0; i < 8; i++)
        {
            int a = (i & 1) == 0 ? 1 : -1, d = (i & 2) == 0 ? 1 : -1, z = (i & 4) == 0 ? 1 : -1;
            for (int j = 0; j < 6; j++)
            {
                int b = j == 5 ? -z : z;
                rows.Add([100 + 5*a*z + 5*a*b + 10*d, z, a, b]);
            }
        }
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var profiles = SpecificationBuilderTests.Source(["Z", "A"], [1.0, 1.0], [2.0, 1.0]);
        profiles.WorksheetName = "Prediction";
        profiles.WorksheetId = "sheet-2";
        profiles.StartRow = 40;
        profiles.Address = "B40:C42";
        profiles.SelectionId = "prediction-fixture";
        profiles.SelectionRevision = "prediction-revision";
        var selection = new StepwiseOptions(StepwiseDirection.Forward, true, StepwiseCriterion.CustomPenalty, penalty: 5);
        var config = new SpreadsheetModelParseOptions { FormulaText = "'Z' + 'A' + 'B'" };
        config.PrepareSelection(selection, new(true, false, false));
        var options = new LinearModelAnalysisOptions().WithDiagnostics(new(true, false)).WithSelection(selection)
            .WithPrediction(new RegressionPredictionRequest(profiles));
        var prepared = LinearModelApplicationService.Prepare(source, config);
        Assert.IsTrue(prepared.Success);
        var completed = SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel, prepared.Data, options);
        Assert.AreEqual(AnalysisDocumentStatus.Succeeded, completed.Status, string.Join(" | ", completed.Faults.Select(fault => fault.Message)));
        LinearModelAnalysisResult? selected = null;
        Assert.IsTrue(completed.TryGetDetail(ref selected));
        CollectionAssert.AreEqual(new[] { "Z", "A" }, selected!.Input.Model.RequiredPredictorNames.ToArray());
        var selectedFit = selected.Input.Model.Selection.Result.Path.Last().Fit;
        Assert.AreEqual(4, selectedFit.Rank);
        Assert.AreEqual(16400.0 / 3, Math.Exp(selectedFit.LogResidualSum), 1e-8);
        var direct = OutputDocument.FromPreparedAnalysis(completed);

        var packet = BasicRegressionWorkerContract.Decode(BasicRegressionWorkerContract.Capture(source, config, options));
        Assert.AreEqual(GeeWorkerShape.Prepared, packet.Shape);
        Assert.AreEqual("'Z' + 'A' + 'B'", packet.Model!.FormulaText);
        Assert.IsNotNull(packet.Selection);
        Assert.AreEqual(StepwiseDirection.Forward, packet.Selection.Direction);
        Assert.AreEqual(StepwiseCriterion.CustomPenalty, packet.Selection.Criterion);
        Assert.AreEqual(5.0, packet.Selection.Penalty);
        Assert.IsTrue(packet.Selection.BlockEntry);
        Assert.AreEqual(0, packet.Selection.Forced.Length);
        Assert.IsNull(packet.Selection.Start);
        Assert.IsTrue(packet.Selection.Generation is { Pairs: true, Triples: false, Powers: false });
        Assert.IsTrue(packet.Linear is { FittedOutput: true, Plots: false });
        Assert.AreEqual(49, packet.Source.RowCount);
        var transported = packet.Prediction;
        Assert.IsNotNull(transported);
        Assert.AreEqual(packet.Source.WorkbookId, transported.WorkbookId);
        Assert.AreNotEqual(packet.Source.WorksheetId, transported.WorksheetId);
        Assert.AreEqual(profiles.WorksheetId, transported.WorksheetId);
        Assert.AreEqual(profiles.WorksheetName, transported.WorksheetName);
        Assert.AreEqual(profiles.SelectionId, transported.SelectionId);
        Assert.AreEqual(profiles.SelectionRevision, transported.SelectionRevision);
        Assert.AreEqual("B40:C42", transported.Address);
        Assert.AreEqual(40, transported.StartRow);
        Assert.AreEqual(2, transported.StartColumn);
        Assert.AreEqual(2, transported.ColumnCount);
        Assert.AreEqual(3, transported.RowCount);
        CollectionAssert.AreEqual(new[] { "Z", "A" }, transported.Rows[0].Select(cell => cell.TextValue).ToArray());
        Assert.IsTrue(transported.Rows.Skip(1).SelectMany(row => row).All(cell => cell.Kind == SpreadsheetCellKind.Number));
        CollectionAssert.AreEqual(new[] { 1.0, 1.0, 2.0, 1.0 }, transported.Rows.Skip(1).SelectMany(row => row).Select(cell => cell.NumberValue).ToArray());
        var worker = BasicRegressionWorkerContract.Compute(packet);
        Assert.IsFalse(worker.Artifacts.OfType<OutputDiagnosticArtifact>().Any(artifact => artifact.Severity == OutputDiagnosticSeverity.Fault));
        const string pathId = "table-regression-selection-path";
        const string fittedId = "table-regression-diagnostic-rows";
        const string forecastId = "table-regression-new-predictions";
        foreach (var id in new[] { pathId, fittedId, forecastId })
            CollectionAssert.AreEqual(Table(direct, id).Values.Cast<object>().ToArray(), Table(worker, id).Values.Cast<object>().ToArray());
        var path = Table(worker, pathId).Values;
        Assert.AreEqual(4, path.GetLength(0));
        Assert.AreEqual("Start", path[2, 1]);
        Assert.AreEqual("Add block", path[3, 1]);
        Assert.AreEqual("Z:A", path[3, 2]);
        Assert.AreEqual("Z + A + Z:A", path[3, 4]);
        Assert.AreEqual(48, path[3, 5]);
        Assert.AreEqual(5, path[3, 6]); // Four coefficients and the residual variance.
        Assert.AreEqual("Z + A + Z:A", path[3, 13]);
        Assert.AreEqual("V2 | V3 | \"V2\":\"V3\"", path[3, 14]);
        Assert.AreEqual(-7.8519684155, (double)path[3, 9], 1e-9);
        var fitted = Table(worker, fittedId).Values;
        int column = Enumerable.Range(0, fitted.GetLength(1)).Single(index => Equals(fitted[0, index], "Fitted response"));
        Assert.AreEqual(49, fitted.GetLength(0));
        Assert.AreEqual(325.0 / 3, (double)fitted[6, column], 1e-9);

        foreach (var (route, output) in new[] { ("Office direct", direct), ("Office worker", worker) })
        {
            var forecast = Table(output, forecastId);
            Assert.AreEqual(3, forecast.RowCount);
            Assert.AreEqual(4, forecast.ColumnCount);
            CollectionAssert.AreEqual(new[] { "Prediction worksheet", "Worksheet row", "Selected row", "Predicted response" },
                Enumerable.Range(0, forecast.ColumnCount).Select(index => (string)forecast.Values[0, index]).ToArray());
            double[] expected = [325.0 / 3, 350.0 / 3];
            for (int row = 1; row <= 2; row++)
            {
                Assert.AreEqual("Prediction", forecast.Values[row, 0]);
                Assert.AreEqual(40 + row, forecast.Values[row, 1]);
                Assert.AreEqual(1 + row, forecast.Values[row, 2]);
                Assert.IsInstanceOfType(forecast.Values[row, 3], typeof(double));
                double response = (double)forecast.Values[row, 3];
                Console.WriteLine(FormattableString.Invariant($"{route} worksheet row {forecast.Values[row, 1]} | predicted response {response:R}"));
                Assert.AreEqual(expected[row - 1], response, 1e-9);
            }
        }
    }

    [TestMethod]
    public async Task OfficeLongSelectionTextSurvivesLocalizedProjectionAndRetry()
    {
        string[] names = ["Y", .. Enumerable.Range(1, 8).Select(i => "X" + i + new string('a', 148))];
        var rows = new List<object?[]> { names };
        for (int i = 0; i < 16; i++)
        {
            int Sign(int j) => System.Numerics.BitOperations.PopCount((uint)(i & j)) % 2 == 0 ? 1 : -1;
            rows.Add([100 + Sign(15), .. Enumerable.Range(1, 8).Select(j => (object)Sign(j))]);
        }
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var selection = new StepwiseOptions(StepwiseDirection.Forward);
        var config = new SpreadsheetModelParseOptions();
        config.PrepareSelection(selection, new(false, true, false));
        var options = new LinearModelAnalysisOptions().WithSelection(selection);
        var fits = new List<int>();
        var document = BasicRegressionWorkerContract.Compute(
            BasicRegressionWorkerContract.Decode(BasicRegressionWorkerContract.Capture(source, config, options)), fits.Add);
        CollectionAssert.AreEqual(Enumerable.Range(1, 9).ToArray(), fits);
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        { Saved = PreferenceSnapshot.Defaults().ToData(), SavedForceEnglish = false }));
        using var slovak = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), preferences);
        await slovak.InitializeAsync();
        var localized = OutputPlanPresentation.LocalizeStepwise(document, slovak);
        var target = new SpreadsheetOutputTarget { WorksheetName = "Output", StartRow = 9, StartColumn = 5 };
        var limit = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetOutputCells = "90" }).Snapshot;
        Assert.ThrowsException<RegressionSelectionOutputLimitException>(() => OutputPlanPresentation.Prepare(localized, target, .05, limit));
        var allowed = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetOutputCells = "100000" }).Snapshot;
        var plan = OutputPlanPresentation.Prepare(localized, target, .05, allowed);
        Assert.AreEqual(9, fits.Count);
        var summary = plan.Tables.Single(table => table.ArtifactId == "table-regression-selection");
        var continuation = plan.Tables.Single(table => table.ArtifactId == RegressionSelectionReport.ContinuationId);
        Assert.AreEqual(9, summary.Bounds.StartRow);
        Assert.AreEqual(5, continuation.Bounds.StartColumn);
        Assert.IsTrue(continuation.Bounds.StartRow > summary.Bounds.EndRow);
        OfficeOutputValue Cell(OfficeOutputTable table, int row, int col) =>
            table.Cells.Single(cell => cell.Row == row && cell.Column == col).Value;
        Assert.AreEqual("Podrobnosti textu výberu", Cell(continuation, 0, 0).TextValue);
        Assert.IsTrue(plan.Tables.SelectMany(table => table.Cells).All(cell => cell.Value.TextValue is not { Length: > 32767 }));
        var original = Table(document, "table-regression-selection").Values;
        string Reconstruct(string label)
        {
            int row = Enumerable.Range(0, original.GetLength(0)).Single(index => Equals(original[index, 0], label));
            var parts = Enumerable.Range(2, continuation.RowCount - 2)
                .Where(index => Cell(continuation, index, 1).NumberValue == row + 1 && Cell(continuation, index, 2).NumberValue == 2)
                .OrderBy(index => Cell(continuation, index, 3).NumberValue).Select(index => Cell(continuation, index, 4).TextValue);
            return Cell(summary, row, 1).TextValue + string.Concat(parts);
        }
        var combinations = Enumerable.Range(1, 8).SelectMany(i => Enumerable.Range(i + 1, 8 - i).Select(j => $"{names[i]}:{names[j]}"))
            .Concat(Enumerable.Range(1, 8).SelectMany(i => Enumerable.Range(i + 1, 8 - i)
                .SelectMany(j => Enumerable.Range(j + 1, 8 - j).Select(k => $"{names[i]}:{names[j]}:{names[k]}"))));
        Assert.AreEqual(33989, Reconstruct("Generated candidates").Length);
        Assert.AreEqual(35213, Reconstruct("Upper terms").Length);
        Assert.AreEqual(string.Join(" + ", combinations), Reconstruct("Generated candidates"));
        Assert.AreEqual(string.Join(" + ", names.Skip(1).Concat(combinations)), Reconstruct("Upper terms"));
    }

    [TestMethod]
    public async Task EmptyAutomaticPoolRendersActionableLocalizedInstructions()
    {
        var source = SpecificationBuilderTests.Source(["Y", "A", "B"], [1, 0, 0], [2, 1, 0], [4, 0, 1]);
        var draft = new LinearModelOptionDraft(new());
        draft.Discover(source, SpreadsheetHeaderMode.Required, [new(0, "Y", 1), new(1, "A", 2), new(2, "B", 3)]);
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1, 2]);
        draft.Specification.AddTerm(new(SpecificationTermKind.Main, 1));
        draft.Specification.AddTerm(new(SpecificationTermKind.Main, 2));
        draft.Selection.Enabled = true;
        draft.Selection.Pairs = true;
        draft.Selection.SetPool("V2", false);
        draft.Selection.SetPool("V3", false);
        var manual = draft.Specification.Rhs(draft.Columns);
        foreach (var (locale, expected) in new[] {
            ("sk-SK", "Vyberte aspoň jednu premennú na generovanie členov."),
            ("en-US", "Select at least one predictor for term generation.")
        })
        {
            var storage = new OfficePreferenceTests.Storage { Saved = PreferenceSnapshot.Defaults().ToData(), SavedForceEnglish = false };
            await using var services = AnalysisComponentTests.Services()
                .AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser(locale))
                .AddSingleton<IOfficePreferenceStorage>(storage).BuildServiceProvider();
            await services.GetRequiredService<OfficeStrings>().InitializeAsync();
            await using var renderer = new HtmlRenderer(services, services.GetRequiredService<ILoggerFactory>());
            var html = await renderer.Dispatcher.InvokeAsync(async () =>
                (await renderer.RenderComponentAsync<BESHStat.OfficeAddin.Components.OptionEditors.StepwiseEditor>(
                    ParameterView.FromDictionary(new Dictionary<string, object?> { ["Draft"] = draft }))).ToHtmlString());
            StringAssert.Contains(WebUtility.HtmlDecode(html), $"<p role=\"alert\">{expected}</p>");
            var missing = new LinearModelOptionDraft(new());
            missing.Discover(source, SpreadsheetHeaderMode.Required, draft.Columns);
            missing.Specification.SetPredictors([1, 2]);
            missing.Selection.Enabled = true;
            missing.Selection.Pairs = true;
            Assert.AreEqual(RegressionGenerationIssue.AuthoredMainsRequired, ((RegressionGenerationException)missing.SelectionPreviewError!).Issue);
            var text = services.GetRequiredService<OfficeStrings>();
            Assert.AreEqual(locale.StartsWith("sk", StringComparison.Ordinal)
                ? "Pridajte hlavné efekty v zostavovači modelu alebo ich zadajte do vzorca."
                : "Add main effects in the model builder or enter them in the formula.",
                StepwiseOptionDraft.PreviewInstruction(missing.SelectionPreviewError!, text));
            var scopeLimit = GenerationFault(24);
            Assert.AreEqual(RegressionGenerationIssue.ScopeLimit, scopeLimit.Issue);
            CollectionAssert.AreEqual(new object[] { 2048 }, scopeLimit.Arguments.ToArray());
            string scope = 2048.ToString("N0", text.Culture);
            Assert.AreEqual(locale.StartsWith("sk", StringComparison.Ordinal)
                ? $"Rozsah výberu presahuje {scope} efektov. Zúžte výber prediktorov alebo znížte stupeň."
                : $"The selection scope exceeds {scope} effects. Narrow the predictor pool or reduce the degree.",
                StepwiseOptionDraft.PreviewInstruction(scopeLimit, text));
            var proposalLimit = GenerationFault(41);
            Assert.AreEqual(RegressionGenerationIssue.ProposalLimit, proposalLimit.Issue);
            CollectionAssert.AreEqual(new object[] { 11480m, 10000 }, proposalLimit.Arguments.ToArray());
            string proposals = 11480.ToString("N0", text.Culture), maximum = 10000.ToString("N0", text.Culture);
            Assert.AreEqual(locale.StartsWith("sk", StringComparison.Ordinal)
                ? $"Generovanie by navrhlo {proposals} členov. Zúžte výber prediktorov alebo znížte stupeň, aby ste neprekročili limit {maximum}."
                : $"Generation would propose {proposals} terms. Narrow the predictor pool or reduce the degree to stay within the limit of {maximum}.",
                StepwiseOptionDraft.PreviewInstruction(proposalLimit, text));
            draft.Selection.Powers = true;
            draft.Selection.Degree = 17;
            Assert.AreEqual(locale.StartsWith("sk", StringComparison.Ordinal)
                ? "Zvoľte najvyšší stupeň polynómu od 2 do 16."
                : "Choose a maximum polynomial degree from 2 to 16.",
                StepwiseOptionDraft.PreviewInstruction(draft.SelectionPreviewError!, text));
            draft.Selection.Degree = 2;
            draft.Selection.Powers = false;
        }
        Assert.IsFalse(draft.IsValid);
        Assert.AreEqual(RegressionGenerationIssue.EmptyPool, ((RegressionGenerationException)draft.SelectionPreviewError!).Issue);
        Assert.ThrowsException<RegressionGenerationException>(() => draft.ConfigureSelection(draft.Specification.ModelOptions(draft.Columns)));
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.LinearModel), draft, workbook, host);
        state.InputReference.Edit("'Input'!A1:C4");
        Assert.IsFalse(state.CanRun);
        await state.RunAsync();
        Assert.AreEqual("input.validation-failed", state.Code);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual(0, host.Inspections);
        draft.Selection.SetPool("V2", true);
        Assert.IsNull(draft.SelectionPreviewError);
        Assert.AreEqual(manual, draft.Specification.Rhs(draft.Columns));
    }

    private static RegressionGenerationException GenerationFault(int predictors)
    {
        var columns = Enumerable.Range(0, predictors + 1).Select(i => new SpecificationColumn(i, "X" + i, i + 1)).ToArray();
        var source = SpecificationBuilderTests.Source(columns.Select(column => (object?)column.Name).ToArray());
        var draft = new LinearModelOptionDraft(new());
        draft.Discover(source, SpreadsheetHeaderMode.Required, columns);
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors(Enumerable.Range(1, predictors));
        draft.Specification.ManualFormula = true;
        draft.Specification.FormulaText = string.Join(" + ", columns.Skip(1).Select(column => $"'{column.Name}'"));
        draft.Selection.Enabled = true;
        draft.Selection.Triples = true;
        return (RegressionGenerationException)draft.SelectionPreviewError!;
    }
    [TestMethod]
    public async Task AutomaticPairAndBlockRoundTripAndReportWithLocalizedLabels()
    {
        var rows = new List<object?[]> { new object?[] { "Y", "A", "B" } };
        for (var i = 0; i < 16; i++)
        {
            double a = 2 * (i & 1) - 1, b = 2 * ((i >> 1) & 1) - 1, c = 2 * ((i >> 2) & 1) - 1;
            rows.Add([100 + 5*a*b + 2*c, a, b]);
        }
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var draft = new LinearModelOptionDraft(new());
        draft.Discover(source, SpreadsheetHeaderMode.Required, [new(0, "Y", 1), new(1, "A", 2), new(2, "B", 3)]);
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1, 2]);
        draft.Selection.Enabled = true;
        draft.Selection.Pairs = true;
        Assert.IsNotNull(draft.SelectionPreviewError);
        draft.Specification.AddTerm(new(SpecificationTermKind.Main, 1));
        draft.Specification.AddTerm(new(SpecificationTermKind.Main, 2));
        var manual = draft.Specification.Rhs(draft.Columns);
        Assert.AreEqual(3, draft.SelectionTerms.Count);
        var id = draft.SelectionTerms.Last().Id;
        draft.Selection.SetForced(id, true);
        draft.Selection.SetPool("V3", false);
        Assert.AreEqual(2, draft.SelectionTerms.Count);
        Assert.IsFalse(draft.Selection.Forced(id));
        Assert.AreEqual(1, draft.Selection.RemovedChoices);
        draft.Selection.SetPool("V3", true);
        Assert.AreEqual(3, draft.SelectionTerms.Count);
        Assert.AreEqual(manual, draft.Specification.Rhs(draft.Columns));

        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var slovak = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), preferences);
        using var english = new OfficeStrings(new OfficePreferenceTests.Browser("en-US"), preferences);
        await slovak.InitializeAsync();
        await english.InitializeAsync();
        foreach (bool block in new[] { false, true })
        {
            draft.Selection.BlockEntry = block;
            draft.Selection.FitBudget = 4;
            draft.Selection.FullTrace = true;
            var config = draft.Specification.ModelOptions(draft.Columns);
            draft.ConfigureSelection(config);
            var opts = (LinearModelAnalysisOptions)draft.Snapshot();
            var parsed = LinearModelApplicationService.Prepare(source, config);
            Assert.IsTrue(parsed.Success);
            CollectionAssert.AreEqual(draft.SelectionTerms.Select(term => term.Id).ToArray(),
                parsed.Data.Model.SelectionEffects.Select(term => term.Key).ToArray());
            var direct = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel, parsed.Data, opts));
            var wire = BasicRegressionWorkerContract.Capture(source, config, opts);
            var request = BasicRegressionWorkerContract.Decode(wire);
            Assert.AreEqual(block, request.Selection!.BlockEntry);
            Assert.IsTrue(request.Selection!.Generation!.Pairs);
            var worker = BasicRegressionWorkerContract.Compute(request);
            const string pathId = "table-regression-selection-path";
            var path = Table(worker, pathId).Values.Cast<object>().ToArray();
            CollectionAssert.AreEqual(Table(direct, pathId).Values.Cast<object>().ToArray(), path);
            Assert.AreEqual(block, path.Contains("Add block"));
            Assert.AreEqual(block, path.Contains("A + B + A:B"));
            if (block) Assert.IsTrue(path.OfType<double>().Any(value => Math.Abs(value - 77.5867428405) < 1e-9));
            Assert.AreSame(worker, OutputPlanPresentation.LocalizeStepwise(worker, english));
            var localized = Table(OutputPlanPresentation.LocalizeStepwise(worker, slovak), pathId).Values.Cast<object>().ToArray();
            Assert.AreEqual(block, localized.Contains("Pridať blok"));
            if (block) Assert.IsTrue(localized.Contains("V2 | V3 | " + id));
            if (block)
            {
                var invalid = JsonNode.Parse(wire)!.AsObject();
                var spec = invalid.Single(item => item.Key.Equals("selection", StringComparison.OrdinalIgnoreCase)).Value!.AsObject();
                var generation = spec.Single(item => item.Key.Equals("generation", StringComparison.OrdinalIgnoreCase)).Value!.AsObject();
                var pairs = generation.Single(item => item.Key.Equals("pairs", StringComparison.OrdinalIgnoreCase)).Key;
                var triples = generation.Single(item => item.Key.Equals("triples", StringComparison.OrdinalIgnoreCase)).Key;
                generation[pairs] = false;
                generation[triples] = true;
                Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(invalid.ToJsonString()));
            }
        }
        draft.Selection.Direction = StepwiseDirection.Backward;
        Assert.IsFalse(draft.Selection.Snapshot()!.BlockEntry);
        draft.Selection.Enabled = false;
        Assert.IsFalse(draft.Selection.Pairs);
        Assert.AreEqual(2, draft.Selection.Degree);
        Assert.AreEqual(manual, draft.Specification.Rhs(draft.Columns));

        var manualConfig = draft.Specification.ModelOptions(draft.Columns);
        manualConfig.FormulaText = "'A' + 'B' + 'B':'A'";
        var manualSelection = new StepwiseOptions(StepwiseDirection.Forward, true);
        manualConfig.PrepareSelection(manualSelection, null);
        var manualFit = new LinearModelAnalysisOptions().WithSelection(manualSelection);
        var explicitWorker = BasicRegressionWorkerContract.Decode(BasicRegressionWorkerContract.Capture(source, manualConfig, manualFit));
        Assert.IsNull(explicitWorker.Selection!.Generation);
        var explicitPath = Table(BasicRegressionWorkerContract.Compute(explicitWorker), "table-regression-selection-path");
        CollectionAssert.Contains(explicitPath.Values.Cast<object>().ToArray(), "Add block");
    }

    [TestMethod]
    public void CountWorkersFitGeneratedPowersAndHoldInflationFormulaFixed()
    {
        var rows = new List<object?[]> { new object?[] { "Y", "X", "Z" } };
        int[] low = [0, 0, 0, 0, 1, 2, 3, 4, 5, 6, 7, 8];
        int[] high = [0, 0, 0, 0, 4, 6, 7, 8, 9, 10, 11, 13];
        for (int x = -1; x <= 1; x++)
            foreach (int z in new[] { -1, 1 })
                for (int replicate = 0; replicate < 2; replicate++)
                    foreach (int y in x == 0 ? low : high)
                        rows.Add([y, x, z]);
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var selection = new StepwiseOptions(StepwiseDirection.Forward, true);
        var generation = new RegressionGenerationOptions(false, false, true);
        var config = new SpreadsheetModelParseOptions { FormulaText = "'X'", PredictorColumnIndices = [1] };
        config.PrepareSelection(selection, generation);
        var nbOptions = new NegativeBinomial2AnalysisOptions().WithSelection(selection);
        var nb = BasicRegressionWorkerContract.Compute(
            BasicRegressionWorkerContract.Decode(BasicRegressionWorkerContract.Capture(source, config, nbOptions)));
        var nbPath = Table(nb, "table-regression-selection-path").Values.Cast<object>().ToArray();
        CollectionAssert.Contains(nbPath, "Add block");
        CollectionAssert.Contains(nbPath, "X + X^2");
        Assert.IsTrue(nbPath.OfType<double>().Any(value => Math.Abs(value - 762.8540207979913) < 1e-6));

        var zero = new SpreadsheetModelParseOptions { FormulaText = "'Z'", PredictorColumnIndices = [2] };
        var zipOptions = (ZeroInflatedPoissonAnalysisOptions)new ZeroInflatedPoissonAnalysisOptions().WithSelection(selection);
        var parsed = ZeroInflatedPoissonApplicationService.Prepare(source, config, zero);
        Assert.IsTrue(parsed.Success);
        var zip = BasicRegressionWorkerContract.Compute(
            BasicRegressionWorkerContract.Decode(BasicRegressionWorkerContract.CaptureZip(source, config, zero, zipOptions)));
        var direct = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.ZeroInflatedPoisson, parsed.Data, zipOptions));
        const string pathId = "table-regression-selection-path";
        var path = Table(zip, pathId).Values.Cast<object>().ToArray();
        CollectionAssert.AreEqual(Table(direct, pathId).Values.Cast<object>().ToArray(), path);
        CollectionAssert.Contains(path, "Add block");
        Assert.IsTrue(path.OfType<double>().Any(value => Math.Abs(value - 645.8385159395593) < 1e-6));
        CollectionAssert.Contains(Table(zip, "table-regression-selection").Values.Cast<object>().ToArray(), "1 + Z");
        Assert.IsFalse(path.Contains("Z"));
    }

    [TestMethod]
    public void BernoulliWorkerReportsTheJointLikelihoodRatioForTheGeneratedPair()
    {
        var rows = new List<object?[]> { new object?[] { "Y", "A", "B" } };
        foreach (int a in new[] { -1, 1 })
            foreach (int b in new[] { -1, 1 })
                for (int i = 0; i < 10; i++)
                    rows.Add([i < (a == b ? 8 : 2) ? 1 : 0, a, b]);
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var selection = new StepwiseOptions(StepwiseDirection.Forward, true, StepwiseCriterion.Threshold);
        var config = new SpreadsheetModelParseOptions { FormulaText = "'A' + 'B'" };
        config.PrepareSelection(selection, new(true, false, false));
        var fit = new BinomialGlmAnalysisOptions().WithSelection(selection);
        var result = BasicRegressionWorkerContract.Compute(
            BasicRegressionWorkerContract.Decode(BasicRegressionWorkerContract.Capture(source, config, fit)));
        var path = Table(result, "table-regression-selection-path").Values;
        var selected = path.GetLength(0) - 1;
        Assert.AreEqual("Add block", path[selected, 1]);
        Assert.AreEqual(3, path[selected, 7]);
        Assert.AreEqual(2 * (32 * Math.Log(.8) + 8 * Math.Log(.2) - 40 * Math.Log(.5)),
            (double)path[selected, 10], 1e-9);
    }

    [TestMethod]
    public void StepwisePreparedAndWorkerReportsRetainTypedPathAndRejectUnknownOptions()
    {
        var rows = Enumerable.Range(0, 16).Select(i =>
        {
            double a = (i & 1) == 0 ? -1 : 1, b = (i & 2) == 0 ? -1 : 1;
            double c = (i & 4) == 0 ? -1 : 1, d = (i & 8) == 0 ? -1 : 1;
            return new object[] { 100 + 15*a + 5*b + 2*c + 5*a*b, a, b, c, d };
        }).ToArray();
        var source = SpecificationBuilderTests.Source(new[] { new object?[] { "Y", "A", "B", "C", "D" } }.Concat(rows).ToArray());
        var config = new SpreadsheetModelParseOptions();
        config.SetSelectionScope(true);
        var options = new LinearModelAnalysisOptions().WithSelection(new StepwiseOptions(StepwiseDirection.Forward, fullTrace: true));
        var prepared = LinearModelApplicationService.Prepare(source, config);
        Assert.IsTrue(prepared.Success);
        var direct = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel, prepared.Data, options));
        var packet = BasicRegressionWorkerContract.Capture(source, config, options);
        var attempted = new List<int>();
        var worker = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(packet), attempted.Add);
        Assert.IsTrue(attempted.Count > 3);
        CollectionAssert.AreEqual(Enumerable.Range(1, attempted.Count).ToArray(), attempted.ToArray());
        string[] ids = ["table-regression-selection", "table-regression-selection-path", "table-regression-selection-trace"];
        foreach (var id in ids)
            CollectionAssert.AreEqual(Table(direct, id).Values.Cast<object>().ToArray(), Table(worker, id).Values.Cast<object>().ToArray());
        var cutoff = WorksheetOutputPrefix.Create(worker, new SpreadsheetOutputTarget
            { WorksheetName = "Output", StartRow = 1, StartColumn = 1 }, 4);
        Assert.IsTrue(cutoff.Retained < cutoff.Requested);
        Assert.IsTrue(cutoff.SourceDocument.Artifacts.OfType<OutputDiagnosticArtifact>().Any(warning =>
            warning.Code == "regression.selection.exploratory" && warning.Message == RegressionSelection.InferenceWarning));
        var path = Table(worker, ids[1]).Values.Cast<object>().ToArray();
        Assert.IsTrue(path.Contains("V2 | V3 | V4"));
        Assert.IsTrue(path.OfType<double>().Any(value => Math.Abs(value - (16 * (Math.Log(2 * Math.PI) + 1 + Math.Log(25)) + 10)) < 1e-8));
        var envelope = JsonNode.Parse(packet)!.AsObject();
        var selection = envelope.Single(item => item.Key.Equals("selection", StringComparison.OrdinalIgnoreCase)).Value!.AsObject();
        var maximumSteps = selection.Single(item => item.Key.Equals("maximumSteps", StringComparison.OrdinalIgnoreCase)).Key;
        selection[maximumSteps] = 0;
        Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(envelope.ToJsonString()));
        selection[maximumSteps] = 1000;
        selection["unexpected"] = true;
        Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(envelope.ToJsonString()));
        envelope.Remove(envelope.Single(item => item.Key.Equals("selection", StringComparison.OrdinalIgnoreCase)).Key);
        var ordinary = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(envelope.ToJsonString()));
        Assert.IsFalse(ordinary.Artifacts.Any(item => item.Id == ids[0]));
    }

    [TestMethod]
    public void SW5WorkerAndDirectUseDeletionPassBeforeAdding()
    {
        var rows = new List<object?[]> { new object?[] { "Y", "A", "B", "C", "D" } };
        for (var i = 0; i < 16; i++)
        {
            double a = 2 * (i & 1) - 1, b = 2 * ((i >> 1) & 1) - 1;
            double c = 2 * ((i >> 2) & 1) - 1, d = 2 * ((i >> 3) & 1) - 1;
            rows.Add([100 + 15*a + 5*b + 2*c + 5*a*b, a, b, c, d]);
        }
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var config = new SpreadsheetModelParseOptions();
        config.SetSelectionScope(true);
        var options = new LinearModelAnalysisOptions().WithSelection(new StepwiseOptions(StepwiseDirection.Both,
            StepwiseCriterion.Threshold, forced: ["V2", "V3"], start: ["V2", "V3", "V4"], fitBudget: 3, fullTrace: true));
        var parsed = LinearModelApplicationService.Prepare(source, config);
        Assert.IsTrue(parsed.Success);
        var direct = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel, parsed.Data, options));
        var progress = new List<int>();
        var worker = BasicRegressionWorkerContract.Compute(
            BasicRegressionWorkerContract.Decode(BasicRegressionWorkerContract.Capture(source, config, options)), progress.Add);
        CollectionAssert.AreEqual(new[] { 1, 2, 3 }, progress);
        var path = Table(worker, "table-regression-selection-path").Values.Cast<object>().ToArray();
        CollectionAssert.AreEqual(Table(direct, "table-regression-selection-path").Values.Cast<object>().ToArray(), path);
        Assert.IsTrue(path.Contains("V2 | V3"));
        Assert.IsTrue(path.OfType<double>().Any(value => Math.Abs(value - .191069649230084) < 1e-12));
        Assert.IsFalse(Table(worker, "table-regression-selection-trace").Values.Cast<object>().Contains("V2 | V3 | V4 | V5"));
    }

    [TestMethod]
    public void SW13SeparationCarriesStableReasonsThroughDirectAndWorkerOutputs()
    {
        var rows = new List<object?[]> { new object?[] { "Y", "Available" } };
        for (var i = 0; i < 16; i++) rows.Add(i < 8 ? [0, -1] : [1, 1]);
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var config = new SpreadsheetModelParseOptions();
        config.SetSelectionScope(true);
        var options = new BinomialGlmAnalysisOptions().WithSelection(new StepwiseOptions(StepwiseDirection.Forward));
        var prepared = BinomialGlmApplicationService.Prepare(source, config);
        Assert.IsTrue(prepared.Success);
        var direct = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.BinomialGlm, prepared.Data, options));
        var worker = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(
            BasicRegressionWorkerContract.Capture(source, config, options)));
        static (string, string, string)[] Details(OutputDocument document) => document.Artifacts
            .OfType<OutputDiagnosticArtifact>().Select(d => (d.Code, d.Message, d.FieldPath)).ToArray();
        CollectionAssert.AreEqual(Details(direct), Details(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(worker))));
        Assert.AreEqual("regression.selection.incomplete", Details(worker)[0].Item1);
        CollectionAssert.Contains(Details(worker),
            ("regression.selection.reason.binomial.separation", "Available", "options.selection.term.V2"));
        Assert.IsFalse(worker.Artifacts.OfType<OutputTableArtifact>().Any());
    }

    [TestMethod]
    public void SW7OrdinaryPoissonAdmitsExplicitOffsetOnlyDesign()
    {
        var counts = new[] { 1, 2, 2, 3, 4, 0, 1, 2, 2, 3, 4, 0 };
        var rows = new List<object?[]> { new object?[] { "Y", "X", "Offset" } };
        for (var i = 0; i < counts.Length; i++)
            rows.Add([counts[i], i < 6 ? -1 : 1, i % 2 == 0 ? -.15 : .15]);
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var ordinary = PoissonLogApplicationService.Prepare(source,
            new SpreadsheetModelParseOptions { PredictorColumnIndices = [] }, offsetColumn: 2);
        Assert.IsTrue(ordinary.Success, string.Join("; ", ordinary.Validation.Issues.Select(issue => issue.Message)));
        var fit = PoissonLogApplicationService.Run(ordinary.Data, new PoissonLogAnalysisOptions());
        var expected = Math.Log(counts.Sum() / (6 * (Math.Exp(-.15) + Math.Exp(.15))));
        Assert.AreEqual(1, fit.Coefficients.Count);
        Assert.AreEqual(expected, fit.Coefficients[0], 1e-10);
        var defaultPredictors = PoissonLogApplicationService.Prepare(source, new SpreadsheetModelParseOptions(), offsetColumn: 2);
        Assert.IsTrue(defaultPredictors.Success);
        Assert.AreEqual(2, PoissonLogApplicationService.Run(defaultPredictors.Data, new PoissonLogAnalysisOptions()).Coefficients.Count);
    }

    [TestMethod]
    public void SW10EnabledWorkerRefusesSquareNoInterceptStartBeforeProgress()
    {
        var source = SpecificationBuilderTests.Source(["Y", "A", "B", "C", "D"],
            [1, 2, 1, 1, 1], [2, 1, 2, 1, 1], [4, 1, 1, 2, 1], [8, 1, 1, 1, 2]);
        var config = new SpreadsheetModelParseOptions();
        config.IncludeIntercept = false;
        config.SetSelectionScope(true);
        var options = new NegativeBinomial2AnalysisOptions().WithSelection(new StepwiseOptions(StepwiseDirection.Backward, forced: ["V2"]));
        var packet = BasicRegressionWorkerContract.Capture(source, config, options);
        var progress = new List<int>();
        var report = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(packet), progress.Add);
        Assert.AreEqual("regression.dimensions", report.Artifacts.OfType<OutputDiagnosticArtifact>().Single().Code);
        Assert.AreEqual(0, progress.Count);
        Assert.IsFalse(report.Artifacts.Any(item => item.Id == "table-regression-selection"));
    }

    [DataTestMethod]
    [DataRow(StepwiseCriterion.Threshold, "Vstupná hranica 0,05, hranica vyradenia 0,1")]
    [DataRow(StepwiseCriterion.CustomPenalty, "Vlastné k = 2,5")]
    [DataRow(StepwiseCriterion.AdjustedRSquared, "Upravené R²")]
    public async Task SW11SlovakLocalizesReportFieldsWithoutRewritingLabels(StepwiseCriterion criterion, string criterionText)
    {
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var slovak = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), preferences);
        using var english = new OfficeStrings(new OfficePreferenceTests.Browser("en-US"), preferences);
        await slovak.InitializeAsync();
        await english.InitializeAsync();

        var rows = new List<object?[]> { new object?[] { "Y", "Available", "B", "C" } };
        for (var i = 0; i < 16; i++)
        {
            double a = 2 * (i & 1) - 1, b = 2 * ((i >> 1) & 1) - 1;
            double c = 2 * ((i >> 2) & 1) - 1, d = 2 * ((i >> 3) & 1) - 1;
            rows.Add([100 + 15*a + 3*b + 2*c + d, a, b, c]);
        }
        var config = new SpreadsheetModelParseOptions();
        config.FormulaText = "A + B + C + A:B";
        config.SetSelectionScope(true);
        var options = new LinearModelAnalysisOptions().WithSelection(new StepwiseOptions(StepwiseDirection.Both,
            criterion, forced: ["V2"], start: ["V2"], penalty: 2.5, fullTrace: true));
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var output = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(
            BasicRegressionWorkerContract.Capture(source, config, options)));
        const string failure = "Stepwise comparison incomplete (FitBudget). Available - fit detail.";
        AnalysisFault[] details =
        [
            new("regression.selection.stop.FitBudget", "3", "options.selection"),
            new("regression.selection.reason.binomial.separation", "Available", "options.selection.term.V2"),
            new("regression.selection.reason.zip.boundary", "Start", "options.selection.start"),
            new("regression.selection.reason.binomial.quasi-separation", "Start", "options.selection.term.V3"),
            new("regression.selection.reason.regression.dimensions", "B", "options.selection.term.V4"),
            new("regression.selection.reason.comparison.unavailable", "C", "options.selection.term.V5")
        ];
        Assert.AreEqual(failure, OutputPlanPresentation.LocalizeStepwiseFailure(failure, details, english));
        var localizedFailure = OutputPlanPresentation.LocalizeStepwiseFailure(failure, details, slovak);
        StringAssert.StartsWith(localizedFailure, slovak["StepwiseReportFitBudget"]);
        StringAssert.Contains(localizedFailure, slovak.Format("StepwiseFailureLimit", 3));
        StringAssert.Contains(localizedFailure, "Available · " + slovak["StepwiseFailure.binomial.separation"]);
        StringAssert.Contains(localizedFailure, slovak["StepwiseReportStart"] + " · " + slovak["StepwiseFailure.zip.boundary"]);
        StringAssert.Contains(localizedFailure, "Start · " + slovak["StepwiseFailure.binomial.quasi-separation"]);
        StringAssert.Contains(localizedFailure, slovak["StepwiseFailure.regression.dimensions"]);
        StringAssert.Contains(localizedFailure, slovak["StepwiseFailure.comparison.unavailable"]);
        Assert.IsFalse(localizedFailure.Contains("fit detail", StringComparison.Ordinal));
        Assert.AreEqual(slovak["StepwiseReportFitBudget"],
            OutputPlanPresentation.LocalizeStepwiseFailure(failure, [], slovak));

        var baseline = PortableOutputCodec.WriteDocument(output);
        var localized = OutputPlanPresentation.LocalizeStepwise(output, slovak);
        Assert.AreSame(output, OutputPlanPresentation.LocalizeStepwise(output, english));
        Assert.AreEqual(baseline, PortableOutputCodec.WriteDocument(output));
        var summary = Table(localized, "table-regression-selection").Values.Cast<object>().ToArray();
        CollectionAssert.Contains(summary, criterionText);
        var trace = Table(localized, "table-regression-selection-trace").Values.Cast<object>().ToArray();
        Assert.IsTrue(trace.Any(value => value is string reason && reason.StartsWith("Vyžaduje členy ", StringComparison.Ordinal)));
        CollectionAssert.Contains(trace, "Available");
        var path = Table(localized, "table-regression-selection-path").Values.Cast<object>().ToArray();
        Assert.IsTrue(path.Any(value => value is int));
        var cutoff = WorksheetOutputPrefix.Create(localized, new SpreadsheetOutputTarget
            { WorksheetName = "Output", StartRow = 1, StartColumn = 1 }, 4);
        Assert.IsTrue(cutoff.Retained < cutoff.Requested);
        Assert.IsTrue(cutoff.SourceDocument.Artifacts.OfType<OutputDiagnosticArtifact>().Any(warning =>
            warning.Message.Contains("p-hodnoty a intervaly nezohľadňujú výber", StringComparison.Ordinal)));
    }

    [DataTestMethod]
    [DataRow("linear")]
    [DataRow("poisson")]
    [DataRow("multinomial")]
    [DataRow("multinomial-offset")]
    [DataRow("ordinal")]
    [DataRow("ordinal-offset")]
    [DataRow("gee-independence")]
    [DataRow("gee-exchangeable")]
    [DataRow("gee-ar")]
    [DataRow("gee-toeplitz")]
    [DataRow("gee-unstructured")]
    public void CompiledShapesPreserveFittedRowsAndPlotPointBindings(string kind)
    {
        var (id, source, model, options, weight, offset) = Fixture(kind);
        var includesOffset = kind.StartsWith("gee") || kind == "poisson" || kind.EndsWith("-offset");
        var prediction = SpecificationBuilderTests.Source(includesOffset ? ["X", "Offset"] : ["X"],
            includesOffset ? [.2d,-.4d] : [.2d], includesOffset ? [1.3d,.6d] : [1.3d]);
        prediction.StartRow = 40;
        prediction.WorksheetName = "Prediction";
        prediction.WorksheetId = "sheet-2";
        prediction.Address = prediction.ColumnCount == 2 ? "B40:C42" : "B40:B42";
        var task = options.WithDiagnostics(new(true,true)).WithPrediction(new(prediction));
        var prepared = Prepare(id, source, model, task, weight, offset);
        var native = SharedAnalysisApplicationService.RunDocument(id, prepared, task);
        Assert.AreEqual(0, native.Faults.Count, string.Join("; ", native.Faults.Select(fault => fault.Message)));
        var preparedOutput = OutputDocument.FromPreparedAnalysis(native);
        var encoded = PortableOutputCodec.WriteDocument(preparedOutput);
        var roundTrip = PortableOutputCodec.ReadDocument(encoded);
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(roundTrip));
        var rows = Table(roundTrip, "table-regression-diagnostic-rows");
        var originalRows = Enumerable.Range(4, source.RowCount - 1).Where(row => row != 9).ToArray();
        CollectionAssert.AreEqual(originalRows, Enumerable.Range(1, rows.RowCount - 1).Select(i => (int)rows.Values[i,0]).ToArray());
        var predictionTable = Table(roundTrip, "table-regression-new-predictions");
        CollectionAssert.AreEqual(new[] {41,42}, Enumerable.Range(1,2).Select(i => (int)predictionTable.Values[i,1]).ToArray());
        var charts = roundTrip.Artifacts.OfType<OutputPlotArtifact>().ToArray();
        Assert.IsTrue(charts.Length is >= 1 and <= 3);
        Assert.IsTrue(charts.All(chart => chart.Data.Available), string.Join("; ", charts.Select(a => a.Data.Diagnostic)));
        var originalPoint = charts[0].Data.Sources[0];
        Assert.AreEqual(4, originalPoint.WorksheetRow);
        VerifyMalformedPointIsRefused(roundTrip, charts[0]);

        var direct = RangeOptions(kind, task);
        var range = SharedAnalysisApplicationService.RunDocument(id, source, direct);
        Assert.AreEqual(0, range.Faults.Count);
        var rangeDocument = OutputDocument.FromPreparedAnalysis(range);
        // The default Poisson range route treats all nonresponse columns as predictors.
        // Its independently specified prepared route additionally binds weight and offset.
        if (kind != "poisson") AssertDiagnosticParity(roundTrip, rangeDocument);
        else Assert.IsNotNull(Table(rangeDocument, "table-regression-diagnostic-rows"));
        var packet = task switch {
            GeeAnalysisOptions gee => GeeWorkerContract.Capture(source, model, gee),
            CategoricalLogitOptions logit => CategoricalLogitWorkerContract.Capture(source, model, logit),
            _ => BasicRegressionWorkerContract.Capture(source, model, task, weight, offset)
        };
        var worker = task switch {
            GeeAnalysisOptions => GeeWorkerContract.Compute(GeeWorkerContract.Decode(packet)),
            CategoricalLogitOptions => LogitWorker(packet),
            _ => BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(packet))
        };
        AssertDiagnosticParity(roundTrip, worker);
        var target = new SpreadsheetOutputTarget { Destination = SpreadsheetOutputDestination.CurrentWorksheet,
            WorksheetName = source.WorksheetName, StartRow = 2, StartColumn = 12 };
        var plan = OutputPlanPresentation.Prepare(roundTrip, target, .05, PreferenceSnapshot.Defaults(), false);
        var plots = BlockedWorksheetPlots.PlacePreviews(charts.Select(AgreementWorksheetPlots.Preview).OfType<BlockedPlotPreview>().ToArray(), plan, 3);
        Assert.AreEqual(charts.Length, plots.Count);
        Assert.IsTrue(plots.All(plot => plot.Svg.Contains("<desc>") && !plot.Svg.Contains("NaN")));
        var intent = new WriteIntent("regression-document", "regression-plan", target,
            plan.Tables.Select(t => new WriteRegion(t.ArtifactId,t.Bounds)).Concat(plots.Select(p => new WriteRegion(p.ArtifactId,p.Bounds))),
            guards: plots.Select(p => p.Bounds), workbookIdentity: "replace-with-pin", worksheetIdentity: "sheet-1");
        var directPacket = direct switch {
            GeeAnalysisOptions gee => GeeWorkerContract.Capture(source,null,gee),
            CategoricalLogitOptions logit => CategoricalLogitWorkerContract.Capture(source,null,logit),
            _ => BasicRegressionWorkerContract.Capture(source,null,direct)
        };
        Capture(kind, new { id, source, prediction, document = encoded, rangeDocument = PortableOutputCodec.WriteDocument(rangeDocument),
            sourceOrder = originalRows, plan, intent, plots, packet, directPacket });
    }

    [TestMethod]
    public void HelpControlAndPerfectFitKeepUnavailableInfluenceSeparateFromZeroResiduals()
    {
        var source = SpecificationBuilderTests.Source(["Y","X"],[1,0],[4,1],[4,2],[7,3]);
        var prediction = new RegressionPredictionRequest(SpecificationBuilderTests.Source(["X"],[4],[5]));
        var options = new LinearModelAnalysisOptions().WithDiagnostics(new(true,true)).WithPrediction(prediction);
        var completed = SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel,source,options);
        Assert.AreEqual(0,completed.Faults.Count);
        var output = OutputDocument.FromPreparedAnalysis(completed);
        var table = Table(output,"table-regression-diagnostic-rows");
        var newRows = Table(output,"table-regression-new-predictions");
        Assert.AreEqual(8.5,(double)newRows.Values[1,3],1e-14);
        Assert.AreEqual(10.3,(double)newRows.Values[2,3],1e-14);
        Assert.AreEqual(.7,(double)table.Values[1,6],1e-14);
        Assert.AreEqual(.3,(double)table.Values[2,6],1e-14);
        Assert.AreEqual(-.3,(double)table.Values[1,5],1e-14);
        Capture("help-control",new { document = PortableOutputCodec.WriteDocument(output) });
        var perfect = SpecificationBuilderTests.Source(["Y","X"],[2,0],[4,1],[6,2],[8,3]);
        var exact = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel,perfect,options));
        var exactRows = Table(exact,"table-regression-diagnostic-rows");
        Assert.AreEqual(0.0, (double)exactRows.Values[1,5],1e-14);
        Assert.IsNull(exactRows.Values[1,7]);
        Assert.IsFalse(exact.Artifacts.OfType<OutputPlotArtifact>().Single(artifact=>artifact.ReferenceKey=="regression-influence").Data.Available);
        Assert.IsTrue(exact.Artifacts.OfType<OutputPlotArtifact>().Single(artifact=>artifact.ReferenceKey=="regression-residual-fitted").Data.Available);
    }

    [TestMethod]
    public void FrozenFactorDictionaryAdmitsAbsentTrainingLevelsAndRejectsTypedUnknownsBeforeFitting()
    {
        var source = SpecificationBuilderTests.Source(["Y","X","Factor"],
            [6,0,"=untouched"],[8,1,"=untouched"],[10,2,"=untouched"], [7,0,"1"],[10,1,"1"],[12,2,"1"],
            [1,0,1d],[4,1,1d],[6,2,1d]);
        var model = new SpreadsheetModelParseOptions { ResponseColumnIndex=0, PredictorColumnIndices=[1,2],
            CategoricalColumnIndices=[2], IncludeIntercept=true, FormulaText="'X' + factor('Factor')" };
        var admitted = LinearModelApplicationService.Prepare(source, model);
        Assert.IsTrue(admitted.Success,string.Join("; ", admitted.Validation.Issues.Select(issue => issue.Message)));
        var forecast = SpecificationBuilderTests.Source(["Factor","X"],["1",1],["=untouched", 2]);
        var accepted = new RegressionPredictionRequest(forecast);
        var protectedSnapshot = accepted.CopySource();
        forecast.Rows[1][0].TextValue = "stale";
        Assert.IsFalse(admitted.Data.Model.ValidatePrediction(accepted).HasErrors);
        var native = SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel, admitted.Data, new LinearModelAnalysisOptions().WithPrediction(accepted));
        Assert.AreEqual(0,native.Faults.Count);
        Assert.AreEqual(3,Table(OutputDocument.FromPreparedAnalysis(native),"table-regression-new-predictions").RowCount);
        Assert.AreEqual("1",protectedSnapshot.Rows[1][0].TextValue);
        var previous = CoreServices.Logger;
        var count = new FitCount();
        CoreServices.Logger = count;
        try
        {
            var refused = SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel, admitted.Data,
                new LinearModelAnalysisOptions().WithPrediction(new(forecast)));
            Assert.AreEqual("regression.prediction.level",refused.Faults.Single().Code);
            Assert.AreEqual(0,count.Fits);
            var positive = SharedAnalysisApplicationService.RunDocument(AnalysisIds.LinearModel, admitted.Data,
                new LinearModelAnalysisOptions().WithPrediction(accepted));
            Assert.AreEqual(0,positive.Faults.Count);
            Assert.AreEqual(1,count.Fits);
        }
        finally { CoreServices.Logger = previous; }
    }

    [TestMethod]
    public void LinearModelReceiptReprojectsWithoutRefittingEitherEquation()
    {
        var source = SpecificationBuilderTests.Source(["Y", "X"], [5, 1], [8, 2], [7, 3], [10, 4], [14, 5],
            [10, 6], [18, 7], [14, 8], [24, 9], [16, 10]);
        var model = new SpreadsheetModelParseOptions { Header = SpreadsheetHeaderMode.Required,
            ResponseColumnIndex = 0, PredictorColumnIndices = [1], IncludeIntercept = true };
        var weighting = new LinearModelWeightOptions(BESHStatNG.Core.regression.LinearModelWeightMethod.AbsoluteResidualSd,
            predictors: [1], includeAuxiliaryIntercept: false);
        var options = (LinearModelAnalysisOptions)new LinearModelAnalysisOptions(.05, LinearModelSumOfSquares.TypeIII, false, false, weighting,
            BESHStatNG.Core.regression.LinearModelCovariance.HC3, false).WithDiagnostics(new(false, true));
        var request = BasicRegressionWorkerContract.Decode(
            BasicRegressionWorkerContract.PrepareRequest(source, model, options, retainObservationWeights: true).EncodeStandalone());
        var prepared = LinearModelApplicationService.Prepare(source, model, -1, weighting);
        Assert.IsTrue(prepared.Success);
        var previous = CoreServices.Logger;
        var count = new FitCount();
        CoreServices.Logger = count;
        try
        {
            var raw = BasicRegressionWorkerContract.Compute(request);
            var (report, observations) = LinearModelObservationReceipt.Read(raw, prepared.Data, options);
            Assert.IsFalse(report.Artifacts.Any(a => a.Id == LinearModelObservationReceipt.Id || a.Id == LinearModelObservationWeights.TableId));
            Assert.IsNotNull(observations);
            for (int i = 0; i < 2; i++)
            {
                var table = observations.ToTable();
                Assert.AreEqual(11, table.RowCount);
                Assert.AreEqual(6.452579827864, (double)table.Model.Values[1, 6], 1e-10);
            }
            Assert.AreEqual(1, count.Fits);
            CollectionAssert.AreEqual(new[] { "Initial mean model", "Estimated SD from absolute residuals auxiliary equation" }, count.WeightStages);
            Capture("linear-weighted-portable", PortableOutputCodec.WriteDocument(new OutputDocument(report.Artifacts.Append(observations.ToTable()))));
        }
        finally { CoreServices.Logger = previous; }
    }

    private static void VerifyMalformedPointIsRefused(OutputDocument document, OutputPlotArtifact chart)
    {
        using var wire = JsonDocument.Parse(PortableOutputCodec.WriteDocument(document));
        var malicious = System.Text.Json.Nodes.JsonNode.Parse(wire.RootElement.GetRawText())!.AsObject();
        var plots = malicious["artifacts"]!.AsArray().Where(a => (string?)a!["kind"] == "plot");
        var point = plots.First()!["reference"]!["data"]!["sources"]![0]!;
        point["worksheetRow"] = chart.Data.Sources[0].WorksheetRow + 100;
        Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(malicious.ToJsonString()));
    }

    private static void AssertDiagnosticParity(OutputDocument expected, OutputDocument actual)
    {
        static OutputDocument Projection(OutputDocument doc) => new(doc.Artifacts.Where(item =>
            item is OutputPlotArtifact || item.Id.StartsWith("table-regression-",StringComparison.Ordinal)));
        Assert.AreEqual(PortableOutputCodec.WriteDocument(Projection(expected)), PortableOutputCodec.WriteDocument(Projection(actual)));
    }

    private static OutputDocument LogitWorker(string wire)
    {
        var packet = CategoricalLogitWorkerContract.Decode(wire);
        return CategoricalLogitWorkerContract.Compute(packet.Request, packet.Options);
    }

    private static SpreadsheetAnalysisInput Prepare(string id, SpreadsheetRangeData source, SpreadsheetModelParseOptions model,
        RegressionSpreadsheetAnalysisOptions options, int weight, int offset)
    {
        return options switch
        {
            GeeAnalysisOptions gee => Required(GeeApplicationService.Prepare(source, model, gee)),
            CategoricalLogitOptions logit => Required(CategoricalLogitApplicationService.Prepare(source, model, logit)),
            PoissonLogAnalysisOptions => Required(PoissonLogApplicationService.Prepare(source,model,weight,offset)),
            _ => Required(LinearModelApplicationService.Prepare(source,model,weight))
        };
        static T Required<T>(SpreadsheetTypedParseResult<T> result) where T : SpreadsheetAnalysisInput
        {
            Assert.IsTrue(result.Success, string.Join("; ", result.Validation.Issues.Select(issue => issue.Message)));
            return result.Data;
        }
    }

    private static (string Id, SpreadsheetRangeData Source, SpreadsheetModelParseOptions Model, RegressionSpreadsheetAnalysisOptions Options, int Weight, int Offset)
        Fixture(string kind)
    {
        var ordinal = kind.StartsWith("ordinal");
        var categorical = ordinal || kind.StartsWith("multinomial");
        var categoricalOffset = categorical && kind.EndsWith("-offset");
        var gee = kind.StartsWith("gee");
        var poisson = kind == "poisson";
        var rows = new List<object?[]> { gee ? ["Y","X","Cluster","Visit","Weight","Offset"] : poisson ? ["Y","X","Weight","Offset"] :
            categoricalOffset ? ["Y","X","Offset"] : ["Y","X"] };
        for (var i = 0; i < (gee ? 43 : 54); i++)
        {
            var cluster = i % 11;
            var visit = i / 11;
            var x = ((i * 13 + 19) % 31 - 15) / 7.0;
            var noise = ((i * 17 + 3) % 23 - 11) / 12.0;
            object y = categorical ? new[] {"zeta","alpha","middle"}[
                x * .26 + noise < -.35 ? 0 : x * .26 + noise > .38 ? 2 : 1]
                : poisson ? (i * 17 + i / 3) % 8 : 2 + 1.4*x + noise;
            var predictor = i == 5 ? null : (object)x;
            rows.Add(gee ? [y,predictor,"c" + cluster,new[]{2,5,11,28}[visit],1+cluster%3, .15*(visit-1)]
                : poisson ? [y,predictor,1+i%3,.12*(i%4-2)] : categoricalOffset ? [y,predictor,.19*(i%5-2)] : [y,predictor]);
        }
        RegressionSpreadsheetAnalysisOptions options = kind switch {
            "linear" => new LinearModelAnalysisOptions(),
            "poisson" => new PoissonLogAnalysisOptions(residuals:true),
            "multinomial" or "multinomial-offset" => new MultinomialLogitOptions(baselineKey:"T:5:alpha",offsetColumn:categoricalOffset?2:-1),
            "ordinal" or "ordinal-offset" => new OrdinalLogitOptions(["T:4:zeta","T:5:alpha","T:6:middle"], reverseOrder:true,offsetColumn:categoricalOffset?2:-1),
            _ => new GeeAnalysisOptions(family:RegressionFamily.Gaussian,link:RegressionLink.Identity,
                epsilon:1e-8,
                correlation:kind switch {
                    "gee-exchangeable"=>GeeWorkingCorrelation.Exchangeable, "gee-ar"=>GeeWorkingCorrelation.Autoregressive,
                    "gee-toeplitz"=>GeeWorkingCorrelation.Toeplitz, "gee-unstructured"=>GeeWorkingCorrelation.Unstructured,
                    _=>GeeWorkingCorrelation.Independence
                }, clusterColumn:2,visitColumn:3,weightColumn:4,offsetColumn:5)
        };
        var id = kind switch { "linear" => AnalysisIds.LinearModel, "poisson" => AnalysisIds.PoissonLog,
            "multinomial" or "multinomial-offset" => AnalysisIds.MultinomialLogit,
            "ordinal" or "ordinal-offset" => AnalysisIds.OrdinalLogit, _=>AnalysisIds.Gee };
        return (id, SpecificationBuilderTests.Source(rows.ToArray()), new() {
            ResponseColumnIndex=0, PredictorColumnIndices=[1], IncludeIntercept=!ordinal,
            Missing=SpreadsheetIncompleteObservationPolicy.Skip
        },options,poisson?2:-1,poisson?3:-1);
    }

    private static RegressionSpreadsheetAnalysisOptions RangeOptions(string kind, RegressionSpreadsheetAnalysisOptions task) =>
        kind == "poisson" ? task.WithPrediction(null) : task;

    private static BESHStatNG.Core.ResultTableOutputModel Table(OutputDocument document, string id) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(item => item.Id == id).Model;

    private static void Capture(string name, object value)
    {
        var folder = Environment.GetEnvironmentVariable("BESHSTAT_REGRESSION_DIAGNOSTICS_CAPTURES");
        if (folder is null) return;
        Directory.CreateDirectory(folder);
        File.WriteAllText(Path.Combine(folder,name+".json"),JsonSerializer.Serialize(value,
            new JsonSerializerOptions { IncludeFields=true, PropertyNamingPolicy=JsonNamingPolicy.CamelCase }));
    }

    private sealed class FitCount : IAppLogger
    {
        public int Fits { get; private set; }
        public List<string> WeightStages { get; } = [];
        public void Debug(string message)
        {
            const string prefix = "LinearModel.PrepareWeights: ";
            if (message.StartsWith("LinearModel.Fit start.", StringComparison.Ordinal)) Fits++;
            else if (message.StartsWith(prefix, StringComparison.Ordinal)) WeightStages.Add(message[prefix.Length..]);
        }
        public void Info(string message) { }
        public void Warn(string message) { }
        public void Error(string message) { }
        public void Error(Exception ex, string? message = null) { }
        public void Trace(string message) { }
        public void WriteError(string message) { }
        public void WriteError(Exception ex, string message) { }
        public void Dispose() { }
    }
}
