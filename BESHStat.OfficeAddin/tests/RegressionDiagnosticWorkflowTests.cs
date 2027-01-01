using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class RegressionDiagnosticWorkflowTests
{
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
