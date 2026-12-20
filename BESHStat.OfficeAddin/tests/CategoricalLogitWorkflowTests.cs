using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class CategoricalLogitWorkflowTests
{
    [TestMethod]
    public void CountBasedMultinomialContrastsAndCovariance()
    {
        var source = Counts([12,18,30]);
        var options = new MultinomialLogitOptions(covariance: true, residuals: true);
        var range = SharedAnalysisApplicationService.RunDocument(AnalysisIds.MultinomialLogit, source, options);
        CategoricalLogitResult? result = null;
        Assert.IsTrue(range.TryGetDetail(ref result), Faults(range));
        Assert.IsTrue(result!.Converged, result.WriteBlockReason);
        Assert.IsNull(result.WriteBlockReason);
        Assert.AreEqual("Number: 3", result.Input.Baseline!.Label);
        var estimates = ParameterRows(result);
        Assert.AreEqual(Math.Log(12d / 30), (double)estimates[0][1]!, 1e-8);
        Assert.AreEqual(Math.Log(18d / 30), (double)estimates[1][1]!, 1e-8);
        var covariance = Covariance(result);
        Assert.AreEqual(1d / 12 + 1d / 30, covariance[0][0], 1e-8);
        Assert.AreEqual(1d / 18 + 1d / 30, covariance[1][1], 1e-8);
        Assert.AreEqual(1d / 30, covariance[0][1], 1e-8);
        Assert.AreEqual(covariance[0][1], covariance[1][0], 1e-12);
        Assert.AreEqual(12 * Math.Log(.2) + 18 * Math.Log(.3) + 30 * Math.Log(.5), FitValue(result, "Final Log Likelihood"), 1e-8);
        var baseline = CheckRoundTrip(AnalysisIds.MultinomialLogit, source, null, options, range);
        Capture("multinomial-counts", result, baseline);
        CaptureWorkerInputs("multinomial", source, new() { PredictorColumnIndices = [] }, options);
    }

    [TestMethod]
    public void CountBasedOrdinalCutpointsAndOrientation()
    {
        var source = Counts([8,12,16,4]);
        foreach (bool reverse in new[] { false, true })
        {
            var options = new OrdinalLogitOptions(reverseOrder: reverse, covariance: true, residuals: true);
            var input = new SpreadsheetModelParseOptions { IncludeIntercept = false, PredictorColumnIndices = [] };
            var result = Fit(source, input, options, out var document);
            Assert.AreEqual(0, result.Input.Model.DesignColumnCount);
            var expected = new[] {Math.Log(.2 / .8), 0d, Math.Log(.9 / .1)};
            if (reverse) expected = expected.Reverse().Select(x => -x).ToArray();
            var estimates = ParameterRows(result);
            for (int i = 0; i < estimates.Length; i++)
            {
                Assert.AreEqual(expected[i], (double)estimates[i][1]!, 5e-7);
                StringAssert.Contains((string)estimates[i][0]!, reverse ? "≥" : "≤");
            }
            Assert.AreEqual(8 * Math.Log(.2) + 12 * Math.Log(.3) + 16 * Math.Log(.4) + 4 * Math.Log(.1),
                FitValue(result, "Final Log Likelihood"), 1e-8);
            var covariance = Covariance(result);
            var cdf = reverse ? new[] {.1,.5,.8} : new[] {.2,.5,.9};
            for (int i = 0; i < 3; i++)
            for (int j = 0; j < 3; j++)
                Assert.AreEqual((Math.Min(cdf[i],cdf[j])-cdf[i]*cdf[j])/(40*cdf[i]*(1-cdf[i])*cdf[j]*(1-cdf[j])), covariance[i][j], 5e-7);
            CheckRoundTrip(AnalysisIds.OrdinalLogit, source, input, options, document);
            Capture($"ordinal-counts-{reverse}", result, OutputDocument.FromPreparedAnalysis(document));
            if (!reverse) CaptureWorkerInputs("ordinal", source, input, options);
        }
    }

    [DataTestMethod]
    [DataRow(CategoricalLogitKind.Multinomial, false)]
    [DataRow(CategoricalLogitKind.Multinomial, true)]
    [DataRow(CategoricalLogitKind.Ordinal, false)]
    [DataRow(CategoricalLogitKind.Ordinal, true)]
    public void FactorModelsKeepAllParametersAndPhysicalRows(CategoricalLogitKind kind, bool alternate)
    {
        var ordinal = kind == CategoricalLogitKind.Ordinal;
        var source = FactorFixture(ordinal);
        var order = new[] { "low", "middle", "upper", "high" }.Select(Key).ToArray();
        CategoricalLogitOptions options = ordinal
            ? new OrdinalLogitOptions(order, alternate, alpha: .08, covariance: true, residuals: true, offsetColumn: -1, weightColumn: 4)
            : new MultinomialLogitOptions(baselineKey: Key(alternate ? "middle" : "high"), alpha: .08, covariance: true, residuals: true, weightColumn: 4);
        var input = new SpreadsheetModelParseOptions { PredictorColumnIndices = [1,2], CategoricalColumnIndices = [2],
            IncludeIntercept = !ordinal, FormulaText = "'Dose' + factor('Group', ref=7)", Missing = SpreadsheetIncompleteObservationPolicy.Skip };
        var result = Fit(source, input, options, out var document);
        Assert.AreEqual(4, result.Input.Levels.Count);
        Assert.AreEqual(1, result.Input.Omissions.Count);
        Assert.AreEqual(ordinal ? 6 : 12, ParameterRows(result).Length);
        if (ordinal) CollectionAssert.AreEqual(alternate ? order.Reverse().ToArray() : order,
            result.Input.Levels.Select(level => level.Value.Key).ToArray());
        else Assert.AreEqual(Key(alternate ? "middle" : "high"), result.Input.Baseline!.Value.Key);
        var rows = Table(result, "rows");
        CollectionAssert.AreEqual(result.Input.Model.SourceRows.Select(row => row.WorksheetRow).ToArray(),
            Enumerable.Range(rows.HeaderTopRows, rows.RowCount - rows.HeaderTopRows).Select(i => (int)rows.Values[i, 0]).ToArray());
        var output = CheckRoundTrip(ordinal ? AnalysisIds.OrdinalLogit : AnalysisIds.MultinomialLogit, source, input, options, document);
        Capture($"{kind}-factors-{alternate}", result, output);
    }

    [TestMethod]
    public void TypedAdmissionFaultsPrecedeFitting()
    {
        var options = new MultinomialLogitOptions(baselineKey: Key("lost"));
        var telemetry = new FitLog();
        var previous = CoreServices.Logger;
        CoreServices.Logger = telemetry;
        try
        {
            var source = Counts([12,18,30]);
            var missing = SharedAnalysisApplicationService.RunDocument(AnalysisIds.MultinomialLogit, source, options);
            Assert.AreEqual("categorical-logit.baseline-stale", missing.Faults.Single().Code);
            var one = SharedAnalysisApplicationService.RunDocument(AnalysisIds.MultinomialLogit, Counts([12]), new MultinomialLogitOptions());
            Assert.AreEqual("categorical-logit.level-count", one.Faults.Single().Code);
            var badReference = SharedAnalysisApplicationService.RunDocument(AnalysisIds.MultinomialLogit, source, new MultinomialLogitOptions((ReferenceCategory)999));
            Assert.AreEqual("categorical-logit.baseline", badReference.Faults.Single().Code);
            var wrongShape = SharedAnalysisApplicationService.RunDocument(AnalysisIds.OrdinalLogit, source, new MultinomialLogitOptions());
            Assert.AreNotEqual(0, wrongShape.Faults.Count);
            var badStarts = SharedAnalysisApplicationService.RunDocument(AnalysisIds.OrdinalLogit, source, new OrdinalLogitOptions(initialValues:[1,0]));
            Assert.AreEqual("categorical-logit.starts-cutpoints", badStarts.Faults.Single().Code);
            var coreOptions = new OrdinalLogitOptions();
            var prepared = CategoricalLogitApplicationService.Prepare(source, new() { IncludeIntercept = false, PredictorColumnIndices = [] }, coreOptions);
            Assert.IsTrue(prepared.Success);
            var stale = SharedAnalysisApplicationService.RunDocument(AnalysisIds.OrdinalLogit, prepared.Data, new OrdinalLogitOptions(reverseOrder:true));
            Assert.AreEqual("categorical-logit.input-stale", stale.Faults.Single().Code);
            source.Rows[2][0].NumberValue = double.PositiveInfinity;
            var infinite = SharedAnalysisApplicationService.RunDocument(AnalysisIds.OrdinalLogit, source, coreOptions);
            Assert.AreNotEqual(0, infinite.Faults.Count);
            Assert.AreEqual(0, telemetry.Fits);
            var typed = SharedAnalysisApplicationService.RunDocument(AnalysisIds.OrdinalLogit, prepared.Data, coreOptions);
            Assert.AreEqual(0, typed.Faults.Count, Faults(typed));
            Assert.AreEqual(1, telemetry.Fits);
        }
        finally { CoreServices.Logger = previous; }
    }

    [DataTestMethod]
    [DataRow(CategoricalLogitKind.Multinomial)]
    [DataRow(CategoricalLogitKind.Ordinal)]
    public void AdditiveOffsetAndCaseWeightKeepTheSpecifiedAxes(CategoricalLogitKind kind)
    {
        var ordinal = kind == CategoricalLogitKind.Ordinal;
        var responseOrder = new[] { "low", "middle", "upper", "high" }.Select(Key).ToArray();
        CategoricalLogitOptions options = ordinal
            ? new OrdinalLogitOptions(responseOrder, alpha: .08, covariance:true, residuals:true, weightColumn:4, offsetColumn:3)
            : new MultinomialLogitOptions(baselineKey:Key("high"), alpha:.08, covariance:true, residuals:true, weightColumn:4, offsetColumn:3);
        var source = FactorFixture(ordinal);
        var model = new SpreadsheetModelParseOptions { PredictorColumnIndices = [1,2], CategoricalColumnIndices = [2],
            IncludeIntercept = !ordinal, FormulaText = "'Dose' + factor('Group', ref=7)", Missing = SpreadsheetIncompleteObservationPolicy.Skip };
        var result = Fit(source, model, options, out var document);
        Assert.AreEqual(179, result.Input.Model.ObservationCount);
        Assert.AreEqual(7, result.Input.FactorReferenceCode(result.Input.Model.CategoricalColumns.Single()));
        Assert.AreEqual(source.Rows[1][3].NumberValue, result.Input.Intent.Request.Offset.Values[0]);
        Assert.AreEqual(source.Rows[1][4].NumberValue, result.Input.Intent.Request.Weights.Values[0]);
        Capture($"{kind}-factors-offset", result, OutputDocument.FromPreparedAnalysis(document));
    }

    [DataTestMethod]
    [DataRow(CategoricalLogitKind.Multinomial)]
    [DataRow(CategoricalLogitKind.Ordinal)]
    public void BoundedFitWithSeparatingInputWithholdsWorksheetOutput(CategoricalLogitKind kind)
    {
        var rows = new List<object?[]> { new object?[] { "Y", "X" } };
        for (int i = 0; i < 16; i++) rows.Add(i < 8 ? [1d,-1d] : [2d,1d]);
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var id = kind == CategoricalLogitKind.Ordinal ? AnalysisIds.OrdinalLogit : AnalysisIds.MultinomialLogit;
        CategoricalLogitOptions options = kind == CategoricalLogitKind.Ordinal
            ? new OrdinalLogitOptions(maximumIterations:1) : new MultinomialLogitOptions(maximumIterations:1);
        var document = SharedAnalysisApplicationService.RunDocument(id, source, options);
        CategoricalLogitResult? result = null;
        Assert.IsTrue(document.TryGetDetail(ref result), Faults(document));
        Assert.IsFalse(result!.Converged);
        Assert.IsNotNull(result.WriteBlockReason);
        Assert.IsTrue(OutputDocument.FromPreparedAnalysis(document).Artifacts.OfType<OutputDiagnosticArtifact>()
            .Any(item => item.Code == "categorical-logit.unsafe-write"));
    }

    [DataTestMethod]
    [DataRow(CategoricalLogitKind.Multinomial)]
    [DataRow(CategoricalLogitKind.Ordinal)]
    public async Task EditorKeepsOneResultAndRequiresFreshConsent(CategoricalLogitKind kind)
    {
        var ordinal = kind == CategoricalLogitKind.Ordinal;
        var source = FactorFixture(ordinal);
        var id = ordinal ? AnalysisIds.OrdinalLogit : AnalysisIds.MultinomialLogit;
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = (CategoricalLogitOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var book = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(descriptor, draft, book, host);
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1,2]);
        draft.Specification.SetFactors([2]);
        draft.Specification.ManualFormula = true;
        draft.Specification.FormulaText = "'Dose' + factor('Group', ref=7)";
        draft.Weight = 4;
        draft.Residuals = true;
        draft.Covariance = true;
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, $"{state.Code} {string.Join(" | ", state.Preview!.Issues.Select(issue => issue.Message))}");
        if (draft is MultinomialLogitDraft nominal) nominal.BaselineChoice = Key("middle");
        else ((OrdinalLogitDraft)draft).Move(draft.OutcomeLevels[1].Value.Key,-1);
        Assert.IsTrue(state.CanRun);
        Assert.IsNull(state.ValidatedCategoricalLogit);
        var logger = new FitLog();
        var previous = CoreServices.Logger;
        CoreServices.Logger = logger;
        try
        {
            await state.RunAsync();
            Assert.AreEqual("analysis.completed", state.Code);
            var completed = state.PreparedDocument!;
            await state.RunAsync();
            Assert.AreSame(completed, state.PreparedDocument);
            await state.WriteResultsAsync();
            Assert.AreEqual(0, book.Writes);
            await state.InspectAsync();
            Assert.IsTrue(state.Inspection!.ConfirmationRequired);
            await state.WriteAsync(false);
            Assert.AreEqual(0, book.Writes);
            await state.InspectAsync();
            await state.WriteAsync(true);
            Assert.AreEqual(1, book.Writes);
            Assert.AreEqual(1, logger.Fits);
            var folder = Environment.GetEnvironmentVariable("BESHSTAT_CATEGORICAL_LOGIT_CAPTURES");
            if (folder is not null)
            {
                Directory.CreateDirectory(Path.Combine(folder, "writer"));
                File.WriteAllText(Path.Combine(folder,"writer",kind+".json"), JsonSerializer.Serialize(new {
                    source, document = PortableOutputCodec.WriteDocument(completed), plan = book.Plan, intent = book.Intent
                }, new JsonSerializerOptions { IncludeFields = true, PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
            }
        }
        finally { CoreServices.Logger = previous; }
    }

    private static CategoricalLogitResult Fit(SpreadsheetRangeData source, SpreadsheetModelParseOptions model,
        CategoricalLogitOptions options, out AnalysisResultDocument document)
    {
        var prepared = CategoricalLogitApplicationService.Prepare(source, model, options);
        Assert.IsTrue(prepared.Success, string.Join(" | ", prepared.Validation.Issues.Select(i => i.Code + " " + i.Message)));
        document = SharedAnalysisApplicationService.RunDocument(options.Kind == CategoricalLogitKind.Ordinal
            ? AnalysisIds.OrdinalLogit : AnalysisIds.MultinomialLogit, prepared.Data, options);
        CategoricalLogitResult? result = null;
        Assert.IsTrue(document.TryGetDetail(ref result), Faults(document));
        Assert.IsTrue(result!.Converged, result.WriteBlockReason);
        Assert.IsNull(result.WriteBlockReason);
        return result;
    }

    private static OutputDocument CheckRoundTrip(string method, SpreadsheetRangeData source, SpreadsheetModelParseOptions? model,
        CategoricalLogitOptions options, AnalysisResultDocument direct)
    {
        var snapshot = CategoricalLogitWorkerContract.Capture(source, model, options);
        var request = CategoricalLogitWorkerContract.Decode(snapshot);
        Assert.AreEqual(method, request.Options.Kind == CategoricalLogitKind.Ordinal ? AnalysisIds.OrdinalLogit : AnalysisIds.MultinomialLogit);
        var result = CategoricalLogitWorkerContract.Compute(request.Request, request.Options);
        var expected = OutputDocument.FromPreparedAnalysis(direct);
        Assert.AreEqual(PortableOutputCodec.WriteDocument(expected), PortableOutputCodec.WriteDocument(result));
        return result;
    }

    private static SpreadsheetRangeData Counts(int[] counts) => SpecificationBuilderTests.Source(
        [["Response"], .. counts.SelectMany((count, i) => Enumerable.Repeat<object?[]>([(double)(i + 1)], count))]);

    internal static SpreadsheetRangeData FactorFixture(bool ordinal)
    {
        var rows = new List<object?[]> { new object?[] { "Y", "Dose", "Group", "Offset", "Case weight" } };
        string[] labels = ["low", "middle", "upper", "high"];
        double[] thresholds = [-1.12,-.15,.84];
        for (int i = 0; i < 180; i++)
        {
            var x = ((17 * i) % 103 - 51) / 37d;
            var g = (i / 9 + i) % 3;
            var effect = g == 0 ? -.38 : g == 2 ? .54 : 0;
            var offset = ((11 * i) % 17 - 8) * .025;
            var uniform = ((61 * i + 19 * (i / 7) + 17) % 181 + .5) / 181;
            int category;
            if (ordinal)
            {
                var location = .53 * x + effect;
                category = thresholds.Count(t => uniform > 1 / (1 + Math.Exp(location - t)));
            }
            else
            {
                var scores = new[] {Math.Exp(-.44+.43*x+effect), Math.Exp(.18-.38*x-.43*effect), Math.Exp(-.2+.22*x+.4*effect), 1d};
                var target = uniform * scores.Sum();
                category = scores.Take(3).TakeWhile(score => (target -= score) > 0).Count();
            }
            rows.Add([labels[category], i == 16 ? null : x, new[] {2d, 7d, 11d}[g], offset, (double)(1 + (i / 3) % 3)]);
        }
        return SpecificationBuilderTests.Source(rows.ToArray());
    }

    private static string Key(string value) => new SpreadsheetCategoryValue(SpreadsheetCellValue.TextCell(value)).Key;
    private static string Faults(AnalysisResultDocument document) => string.Join(" | ", document.Faults.Select(fault => fault.Code + " " + fault.Message));
    private static BESHStatNG.Core.ResultTableOutputModel Table(CategoricalLogitResult result, string section) =>
        result.Tables.Single(t => t.Id == "table-categorical-logit-" + section).Model;
    private static object?[][] ParameterRows(CategoricalLogitResult result) => Body(Table(result,"coefficients"));
    private static double[][] Covariance(CategoricalLogitResult result) => Body(Table(result, "covariance"))
        .Select(row => row.Skip(1).Select(value => Convert.ToDouble(value)).ToArray()).ToArray();
    private static object?[][] Body(BESHStatNG.Core.ResultTableOutputModel table) => Enumerable.Range(table.TitleRows + table.HeaderTopRows,
        table.RowCount - table.TitleRows - table.HeaderTopRows - table.FooterRows).Select(row =>
        Enumerable.Range(0,table.ColumnCount).Select(col => table.Values[row,col]).ToArray()).ToArray();
    private static double FitValue(CategoricalLogitResult result, string label) => Convert.ToDouble(Body(Table(result,"fit")).Single(row => Equals(row[0],label))[1]);

    private static void Capture(string name, CategoricalLogitResult result, OutputDocument output)
    {
        var folder = Environment.GetEnvironmentVariable("BESHSTAT_CATEGORICAL_LOGIT_CAPTURES");
        if (folder is null) return;
        Directory.CreateDirectory(folder);
        File.WriteAllText(Path.Combine(folder, name + ".json"), JsonSerializer.Serialize(new {
            rows = result.Input.Model.SourceRows.Select(row => row.WorksheetRow),
            x = LinearModelWorkflowTests.Matrix(result.Input.Intent.Primary.Data),
            weights = result.Input.Intent.Request.Weights?.Values, offsets = result.Input.Intent.Request.Offset?.Values,
            levels = result.Input.Levels.Select(level => new { level.Code, level.Value.Key, level.Label }),
            baseline = result.Input.Baseline?.Code, coefficients = ParameterRows(result),
            covariance = Covariance(result), likelihood = FitValue(result, "Final Log Likelihood"),
            residuals = Body(Table(result, "rows")), document = PortableOutputCodec.WriteDocument(output)
        }));
    }

    private static void CaptureWorkerInputs(string model, SpreadsheetRangeData source, SpreadsheetModelParseOptions prepared,
        CategoricalLogitOptions options)
    {
        var folder = Environment.GetEnvironmentVariable("BESHSTAT_CATEGORICAL_LOGIT_CAPTURES");
        if (folder is null) return;
        Directory.CreateDirectory(Path.Combine(folder, "worker"));
        File.WriteAllText(Path.Combine(folder, "worker", model + ".json"), JsonSerializer.Serialize(new {
            range = CategoricalLogitWorkerContract.Capture(source, null, options),
            prepared = CategoricalLogitWorkerContract.Capture(source, prepared, options)
        }));
    }

    private sealed class FitLog : IAppLogger
    {
        public int Fits { get; private set; }
        public void Debug(string message) { if (message.Contains("LogtModel.Fit start.") || message.Contains("LogitModel.Fit start.")) Fits++; }
        public void Trace(string message) { }
        public void Info(string message) { }
        public void Warn(string message) { }
        public void Error(string message) { }
        public void Error(Exception exception, string? message = null) { }
        public void WriteError(string message) { }
        public void WriteError(Exception exception, string message) { }
        public void Dispose() { }
    }
}
