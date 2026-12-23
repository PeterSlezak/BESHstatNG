using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core.AppInfrastructure;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GeeOfficeWorkflowTests
{
    private static readonly IAnalysisDescriptor Descriptor = AnalysisCatalog.GetById(AnalysisIds.Gee);

    [DataTestMethod]
    [DataRow(GeeWorkingCorrelation.Independence, false)]
    [DataRow(GeeWorkingCorrelation.Exchangeable, false)]
    [DataRow(GeeWorkingCorrelation.Autoregressive, false)]
    [DataRow(GeeWorkingCorrelation.Toeplitz, false)]
    [DataRow(GeeWorkingCorrelation.Unstructured, false)]
    [DataRow(GeeWorkingCorrelation.Independence, true)]
    [DataRow(GeeWorkingCorrelation.Exchangeable, true)]
    [DataRow(GeeWorkingCorrelation.Autoregressive, true)]
    [DataRow(GeeWorkingCorrelation.Toeplitz, true)]
    [DataRow(GeeWorkingCorrelation.Unstructured, true)]
    public void CompiledBalancedAndSparseRunsRetainTheSameDesignAcrossCovariances(GeeWorkingCorrelation correlation, bool weighted)
    {
        var source = Fixture(weighted);
        var capture = new List<object>();
        double[]? before = null;
        foreach (var se in Enum.GetValues<GeeStandardError>())
        {
            var options = Options(correlation, weighted, se);
            var parsed = Prepare(source, options);
            Assert.IsTrue(parsed.Success, string.Join(" | ", parsed.Validation.Issues.Select(i => i.Message)));
            var input = parsed.Data;
            var result = GeeApplicationService.Run(input, options);
            Assert.IsTrue(result.Converged, $"{correlation}/{se}/{weighted}: {result.WriteBlockReason}; {string.Join(" | ", result.Warnings.Select(w => w.Message))}");
            Assert.IsNull(result.WriteBlockReason);
            var report = result.Report!;
            var beta = ReadCoefficients(result);
            if (before is not null) CollectionAssert.AreEqual(before, beta);
            before = beta;
            var working = report.WorkingCorrelation;
            Assert.IsNotNull(working);
            Assert.AreEqual(12, input.Intent.AdmissionSummary.EffectiveClusterCount);
            Assert.AreEqual(weighted ? 34 : 36, input.Model.ObservationCount);
            var outputRows = Table(result, "rows");
            var outputIds = Enumerable.Range(Body(outputRows), input.Model.ObservationCount).Select(i => Convert.ToInt32(outputRows.Values[i, 0])).ToArray();
            CollectionAssert.AreEqual(input.Model.SourceRows.Select(row => row.WorksheetRow).Order().ToArray(), outputIds);
            if (weighted)
            {
                var model = Table(result, "model");
                foreach (var name in new[] {"QIC", "QICu"})
                {
                    var row = Enumerable.Range(0, model.RowCount).Single(i => Equals(model.Values[i, 0], name));
                    Assert.IsNull(model.Values[row, 1]);
                }
            }
            var cov = se switch { GeeStandardError.Naive => "model", GeeStandardError.Robust => "robust", _ => "bias-reduced" };
            var covariance = CellMatrix(result, "covariance-" + cov);
            var coefficientTable = Table(result, "coefficients");
            for (int j = 0; j < beta.Length; j++)
                Assert.AreEqual(Math.Sqrt(covariance[j][j]), Convert.ToDouble(coefficientTable.Values[Body(coefficientTable) + j, 2]), 1e-10);
            capture.Add(new { covarianceKind = se.ToString(), beta, covariance,
                working = LinearModelWorkflowTests.Matrix(working), predicted = LinearModelWorkflowTests.Matrix(report.Rows.Fitted),
                X = LinearModelWorkflowTests.Matrix(input.Model.DesignMatrix), y = report.Observed,
                offset = input.Intent.MeanRequest.Offset.Values, weights = report.ObservationWeights,
                cluster = input.Intent.Cluster.Values, visits = input.Intent.Time.Values, rows = report.Rows.RowIds,
                coefficientRows = Enumerable.Range(Body(coefficientTable), beta.Length).Select(i =>
                    Enumerable.Range(0, coefficientTable.ColumnCount).Select(j => coefficientTable.Values[i, j]).ToArray()).ToArray(),
                scale = ModelValue(result, "Scale"),
                diagnostics = result.Warnings.Select(w => w.Message).ToArray() });
        }
        WriteCapture($"gee-{correlation}-{weighted}", capture);
    }

    [TestMethod]
    public async Task EditorFitsOnceAndRequiresFreshInspectionAndConsent()
    {
        var source = Fixture(true);
        using var draft = (GeeOptionDraft)new AnalysisEditorRegistry().Create(Descriptor)!.Draft;
        Assert.AreEqual(RegressionFamily.Binomial, draft.Family);
        Assert.AreEqual(RegressionLink.Logit, draft.Link);
        Assert.AreEqual("50", draft.Iterations);
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Descriptor, draft, book,
            new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied });
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Family = RegressionFamily.Gaussian;
        draft.Link = RegressionLink.Identity;
        draft.Correlation = GeeWorkingCorrelation.Autoregressive;
        draft.Cluster = 2;
        draft.Visit = 3;
        draft.Weight = 4;
        draft.Offset = 5;
        draft.Residuals = true;
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1]);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, $"{state.Code} {string.Join(" | ", state.Preview!.Issues.Select(i => i.Message))}");
        Assert.IsNotNull(state.ValidatedGee);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsNull(state.AgreementWriteBlockReason);
        var document = state.PreparedDocument!;
        await state.RunAsync();
        Assert.AreSame(document, state.PreparedDocument);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection!.ConfirmationRequired);
        await state.WriteAsync(false);
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(1, book.Writes);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(PortableOutputCodec.WriteDocument(document), PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document))));
        WriteCapture("gee-office-write", new { source, document = PortableOutputCodec.WriteDocument(document), plan = book.Plan, intent = book.Intent });
        draft.Link = RegressionLink.Log;
        Assert.IsNull(state.PreparedDocument);
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(1, book.Writes);
        draft.Reset();
        Assert.AreEqual(RegressionFamily.Binomial, draft.Family);
        Assert.AreEqual(RegressionLink.Logit, draft.Link);
        Assert.AreEqual(-1, draft.Cluster);
        Assert.AreEqual(-1, draft.Visit);
        Assert.AreEqual(-1, draft.Weight);
        Assert.AreEqual(-1, draft.Offset);
    }

    [TestMethod]
    public void DirectAndRangeGuardsRefuseForgedOptionsAndCancellation()
    {
        var source = Fixture(true);
        var o = Options(GeeWorkingCorrelation.Independence, true, GeeStandardError.Robust);
        var input = Prepare(source, o).Data;
        var different = Options(GeeWorkingCorrelation.Toeplitz, true, GeeStandardError.Robust);
        var stale = SharedAnalysisApplicationService.RunDocument(AnalysisIds.Gee, input, different);
        Assert.AreEqual("gee.input.stale", stale.Faults.Single().Code);
        var forged = new GeeAnalysisOptions(family: (RegressionFamily)123);
        var fault = SharedAnalysisApplicationService.RunDocument(AnalysisIds.Gee, source, forged);
        Assert.AreEqual("gee.family.unknown", fault.Faults.Single().Code);
        var wrongLink = new GeeAnalysisOptions(family: RegressionFamily.Poisson, link: RegressionLink.Probit);
        Assert.AreEqual("gee.link.incompatible", SharedAnalysisApplicationService.RunDocument(AnalysisIds.Gee, source, wrongLink).Faults.Single().Code);
        Assert.ThrowsException<OperationCanceledException>(() => GeeApplicationService.Run(input, o, new CancellationToken(true)));
        Assert.AreEqual(53, AnalysisCatalog.All.Count);
        Assert.AreEqual(106, AnalysisHandlerRegistry.All.Count);
        Assert.AreEqual(2, AnalysisHandlerRegistry.All.Count(h => h.AnalysisId == AnalysisIds.Gee));
    }

    [DataTestMethod]
    [DataRow(RegressionFamily.Gaussian, "Identity,Log,Sqrt,Inverse,Power")]
    [DataRow(RegressionFamily.Binomial, "Identity,Log,Logit,Probit")]
    [DataRow(RegressionFamily.Poisson, "Identity,Log,Sqrt,Power")]
    [DataRow(RegressionFamily.NegativeBinomial, "Identity,Log,Power")]
    [DataRow(RegressionFamily.Gamma, "Identity,Log,Sqrt,Inverse,Power")]
    public void FamilyLinksReachTheExistingCoreConstructors(RegressionFamily family, string expected)
    {
        var links = expected.Split(',').Select(Enum.Parse<RegressionLink>).ToArray();
        CollectionAssert.AreEqual(links, GeeAnalysisOptions.FamilySpecification(family).SupportedLinks.ToArray());
        var source = Fixture(false);
        foreach (var row in source.Rows.Skip(1)) row[0].NumberValue = family == RegressionFamily.Binomial ? .25 : 2;
        foreach (var link in Enum.GetValues<RegressionLink>())
        {
            var o = new GeeAnalysisOptions(family, link, power: link == RegressionLink.Power ? .5 : null,
                dispersion: family == RegressionFamily.NegativeBinomial ? .7 : null, clusterColumn: 2, visitColumn: 3);
            var preparation = Prepare(source, o);
            Assert.AreEqual(links.Contains(link), preparation.Success, $"{family}/{link}");
            if (!preparation.Success) continue;
            var intent = preparation.Data.Intent;
            Assert.AreEqual(link.ToString(), intent.CreateLink().ToString());
            Assert.AreEqual(family.ToString().Replace("NegativeBinomial", "Negative Binomial"), intent.CreateFamily().ToString());
            if (family == RegressionFamily.NegativeBinomial) Assert.AreEqual(.7, intent.CreateFamily().pdAlpha);
        }
    }

    [TestMethod]
    public void SourcePermutationAndExplicitUnitWeightsPreserveTheFit()
    {
        var source = Fixture(false);
        var a = Options(GeeWorkingCorrelation.Toeplitz, false, GeeStandardError.Robust);
        var fit = GeeApplicationService.Run(Prepare(source, a).Data, a);
        var reversed = source.Rows.Skip(1).Reverse().ToArray();
        source.Rows.RemoveRange(1, source.Rows.Count - 1);
        source.Rows.AddRange(reversed);
        foreach (var observation in source.Rows.Skip(1)) observation[4].NumberValue = 1;
        var b = Options(GeeWorkingCorrelation.Toeplitz, true, GeeStandardError.Robust);
        var other = GeeApplicationService.Run(Prepare(source, b).Data, b);
        CollectionAssert.AreEqual(ReadCoefficients(fit), ReadCoefficients(other));
        Assert.IsNotNull(ModelValue(other, "QIC"));
    }

    [TestMethod]
    public void SuppliedStartsAndThroughOriginMatchTheDirectWeightedEquation()
    {
        var source = Fixture(true);
        var o = new GeeAnalysisOptions(RegressionFamily.Gaussian, RegressionLink.Identity,
            includeIntercept: false, initialValues: [.8], alpha: .09, scalingFactor: 1.75, useP: true,
            clusterColumn: 2, visitColumn: 3, weightColumn: 4, offsetColumn: 5);
        var parsed = GeeApplicationService.Prepare(source, new SpreadsheetModelParseOptions { IncludeIntercept = false, PredictorColumnIndices = [1] }, o);
        Assert.IsTrue(parsed.Success);
        var result = GeeApplicationService.Run(parsed.Data, o);
        Assert.IsTrue(result.Converged, result.WriteBlockReason);
        var y = parsed.Data.Model.Response;
        var x = parsed.Data.Model.DesignMatrix;
        var offset = parsed.Data.Intent.MeanRequest.Offset.Values;
        var weight = parsed.Data.Intent.MeanRequest.Weights.Values;
        var range = Enumerable.Range(0, y.Length);
        var expected = range.Sum(i => weight[i] * x[i, 0] * (y[i] - offset[i])) /
            range.Sum(i => weight[i] * x[i, 0] * x[i, 0]);
        Assert.AreEqual(expected, ReadCoefficients(result).Single(), 1e-10);
        var interceptOnly = new GeeAnalysisOptions(RegressionFamily.Gaussian, RegressionLink.Identity, clusterColumn: 2, visitColumn: 3);
        var only = GeeApplicationService.Prepare(source, new SpreadsheetModelParseOptions { PredictorColumnIndices = [] }, interceptOnly);
        Assert.IsTrue(only.Success);
        Assert.AreEqual(1, only.Data.Model.DesignColumnCount);
    }

    [TestMethod]
    [DoNotParallelize]
    public void ValidationIsFitFreeAndCoreObservesRequestScopedCancellation()
    {
        var previous = CoreServices.Logger;
        using var telemetry = new FitTelemetry();
        CoreServices.Logger = telemetry;
        try
        {
            var source = Fixture(true);
            var selected = Options(GeeWorkingCorrelation.Autoregressive, true, GeeStandardError.Robust);
            var bad = new GeeAnalysisOptions(RegressionFamily.Gaussian, RegressionLink.Identity, clusterColumn: 1);
            Assert.IsFalse(Prepare(source, bad).Success);
            Assert.AreEqual(0, telemetry.Fits);
            var input = Prepare(source, selected).Data;
            Assert.ThrowsException<SpreadsheetInputValidationException>(() => GeeApplicationService.Run(input,
                Options(GeeWorkingCorrelation.Toeplitz, true, GeeStandardError.Robust)));
            Assert.AreEqual(0, telemetry.Fits);
            using var cancellation = new CancellationTokenSource();
            telemetry.CancelOnFit = cancellation.Cancel;
            Assert.ThrowsException<OperationCanceledException>(() => GeeApplicationService.Run(input, selected, cancellation.Token));
            Assert.AreEqual(1, telemetry.Fits);
            telemetry.CancelOnFit = null;
            Assert.IsTrue(GeeApplicationService.Run(input, selected).Converged);
            Assert.AreEqual(2, telemetry.Fits);
        }
        finally { CoreServices.Logger = previous; }
    }

    [TestMethod]
    public void ZeroWeightAndMissingCellsRetainOriginalWorksheetCoordinates()
    {
        var source = Fixture(true);
        source.Rows[2][4].NumberValue = 0;
        source.Rows[3][1] = SpreadsheetCellValue.BlankCell();
        var o = Options(GeeWorkingCorrelation.Autoregressive, true, GeeStandardError.Robust);
        var parsed = GeeApplicationService.Prepare(source, new SpreadsheetModelParseOptions
            { PredictorColumnIndices = [1], Missing = SpreadsheetIncompleteObservationPolicy.Skip }, o);
        Assert.IsTrue(parsed.Success);
        var input = parsed.Data;
        Assert.AreEqual(32, input.Model.ObservationCount);
        Assert.AreEqual(2, input.Omissions.Count);
        var omitted = input.Omissions.OrderBy(row => row.Row.WorksheetRow).ToArray();
        Assert.AreEqual(source.StartRow + 2, omitted[0].Row.WorksheetRow);
        Assert.AreEqual(source.StartRow + 3, omitted[1].Row.WorksheetRow);
        CollectionAssert.AreEqual(new[] {source.StartRow + 2}, input.Intent.ExcludedZeroWeightRowIds);
        Assert.AreEqual(33, input.Intent.AdmittedObservationCount);
    }

    private sealed class FitTelemetry : IAppLogger
    {
        public int Fits { get; private set; }
        public Action? CancelOnFit { get; set; }
        public void Debug(string message)
        {
            if (!message.StartsWith("GEE.Fit start", StringComparison.Ordinal)) return;
            Fits++;
            CancelOnFit?.Invoke();
        }
        public void Trace(string message) { }
        public void Info(string message) { }
        public void Warn(string message) { }
        public void Error(string message) { }
        public void Error(Exception exception, string? message = null) { }
        public void WriteError(string message) { }
        public void WriteError(Exception exception, string message) { }
        public void Dispose() { }
    }

    [TestMethod]
    public void WorkerSnapshotPreservesExactInputAndBothTypedRoutes()
    {
        var source = Fixture(true);
        var options = Options(GeeWorkingCorrelation.Autoregressive, true, GeeStandardError.Robust);
        source.WorkbookId = "id-\ud800";
        source.Rows[1][5].NumberValue = BitConverter.Int64BitsToDouble(long.MinValue);
        source.Rows[2][4].NumberValue = Math.BitIncrement(1.0);
        var model = new SpreadsheetModelParseOptions { PredictorColumnIndices = [1], FormulaText = "'X'" };
        var prepared = GeeApplicationService.Prepare(source, model, options);
        Assert.IsTrue(prepared.Success, string.Join(" | ", prepared.Validation.Issues.Select(i => i.Message)));
        var direct = SharedAnalysisApplicationService.RunDocument(AnalysisIds.Gee, prepared.Data, options);
        var roundTrip = GeeWorkerContract.Decode(GeeWorkerContract.Capture(source, model, options));
        Assert.AreEqual(source.WorkbookId, roundTrip.Source.WorkbookId);
        Assert.AreEqual(source.StartRow, roundTrip.Source.StartRow);
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits(roundTrip.Source.Rows[1][5].NumberValue));
        Assert.AreEqual(Math.BitIncrement(1.0), roundTrip.Source.Rows[2][4].NumberValue);
        Assert.AreEqual(model.FormulaText, roundTrip.Model!.FormulaText);
        source.Rows[1][0].NumberValue = 15;
        Assert.AreNotEqual(source.Rows[1][0].NumberValue, roundTrip.Source.Rows[1][0].NumberValue);
        AssertSameDeterministicDocument(OutputDocument.FromPreparedAnalysis(direct), GeeWorkerContract.Compute(roundTrip));

        var range = GeeWorkerContract.Capture(roundTrip.Source, null, options);
        var rangeInput = GeeWorkerContract.Decode(range);
        AssertSameDeterministicDocument(OutputDocument.FromPreparedAnalysis(
            SharedAnalysisApplicationService.RunDocument(AnalysisIds.Gee, rangeInput.Source, options)), GeeWorkerContract.Compute(rangeInput));
        Assert.ThrowsException<JsonException>(() => GeeWorkerContract.Decode(range.Replace("\"Shape\":1", "\"Shape\":2")));
        Assert.ThrowsException<JsonException>(() => GeeWorkerContract.Decode(range.Replace("\"Version\":1", "\"Version\":1,\"Version\":1")));
        Assert.ThrowsException<JsonException>(() => GeeWorkerContract.Decode(range.Replace("\"Family\":3,", "")));
    }

    [TestMethod]
    [DataRow(9999)]
    [DataRow(10000)]
    [DataRow(10001)]
    public void WorkerFitsCompleteWorksheetRangeAcrossLegacyRowBoundary(int worksheetRows)
    {
        var rows = new List<object?[]> { new object?[] { "Y", "X", "Subject", "Visit" } };
        for (var index = 0; index < worksheetRows - 1; index++)
        {
            var subject = index / 4;
            var visit = index % 4;
            var predictor = (subject % 17) / 8d + visit / 4d;
            rows.Add([2 + 0.6 * predictor + Math.Sin((index + 1) * 0.73), predictor, subject, visit]);
        }
        var source = SpecificationBuilderTests.Source(rows.ToArray());
        var options = new GeeAnalysisOptions(RegressionFamily.Gaussian, RegressionLink.Identity,
            correlation: GeeWorkingCorrelation.Independence, clusterColumn: 2, visitColumn: 3);
        var model = new SpreadsheetModelParseOptions { PredictorColumnIndices = [1] };
        var packet = GeeWorkerContract.Decode(GeeWorkerContract.Capture(source, model, options));
        Assert.AreEqual(worksheetRows, packet.Source.RowCount);
        Assert.AreEqual(4, packet.Source.ColumnCount);
        var directFit = GeeApplicationService.Prepare(source, model, options);
        Assert.IsTrue(directFit.Success, string.Join(" | ", directFit.Validation.Issues.Select(i => i.Message)));
        var direct = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.Gee, directFit.Data, options));
        var actual = GeeWorkerContract.Compute(packet);
        Assert.IsTrue(actual.Artifacts.OfType<OutputTableArtifact>().Any(table => table.Id == "table-gee-coefficients"));
        AssertSameDeterministicDocument(direct, actual);
    }

    [TestMethod]
    public void WorkerSnapshotAllowsMoreThan250000PositionsAndRejectsOffGridAndRaggedRows()
    {
        var observations = Enumerable.Range(0, 10001).Select(_ => new object?[25]).ToArray();
        var source = SpecificationBuilderTests.Source(observations);
        GeeWorkerContract.ValidateRange(source);
        source.StartColumn = SpreadsheetRangeAddress.ExcelMaxColumns - 23;
        Assert.ThrowsException<JsonException>(() => GeeWorkerContract.ValidateRange(source));
        source.StartColumn = 1;
        source.Rows[^1].RemoveAt(0);
        Assert.ThrowsException<JsonException>(() => GeeWorkerContract.ValidateRange(source));
    }

    private static void AssertSameDeterministicDocument(OutputDocument expected, OutputDocument actual)
    {
        static JsonNode Normalize(OutputDocument document)
        {
            var wire = JsonNode.Parse(PortableOutputCodec.WriteDocument(document))!;
            foreach (var artifact in wire["artifacts"]!.AsArray())
            {
                if (artifact?["table"]?["values"] is not JsonArray cells) continue;
                foreach (var cell in cells.Where(cell => cell?["kind"]?.GetValue<string>() == "string"))
                {
                    var label = System.Text.Encoding.Unicode.GetString(Convert.FromBase64String(cell!["data"]!.GetValue<string>()));
                    if (label.StartsWith("Computational time:", StringComparison.Ordinal)) cell["data"] = "elapsed-time";
                }
            }
            return wire;
        }

        var left = Normalize(expected);
        var right = Normalize(actual);
        Assert.IsTrue(JsonNode.DeepEquals(left, right), "Typed deterministic report artifacts changed across the worker boundary.");
    }

    [TestMethod]
    public void WorkerTransportRetainsTheWriteHoldAndSummaryForAnOversizedOptionalTable()
    {
        var summary = new OutputTableArtifact("table-gee-coefficients", new BESHStatNG.Core.ResultTableOutputModel(new object[,] { { 1.25 } }));
        var large = new OutputTableArtifact("table-gee-iterations",
            new BESHStatNG.Core.ResultTableOutputModel(new object[799, 126]));
        var hold = new OutputDiagnosticArtifact("gee-write-hold", OutputDiagnosticSeverity.Fault, "gee.unsafe-write", "Output is too large.", "output");
        var decoded = PortableOutputCodec.ReadDocument(GeeWorkerContract.EncodeResult(new OutputDocument([summary, large, hold])));
        CollectionAssert.AreEqual(new[] { "table-gee-coefficients", "gee-write-hold", "gee-worker-output-budget" },
            decoded.Artifacts.Select(item => item.Id).ToArray());
        Assert.AreEqual(1.25, ((OutputTableArtifact)decoded.Artifacts[0]).Model.Values[0, 0]);
        Assert.AreEqual("gee.unsafe-write", ((OutputDiagnosticArtifact)decoded.Artifacts[1]).Code);
    }

    [TestMethod]
    public async Task ObsoleteBackgroundCompletionCannotRestoreAResultAndRetryRequiresInspection()
    {
        var source = Fixture(true);
        var book = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var worker = new DelayedGeeWorker();
        using var draft = new GeeOptionDraft(new GeeAnalysisOptions(family: RegressionFamily.Gaussian));
        await using var state = new AnalysisPilotState(Descriptor, draft, book, host, geeBackground: worker);
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        Assert.AreEqual(0, worker.Starts);
        draft.Cluster = 2;
        draft.Visit = 3;
        draft.Weight = 4;
        draft.Offset = 5;
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1]);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, $"{state.Code} {string.Join(" | ", state.Preview!.Issues.Select(i => i.Message))}");
        var obsolete = state.RunAsync();
        await worker.Entered.Task.WaitAsync(TimeSpan.FromSeconds(5));
        state.Cancel();
        Assert.IsTrue(worker.Token.IsCancellationRequested);
        worker.Release.TrySetResult();
        await obsolete;
        Assert.AreEqual("user.cancelled", state.Code);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsNull(state.Inspection);
        Assert.AreEqual(0, book.Writes);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual(2, worker.Starts);
        Assert.AreEqual("analysis.completed", state.Code);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection!.ConfirmationRequired);
        await state.WriteAsync(false);
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(1, book.Writes);
    }

    private sealed class DelayedGeeWorker : IGeeBackgroundExecution
    {
        public bool UsesWorker => true;
        public int Starts { get; private set; }
        public CancellationToken Token { get; private set; }
        public TaskCompletionSource Entered { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource Release { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public async Task<GeeBackgroundResult> RunAsync(string snapshot, CancellationToken cancellation)
        {
            Starts++;
            Token = cancellation;
            if (Starts == 1)
            {
                Entered.TrySetResult();
                await Release.Task; // Simulates a completion already in flight when cancellation was requested.
            }
            return new("gee.worker.ok", GeeWorkerContract.Compute(GeeWorkerContract.Decode(snapshot)));
        }
    }

    [DataTestMethod]
    [DataRow(RegressionFamily.Binomial, false)]
    [DataRow(RegressionFamily.Binomial, true)]
    [DataRow(RegressionFamily.Poisson, false)]
    [DataRow(RegressionFamily.Poisson, true)]
    public void CountFamiliesRetainWorkingAssociationAndInference(RegressionFamily family, bool weighted)
    {
        var source = CountFixture(family, weighted);
        var model = new SpreadsheetModelParseOptions { PredictorColumnIndices = [1] };
        var capture = new List<object>();
        foreach (var se in Enum.GetValues<GeeStandardError>())
        {
            var options = new GeeAnalysisOptions(family: family,
                correlation: weighted ? GeeWorkingCorrelation.Autoregressive : GeeWorkingCorrelation.Independence,
                standardError: se, alpha: weighted ? .08 : .05, maximumIterations: weighted ? 100 : 50,
                epsilon: weighted ? 1e-8 : 1e-6, useP: weighted, scalingFactor: weighted ? 1.25 : 1,
                residuals: true, clusterColumn: 2, visitColumn: 3, weightColumn: weighted ? 4 : -1, offsetColumn: 5);
            var prepared = GeeApplicationService.Prepare(source, model, options);
            Assert.IsTrue(prepared.Success, string.Join(" | ", prepared.Validation.Issues.Select(i => i.Message)));
            var input = prepared.Data;
            var fitted = GeeApplicationService.Run(input, options);
            Assert.IsTrue(fitted.Converged, fitted.WriteBlockReason);
            Assert.IsNull(fitted.WriteBlockReason);
            Assert.AreEqual(weighted ? 60 : 64, input.Model.ObservationCount);
            Assert.AreEqual(16, input.Intent.AdmissionSummary.EffectiveClusterCount);
            if (weighted)
            {
                Assert.IsNull(ModelValue(fitted, "QIC"));
                Assert.IsNull(ModelValue(fitted, "QICu"));
            }
            var report = fitted.Report!;
            var coefficientTable = Table(fitted, "coefficients");
            var cov = se switch { GeeStandardError.Naive => "model", GeeStandardError.Robust => "robust", _ => "bias-reduced" };
            var covariance = CellMatrix(fitted, "covariance-" + cov);
            for (int j = 0; j < covariance.Length; j++)
                Assert.AreEqual(Math.Sqrt(covariance[j][j]), Convert.ToDouble(coefficientTable.Values[Body(coefficientTable) + j, 2]), 1e-10);
            capture.Add(new { covarianceKind = se.ToString(), beta = ReadCoefficients(fitted), covariance,
                working = LinearModelWorkflowTests.Matrix(report.WorkingCorrelation), predicted = LinearModelWorkflowTests.Matrix(report.Rows.Fitted),
                X = LinearModelWorkflowTests.Matrix(input.Model.DesignMatrix), y = report.Observed, offset = input.Intent.MeanRequest.Offset.Values,
                weights = report.ObservationWeights, cluster = input.Intent.Cluster.Values, visits = input.Intent.Time.Values, rows = report.Rows.RowIds,
                coefficientRows = Enumerable.Range(Body(coefficientTable), covariance.Length).Select(i =>
                    Enumerable.Range(0, coefficientTable.ColumnCount).Select(j => coefficientTable.Values[i, j]).ToArray()).ToArray(),
                scale = ModelValue(fitted, "Scale"), warnings = fitted.Warnings.Select(w => w.Code).ToArray() });
        }
        WriteCapture($"gee-count-{family}-{weighted}", capture);
    }

    private static SpreadsheetRangeData CountFixture(RegressionFamily family, bool weighted)
    {
        var observations = new List<object?[]>();
        int[] visits = [2, 5, 11, 21];
        for (int group = 0; group < 16; group++)
        for (int visit = 0; visit < visits.Length; visit++)
        {
            if (weighted && group % 5 == 0 && visit == 1) continue;
            var predictor = .11 * (group - 8) + .33 * (visit - 1) + .07 * ((3 * group + visit) % 5);
            var offset = .08 * (group % 5 - 2) + .04 * visit;
            var response = family == RegressionFamily.Binomial
                ? ((17 * group + 11 * visit + 3 * (group / 3)) % 31 < 12 + 2 * visit + group % 4 ? 1 : 0)
                : (13 * group + 3 * visit + 2 * (group / 3)) % 7 + (visit + group % 4) / 3;
            observations.Add([(double)response, predictor, $"S{group:D2}", visits[visit], .7 + .13 * ((2 * group + visit) % 7), offset]);
        }
        observations.Reverse();
        return SpecificationBuilderTests.Source([["Y", "X", "Group", "Visit", "Weight", "Offset"], .. observations]);
    }

    private static object? ModelValue(GeeAnalysisResult result, string label)
    {
        var model = Table(result, "model");
        var row = Enumerable.Range(0, model.RowCount).Single(i => Equals(model.Values[i, 0], label));
        return model.Values[row, 1];
    }

    private static GeeAnalysisOptions Options(GeeWorkingCorrelation correlation, bool weighted, GeeStandardError se) =>
        new(family: RegressionFamily.Gaussian, link: RegressionLink.Identity, correlation: correlation, standardError: se,
            alpha: .08, maximumIterations: 100, epsilon: 1e-8, useP: true, scalingFactor: 1.25,
            residuals: true, iterationDetails: true, clusterColumn: 2, visitColumn: 3, weightColumn: weighted ? 4 : -1, offsetColumn: 5);

    private static SpreadsheetTypedParseResult<PreparedGeeInput> Prepare(SpreadsheetRangeData source, GeeAnalysisOptions options) =>
        GeeApplicationService.Prepare(source, new SpreadsheetModelParseOptions { PredictorColumnIndices = [1] }, options);

    private static SpreadsheetRangeData Fixture(bool sparse)
    {
        int[] visits = [2, 5, 11];
        var observations = new List<object?[]>();
        for (int g = 0; g < 12; g++)
        for (int v = 0; v < visits.Length; v++)
        {
            if (sparse && g % 7 == 0 && v == 1) continue;
            double x = .19 * g + .4 * v + .1 * ((g + 2 * v) % 4);
            double offset = .03 * (g - 6) + .02 * v;
            double residual = Math.Sin(1.7 * g + 2.3 * v) * .44 + Math.Cos(.63 * g) * .4;
            observations.Add([1.25 + .65 * x + offset + residual, x, $"S{g:D2}", visits[v], .7 + .13 * ((2 * g + v) % 7), offset]);
        }
        observations.Reverse();
        return SpecificationBuilderTests.Source([["Y", "X", "Subject", "Visit", "Weight", "Offset"], .. observations]);
    }

    private static BESHStatNG.Core.ResultTableOutputModel Table(GeeAnalysisResult result, string id) =>
        result.Tables.Single(t => t.Id == "table-gee-" + id).Model;
    private static int Body(BESHStatNG.Core.ResultTableOutputModel table) => table.TitleRows + table.HeaderTopRows;
    private static double[] ReadCoefficients(GeeAnalysisResult result)
    {
        var table = Table(result, "coefficients");
        return Enumerable.Range(Body(table), result.Input.Model.DesignColumnCount).Select(i => Convert.ToDouble(table.Values[i, 1])).ToArray();
    }
    private static double[][] CellMatrix(GeeAnalysisResult result, string artifact)
    {
        var table = Table(result, artifact);
        return Enumerable.Range(Body(table), result.Input.Model.DesignColumnCount).Select(i =>
            Enumerable.Range(table.HeaderLeftColumns, result.Input.Model.DesignColumnCount).Select(j => Convert.ToDouble(table.Values[i, j])).ToArray()).ToArray();
    }
    private static void WriteCapture(string name, object value)
    {
        var dir = Environment.GetEnvironmentVariable("BESHSTAT_GEE_OFFICE_CAPTURES");
        if (dir is null) return;
        Directory.CreateDirectory(dir);
        File.WriteAllText(Path.Combine(dir, name + ".json"), JsonSerializer.Serialize(value, new JsonSerializerOptions { IncludeFields = true, PropertyNamingPolicy = name == "gee-office-write" ? JsonNamingPolicy.CamelCase : null }));
    }
}
