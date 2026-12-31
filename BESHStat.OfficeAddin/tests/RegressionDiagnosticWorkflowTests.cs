using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class RegressionDiagnosticWorkflowTests
{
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
