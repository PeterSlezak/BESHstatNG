using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class GaussianIdentityWorkflowTests
{
    private const string Id = AnalysisIds.GaussianIdentity;
    private static SpreadsheetRangeData Hand() => SpecificationBuilderTests.Source(
        ["Y", "X", "Offset", "Weight"], [1.5, 0, .5, 1], [2, 1, -1, 2], [4, 2, 2, 1], [6.25, 3, .25, 2]);
    private static SpreadsheetModelParseOptions Design() => new()
        { PredictorColumnIndices = [1], Missing = SpreadsheetIncompleteObservationPolicy.Skip };

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public void CompiledHandControlsPreserveOffsetScaleIdsAndNativeInference(bool weighted)
    {
        var source = Hand();
        var model = Design();
        var prepared = Prepare(source, model, weighted ? 3 : -1, 2);
        var prediction = SpecificationBuilderTests.Source(["X", "Offset"], [4, -2]);
        prediction.StartRow = 40;
        prediction.WorksheetName = "Prediction";
        prediction.WorksheetId = "sheet-2";
        prediction.Address = "B40:C41";
        var options = (GaussianIdentityAnalysisOptions)new GaussianIdentityAnalysisOptions(alpha: .1, residuals: true,
            covariance: true, iterationDetails: true, initialValues: [.2, -.4]).WithDiagnostics(new(true,true)).WithPrediction(new(prediction));
        using var count = new FitCount();
        var result = GaussianIdentityApplicationService.Run(prepared, options);
        Assert.AreEqual(1, count.Main);
        Assert.IsNull(result.WriteBlockReason, result.WriteBlockReason);
        Near(weighted ? [1, 1.5] : [.9, 1.4], result.Coefficients);
        Near(weighted ? [1.5, 1.5, 6, 5.75] : [1.4, 1.3, 5.7, 5.35], result.Fitted);
        Assert.AreEqual(2, result.ResidualDegreesOfFreedom);
        Assert.AreEqual(weighted ? 2.5 : 2.1, result.InferenceScale!.Value, 2e-13);
        var native = SharedAnalysisApplicationService.RunDocument(Id, prepared, options);
        var output = OutputDocument.FromPreparedAnalysis(native);
        Assert.AreEqual(2, count.Main);
        var summary = Table(output, "table-gaussian-identity-fit");
        Assert.AreEqual(weighted ? 5d : 4.2, (double)Measure(summary, "Pearson residual sum of squares (prior-weighted)")!, 2e-13);
        Assert.AreEqual(weighted ? 2.25 : 2.1, (double)Measure(summary, "Native reporting scale (unweighted Pearson)")!, 2e-13);
        Assert.AreEqual(weighted, Measure(summary, "Native log likelihood (Pearson scale)") is null);
        Assert.AreEqual(1, summary.Model.PvalueCells.Count);
        var observed = Table(output, "table-regression-diagnostic-rows");
        Near(weighted ? [0, .5, -2, .5] : [.1, .7, -1.7, .9],
            Column(observed, "Response residual").Cast<double>());
        Assert.AreEqual(2.0, Column(observed, "Leverage").Cast<double>().Sum(), 2e-13);
        Assert.AreEqual(weighted ? 5 : 4.5, (double)Column(Table(output, "table-regression-new-predictions"), "Predicted response").Single()!, 2e-13);
        var packet = BasicRegressionWorkerContract.Capture(source, model, options, weighted ? 3 : -1, 2);
        var worker = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(packet));
        Assert.AreEqual(3, count.Main);
        foreach (var id in new[] {"table-gaussian-identity-fit", "table-regression-diagnostic-rows", "table-regression-new-predictions"})
            CollectionAssert.AreEqual(Table(output,id).Model.Values.Cast<object>().ToArray(), Table(worker,id).Model.Values.Cast<object>().ToArray());
        var encoded = PortableOutputCodec.WriteDocument(output);
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)));
        var plots = output.Artifacts.OfType<OutputPlotArtifact>().ToArray();
        Assert.AreEqual(3, plots.Length);
        Assert.AreEqual(!weighted, plots.Single(p => p.Id.EndsWith("influence", StringComparison.Ordinal)).Data.Available);
        Assert.AreEqual(3, count.Main);
        Capture(weighted ? "gaussian-weighted" : "gaussian-unweighted", output, source, prediction, packet,
            new { columns=model.PredictorColumnIndices, weight=weighted ? 3 : -1, offset=2, includeIntercept=true, alpha=.1 });
    }

    [DataTestMethod]
    [DataRow(false, false)]
    [DataRow(true, false)]
    [DataRow(true, true)]
    public void FractionalAndZeroWeightsPreservePhysicalDegreesAndOmissions(bool intercept, bool withWeights)
    {
        var source = SpecificationBuilderTests.Source(["Y","X","Offset","Weight"], [-2.5,-2,1.25,0], [1,-1,.25,.5],
            [null,2,7,5], [2.7,0,-1,1.25], [-3,1,.75,2], [-5,3,-.25,1.1], [1,4,0,1.5], [2,5,-.4,.75]);
        var config = Design();
        config.IncludeIntercept = intercept;
        var input = Prepare(source, config, withWeights ? 3 : -1, 2);
        var options = new GaussianIdentityAnalysisOptions(covariance:true).WithDiagnostics(new(true,true));
        var output = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(Id,input,options));
        Assert.IsFalse(output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Severity == OutputDiagnosticSeverity.Fault));
        Assert.AreEqual(1, input.Omissions.Count);
        var observed = Table(output,"table-regression-diagnostic-rows");
        CollectionAssert.AreEqual(input.Model.SourceRows.Select(row => row.WorksheetRow).ToArray(), Column(observed,"Source row").Cast<int>().ToArray());
        if (withWeights) Assert.AreEqual(0d, Column(observed,"Leverage").First());
        Assert.AreEqual(7-(intercept?2:1), Measure(Table(output,"table-gaussian-identity-fit"), "Residual degrees of freedom (physical rows minus rank)"));
        var packet = BasicRegressionWorkerContract.Capture(source,config,options,withWeights ? 3 : -1,2);
        Capture($"gaussian-fractional-{intercept}-{withWeights}", output, source, null, packet,
            new { columns=config.PredictorColumnIndices, weight=withWeights?3:-1, offset=2, includeIntercept=intercept, alpha=.05 });
    }

    [TestMethod]
    public void RangeAndPreparedMatchWithOmittedRolesAndAllOneWeights()
    {
        var source = SpecificationBuilderTests.Source(["Y","X"], [-2,-1], [1,0], [3,1], [7,2], [7,3]);
        var options = new GaussianIdentityAnalysisOptions(covariance:true).WithDiagnostics(new(true,true));
        var packet = BasicRegressionWorkerContract.Capture(source,null,options);
        var range = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(packet));
        var result = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(Id,Prepare(source,Design()),options));
        Near(Column(Table(range,"table-gaussian-identity-coefficients"),"Coefficient").Cast<double>(),
            Column(Table(result,"table-gaussian-identity-coefficients"),"Coefficient").Cast<double>());
        var withWeights = SpecificationBuilderTests.Source(["Y","X","Weight"], [-2,-1,1], [1,0,1], [3,1,1], [7,2,1], [7,3,1]);
        var zero = GaussianIdentityApplicationService.Run(Prepare(withWeights,Design(),2),new());
        Assert.IsNull(zero.WriteBlockReason, zero.WriteBlockReason);
        Near(Column(Table(range,"table-gaussian-identity-coefficients"),"Coefficient").Cast<double>(),zero.Coefficients);
        Capture("gaussian-range",range,source,null,packet,new {columns=new[]{1}, weight=-1,offset=-1,includeIntercept=true,alpha=.05});
    }

    [TestMethod]
    public void FactorRebasingAndTransformationPreservePredictions()
    {
        var source = SpecificationBuilderTests.Source([["Y","X","Factor","Offset","Weight"],
            ..Enumerable.Range(0,20).Select(i =>
            {
                var x = (i / 2 - 4.0) / 2;
                var group = i % 2;
                var off = (i % 5 - 2) / 8.0;
                var y = 1.1 + .2*x + .4*x*x + group*(.7 - .3*x) + off + (i % 3 - 1)*.14;
                return new object?[]{y,x,group==0?"Amber":"Violet",off,.5+(i%7)*.25};
            })]);
        var next = SpecificationBuilderTests.Source(["X","Factor","Offset"], [.25,"Violet",.2], [-.75,"Amber",-.1]);
        var options = new GaussianIdentityAnalysisOptions(covariance:true)
            .WithDiagnostics(new(true,true)).WithPrediction(new(next));
        var outputs = new List<OutputDocument>();
        foreach (var reference in new[]{1,2})
        {
            var design = new SpreadsheetModelParseOptions { PredictorColumnIndices=[1,2], CategoricalColumnIndices=[2],
                FormulaText=$"'X' + factor('Factor', ref={reference}) + 'X':factor('Factor', ref={reference}) + 'X'^2" };
            var result = SharedAnalysisApplicationService.RunDocument(Id,Prepare(source,design,4,3),options);
            Assert.AreEqual(0,result.Faults.Count);
            var output=OutputDocument.FromPreparedAnalysis(result);
            Assert.IsFalse(output.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a=>a.Severity==OutputDiagnosticSeverity.Fault));
            var packet=BasicRegressionWorkerContract.Capture(source,design,options,4,3);
            Capture($"gaussian-factor-{reference}",output,source,next,packet,
                new {columns=new[]{1,2}, weight=4,offset=3,includeIntercept=true,alpha=.05,reference});
            outputs.Add(output);
        }
        Near(Column(Table(outputs[0],"table-regression-diagnostic-rows"),"Fitted response").Cast<double>(),
            Column(Table(outputs[1],"table-regression-diagnostic-rows"),"Fitted response").Cast<double>());
        Near(Column(Table(outputs[0],"table-regression-new-predictions"),"Predicted response").Cast<double>(),
            Column(Table(outputs[1],"table-regression-new-predictions"),"Predicted response").Cast<double>());
    }

    [DataTestMethod]
    [DataRow(RegressionFamily.Poisson, RegressionLink.Identity, "regression.payload.invalid")]
    [DataRow(RegressionFamily.Gaussian, RegressionLink.Log, "regression.workflow.unavailable")]
    [DataRow(RegressionFamily.Gaussian, (RegressionLink)99, "regression.link.unknown")]
    public void FamilyAndHandlerRefusalsNeverInvokeFit(RegressionFamily family, RegressionLink link, string expected)
    {
        var source = Hand();
        var prepared = Prepare(source,Design(),3,2);
        var options = new GaussianIdentityAnalysisOptions(family:family, link:link);
        using var count = new FitCount();
        foreach (SpreadsheetAnalysisInput input in new SpreadsheetAnalysisInput[]{source,prepared})
            Assert.AreEqual(expected,SharedAnalysisApplicationService.RunDocument(Id,input,options).Faults.Single().Code);
        Assert.IsTrue(SharedAnalysisApplicationService.RunDocument(AnalysisIds.PoissonLog,source,options).Faults.Count>0);
        Assert.IsTrue(SharedAnalysisApplicationService.RunDocument(Id,prepared,new PoissonLogAnalysisOptions()).Faults.Count>0);
        var packet=JsonNode.Parse(BasicRegressionWorkerContract.Capture(source,Design(),new GaussianIdentityAnalysisOptions(),3,2))!.AsObject();
        packet["kind"]=2;
        Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(packet.ToJsonString()));
        Assert.AreEqual(0,count.Main);
        Assert.IsNull(GaussianIdentityApplicationService.Run(prepared,new()).WriteBlockReason);
        Assert.AreEqual(1,count.Main);
    }

    [TestMethod]
    public void FitHoldsAndPreflightAreDistinct()
    {
        using var count = new FitCount();
        var noRank = SpecificationBuilderTests.Source(["Y","X","Alias"],[1,2,2],[4,3,3],[2,4,4],[8,5,5]);
        Assert.IsFalse(GaussianIdentityApplicationService.Prepare(noRank,new() { PredictorColumnIndices=[1,2]}).Success);
        var noDf = SpecificationBuilderTests.Source(["Y","X"],[1,1],[2,2]);
        Assert.AreEqual("gaussian-identity.residual-df",GaussianIdentityApplicationService.Prepare(noDf,Design()).Validation.Issues.First().Code);
        var zeros = SpecificationBuilderTests.Source(["Y","X","W"],[1,1,0],[2,2,0],[3,3,0]);
        Assert.IsFalse(GaussianIdentityApplicationService.Prepare(zeros,Design(),2).Success);
        var stale = Prepare(Hand(),Design(),3,2);
        var prediction = new RegressionPredictionRequest(SpecificationBuilderTests.Source(["X"],[4]));
        var task = new GaussianIdentityAnalysisOptions().WithPrediction(prediction);
        Assert.AreEqual("regression.prediction.role",SharedAnalysisApplicationService.RunDocument(Id,stale,task).Faults.Single().Code);
        Assert.AreEqual(0,count.Main);
        var exact = SpecificationBuilderTests.Source(["Y","X"],[1,0],[1,1],[1,2],[1,3],[1,4]);
        var hold = GaussianIdentityApplicationService.Run(Prepare(exact,Design()),new());
        Assert.IsNotNull(hold.WriteBlockReason);
        Assert.AreEqual(1,count.Main);
        var limited = GaussianIdentityApplicationService.Run(stale,new(maximumIterations:1,epsilon:1e-40,initialValues:[0,0]));
        Assert.AreEqual(2,count.Main);
        if (limited.Status == RegressionConvergence.NotConverged)
        {
            Assert.IsNotNull(limited.WriteBlockReason);
            Assert.AreEqual(0,limited.Fitted.Count);
        }
        else Near([1,1.5],limited.Coefficients);
    }

    private static PreparedGaussianIdentityInput Prepare(SpreadsheetRangeData source, SpreadsheetModelParseOptions options,
        int weight = -1,int offset = -1)
    {
        var parsed = GaussianIdentityApplicationService.Prepare(source,options,weight,offset);
        Assert.IsTrue(parsed.Success,string.Join(" | ",parsed.Validation.Issues.Select(i=>i.Code+": "+i.Message)));
        return parsed.Data!;
    }

    private static OutputTableArtifact Table(OutputDocument document,string id) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(table=>table.Id==id);
    private static object? Measure(OutputTableArtifact table,string label) =>
        table.Model.Values[Enumerable.Range(1,table.RowCount-1).Single(i=>Equals(table.Model.Values[i,0],label)),1];
    private static IEnumerable<object?> Column(OutputTableArtifact table,string label)
    {
        var header=table.Model.TitleRows+table.Model.HeaderTopRows-1;
        var col=Enumerable.Range(0,table.ColumnCount).Single(j=>Equals(table.Model.Values[header,j],label));
        return Enumerable.Range(header+1,table.RowCount-header-1-table.Model.FooterRows).Select(i=>table.Model.Values[i,col]);
    }
    private static void Near(IEnumerable<double> expected,IEnumerable<double> actual)
    {
        var lhs=expected.ToArray();
        var rhs=actual.ToArray();
        Assert.AreEqual(lhs.Length,rhs.Length);
        for(var i=0;i<lhs.Length;i++) Assert.AreEqual(lhs[i],rhs[i],2e-12);
    }
    private static void Capture(string name,OutputDocument document,SpreadsheetRangeData source,SpreadsheetRangeData? prediction,
        string packet,object settings)
    {
        var folder=Environment.GetEnvironmentVariable("BESHSTAT_GAUSSIAN_IDENTITY_CAPTURES");
        if(string.IsNullOrEmpty(folder)) return;
        Directory.CreateDirectory(folder);
        var target=new SpreadsheetOutputTarget {Destination=SpreadsheetOutputDestination.CurrentWorksheet,
            WorksheetName=source.WorksheetName,StartRow=2,StartColumn=12};
        var plan=OutputPlanPresentation.Prepare(document,target,.05,PreferenceSnapshot.Defaults(),false);
        var plots=BlockedWorksheetPlots.PlacePreviews(document.Artifacts.OfType<OutputPlotArtifact>()
            .Select(AgreementWorksheetPlots.Preview).OfType<BlockedPlotPreview>().ToArray(),plan,3);
        var intent=new WriteIntent("gaussian-document","gaussian-plan",target,
            plan.Tables.Select(t=>new WriteRegion(t.ArtifactId,t.Bounds)).Concat(plots.Select(p=>new WriteRegion(p.ArtifactId,p.Bounds))),
            guards:plots.Select(p=>p.Bounds),workbookIdentity:"replace-with-pin",worksheetIdentity:source.WorksheetId);
        File.WriteAllText(Path.Combine(folder,name+".json"),JsonSerializer.Serialize(new
            {id=Id, source, prediction, document=PortableOutputCodec.WriteDocument(document),packet,settings,plan,plots,intent},
            new JsonSerializerOptions {IncludeFields=true, PropertyNamingPolicy=JsonNamingPolicy.CamelCase}));
    }
    private sealed class FitCount : IAppLogger, IDisposable
    {
        private readonly IAppLogger saved=CoreServices.Logger;
        public FitCount()=>CoreServices.Logger=this;
        public int Main {get;private set;}
        public void Debug(string message) { if(message.StartsWith("GLM.Fit start. family=Gaussian;",StringComparison.Ordinal)) Main++; }
        public void Trace(string message) { }
        public void Info(string message) { }
        public void Warn(string message) { }
        public void Error(string message) { }
        public void Error(Exception ex, string? message = null) { }
        public void WriteError(string message) { }
        public void WriteError(Exception ex, string message) { }
        public void Dispose()=>CoreServices.Logger=saved;
    }
}
