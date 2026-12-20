using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class NegativeBinomial2WorkflowTests
{
    private const string Id = AnalysisIds.NegativeBinomial2;
    private static SpreadsheetRangeData Interior() => SpecificationBuilderTests.Source(
        ["Y", "X"], [0, 0], [0, 0], [1, 0], [3, 0], [6, 0], [0, 1], [1, 1], [2, 1], [7, 1], [10, 1]);
    private static SpreadsheetModelParseOptions Design() => new() { PredictorColumnIndices = [1] };

    [TestMethod]
    public void OfficeFamilyAvailabilityPreservesFixedAndDeferredContracts()
    {
        Assert.IsNull(GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.NegativeBinomial2Id, RegressionLink.Log));
        foreach (var link in new[] { RegressionLink.Identity, RegressionLink.Power })
            Assert.AreEqual("options.link", GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.NegativeBinomial2Id, link).FieldPath);
        Assert.IsNotNull(GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.FixedNegativeBinomialId, null));
        Assert.IsNull(GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.ZeroInflatedPoissonId, null));
        Assert.AreEqual("options.link", GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.ZeroInflatedPoissonId, RegressionLink.Log).FieldPath);
    }

    [TestMethod]
    public void ProtocolAndServiceRefusalsNeverInvokeTheEstimator()
    {
        using var fits = new FitCount();
        var source = Interior();
        var valid = NegativeBinomial2ApplicationService.Prepare(source, Design());
        Assert.IsTrue(valid.Success);
        var options = new NegativeBinomial2AnalysisOptions();
        var wire = BasicRegressionWorkerContract.Capture(source, Design(), options);
        var poissonWire = BasicRegressionWorkerContract.Capture(source, Design(), new PoissonLogAnalysisOptions());
        Assert.IsFalse(JsonNode.Parse(poissonWire)!.AsObject().ContainsKey("NegativeBinomial2"));
        foreach (var field in new[] {"Dispersion", "Family", "Link", "Classification", "EmIterations"})
        {
            var forged = JsonNode.Parse(wire)!.AsObject();
            forged["NegativeBinomial2"]!.AsObject().Add(field, 1);
            Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(forged.ToJsonString()));
        }
        foreach (var field in new[] {"Version", "Kind", "Shape"})
        {
            var forged = JsonNode.Parse(wire)!.AsObject();
            forged[field] = 99;
            Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(forged.ToJsonString()));
        }
        var badHeader = JsonNode.Parse(wire)!.AsObject();
        badHeader["Model"]!.AsObject()["Header"] = 99;
        Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(badHeader.ToJsonString()));
        var badPolicy = JsonNode.Parse(wire)!.AsObject();
        badPolicy["Model"]!["CellPolicy"]!.AsObject()["NumericText"] = 99;
        var policyFault = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(badPolicy.ToJsonString()))
            .Artifacts.OfType<OutputDiagnosticArtifact>().Single();
        Assert.AreEqual("options.cellPolicy", policyFault.FieldPath);
        var badMetadata = JsonNode.Parse(wire)!.AsObject();
        badMetadata["Source"]!.AsObject()["DateSystem"] = 99;
        var metadataFault = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(badMetadata.ToJsonString()))
            .Artifacts.OfType<OutputDiagnosticArtifact>().Single();
        Assert.AreEqual("selection", metadataFault.FieldPath);
        var impossibleRange = new SpreadsheetRangeData { RowCount = 0, ColumnCount = int.MaxValue };
        var shapeFault = SharedAnalysisApplicationService.RunDocument(Id, impossibleRange, options).Faults.Single();
        Assert.AreEqual("range.shape", shapeFault.Code);
        Assert.AreEqual("range", shapeFault.FieldPath);

        foreach (var input in new SpreadsheetAnalysisInput[] { source, valid.Data })
        {
            foreach (var invalid in new NegativeBinomial2AnalysisOptions[] {
                new(family: RegressionFamily.Poisson), new(link: RegressionLink.Identity), new(link: (RegressionLink)99),
                new(maximumIterations: 7), new(maximumIterations: int.MaxValue), new(epsilon: double.NaN), new(initialValues: [0]) })
                Assert.AreEqual(1, SharedAnalysisApplicationService.RunDocument(Id, input, invalid).Faults.Count);
            Assert.AreEqual(1, SharedAnalysisApplicationService.RunDocument(Id, input, new PoissonLogAnalysisOptions()).Faults.Count);
        }
        Assert.AreEqual(0, fits.Main);
        var result = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(wire));
        Assert.IsTrue(result.Artifacts.OfType<OutputTableArtifact>().Any(table => table.Id == "table-negative-binomial-2-fit"));
        Assert.AreEqual(1, fits.Main);
        var encoded = PortableOutputCodec.WriteDocument(result);
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)));
        Assert.AreEqual(1, fits.Main);
    }

    [TestMethod]
    public void WorkerFaultRetainsPhysicalRowAfterAnEarlierOmission()
    {
        using var fits = new FitCount();
        var source = Interior();
        source.Rows[1][0] = SpreadsheetCellValue.BlankCell();
        source.Rows[4][0] = SpreadsheetCellValue.NumberCell(-1);
        var model = Design();
        model.Missing = SpreadsheetIncompleteObservationPolicy.Skip;
        var options = new NegativeBinomial2AnalysisOptions();
        foreach (var shape in new SpreadsheetModelParseOptions?[] { null, model })
        {
            var wire = BasicRegressionWorkerContract.Capture(source, shape, options);
            var fault = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(wire))
                .Artifacts.OfType<OutputDiagnosticArtifact>().Single();
            Assert.AreEqual("negative-binomial-2.count", fault.Code);
            Assert.AreEqual("response", fault.FieldPath);
            StringAssert.Contains(fault.Message, "Worksheet row 7.");
        }
        Assert.AreEqual(0, fits.Main);
    }

    [TestMethod]
    public async Task ValidatedFitIsReusedAcrossDestinationInspectionAndExplicitWrite()
    {
        using var fits = new FitCount();
        using var draft = new NegativeBinomial2OptionDraft(new());
        var source = Interior();
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(Id), draft, workbook, host);
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1]);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, $"{state.Code} {string.Join(" | ", state.Preview!.Issues.Select(issue => issue.Message))}");
        Assert.AreEqual(0, fits.Main);
        await state.RunAsync();
        Assert.AreEqual(1, fits.Main);
        Assert.IsTrue(state.CanInspect, state.Code);
        await state.InspectAsync();
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "B7", "Results");
        Assert.IsNull(state.Inspection);
        Assert.AreEqual(1, fits.Main);
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, fits.Main);
    }

    [TestMethod]
    public async Task ProvenZeroCountGroupRefusalLeavesWorkbookUnchanged()
    {
        using var fits = new FitCount();
        using var draft = new NegativeBinomial2OptionDraft(new());
        var source = SpecificationBuilderTests.Source(["Y", "X"],
            [0, 0], [0, 0], [0, 0], [2, 0], [15, 0], [0, 1], [0, 1], [0, 1], [0, 1], [0, 1]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(Id), draft, workbook, host);
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1]);
        await state.ValidateAsync();
        Assert.IsFalse(state.Preview!.Valid);
        Assert.IsFalse(state.CanInspect);
        Assert.IsTrue(state.Preview!.Issues.Any(issue => issue.Code == "negative-binomial-2.zero-count-direction"));
        await state.RunAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(0, fits.Main);
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, workbook.Writes);
    }

    private sealed class FitCount : IAppLogger, IDisposable
    {
        private readonly IAppLogger prior = CoreServices.Logger;
        private int main;
        public FitCount() => CoreServices.Logger = this;
        public int Main => Volatile.Read(ref main);
        public void Debug(string message)
        {
            if (message == "NB2 Office fit started.") Interlocked.Increment(ref main);
        }
        public void Trace(string message) { }
        public void Info(string message) { }
        public void Warn(string message) { }
        public void Error(string message) { }
        public void Error(Exception ex, string? message = null) { }
        public void WriteError(string message) { }
        public void WriteError(Exception ex, string message) { }
        public void Dispose() => CoreServices.Logger = prior;
    }
}
