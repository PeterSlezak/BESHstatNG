using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class GammaGlmWorkflowTests
{
    private const string Id = AnalysisIds.GammaGlm;

    private static SpreadsheetRangeData HandRange() => SpecificationBuilderTests.Source(
        ["Y", "X"], [1, 0], [2, 0], [3, 0], [2, 1], [4, 1], [6, 1]);

    private static SpreadsheetModelParseOptions Design() => new()
        { PredictorColumnIndices = [1], Missing = SpreadsheetIncompleteObservationPolicy.Skip };

    [TestMethod]
    public void BothTypedRoutesRejectInvalidLinksAndResponsesBeforeFit()
    {
        using var fits = new FitCount();
        var source = HandRange();
        var prepared = GammaGlmApplicationService.Prepare(source, Design());
        Assert.IsTrue(prepared.Success);
        Assert.IsNull(GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.GammaId, null));
        Assert.IsNull(GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.GammaId, RegressionLink.Log));
        foreach (var input in new SpreadsheetAnalysisInput[] { source, prepared.Data })
        {
            foreach (var link in new[] { RegressionLink.Identity, RegressionLink.Sqrt, RegressionLink.Power })
            {
                var invalid = SharedAnalysisApplicationService.RunDocument(Id, input, new GammaGlmAnalysisOptions(link: link));
                var fault = invalid.Faults.Single();
                Assert.AreEqual("regression.link.office-gamma", fault.Code);
                Assert.AreEqual("options.link", fault.FieldPath);
            }
        }

        source.Rows[1][1] = SpreadsheetCellValue.BlankCell();
        source.Rows[3][0] = SpreadsheetCellValue.NumberCell(0);
        foreach (var model in new[] { null, Design() })
        {
            var wire = BasicRegressionWorkerContract.Capture(source, model, new GammaGlmAnalysisOptions());
            var fault = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(wire))
                .Artifacts.OfType<OutputDiagnosticArtifact>().Single();
            Assert.AreEqual("regression.value.domain", fault.Code);
            Assert.AreEqual("primary.response", fault.FieldPath);
            StringAssert.Contains(fault.Message, "Worksheet row 6.");
        }
        Assert.AreEqual(0, fits.Started);
    }

    [DataTestMethod]
    [DataRow(RegressionLink.Inverse)]
    [DataRow(RegressionLink.Log)]
    public void BothWorkerShapesFitHandControlAndRejectMixedPayloads(RegressionLink link)
    {
        var source = HandRange();
        var options = new GammaGlmAnalysisOptions(covariance: true, link: link)
            .WithDiagnostics(new(true, true));
        foreach (var specification in new[] { null, Design() })
        {
            var wire = BasicRegressionWorkerContract.Capture(source, specification, options);
            var decoded = BasicRegressionWorkerContract.Decode(wire);
            Assert.AreEqual(BasicRegressionKind.GammaGlm, decoded.Kind);
            Assert.AreEqual(link, decoded.Gamma!.Link);
            var output = BasicRegressionWorkerContract.Compute(decoded);
            var faults = output.Artifacts.OfType<OutputDiagnosticArtifact>().Where(a => a.Severity == OutputDiagnosticSeverity.Fault).ToArray();
            Assert.AreEqual(0, faults.Length, string.Join(" | ", faults.Select(fault => fault.Message)));
            var table = output.Artifacts.OfType<OutputTableArtifact>().Single(a => a.Id == "table-gamma-glm-coefficients");
            Assert.AreEqual(link == RegressionLink.Inverse ? 0.5 : Math.Log(2), (double)table.Model.Values[1, 1], 2e-6);
            Assert.AreEqual(link == RegressionLink.Inverse ? -0.25 : Math.Log(2), (double)table.Model.Values[2, 1], 2e-6);
            Assert.IsTrue(output.Artifacts.OfType<OutputPlotArtifact>().Any());
            var payload = PortableOutputCodec.WriteDocument(output);
            Assert.AreEqual(payload, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(payload)));

            var mixed = JsonNode.Parse(wire)!.AsObject();
            mixed["Gaussian"] = mixed["Gamma"]!["Fit"]!.DeepClone();
            Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(mixed.ToJsonString()));
        }
    }

    [TestMethod]
    public async Task ConsentControlsWritesAndTheCompletedFitIsReused()
    {
        using var fits = new FitCount();
        var source = HandRange();
        using var draft = new GammaGlmOptionDraft(new());
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(Id), draft, workbook, host);
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1]);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        Assert.AreEqual(6, state.ValidatedGammaGlm!.Model.ObservationCount);
        Assert.AreEqual(0, fits.Started);

        await state.RunAsync();
        Assert.AreEqual(1, fits.Started);
        Assert.AreEqual(1, fits.Completed);
        Assert.IsTrue(state.CanInspect, state.Code);
        await state.InspectAsync();
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);

        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "B7", "Results");
        Assert.IsNull(state.Inspection);
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, fits.Started);

        draft.Link = RegressionLink.Log;
        Assert.IsFalse(state.Current);
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
        draft.Reset();
        Assert.AreEqual(RegressionLink.Inverse, draft.Link);
    }

    private sealed class FitCount : IAppLogger, IDisposable
    {
        private readonly IAppLogger previous = CoreServices.Logger;
        public FitCount() => CoreServices.Logger = this;
        public int Started { get; private set; }
        public int Completed { get; private set; }
        public void Debug(string message)
        {
            if (message.StartsWith("GLM.Fit start. family=Gamma;", StringComparison.Ordinal)) Started++;
            if (message.StartsWith("GLM.Fit completed.", StringComparison.Ordinal)) Completed++;
        }
        public void Trace(string message) { }
        public void Info(string message) { }
        public void Warn(string message) { }
        public void Error(string message) { }
        public void Error(Exception ex, string? message = null) { }
        public void WriteError(string message) { }
        public void WriteError(Exception ex, string message) { }
        public void Dispose() => CoreServices.Logger = previous;
    }
}
