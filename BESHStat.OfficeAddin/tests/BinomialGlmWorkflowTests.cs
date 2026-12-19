using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class BinomialGlmWorkflowTests
{
    private const string Id = AnalysisIds.BinomialGlm;

    private static SpreadsheetRangeData HandRange() => SpecificationBuilderTests.Source(
        ["Y", "X"], [0, 0], [0, 0], [0, 0], [1, 0], [0, 1], [0, 1], [1, 1], [1, 1], [0, 2], [1, 2], [1, 2], [1, 2]);

    private static SpreadsheetModelParseOptions Design() => new()
        { PredictorColumnIndices = [1], Missing = SpreadsheetIncompleteObservationPolicy.Skip };

    [TestMethod]
    public void OfficeFamilyHasTwoLinksAndBothTypedShapesEnforceThePair()
    {
        Assert.IsNull(GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.BinomialId, null));
        Assert.IsNull(GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.BinomialId, RegressionLink.Probit));
        Assert.AreEqual("options.link", GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.BinomialId, RegressionLink.Identity).FieldPath);

        var source = HandRange();
        var prepared = BinomialGlmApplicationService.Prepare(source, Design());
        Assert.IsTrue(prepared.Success);
        foreach (var input in new SpreadsheetAnalysisInput[] { source, prepared.Data })
        {
            (BinomialGlmAnalysisOptions Options, string Code, string Field)[] invalidOptions = [
                (new(family: RegressionFamily.Poisson), "regression.payload.invalid", "options.family"),
                (new(link: RegressionLink.Identity), "regression.link.office-binomial", "options.link"),
                (new(link: RegressionLink.Log), "regression.link.office-binomial", "options.link"),
                (new(link: (RegressionLink)99), "regression.link.unknown", "options.link")
            ];
            foreach (var (options, code, field) in invalidOptions)
            {
                var invalid = SharedAnalysisApplicationService.RunDocument(Id, input, options);
                var fault = invalid.Faults.Single();
                Assert.AreEqual(code, fault.Code);
                Assert.AreEqual(field, fault.FieldPath);
                Assert.AreEqual(0, invalid.Tables.Count);
            }
        }
    }

    [DataTestMethod]
    [DataRow(RegressionLink.Logit)]
    [DataRow(RegressionLink.Probit)]
    public void BasicWorkerRoutesRoundTripAndRejectMixedPayloads(RegressionLink link)
    {
        var source = HandRange();
        var options = new BinomialGlmAnalysisOptions(covariance: true, link: link, classification: true, brier: true)
            .WithDiagnostics(new(true, true));
        foreach (var specification in new[] { null, Design() })
        {
            var wire = BasicRegressionWorkerContract.Capture(source, specification, options);
            var decoded = BasicRegressionWorkerContract.Decode(wire);
            Assert.AreEqual(BasicRegressionKind.BinomialGlm, decoded.Kind);
            Assert.AreEqual(link, decoded.Binomial!.Link);
            var result = BasicRegressionWorkerContract.Compute(decoded);
            Assert.IsFalse(result.Artifacts.OfType<OutputDiagnosticArtifact>().Any(a => a.Severity == OutputDiagnosticSeverity.Fault));
            Assert.IsTrue(result.Artifacts.OfType<OutputTableArtifact>().Any(a => a.Id == "table-binomial-glm-coefficients"));
            Assert.IsTrue(result.Artifacts.OfType<OutputPlotArtifact>().Any());
            var payload = PortableOutputCodec.WriteDocument(result);
            Assert.AreEqual(payload, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(payload)));

            var mixed = JsonNode.Parse(wire)!.AsObject();
            mixed["Gaussian"] = mixed["Binomial"]!["Fit"]!.DeepClone();
            Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(mixed.ToJsonString()));
        }
    }

    [TestMethod]
    public async Task ValidateRunInspectAndWriteThroughExistingConsentState()
    {
        using var fits = new FitCount();
        var source = HandRange();
        using var draft = new BinomialGlmOptionDraft(new());
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(Id), draft, workbook, host);
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1]);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        Assert.AreEqual(6, state.ValidatedBinomialGlm!.Model.Response.Count(y => y == 1d));
        Assert.AreEqual(0, state.Tables.Count);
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
        var inspected = state.PreparedDocument;
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, fits.Started);
        Assert.AreSame(inspected, state.PreparedDocument);

        draft.Link = RegressionLink.Probit;
        Assert.IsFalse(state.Current);
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
    }

    [TestMethod]
    public void ResetRestoresLogitAndValidatesClassificationInputs()
    {
        using var draft = new BinomialGlmOptionDraft(new());
        Assert.AreEqual(RegressionLink.Logit, draft.Link);
        Assert.IsFalse(draft.Classification);
        draft.Classification = true;
        draft.Threshold = "NaN";
        Assert.IsFalse(draft.HasValidThreshold);
        draft.Threshold = "";
        draft.Calibration = true;
        draft.CalibrationBins = "1";
        Assert.IsFalse(draft.HasValidBins);
        draft.Link = RegressionLink.Probit;
        draft.Reset();
        Assert.AreEqual(RegressionLink.Logit, draft.Link);
        Assert.AreEqual("0.5", draft.Threshold);
        Assert.AreEqual("10", draft.CalibrationBins);
        Assert.IsFalse(draft.Classification);
    }

    private sealed class FitCount : IAppLogger, IDisposable
    {
        private readonly IAppLogger previous = CoreServices.Logger;
        public FitCount() => CoreServices.Logger = this;
        public int Started { get; private set; }
        public int Completed { get; private set; }
        public void Debug(string message)
        {
            if (message.StartsWith("GLM.Fit start. family=Binomial;", StringComparison.Ordinal)) Started++;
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
