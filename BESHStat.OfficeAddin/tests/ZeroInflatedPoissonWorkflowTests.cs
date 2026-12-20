using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass, DoNotParallelize]
public sealed class ZeroInflatedPoissonWorkflowTests
{
    private const string Id = AnalysisIds.ZeroInflatedPoisson;

    [TestMethod]
    public void ForgedWorkerMessagesAndInvalidCountsNeverReachTheFitter()
    {
        using var fits = new FitCount();
        var source = ZeroInflatedPoissonWriterCaptureTests.Worked();
        var count = ZeroInflatedPoissonWriterCaptureTests.CountDesign();
        var zero = ZeroInflatedPoissonWriterCaptureTests.ZeroDesign();
        var options = new ZeroInflatedPoissonAnalysisOptions();

        foreach (var shape in new[] { GeeWorkerShape.Range, GeeWorkerShape.Prepared })
        {
            var packet = BasicRegressionWorkerContract.CaptureZip(source, count, zero, options, 3, shape);
            foreach (var field in new[] { "Version", "Shape", "Kind" })
            {
                var invalid = JsonNode.Parse(packet)!.AsObject();
                invalid[field] = 999;
                Assert.ThrowsException<JsonException>(() => BasicRegressionWorkerContract.Decode(invalid.ToJsonString()));
            }
            source.Rows[7][2] = SpreadsheetCellValue.BlankCell();
            source.Rows[9][0] = SpreadsheetCellValue.NumberCell(1.25);
            var badPacket = BasicRegressionWorkerContract.CaptureZip(source, count, zero, options, 3, shape);
            var result = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(badPacket));
            Assert.IsFalse(result.Artifacts.OfType<OutputTableArtifact>().Any());
            var diagnostics = result.Artifacts.OfType<OutputDiagnosticArtifact>().ToArray();
            CollectionAssert.AreEqual(shape == GeeWorkerShape.Range ? new[] { "count.response" } : new[] { "count.response", "zero.response" },
                diagnostics.Select(issue => issue.FieldPath).ToArray());
            foreach (var diagnostic in diagnostics)
            {
                Assert.AreEqual("zero-inflated-poisson.count", diagnostic.Code, shape.ToString());
                StringAssert.Contains(diagnostic.Message, "Worksheet row 12.");
            }
            Assert.AreEqual(0, fits.Started);
            source = ZeroInflatedPoissonWriterCaptureTests.Worked();
        }
    }

    [TestMethod]
    public async Task ConsentCoversOneInspectedDesignAndWritingNeverRefits()
    {
        using var fits = new FitCount();
        using var draft = new ZeroInflatedPoissonOptionDraft(new());
        var source = ZeroInflatedPoissonWriterCaptureTests.Worked();
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(Id), draft, workbook, host);
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1]);
        draft.ZeroSpecification.SetPredictors([2]);
        draft.Offset = 3;
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, $"{state.Code} {string.Join(" | ", state.Preview!.Issues.Select(issue => issue.Message))}");
        Assert.AreEqual(0, fits.Started);

        await state.RunAsync();
        Assert.IsTrue(state.CanInspect, state.Code);
        Assert.AreEqual(1, fits.Started);
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "B7", "ZIP Results");
        await state.InspectAsync();
        Assert.IsNotNull(state.Inspection);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, fits.Started);

        draft.ZeroSpecification.SetPredictors([]);
        Assert.IsFalse(state.CanInspect);
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, fits.Started);

        draft.ZeroStarts = "1, 2";
        await state.ValidateAsync();
        Assert.IsFalse(state.Preview!.Valid);
        await state.RunAsync();
        Assert.AreEqual(1, fits.Started);
        Assert.IsFalse(state.CanInspect);
    }

    private sealed class FitCount : IAppLogger, IDisposable
    {
        private readonly IAppLogger prior = CoreServices.Logger;
        private int started;
        public FitCount() => CoreServices.Logger = this;
        public int Started => Volatile.Read(ref started);
        public void Debug(string message)
        {
            if (message == "ZIP Office fit started.") Interlocked.Increment(ref started);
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
