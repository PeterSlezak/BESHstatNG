using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class PoissonLogWorkflowTests
{
    private static readonly IAnalysisDescriptor Descriptor = AnalysisCatalog.GetById(AnalysisIds.PoissonLog);
    private static PoissonLogOptionDraft Draft() => (PoissonLogOptionDraft)new AnalysisEditorRegistry().Create(Descriptor)!.Draft;

    [TestMethod]
    public async Task HandFitUsesOneInspectedResultAndTypedWrite()
    {
        var source = SpecificationBuilderTests.Source(["Y", "=X", "Unused"],
            [0, 0, null], [1, "0", null], [38, null, null], [2, 0, null], [1, 1, null], [2, 1, 5], [3, 1, null]);
        using var draft = Draft();
        Assert.AreEqual("50", draft.Iterations);
        Assert.IsFalse(draft.Residuals);
        Assert.IsFalse(draft.Covariance);
        Assert.IsFalse(draft.IterationDetails);
        draft.Residuals = draft.Covariance = draft.IterationDetails = true;
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Descriptor, draft, book,
            new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied });
        await Validate(state, draft, source, "'=X'");
        var model = state.ValidatedPoissonLog!;
        CollectionAssert.AreEqual(new[] {4, 5, 7, 8, 9, 10}, model.Model.SourceRows.Select(row => row.WorksheetRow).ToArray());
        Assert.AreEqual(6, model.Omissions.Single().Row.WorksheetRow);
        Assert.AreEqual(0, book.Writes);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsNull(state.AgreementWriteBlockReason);
        var doc = state.PreparedDocument!;
        await state.RunAsync();
        Assert.AreSame(doc, state.PreparedDocument);
        var wire = PortableOutputCodec.WriteDocument(doc);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        var tables = doc.Artifacts.OfType<OutputTableArtifact>().ToDictionary(artifact => artifact.Id, artifact => artifact.Model);
        var coefficients = tables["table-poisson-log-coefficients"];
        var start = LinearModelWorkflowTests.Body(coefficients);
        LinearModelWorkflowTests.Close(0, coefficients.Values[start, 1], 1e-8);
        LinearModelWorkflowTests.Close(Math.Log(2), coefficients.Values[start + 1, 1], 1e-8);
        LinearModelWorkflowTests.Close(Math.Sqrt(1.0 / 3), coefficients.Values[start, 2], 1e-8);
        LinearModelWorkflowTests.Close(Math.Sqrt(0.5), coefficients.Values[start + 1, 2], 1e-8);
        var rows = tables["table-poisson-log-rows"].Values;
        for (var i = 1; i <= 6; i++)
        {
            Assert.AreEqual(model.Model.SourceRows[i - 1].WorksheetRow, rows[i, 0]);
            LinearModelWorkflowTests.Close(i <= 3 ? 1 : 2, rows[i, 3], 1e-8);
        }
        await state.WriteResultsAsync();
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection!.ConfirmationRequired);
        await state.WriteAsync(false);
        Assert.AreEqual(0, book.Writes);
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, $"'{source.WorksheetName}'!M2", "Results");
        await state.WriteAsync(true);
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(1, book.Writes);
        await state.WriteAsync(true);
        Assert.AreEqual(1, book.Writes);
        LinearModelWorkflowTests.Capture("poisson-log-hand-workflow", new
        {
            source, document = wire, plan = book.Plan, intent = book.Intent,
            design = LinearModelWorkflowTests.Matrix(model.Model.DesignMatrix), model.Model.Response
        });
        draft.Iterations = "23";
        Assert.IsNull(state.PreparedDocument);
        draft.Reset();
        Assert.AreEqual("50", draft.Iterations);
        Assert.AreEqual("1E-06", draft.Epsilon);
        Assert.IsTrue(draft.Specification.IncludeIntercept);
        Assert.IsFalse(draft.Residuals || draft.Covariance || draft.IterationDetails);
        Assert.AreEqual(-1, draft.Offset);
        Assert.AreEqual(-1, draft.Weight);
    }

    [DataTestMethod]
    [DataRow(0.5, "poisson-log.count")]
    [DataRow(-1.0, "poisson-log.count")]
    [DataRow(9007199254740992.0, "poisson-log.count")]
    public async Task InvalidCountsNeverRun(double count, string issue)
    {
        var source = SpecificationBuilderTests.Source(["Y", "X"], [count, 0], [1, 1], [2, 2], [3, 3], [4, 4]);
        using var draft = Draft();
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Descriptor, draft, book, new AnalysisPilotTests.Host());
        await Validate(state, draft, source, "'X'", expectSuccess: false);
        Assert.IsTrue(state.Preview!.Issues.Any(i => i.Code == issue), string.Join(" | ", state.Preview.Issues.Select(i => i.Code)));
        await state.RunAsync();
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, book.Writes);
    }

    [TestMethod]
    public async Task TinyChiSquareTailIsRestoredAndWriteCompletes()
    {
        var source = SpecificationBuilderTests.Source(["Y", "X"], [0, 0], [1, 0], [2, 0], [90, 1], [100, 1], [110, 1]);
        using var draft = Draft();
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Descriptor, draft, book, new AnalysisPilotTests.Host());
        await Validate(state, draft, source, "'X'");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsNull(state.AgreementWriteBlockReason);
        var document = state.PreparedDocument!;
        var fit = document.Artifacts.OfType<OutputTableArtifact>().Single(row => row.Id == "table-poisson-log-fit").Model;
        var probability = (double)fit.Values[LinearModelWorkflowTests.Body(fit) + 6, 3];
        const double expected = 5.065239437009418e-86;
        Assert.IsTrue(probability > 0 && Math.Abs(probability / expected - 1) < 3e-12);
        await state.InspectAsync();
        await state.WriteResultsAsync();
        Assert.AreEqual(1, book.Writes);
        LinearModelWorkflowTests.Capture("poisson-log-tiny-corrected", new
        {
            source, document = PortableOutputCodec.WriteDocument(document), plan = book.Plan, intent = book.Intent, probability
        });
    }

    [TestMethod]
    public async Task WeightedOffsetWritesOnlyQualifiedStatistics()
    {
        var source = SpecificationBuilderTests.Source(["Y", "X", "Offset", "Weight"],
            [1, 0, 0, 1], [4, 1, Math.Log(2), 2], [3, 2, 0, 3], [7, 3, Math.Log(4), 4],
            [5, 4, Math.Log(2), 2], [4, 5, 0, 1], [11, 6, Math.Log(3), 1], [8, 7, Math.Log(2), 3]);
        using var draft = Draft();
        draft.Residuals = true;
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Descriptor, draft, book, new AnalysisPilotTests.Host());
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1]);
        draft.Offset = 2;
        draft.Weight = 3;
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun);
        await state.RunAsync();
        Assert.IsNull(state.AgreementWriteBlockReason);
        var document = state.PreparedDocument!;
        var fit = document.Artifacts.OfType<OutputTableArtifact>().Single(row => row.Id == "table-poisson-log-fit").Model;
        var start = LinearModelWorkflowTests.Body(fit);
        Assert.IsNull(fit.Values[start + 6, 1]);
        Assert.IsNull(fit.Values[start + 10, 1]);
        Assert.IsNull(fit.Values[start + 11, 1]);
        Assert.IsNull(fit.Values[start + 12, 1]);
        LinearModelWorkflowTests.Close(-14.3185870117268, fit.Values[start + 4, 1], 3e-12);
        await state.InspectAsync();
        await state.WriteResultsAsync();
        Assert.AreEqual(1, book.Writes);
        LinearModelWorkflowTests.Capture("poisson-log-weighted-corrected", new
        {
            source, document = PortableOutputCodec.WriteDocument(document), plan = book.Plan, intent = book.Intent
        });
    }

    [TestMethod]
    public async Task PositiveSmallChiSquareTailRemainsNumericThroughTheWriterPlan()
    {
        var source = SpecificationBuilderTests.Source(["Y", "X"], [0, 0], [1, 0], [2, 0], [14, 1], [15, 1], [16, 1]);
        using var draft = Draft();
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Descriptor, draft, book, new AnalysisPilotTests.Host());
        await Validate(state, draft, source, "'X'");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsNull(state.AgreementWriteBlockReason);
        var document = state.PreparedDocument!;
        var fit = document.Artifacts.OfType<OutputTableArtifact>().Single(row => row.Id == "table-poisson-log-fit").Model;
        var probability = (double)fit.Values[LinearModelWorkflowTests.Body(fit) + 6, 3];
        const double expected = 3.1231915304852322e-11;
        Assert.IsTrue(probability > 0 && Math.Abs(probability / expected - 1) < 1e-6);
        await state.InspectAsync();
        await state.WriteResultsAsync();
        Assert.AreEqual(1, book.Writes);
        LinearModelWorkflowTests.Capture("poisson-log-positive-tail", new
        {
            source, document = PortableOutputCodec.WriteDocument(document), plan = book.Plan, intent = book.Intent, probability
        });
    }

    [TestMethod]
    public async Task SingletonDesignDirectionWithholdsUnsupportedInfluence()
    {
        var source = SpecificationBuilderTests.Source(["Y", "X"], [1, 0], [2, 0], [4, 0], [0, 0], [3, 1]);
        using var draft = Draft();
        draft.Residuals = true;
        await using var state = new AnalysisPilotState(Descriptor, draft, new AnalysisPilotTests.Workbook(source),
            new AnalysisPilotTests.Host());
        await Validate(state, draft, source, "'X'");
        await state.RunAsync();
        Assert.IsNull(state.AgreementWriteBlockReason);
        var document = state.PreparedDocument!;
        var table = document.Artifacts.OfType<OutputTableArtifact>().Single(row => row.Id == "table-poisson-log-rows").Model;
        LinearModelWorkflowTests.Close(1, table.Values[5, 7], 4e-15);
        for (int col = 8; col <= 10; col++) Assert.IsNull(table.Values[5, col]);
        Assert.IsTrue(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(issue =>
            issue.Code == "poisson-log.unit-leverage"));
    }

    private static async Task Validate(AnalysisPilotState state, PoissonLogOptionDraft draft, SpreadsheetRangeData source,
        string formula, bool expectSuccess = true)
    {
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1]);
        draft.Specification.ManualFormula = true;
        draft.Specification.FormulaText = formula;
        await state.ValidateAsync();
        Assert.AreEqual(expectSuccess, state.Preview?.Valid == true && state.Current, $"{state.Code} {string.Join(" | ", state.Preview?.Issues.Select(i => i.Message) ?? [])}");
    }
}
