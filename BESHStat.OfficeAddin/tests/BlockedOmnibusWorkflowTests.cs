using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class BlockedOmnibusWorkflowTests
{
    internal static SpreadsheetRangeData Cochran() => SpecificationBuilderTests.Source(
        ["A", "B", "B"], [1, 0, 0], [1, 1, 0], [1, 0, 1], [0, 1, 0], [1, 1, 1], [0, 0, 0], [0, null, 1]);

    internal static SpreadsheetRangeData Skillings() => SpecificationBuilderTests.Source(
        ["A", "B", "C", "D"], [1, 3, null, 2], [2, null, 4, null], [null, 1, 3, null], [2, 4, 3, null],
        [null, null, 5, 4], [null, null, null, 8], [null, null, null, null]);

    [DataTestMethod]
    [DataRow(true, 1.5, .4723665527410147, 6)]
    [DataRow(false, 37d / 7, .152032060052424, 5)]
    public async Task ProductionRoutePreservesTypedOutputAndFreshConsent(bool binary, double stat, double probability, int n)
    {
        var source = binary ? Cochran() : Skillings();
        var descriptor = AnalysisCatalog.GetById(binary ? AnalysisIds.CochranQ : AnalysisIds.SkillingsMack);
        using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(descriptor, draft, book, host);
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        Assert.AreEqual(n, state.Preview!.Blocked!.Admitted);
        Assert.AreEqual(0, book.Writes);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(0, state.Plots.Count);
        var document = state.PreparedDocument!;
        var wire = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        var primary = document.Artifacts.OfType<OutputTableArtifact>().First().Model;
        Assert.AreEqual(stat, (double)primary.Values[1, 1], 2e-13);
        Assert.AreEqual(probability, (double)primary.Values[2, 1], 2e-14);
        Assert.AreEqual(1, primary.PvalueCells.Count);
        Reject(wire, json => json["blockedSubjects"]!["method"] = AnalysisIds.Friedman);
        Reject(wire, json => json["blockedSubjects"]!["cells"]![1]!["row"] = 99);
        Reject(wire, json => json["blockedSubjects"]!["probability"] = "0000000000000000");
        Reject(wire, json => json["blockedSubjects"]!["admitted"]![0] = 50);
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection!.ConfirmationRequired);
        await state.WriteAsync();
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
        var captures = Environment.GetEnvironmentVariable("BESHSTAT_BLOCKED_OMNIBUS_CAPTURES");
        if (!string.IsNullOrEmpty(captures))
        {
            Directory.CreateDirectory(captures);
            var file = binary ? "cochran-q" : "skillings-mack";
            var options = new JsonSerializerOptions(JsonSerializerDefaults.Web);
            File.WriteAllText(Path.Combine(captures, file + "-workflow.json"),
                JsonSerializer.Serialize(new { source, document = wire, plan = book.Plan, intent = book.Intent }, options));
        }
    }

    [DataTestMethod]
    [DataRow(true)]
    [DataRow(false)]
    public async Task UnavailableInferenceRemainsInspectableButCannotWrite(bool binary)
    {
        var source = binary
            ? SpecificationBuilderTests.Source(["A", "B", "C"], [0, 0, 0], [1, 1, 1])
            : SpecificationBuilderTests.Source(["A", "B", "C"], [1, 2, null], [2, 1, null]);
        using AnalysisOptionDraft draft = binary ? new CochranQOptionDraft() : new SkillingsMackOptionDraft();
        var id = binary ? AnalysisIds.CochranQ : AnalysisIds.SkillingsMack;
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(id), draft, book, new AnalysisPilotTests.Host());
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        await state.RunAsync();
        Assert.IsNotNull(state.AgreementWriteBlockReason);
        StringAssert.Contains(state.AgreementWriteBlockReason!, binary ? "both zero and one" : "C (column 4)");
        var table = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().First().Model;
        Assert.IsNull(table.Values[2, 1]);
        Assert.AreEqual(0, table.PvalueCells.Count);
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(0, book.Writes);
    }

    [TestMethod]
    public void BinaryValidationKeepsZerosAndRejectsAnInvalidResponseInAnIncompleteBlock()
    {
        var source = SpecificationBuilderTests.Source(["T", "T"], ["0", 1], [0, 0], [2, null]);
        var read = BlockedOmnibusApplicationService.Prepare(source, SpreadsheetHeaderMode.Required, true);
        Assert.IsFalse(read.Success);
        var excluded = read.Validation.Issues.Single(issue => issue.Code == "blocked.binary-required");
        Assert.AreEqual(6, excluded.WorksheetRow);
        Assert.AreEqual(2, excluded.WorksheetColumn);
        source.Rows[3][0] = SpreadsheetCellValue.NumberCell(1);
        read = BlockedOmnibusApplicationService.Prepare(source, SpreadsheetHeaderMode.Required, true);
        Assert.IsTrue(read.Success);
        Assert.AreEqual(0d, read.Data.Cell(0, 0).Response.Value);
        CollectionAssert.AreEqual(new[] { 0, 1 }, read.Data.IncludedSubjects.ToArray());
    }

    [DataTestMethod]
    [DataRow(true, 40, 4.248354255291589e-18)]
    [DataRow(false, 40, 4.248354255291589e-18)]
    [DataRow(true, 745, double.Epsilon)]
    [DataRow(false, 746, 0d)]
    public async Task CompiledTailTravelsToAConsentedNumericWrite(bool binary, int repetitions, double expected)
    {
        var row = binary ? new object?[] { 0, 0, 1 } : [1, 2, 3];
        var source = SpecificationBuilderTests.Source(new[] { new object?[] { "A", "B", "C" } }
            .Concat(Enumerable.Repeat(row, repetitions)).ToArray());
        var id = binary ? AnalysisIds.CochranQ : AnalysisIds.SkillingsMack;
        using var draft = new AnalysisEditorRegistry().Create(AnalysisCatalog.GetById(id))!.Draft;
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(id), draft, book,
            new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied });
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        await state.RunAsync();
        Assert.IsNull(state.AgreementWriteBlockReason);
        var wire = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        var primary = PortableOutputCodec.ReadDocument(wire).Artifacts.OfType<OutputTableArtifact>().First().Model;
        var actual = (double)primary.Values[2, 1];
        if (repetitions >= 745) Assert.AreEqual(expected, actual);
        else Assert.AreEqual(1d, actual / expected, 2e-12);
        Assert.AreEqual(1, primary.PvalueCells.Count);
        await state.InspectAsync();
        await state.WriteAsync();
        Assert.AreEqual(0, book.Writes);
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, $"'{source.WorksheetName}'!M2", "Results");
        await state.WriteAsync(true);
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(1, book.Writes);
        var captures = Environment.GetEnvironmentVariable("BESHSTAT_BLOCKED_OMNIBUS_CAPTURES");
        if (!string.IsNullOrEmpty(captures))
        {
            Directory.CreateDirectory(captures);
            var file = (binary ? "cochran-q" : "skillings-mack") + "-tail-" + repetitions;
            var options = new JsonSerializerOptions(JsonSerializerDefaults.Web);
            File.WriteAllText(Path.Combine(captures, file + "-workflow.json"),
                JsonSerializer.Serialize(new { source, document = wire, plan = book.Plan, intent = book.Intent }, options));
        }
    }

    private static void Reject(string wire, Action<JsonNode> mutation)
    {
        var node = JsonNode.Parse(wire)!;
        mutation(node);
        Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(node.ToJsonString()));
    }
}
