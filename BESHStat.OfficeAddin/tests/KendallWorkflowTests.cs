using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class KendallWorkflowTests
{
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById("nonparametric.kendall-rank-correlation");

    [TestMethod]
    public void RegisteredEditorSupportsSlovakDecimalAndRestoresInheritedDefaults()
    {
        using var draft = (KendallOptionDraft)new AnalysisEditorRegistry().Create(Descriptor)!.Draft;
        var culture = CultureInfo.GetCultureInfo("sk-SK");
        draft.FollowGlobalAlpha(.15);
        draft.SetLocalAlpha("0,10", culture);
        draft.IncludeDescriptive = false;
        Assert.AreEqual(.10, ((KendallCorrelationAnalysisOptions)draft.Snapshot()).Alpha);
        Assert.AreEqual("0,1", draft.LocalAlpha(culture));
        draft.Reset();
        Assert.AreEqual(.15, ((KendallCorrelationAnalysisOptions)draft.Snapshot()).Alpha);
        Assert.IsTrue(draft.IncludeDescriptive);
        Assert.IsTrue(draft.AlphaInherited);
    }

    [TestMethod]
    public void ManagedReaderAcceptsIndependentEncodingAndRejectsMalformedReciprocalCaptures()
    {
        var directory = Environment.GetEnvironmentVariable("BESHSTAT_KENDALL_JS_CAPTURES");
        if (string.IsNullOrEmpty(directory)) return;
        var valid = File.ReadAllText(Path.Combine(directory, "independent-document.json"));
        var document = PortableOutputCodec.ReadDocument(valid);
        var primary = document.Artifacts.OfType<OutputTableArtifact>().Single().Model;
        Assert.AreEqual(2 / Math.Sqrt(6), (double)primary.Values[2, 1]);
        Assert.AreEqual(4d / 6, (double)primary.Values[7, 1]);
        Assert.IsNull(primary.Values[4, 1]);
        var malformed = Directory.GetFiles(directory, "*-rejected.json");
        Assert.AreEqual(12, malformed.Length);
        foreach (var path in malformed)
            Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(File.ReadAllText(path)), Path.GetFileName(path));
    }

    [DataTestMethod]
    [DataRow("tied", 6, 8d/13, 84d/720, false)]
    [DataRow("untied", 6, 7d/15, 196d/720, true)]
    public async Task ValidateRunInspectAndWriteBindOneKendallDocument(string fixture, int n, double tau, double exact, bool heldNormal)
    {
        var sources = Sources(fixture);
        var host = PairedTTestWorkflowTests.HostFor(sources);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        using var draft = new KendallOptionDraft(new(.1, false));
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        PairedTTestWorkflowTests.SetReferences(state, sources);

        await state.ValidateAsync();
        Assert.IsTrue(state.Preview!.Valid, state.Code);
        Assert.AreEqual(n, state.Preview.Paired!.Admitted);
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(0, state.Plots.Count);
        Assert.AreEqual(1, state.Tables.Count);

        host.Occupancy = OutputOccupancy.Occupied;
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!M2", "Kendall results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync(true);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);

        var cells = workbook.Plan!.Tables[0].Cells.ToDictionary(cell => (cell.Row, cell.Column));
        Assert.AreEqual(n, cells[(1, 1)].Value.NumberValue!.Value);
        Assert.AreEqual(tau, cells[(2, 1)].Value.NumberValue!.Value, 2e-15);
        Assert.IsNotNull(cells[(3, 1)].Value.NumberValue);
        Assert.IsNotNull(cells[(3, 2)].Value.NumberValue);
        Assert.IsTrue(cells[(4, 1)].IsPValue);
        Assert.AreEqual("number", cells[(4, 1)].Value.Kind);
        if (!heldNormal)
            Assert.AreEqual(.10675413758032229, cells[(4, 1)].Value.NumberValue!.Value, 3e-15);
        Assert.IsTrue(cells[(7, 1)].IsPValue);
        Assert.AreEqual(exact, cells[(7, 1)].Value.NumberValue!.Value, 2e-15);

        var document = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        Assert.AreEqual(document, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(document)));
        Reject(document, json => json["kendall"]!["method"] = "spearman-midranks");
        Reject(document, json => json["kendall"]!["input"]!["candidateCount"] = 1);
        Reject(document, json => json["kendall"]!["input"]!["pairs"]![0]!["first"]!["worksheetRow"] = 30);
        Reject(document, json => json["kendall"]!["limits"]![0] = "7ff0000000000000");
        Reject(document, json => json["kendall"]!["normal"] = JsonNode.Parse("{\"lower\":\"3fe0000000000000\"}"));

        var directory = Environment.GetEnvironmentVariable("BESHSTAT_KENDALL_OFFICE_CAPTURES");
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
            File.WriteAllText(Path.Combine(directory, fixture + "-document.json"), document);
            var options = new JsonSerializerOptions(JsonSerializerDefaults.Web);
            File.WriteAllText(Path.Combine(directory, fixture + "-plan.json"), JsonSerializer.Serialize(workbook.Plan, options));
            File.WriteAllText(Path.Combine(directory, fixture + "-inputs.json"), JsonSerializer.Serialize(sources, options));
        }
    }

    private static void Reject(string document, Action<JsonNode> mutation)
    {
        var json = JsonNode.Parse(document)!;
        mutation(json);
        Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(json.ToJsonString()));
    }

    private static SpreadsheetRangeData[] Sources(string fixture) => fixture == "tied"
        ? [PairedTTestWorkflowTests.Column(1, 20, "X", 1d, 1d, 2d, 3d, 3d, 4d),
           PairedTTestWorkflowTests.Column(11, 20, "Y", 1d, 2d, 2d, 4d, 4d, 3d)]
        : [PairedTTestWorkflowTests.Column(1, 20, "X", 1d, 2d, 3d, 4d, 5d, 6d),
           PairedTTestWorkflowTests.Column(11, 20, "Y", 1d, 3d, 2d, 6d, 5d, 4d)];
}
