using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class WilcoxonWorkflowTests
{
    private const string AnalysisId = "nonparametric.wilcoxon-signed-rank";
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById(AnalysisId);
    private const string CaptureVariable = "BESHSTAT_WILCOXON_MANAGED_CAPTURES";
    private static string Bits(double value) => BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture);

    [TestMethod]
    public void DefaultsAndLocalizedAlphaFollowClampedSessionWithOverrideAndReset()
    {
        using var draft = (WilcoxonOptionDraft)new AnalysisEditorRegistry().Create(Descriptor)!.Draft;
        Assert.IsTrue(draft.IncludeSignTest);
        Assert.IsTrue(draft.IncludeDescriptive);
        Assert.IsTrue(draft.AlphaInherited);
        Assert.AreEqual(.05, ((WilcoxonSignedRankAnalysisOptions)draft.Snapshot()).Alpha);
        draft.FollowGlobalAlpha(.0005);
        Assert.AreEqual(.001, ((WilcoxonSignedRankAnalysisOptions)draft.Snapshot()).Alpha);
        draft.FollowGlobalAlpha(.15);
        var culture = CultureInfo.GetCultureInfo("sk-SK");
        Assert.AreEqual("0,15", draft.LocalAlpha(culture));
        draft.SetLocalAlpha("0,12", culture);
        draft.FollowGlobalAlpha(.2);
        Assert.IsFalse(draft.AlphaInherited);
        Assert.AreEqual(.12, ((WilcoxonSignedRankAnalysisOptions)draft.Snapshot()).Alpha);
        foreach (var invalid in new[] { "0", "0,0009", "1", "NaN", "Infinity" })
        {
            draft.SetLocalAlpha(invalid, culture);
            Assert.IsFalse(draft.IsValid, invalid);
        }
        draft.IncludeSignTest = false;
        draft.IncludeDescriptive = false;
        draft.Reset();
        Assert.IsTrue(draft.IncludeSignTest && draft.IncludeDescriptive && draft.AlphaInherited);
        Assert.AreEqual(.2, ((WilcoxonSignedRankAnalysisOptions)draft.Snapshot()).Alpha);
    }

    [DataTestMethod]
    [DataRow("missing", 4, 4, 8.5, .269294136719737, .375, true, true, false)]
    [DataRow("offset", 4, 4, 8.5, .26520539259150755, .375, false, true, true)]
    [DataRow("whole", 2, 2, 3d, .37109336952269756, .5, true, false, false)]
    [DataRow("tied", 9, 7, 16d, .798788307861741, 102d / 128, false, false, false)]
    [DataRow("positive", 6, 6, 21d, .036031686218234, 2d / 64, true, true, false)]
    [DataRow("reflected", 6, 6, 0d, .036031686218234, 2d / 64, true, false, false)]
    [DataRow("small", 4, 4, 10d, .100348246462291, .125, false, true, false)]
    [DataRow("zero", 4, 0, 0d, 1d, -1d, true, true, false)]
    [DataRow("exact-60", 60, 60, 1830d, 1.67132856965264e-11, 2d / 1152921504606846976d, true, false, false)]
    [DataRow("approximate-61", 61, 61, 1891d, 1.13917092524488e-11, -1d, false, true, false)]
    public async Task ValidatedPhysicalPairsProduceConsentedTableOnlyOutput(string fixture, int n, int m, double w, double p,
        double exact, bool sign, bool descriptive, bool newSheet)
    {
        var sources = Sources(fixture);
        using var draft = new WilcoxonOptionDraft(new()) { IncludeSignTest = sign, IncludeDescriptive = descriptive };
        if (fixture == "small") draft.SetAlpha(".11");
        var host = PairedTTestWorkflowTests.HostFor(sources);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        Select(state, sources, fixture);
        await state.ValidateAsync();
        Assert.IsTrue(state.Preview!.Valid, state.Code);
        Assert.AreEqual(n, state.Preview.Paired!.Admitted);
        var signs = state.Preview.Paired.Wilcoxon!;
        Assert.AreEqual(m, signs.Positive + signs.Negative);
        Assert.AreEqual(n - m, signs.Zero);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(1, host.PairedReads);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(2 + (sign ? 1 : 0) + (descriptive ? 1 : 0), state.Tables.Count);
        Assert.AreEqual(0, state.Plots.Count);
        var original = state.PreparedDocument!;
        host.Occupancy = newSheet ? OutputOccupancy.Empty : OutputOccupancy.Occupied;
        state.SetDestination(newSheet ? SpreadsheetOutputDestination.NewWorksheet : SpreadsheetOutputDestination.CurrentWorksheet,
            newSheet ? "A1" : "Input!M2", "Wilcoxon results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.AreSame(original, state.PreparedDocument);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync(newSheet ? null : true);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads, "All measurements use the paired source lease.");

        var plan = workbook.Plan!;
        Assert.AreEqual("table-wilcoxon-signed-rank", plan.Tables[0].ArtifactId);
        var cells = plan.Tables[0].Cells.Where(cell => cell.Column == 1).ToDictionary(cell => cell.Row);
        Assert.AreEqual((double)n, cells[1].Value.NumberValue!.Value);
        Assert.AreEqual((double)m, cells[2].Value.NumberValue!.Value);
        Assert.AreEqual(w, cells[3].Value.NumberValue!.Value);
        Assert.AreEqual(p, cells[5].Value.NumberValue!.Value, p * 3e-13);
        Assert.IsTrue(cells[5].IsPValue);
        Assert.AreEqual(plan.PvalueNumberFormat, cells[5].NumberFormat);
        Assert.IsFalse(cells[4].IsPValue);
        if (m == 0) Assert.AreEqual("blank", cells[4].Value.Kind);
        if (exact < 0)
        {
            Assert.AreEqual("blank", cells[6].Value.Kind);
            Assert.IsFalse(cells[6].IsPValue);
        }
        else
        {
            Assert.AreEqual(exact, cells[6].Value.NumberValue!.Value);
            Assert.IsTrue(cells[6].IsPValue && cells[7].IsPValue && cells[8].IsPValue);
        }
        if (fixture == "small")
        {
            Assert.IsTrue(cells[5].IsSignificant, "The selected .11 alpha, not session .05, styles this normal probability.");
            Assert.IsFalse(cells[6].IsSignificant);
        }
        Assert.IsTrue(plan.Tables[1].Cells.All(cell => !cell.IsPValue));
        Capture(fixture, original, plan, sources);
    }

    [DataTestMethod]
    [DataRow("first")]
    [DataRow("second")]
    [DataRow("header")]
    [DataRow("alpha")]
    [DataRow("sign")]
    [DataRow("descriptive")]
    [DataRow("target")]
    public async Task EditingEitherMeasurementOptionsOrTargetRetiresInspectedConsent(string edit)
    {
        var sources = Sources("missing");
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        using var draft = new WilcoxonOptionDraft(new());
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, PairedTTestWorkflowTests.HostFor(sources));
        Select(state, sources, "missing");
        await state.RunAsync();
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!M2", "Wilcoxon results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        switch (edit)
        {
            case "first": state.FirstPairedReference.Edit("Input!A20:A25"); break;
            case "second": state.SecondPairedReference.Edit("Input!K20:K25"); break;
            case "header": state.SetInterpretation(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.Required); break;
            case "alpha": draft.SetAlpha(".2"); break;
            case "sign": draft.IncludeSignTest = false; break;
            case "descriptive": draft.IncludeDescriptive = false; break;
            case "target": state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!N2", "Wilcoxon results"); break;
        }
        Assert.IsFalse(state.CanWrite);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task SubtractionOverflowIdentifiesTheOriginalPairAndPreventsRun()
    {
        var sources = new[] { Column(1, 20, "X", 1d, 1e308), Column(11, 20, "Y", 0d, -1e308) };
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        using var draft = new WilcoxonOptionDraft(new());
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, PairedTTestWorkflowTests.HostFor(sources));
        Select(state, sources, "missing");
        await state.ValidateAsync();
        Assert.IsFalse(state.Preview!.Valid);
        var issue = state.Preview.Issues.Single(item => item.Code == "wilcoxon.difference-nonfinite");
        Assert.AreEqual(22, issue.WorksheetRow);
        Assert.AreEqual(1, issue.WorksheetColumn);
        await state.RunAsync();
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task ManagedReaderRejectsPairedWitnessMutations()
    {
        var sources = Sources("missing");
        using var draft = new WilcoxonOptionDraft(new());
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, PairedTTestWorkflowTests.HostFor(sources));
        Select(state, sources, "missing");
        await state.RunAsync();
        var payload = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        var mutations = new Dictionary<string, Action<JsonObject>> {
            ["missing-witness"] = root => root.Remove("wilcoxon"),
            ["wrong-alpha"] = root => root["wilcoxon"]!["alpha"] = Bits(.10),
            ["wrong-role"] = root => root["wilcoxon"]!["pairs"]![0]!["first"]!["worksheetColumn"] = 11,
            ["wrong-row"] = root => root["wilcoxon"]!["pairs"]![0]!["second"]!["worksheetRow"] = 22,
            ["wrong-ordinal"] = root => root["wilcoxon"]!["pairs"]![0]!["originalOrdinal"] = 2,
            ["wrong-difference"] = root => root["wilcoxon"]!["pairs"]![0]!["difference"] = Bits(-3),
            ["wrong-rank"] = root => root["wilcoxon"]!["w"] = Bits(8),
            ["wrong-normal"] = root => root["wilcoxon"]!["normalP"] = Bits(.5),
            ["wrong-exact-total"] = root => root["wilcoxon"]!["exactCounts"]![3] = "15",
            ["wrong-label"] = root => root["wilcoxon"]!["firstName"] = Convert.ToBase64String(Encoding.Unicode.GetBytes("Other")),
            ["blank-role"] = root => root["artifacts"]![1]!["table"]!["pvalueCells"]!.AsArray().Add(new JsonObject { ["row"] = 3, ["column"] = 2 }),
            ["missing-supplement"] = root => root["artifacts"]!.AsArray().RemoveAt(2)
        };
        foreach (var (name, mutate) in mutations)
        {
            var root = JsonNode.Parse(payload)!.AsObject();
            mutate(root);
            var altered = root.ToJsonString();
            Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(altered), name);
            Capture("rejected-" + name + ".json", altered);
        }
    }

    [TestMethod]
    public void ManagedReaderReplaysIndependentJavaScriptDocumentsWhenSupplied()
    {
        var folder = Environment.GetEnvironmentVariable("BESHSTAT_WILCOXON_JS_CAPTURES");
        if (string.IsNullOrEmpty(folder))
        {
            var generic = new OutputDocument(Array.Empty<OutputArtifact>());
            Assert.AreEqual(0, PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(generic)).Artifacts.Count);
            return;
        }
        foreach (var name in new[] { "positive", "zero" })
        {
            var raw = File.ReadAllText(Path.Combine(folder, "accepted-" + name + ".json"));
            var restored = PortableOutputCodec.ReadDocument(raw);
            Assert.AreEqual(2, restored.Artifacts.OfType<OutputTableArtifact>().Count());
            Capture("reciprocal-" + name + ".json", PortableOutputCodec.WriteDocument(restored));
        }
        var rejected = Directory.GetFiles(folder, "rejected-*.json");
        Assert.IsTrue(rejected.Length > 0);
        foreach (var file in rejected)
            Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(File.ReadAllText(file)), file);
    }

    private static SpreadsheetRangeData[] Sources(string fixture) => fixture switch
    {
        "offset" => [Column(1, 20, 999d, 888d, 9d, 13d, 15d, 20d), Column(11, 22, 8d, 14d, 12d, 17d, 777d, 666d)],
        "whole" => [Column(1, 1, "X", 10d, null, 20d, 30d), Column(11, 1, "Y", 8d, 6d, null, 21d)],
        "tied" => Differences([0, 1, -1, 2, -2, 3, 3, -4, 0]),
        "positive" => Differences([1, 2, 3, 4, 5, 6]),
        "reflected" => Differences([1, 2, 3, 4, 5, 6]).Reverse().ToArray(),
        "small" => Differences([1, 2, 3, 4]),
        "zero" => Differences([0, -0.0, 0, 0]),
        "exact-60" => Differences(Enumerable.Range(1, 60).Select(value => (double)value).ToArray()),
        "approximate-61" => Differences(Enumerable.Range(1, 61).Select(value => (double)value).ToArray()),
        _ => PairedTTestWorkflowTests.WorkedPair()
    };

    private static SpreadsheetRangeData[] Differences(double[] differences) =>
        [Column(1, 20, new object?[] { "X" }.Concat(differences.Cast<object?>()).ToArray()),
            Column(11, 20, new object?[] { "Y" }.Concat(differences.Select(_ => (object?)0d)).ToArray())];

    private static SpreadsheetRangeData Column(int column, int first, params object?[] values) =>
        PairedTTestWorkflowTests.Column(column, first, values);

    private static void Select(AnalysisPilotState state, SpreadsheetRangeData[] sources, string fixture)
    {
        if (fixture == "offset") state.SetInterpretation(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.None);
        if (fixture == "whole")
        {
            state.FirstPairedReference.Edit("Input!A:A");
            state.SecondPairedReference.Edit("Input!K:K");
        }
        else PairedTTestWorkflowTests.SetReferences(state, sources);
    }

    private static void Capture(string fixture, OutputDocument document, OfficeOutputPlan plan, SpreadsheetRangeData[] sources)
    {
        var wire = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        Capture(fixture + "-document.json", wire);
        var options = new JsonSerializerOptions(JsonSerializerDefaults.Web);
        Capture(fixture + "-plan.json", JsonSerializer.Serialize(plan, options));
        Capture(fixture + "-inputs.json", JsonSerializer.Serialize(sources, options));
    }

    private static void Capture(string name, string body)
    {
        var directory = Environment.GetEnvironmentVariable(CaptureVariable);
        if (string.IsNullOrWhiteSpace(directory)) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, name), body);
    }
}
