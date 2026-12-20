using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class TheilSenWorkflowTests
{
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById(AnalysisIds.TheilSenSimpleRegression);

    [DataTestMethod]
    [DataRow("tied", 1d, 0d, 6, 2, .01)]
    [DataRow("even", 71d / 40, 17d / 16, 6, 1, .10)]
    [DataRow("missing", 2d, 1d, 4, 1, .05)]
    public async Task ValidateRunInspectAndWriteRetainPointModelAndChart(string name, double slope, double intercept, int count, int ties, double alpha)
    {
        var sources = Sources(name);
        var host = PairedTTestWorkflowTests.HostFor(sources);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        using var draft = new TheilSenOptionDraft(new(alpha, true, SpreadsheetHeaderMode.Required));
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        PairedTTestWorkflowTests.SetReferences(state, sources);
        Assert.IsTrue(state.CanRun);
        await state.RunAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        Assert.AreEqual(count, state.Preview!.Paired!.Admitted);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual("analysis.completed", state.Code);
        var plot = state.Plots.Single();
        var prepared = plot.Data!.ScatterGeometry;
        Assert.AreEqual("Predictor", prepared.XAxisTitle);
        Assert.AreEqual("Response", prepared.YAxisTitle);
        var observed = prepared.Series[0];
        var fit = prepared.Series[1];
        Assert.AreEqual(count, observed.XValues.Length);
        Assert.AreEqual("Nonparametric Fit", fit.Name);
        CollectionAssert.AreEqual(new[] { observed.XValues.Min(), observed.XValues.Max() }, fit.XValues);
        foreach (var (x, y) in fit.XValues.Zip(fit.YValues))
            Assert.AreEqual(intercept + slope * x, y, 4e-15);
        var expectedRows = name == "missing" ? new[] { 21, 24, 25, 26 } : Enumerable.Range(21, count).ToArray();
        CollectionAssert.AreEqual(expectedRows.Select(row => "Row " + row).ToArray(), observed.Labels);
        var preview = state.PreviewPlot(plot)!;
        var svg = XDocument.Parse(preview.Svg);
        XNamespace ns = "http://www.w3.org/2000/svg";
        Assert.IsNotNull(svg.Root!.Element(ns + "desc"));
        Assert.AreEqual(count + 1, svg.Descendants(ns + "circle").Count());
        CollectionAssert.AreEqual(observed.Labels, svg.Descendants(ns + "circle").Select(c => c.Element(ns + "title")?.Value).OfType<string>().ToArray());
        var document = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        Assert.AreEqual(document, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(document)));
        Reject(document, json => json["theilSen"]!["xTies"] = 4);
        Reject(document, json => json["theilSen"]!["endpoints"]![1] = "3ff0000000000000");
        Reject(document, json => json["theilSen"]!["limits"]![0] = "7ff0000000000000");
        Reject(document, json => json["theilSen"]!["interval"] = "numeric");
        Reject(document, json => json["theilSen"]!["input"]!["pairs"]![0]!["first"]!["worksheetRow"] = 30);
        Reject(document, json => json["theilSen"]!["input"]!["pairs"]![1] = json["theilSen"]!["input"]!["pairs"]![0]!.DeepClone());
        Reject(document, json => json["theilSen"]!["slope"] = "7FF0000000000000");

        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!M2", "Theil-Sen results");
        host.Occupancy = OutputOccupancy.Occupied;
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync(true);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        var tables = workbook.Plan!.Tables;
        var cells = tables[0].Cells.ToDictionary(cell => (cell.Row, cell.Column));
        Assert.AreEqual((double)ties, cells[(2, 1)].Value.NumberValue!.Value);
        Assert.AreEqual(slope, cells[(3, 1)].Value.NumberValue!.Value, 2e-15);
        Assert.AreEqual(intercept, cells[(4, 1)].Value.NumberValue!.Value, 2e-15);
        var (lower, upper) = name switch
        {
            "tied" => (-1d, 2d),
            "even" => (1.25, 7d / 3),
            _ => (2d, 2d)
        };
        Assert.AreEqual(lower, cells[(6, 1)].Value.NumberValue!.Value);
        Assert.AreEqual(upper, cells[(7, 1)].Value.NumberValue!.Value);
        Assert.IsFalse(cells[(6, 1)].IsPValue);
        Assert.IsFalse(cells[(7, 1)].IsPValue);
        Assert.AreEqual(alpha, cells[(8, 1)].Value.NumberValue!.Value);
        Assert.IsTrue(host.Plots.Single().Bounds.StartRow > tables.Last().Bounds.EndRow);
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
        Capture(name, sources, document, workbook, host.Plots);
    }

    [TestMethod]
    public async Task NoSlopeRefusesValidationAndPreventsWrite()
    {
        var sources = new[] { PairedTTestWorkflowTests.Column(1, 21, 3d, 3d), PairedTTestWorkflowTests.Column(11, 21, 2d, 5d) };
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        using var draft = new TheilSenOptionDraft(new());
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, PairedTTestWorkflowTests.HostFor(sources));
        PairedTTestWorkflowTests.SetReferences(state, sources);
        await state.ValidateAsync();
        Assert.IsFalse(state.Preview!.Valid);
        StringAssert.Contains(state.Preview.Issues.First(issue => issue.Message is not null).Message!, "distinct");
        await state.RunAsync();
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanInspect);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task NarrowTranslatedAxisLabelsAndExactEndpointsRemainDistinct()
    {
        var next = Math.BitIncrement(1e300);
        var sources = new[]
        {
            PairedTTestWorkflowTests.Column(1, 20, "X", 1e300, next),
            PairedTTestWorkflowTests.Column(11, 20, "Y", 1e300, next)
        };
        using var draft = new TheilSenOptionDraft(new(.05, false, SpreadsheetHeaderMode.Required));
        await using var state = new AnalysisPilotState(Descriptor, draft, new AnalysisPilotTests.Workbook(sources[0]),
            PairedTTestWorkflowTests.HostFor(sources));
        PairedTTestWorkflowTests.SetReferences(state, sources);
        await state.ValidateAsync();
        await state.RunAsync();
        var plot = state.Plots.Single();
        var svg = state.PreviewPlot(plot)!.Svg;
        XNamespace ns = "http://www.w3.org/2000/svg";
        var labels = XDocument.Parse(svg).Descendants(ns + "text").Take(4).Select(element => element.Value).ToArray();
        Assert.AreNotEqual(labels[0], labels[1]);
        Assert.AreNotEqual(labels[2], labels[3]);
        CollectionAssert.AreEqual(new[] { 1e300, next }, plot.Data!.ScatterGeometry!.Series[1].YValues);
        var directory = Environment.GetEnvironmentVariable("BESHSTAT_THEIL_SEN_OFFICE_CAPTURES");
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
            File.WriteAllText(Path.Combine(directory, "narrow-translated.svg"), svg);
        }
    }

    [TestMethod]
    public void TableOnlyProjectionRetainsTheCompletedFitWithoutAddingAPlot()
    {
        var sources = Sources("tied");
        foreach (var source in sources) source.WorkbookId = "table-only-test";
        var input = new SpreadsheetPairedRangeInput(sources[0], sources[1]);
        var result = SharedAnalysisApplicationService.Run(AnalysisIds.TheilSenSimpleRegression, input,
            new TheilSenAnalysisOptions(.05, false, SpreadsheetHeaderMode.Required));
        var prepared = OutputDocument.FromPreparedAnalysis(result.Document);
        var tableOnly = OutputDocument.FromAnalysis(result.Document);
        var fromResult = OutputDocument.FromResult(result);
        Assert.AreEqual(1, prepared.Artifacts.OfType<OutputPlotArtifact>().Count());
        Assert.AreEqual(0, tableOnly.Artifacts.OfType<OutputPlotArtifact>().Count());
        var portable = PortableOutputCodec.WriteDocument(tableOnly);
        Assert.AreEqual(portable, PortableOutputCodec.WriteDocument(fromResult));
        var read = PortableOutputCodec.ReadDocument(portable);
        Assert.AreEqual(portable, PortableOutputCodec.WriteDocument(read));
        var table = read.Artifacts.OfType<OutputTableArtifact>().Single().Model;
        Assert.AreEqual(-1d, table.Values[6, 1]);
        Assert.AreEqual(2d, table.Values[7, 1]);
    }

    private static SpreadsheetRangeData[] Sources(string name) => name switch
    {
        "tied" => [PairedTTestWorkflowTests.Column(1, 20, "Predictor", 1d, 1d, 2d, 3d, 3d, 4d),
                   PairedTTestWorkflowTests.Column(11, 20, "Response", 1d, 2d, 2d, 4d, 4d, 3d)],
        "even" => [PairedTTestWorkflowTests.Column(1, 20, "Predictor", 1d, 1d, 2d, 3d, 5d, 8d),
                   PairedTTestWorkflowTests.Column(11, 20, "Response", 2d, 4d, 4d, 7d, 9d, 16d)],
        _ => [PairedTTestWorkflowTests.Column(1, 20, "Predictor", 0d, 2d, null, 3d, 3d, 5d),
              PairedTTestWorkflowTests.Column(11, 20, "Response", 1d, null, 5d, 7d, 7d, 11d)]
    };

    private static void Reject(string document, Action<JsonNode> mutation)
    {
        var json = JsonNode.Parse(document)!;
        mutation(json);
        Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(json.ToJsonString()));
    }

    private static void Capture(string name, SpreadsheetRangeData[] sources, string document,
        AnalysisPilotTests.Workbook workbook, IReadOnlyList<WorksheetPlot> plots)
    {
        var directory = Environment.GetEnvironmentVariable("BESHSTAT_THEIL_SEN_OFFICE_CAPTURES");
        if (string.IsNullOrEmpty(directory)) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, name + "-workflow.json"),
            JsonSerializer.Serialize(new { sources, document, plan = workbook.Plan, intent = workbook.Intent, plots },
                new JsonSerializerOptions(JsonSerializerDefaults.Web)));
        File.WriteAllText(Path.Combine(directory, name + ".svg"), plots.Single().Svg);
    }
}
