using System.IO.Compression;
using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using BESHStatNG.Core;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.CausalInference;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Web;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class WorksheetChartReviewTests
{
    [TestMethod]
    [DataRow("en")]
    [DataRow("sk")]
    public async Task MixedRetainedReportReviewsEachChoiceAndPublishesOnlyFinalRoutes(string locale)
    {
        var source = LoveInput();
        using var preferences = Preferences();
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser(locale), preferences);
        await strings.InitializeAsync();
        using var draft = new PsmOptionDraft(.05)
        {
            Treatment = "1", ScoreMethod = PsmScoreMethod.Supplied, Score = "3", Outcome = "4",
            Covariates = "2,5,6", IncludeOverlap = true
        };
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true));
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.PropensityScoreMatching),
            draft, workbook, host, strings: strings);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var retained = state.PreparedDocument;
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Mixed report");
        Assert.IsTrue(state.WorksheetChartDecisions.All(d => d.Outcome == strings["ChartReviewPending"]));

        await state.WriteResultsAsync();
        Assert.IsTrue(state.HasInspectedChartDecisions, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        var refused = state.WorksheetChartDecisions.Single(d => d.ArtifactId == "psm-love");
        var distribution = state.WorksheetChartDecisions.Single(d => d.ArtifactId == "psm-score-distribution");
        Assert.AreEqual(strings["ChartReviewOmitted"], refused.Outcome);
        StringAssert.Contains(refused.Reason!, strings["ChartReviewImageRefused"]);
        var geometry = locale == "sk" ? "Na zachovanie vzhľadu tohto grafu je potrebný statický obrázok."
            : "This plot needs a static picture to preserve its appearance.";
        StringAssert.Contains(refused.Reason!, geometry);
        Assert.AreEqual(strings["ChartReviewPreview"], refused.Preview);
        Assert.AreEqual(strings["ChartReviewXY"], distribution.Outcome);
        StringAssert.Contains(distribution.Fidelity!, strings["ChartReviewHelperSeries"]);
        Assert.IsFalse(host.Plots.Any(p => p.ArtifactId == refused.ArtifactId));
        Assert.AreEqual("office.xy", host.Plots.Single(p => p.ArtifactId == distribution.ArtifactId).Renderer);
        var html = await RenderReview(state, strings);
        StringAssert.Contains(html, "<summary>");
        StringAssert.Contains(html, "role=\"status\"");
        StringAssert.Contains(html, "aria-labelledby=\"worksheet-chart-review-heading\"");
        StringAssert.Contains(html, strings["ChartReviewOmitted"]);
        StringAssert.Contains(html, strings["ChartReviewImageRefused"]);
        StringAssert.Contains(html, geometry);
        Assert.IsFalse(html.Contains("ChartReview", StringComparison.Ordinal));
        var duplicate = state.DescribeCharts([
            new("first-id", "Same caption", true, null), new("second-id", "Same caption", false, null)], null, null);
        Assert.AreEqual("first-id", duplicate[0].ArtifactId);
        Assert.AreEqual("second-id", duplicate[1].ArtifactId);
        Assert.AreNotEqual(duplicate[0].Caption, duplicate[1].Caption);
        StringAssert.Contains(duplicate[0].Caption, locale == "sk" ? "(graf 1)" : "(plot 1)");
        Assert.AreEqual(strings["ChartReviewNoPreview"], duplicate[1].Preview);
        Console.WriteLine($"{locale} | {refused.Caption} | {refused.Outcome} | {refused.Reason} | {distribution.Outcome} | mutations=0");

        state.SetAllowChartImage(true);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        var picture = state.WorksheetChartDecisions.Single(d => d.ArtifactId == refused.ArtifactId);
        Assert.AreEqual(strings["ChartReviewPicture"], picture.Outcome);
        Assert.AreEqual(geometry, picture.Reason);
        StringAssert.Contains(picture.Fidelity!, strings["ChartReviewPictureFidelity"]);
        Assert.AreEqual("office.png", host.Plots.Single(p => p.ArtifactId == refused.ArtifactId).Renderer);
        Assert.AreEqual("office.xy", host.Plots.Single(p => p.ArtifactId == distribution.ArtifactId).Renderer);
        Console.WriteLine($"{locale} | {picture.Outcome} | {picture.Reason} | {picture.Fidelity} | route=office.png | mutations=0");

        var sizedPlot = state.Plots.Single(plot => plot.Id == refused.ArtifactId);
        Assert.IsTrue(state.SetChartSize(sizedPlot, "900", "520"));
        Assert.IsNull(state.Inspection);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        var resized = state.WorksheetChartDecisions.Single(d => d.ArtifactId == refused.ArtifactId);
        Assert.AreEqual(strings["ChartReviewPicture"], resized.Outcome);
        Assert.AreEqual(strings.Format("ChartWorksheetDimensions", 675, 390), resized.Dimensions);
        Assert.AreEqual("office.xy", host.Plots.Single(plot => plot.ArtifactId == distribution.ArtifactId).Renderer);

        if (locale == "sk")
        {
            var preview = state.PreviewPlot(sizedPlot)!;
            var worksheet = host.Plots.Single(plot => plot.ArtifactId == sizedPlot.Id);
            Assert.AreEqual(preview.Svg, worksheet.Svg);
            var dom = XElement.Parse(preview.Svg);
            var ns = dom.Name.Namespace;
            var labels = dom.Descendants(ns + "g").Where(node => (string?)node.Attribute("data-role") == "covariate-label").ToArray();
            CollectionAssert.AreEqual(new[] { "1", "2", "3" }, labels.Select(node => (string?)node.Attribute("data-row")).ToArray());
            CollectionAssert.AreEqual(new[] { "X", "Balanced", UndefinedCovariate }, labels.Select(node => node.Element(ns + "title")!.Value).ToArray());
            foreach (var label in labels) Assert.AreEqual(1, label.Elements(ns + "text").Count());
            var zeroY = (double)labels[1].Element(ns + "text")!.Attribute("y")! - 5;
            var undefinedY = (double)labels[2].Element(ns + "text")!.Attribute("y")! - 5;
            var marks = dom.Descendants(ns + "circle").ToArray();
            Assert.IsTrue(marks.Any(mark => Math.Abs((double)mark.Attribute("cy")! - zeroY) < .001));
            Assert.IsFalse(marks.Any(mark => Math.Abs((double)mark.Attribute("cy")! - undefinedY) < .001));
            var export = new { preview.Caption, preview.ArtifactId, preview.Description, preview.Svg, preview.Width, preview.Height, preview.SizeInPoints };
            Witness("love-request", new { export, plan = host.InspectedPlan, intent = host.InspectedCharts.Last().Intent, plots = host.Plots });
        }
        // The worksheet view must associate each observed size with the corresponding route.
        foreach (var malformed in new[] { "short", "reordered" })
        {
            host.InspectPlots = (_, reply, _) =>
            {
                reply!.PlotDimensions = malformed == "short" ? [reply.PlotDimensions![0]] : reply.PlotDimensions!.Reverse().ToArray();
                return Task.FromResult<PilotReply?>(reply);
            };
            await state.InspectAsync();
            Assert.AreEqual("host.invalid-response", state.Code, malformed);
            Assert.IsNull(state.Inspection);
            await state.WriteAsync();
            Assert.AreEqual(0, workbook.Writes);
        }
        var beforeRetry = host.InspectedCharts.Count;
        host.InspectPlots = (plots, reply, _) => Task.FromResult(plots.Any(plot => plot.Renderer == "office.png")
            ? new PilotReply { Code = "output.chart-image-unavailable", ChartArtifactId = refused.ArtifactId } : reply);
        await state.InspectAsync();
        Assert.AreEqual(beforeRetry + 2, host.InspectedCharts.Count);
        Assert.AreEqual("office.xy", host.Plots.Single().Renderer);
        Assert.AreEqual(distribution.ArtifactId, host.Plots.Single().ArtifactId);
        var failedPicture = state.WorksheetChartDecisions.Single(d => d.ArtifactId == refused.ArtifactId);
        Assert.AreEqual(strings["ChartReviewOmitted"], failedPicture.Outcome);
        StringAssert.Contains(failedPicture.Reason!, geometry);
        StringAssert.Contains(await RenderReview(state, strings), strings["PortableChartImageFailed"]);
        Assert.AreEqual(0, workbook.Writes);
        host.InspectPlots = null;

        state.SetTablesOnly(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation);
        Assert.IsTrue(state.WorksheetChartDecisions.All(d => d.Outcome == strings["ChartReviewOmitted"] &&
            d.Reason == strings["ChartReviewTablesChosen"]));
        Assert.AreEqual(strings["ChartReviewPreview"], state.WorksheetChartDecisions.Single(d => d.ArtifactId == refused.ArtifactId).Preview);
        Assert.AreEqual(0, workbook.Writes);
        var tableInspection = state.Inspection!.Intent;
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes, state.Code);
        Assert.AreSame(tableInspection, workbook.Intent);
        Assert.IsTrue(workbook.Plan!.Tables.Any(table => table.ArtifactId == "psm-love-data"));
        Assert.IsFalse(workbook.Intent!.Regions.Any(part => part.ArtifactId == refused.ArtifactId || part.ArtifactId == distribution.ArtifactId));
        Console.WriteLine($"{locale} | {strings["ChartReviewOnlyTables"]} | {state.Code} | mutations=1");

        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Mixed with picture");
        state.SetAllowChartImage(true);
        await state.InspectAsync();
        Assert.AreEqual(1, workbook.Writes);
        await state.WriteAsync();
        Assert.AreEqual(2, workbook.Writes, state.Code);
        CollectionAssert.IsSubsetOf(new[] { refused.ArtifactId, distribution.ArtifactId },
            state.WriteOutcome!.ConfirmedWritten.Select(region => region.ArtifactId).ToArray());
        Assert.AreSame(retained, state.PreparedDocument);
        Assert.AreEqual(1, workbook.Reads);
        Console.WriteLine($"{locale} | office.xy + office.png | {state.Code} | mutations=2");
    }

    private const string UndefinedCovariate = "Žilina & <Sever>";
    private static SpreadsheetRangeData LoveInput()
    {
        var source = MixedChartPublicationTests.Worksheet(11, 1, [
            ["T", "X", "Score", "Y", UndefinedCovariate, "Balanced"],
            [1, 2, .2, 8, 1, 1], [0, 1, .18, 5, 1, 1], [1, 0, .3, 0, 1, 1],
            [1, 4, .8, 13, 1, 3], [0, 3, .77, 9, 1, 3], [0, 1, .1, 0, 1, 1], [0, 2, .46, 100, 1, 2]]);
        source.Rows[3][1] = SpreadsheetCellValue.BlankCell();
        source.Rows[6][0] = SpreadsheetCellValue.BlankCell();
        return source;
    }

    private static readonly JsonSerializerOptions BridgeJson = new(JsonSerializerDefaults.Web);
    private static string? CorrectionEvidence => Environment.GetEnvironmentVariable("BESH_1008_EX_EVIDENCE");

    private static void Witness(string name, object payload)
    {
        var actual = JsonSerializer.SerializeToElement(payload, BridgeJson);
        using var file = File.OpenRead(Path.Combine(AppContext.BaseDirectory, name + ".json.gz"));
        using var content = new GZipStream(file, CompressionMode.Decompress);
        using var document = JsonDocument.Parse(content);
        foreach (var property in actual.EnumerateObject().Where(property => property.Name != "intent"))
            Assert.IsTrue(JsonElement.DeepEquals(document.RootElement.GetProperty(property.Name), property.Value), property.Name);
        if (CorrectionEvidence is { } dir) File.WriteAllText(Path.Combine(dir, name + ".json"), actual.GetRawText());
    }

    [TestMethod]
    public async Task OversizedPlotReinspectionKeepsTheEditableSibling()
    {
        var workbook = new AnalysisPilotTests.Workbook(LoveInput());
        var host = new PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true));
        using var draft = new PsmOptionDraft(.05)
        {
            Treatment = "1", ScoreMethod = PsmScoreMethod.Supplied, Score = "3", Outcome = "4",
            Covariates = "2,5,6", IncludeOverlap = true
        };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.PropensityScoreMatching), draft, workbook, host);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var retained = state.PreparedDocument;
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "'Input'!J6", "Placement test");
        state.SetChartPlacement(ChartPlacement.Below);
        state.SetAllowChartImage(true);
        var a = state.Plots.Single(plot => plot.Id == "psm-love");
        var b = state.Plots.Single(plot => plot.Id == "psm-score-distribution");
        Assert.IsTrue(state.SetChartSize(b, "640", "360"));
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Assert.IsTrue(state.SetChartSize(a, "4000", "600"));
        Assert.IsNull(state.Inspection);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);

        var bridgePath = CorrectionEvidence is { } dir ? Path.Combine(dir, "placement-replies.json") : "";
        if (!File.Exists(bridgePath)) bridgePath = Path.Combine(AppContext.BaseDirectory, "placement-replies.json");
        using var bridge = JsonDocument.Parse(File.ReadAllText(bridgePath));
        host.InspectPlots = (_, _, _) => Task.FromResult<PilotReply?>(new() { Code = "output.chart-placement-unavailable" });
        await state.InspectAsync();
        Assert.AreEqual("output.chart-placement-unavailable", state.Code);
        Assert.IsNull(state.Inspection);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);

        var before = host.InspectedCharts.Count;
        host.InspectPlots = (plots, _, _) =>
        {
            var intent = host.InspectedCharts.Last().Intent;
            if (plots.Count == 2)
            {
                Witness("placement-request", new { plan = host.InspectedPlan, intent, plots });
                return Task.FromResult(bridge.RootElement.GetProperty("oversizedLast").Deserialize<PilotReply>(BridgeJson));
            }
            var published = bridge.RootElement.GetProperty("survivor").Deserialize<PilotReply>(BridgeJson)!;
            Assert.IsTrue(published.ChartInspection!.PlotIds.SequenceEqual(plots.Select(plot => plot.ArtifactId)));
            published.ChartInspection = PortableChartTests.InspectionIdentity(intent, published.ObservationIdentity!, plots);
            return Task.FromResult<PilotReply?>(published);
        };
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        var attempts = host.InspectedCharts.Skip(before).ToArray();
        Assert.AreEqual(2, attempts.Length);
        CollectionAssert.AreEqual(new[] { b.Id, a.Id }, attempts[0].Plots.Select(plot => plot.ArtifactId).ToArray());
        CollectionAssert.AreEqual(new[] { b.Id }, attempts[1].Plots.Select(plot => plot.ArtifactId).ToArray());
        var omitted = state.WorksheetChartDecisions.Single(plot => plot.ArtifactId == a.Id);
        Assert.AreEqual("Omitted", omitted.Outcome);
        StringAssert.Contains(omitted.Reason!, "does not fit");
        var kept = state.WorksheetChartDecisions.Single(plot => plot.ArtifactId == b.Id);
        StringAssert.Contains(kept.Dimensions!, "480 × 270");
        Assert.AreEqual(3, kept.Bindings.Count);
        var source = bridge.RootElement.GetProperty("survivor").GetProperty("chartSeriesSources").GetProperty(b.Id)
            .Deserialize<PilotChartSeriesSource>(BridgeJson)!;
        var series = source.Series![0];
        StringAssert.Contains(kept.Bindings[1], $"J{series.X.StartRow}:J{series.X.EndRow}");
        StringAssert.Contains(kept.Bindings[1], $"K{series.Y.StartRow}:K{series.Y.EndRow}");

        var reversed = attempts[0].Plots.Reverse().ToArray();
        var replayed = new List<string[]>();
        var replanned = await PortableWorksheetCharts.InspectAsync(excluded =>
            new(reversed.Where(plot => !excluded.ContainsKey(plot.ArtifactId)).ToArray(), []),
            plots => attempts[plots.Count == 2 ? 0 : 1].Intent,
            (plots, _) =>
            {
                replayed.Add(plots.Select(plot => plot.ArtifactId).ToArray());
                var name = plots.Count == 2 ? "oversizedFirst" : "survivor";
                return Task.FromResult(bridge.RootElement.GetProperty(name).Deserialize<PilotReply>(BridgeJson));
            }, default);
        Assert.AreEqual(2, replayed.Count);
        CollectionAssert.AreEqual(new[] { a.Id, b.Id }, replayed[0]);
        CollectionAssert.AreEqual(new[] { b.Id }, replayed[1]);
        Assert.AreEqual(b.Id, replanned.Charts.Plots.Single().ArtifactId);
        Assert.AreEqual("workbook.ok", replanned.Observation!.Code);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes, state.Code);
        Assert.IsTrue(workbook.Plan!.Tables.Any(table => table.ArtifactId == "psm-love-data"));
        Assert.IsTrue(workbook.Plan.Tables.Count >= 2);
        Assert.IsTrue(workbook.Intent!.Regions.Any(part => part.ArtifactId == b.Id));
        Assert.IsFalse(workbook.Intent.Regions.Any(part => part.ArtifactId == a.Id));
        Assert.AreSame(retained, state.PreparedDocument);
        Assert.AreEqual(1, workbook.Reads);
        Console.WriteLine($"{omitted.Caption} | {omitted.Reason} | {kept.Dimensions} | {string.Join(" | ", kept.Bindings)} | writes={workbook.Writes}");
    }

    [TestMethod]
    public async Task EmptyColumnReviewRejectsLateAndInvalidRoutesBeforeWriting()
    {
        var source = MixedChartPublicationTests.Worksheet(2, 2, [["Group"], ["Red"], ["Blue"], ["Red"]]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true) { Columns = true });
        using var draft = new DistributionPlotDraft(SpreadsheetAnalysisKind.CategoricalHistogram);
        draft.Update(options => options.DiscreteFrequencies = true);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.CategoricalHistogram), draft, workbook, host);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "Categories");
        var retained = state.PreparedDocument;
        var ready = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        host.InspectPlots = async (_, reply, _) => { ready.SetResult(); await release.Task; return reply; };
        var late = state.WriteResultsAsync();
        await ready.Task.WaitAsync(TimeSpan.FromSeconds(5));
        state.SetAllowChartImage(true);
        release.SetResult();
        await late;
        Assert.IsNull(state.Inspection);
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsFalse(state.HasInspectedChartDecisions);
        state.SetAllowChartImage(false);
        foreach (var invalid in new[] { "missing", "extra", "unknown", "wrong", "unpermitted", "no-sources",
            "wrong-helper", "joint-shift", "joint-shape", "series-column", "target", "observation", "orphan-helper" })
        {
            host.InspectPlots = (plots, reply, _) =>
            {
                var response = reply!;
                var id = plots.Single().ArtifactId;
                response.ChartRoutes = invalid switch
                {
                    "missing" => null,
                    "extra" => new Dictionary<string, string> { [id] = "office.columns", ["extra"] = "office.xy" },
                    "unknown" => new Dictionary<string, string> { ["unknown"] = "office.columns" },
                    "wrong" => new Dictionary<string, string> { [id] = "office.xy" },
                    "unpermitted" => new Dictionary<string, string> { [id] = "office.png" },
                    _ => response.ChartRoutes
                };
                if (invalid == "no-sources") response.ChartSeriesSources = null;
                if (invalid is "target" or "observation")
                    response.ChartInspection = invalid == "target" ? response.ChartInspection! with { WorksheetName = "Other" }
                        : response.ChartInspection! with { ObservationIdentity = "previous-inspection" };
                if (invalid == "orphan-helper")
                    response.ChartDataBounds = [.. response.ChartDataBounds!, new OutputRectangle(120, 10, 123, 11)];
                if (invalid is "wrong-helper" or "joint-shift" or "joint-shape" or "series-column")
                {
                    var existing = response.ChartSeriesSources![id];
                    var block = existing.HelperBounds!;
                    var wrong = invalid switch
                    {
                        "joint-shape" => new OutputRectangle(block.StartRow, block.StartColumn, block.StartRow + 1, block.StartColumn + 3),
                        _ => new OutputRectangle(block.StartRow + 2, block.StartColumn, block.EndRow + 2, block.EndColumn)
                    };
                    var changed = invalid == "series-column"
                        ? existing with { Series = [existing.Series![0] with { Y = existing.Series[0].X }] }
                        : existing with { HelperBounds = wrong };
                    response.ChartSeriesSources = new Dictionary<string, PilotChartSeriesSource> { [id] = changed };
                    if (invalid is "joint-shift" or "joint-shape") response.ChartDataBounds = [wrong];
                }
                return Task.FromResult(reply);
            };
            var retired = host.RetiredOutputs;
            await state.InspectAsync();
            Assert.AreEqual("host.invalid-response", state.Code, invalid);
            Assert.IsNull(state.Inspection);
            Assert.IsFalse(state.ShowsEmptyConfirmation);
            Assert.IsFalse(state.HasInspectedChartDecisions);
            Assert.AreSame(retained, state.PreparedDocument);
            Assert.AreEqual(retired + 1, host.RetiredOutputs);
            await state.WriteAsync();
            Assert.AreEqual(0, workbook.Writes, invalid);
        }
        var json = new JsonSerializerOptions(JsonSerializerDefaults.Web);
        var request = JsonNode.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "categorical-review-writer-request.json")))!;
        host.InspectPlots = (plots, _, _) =>
        {
            var intent = host.InspectedCharts.Last().Intent;
            Assert.IsTrue(JsonNode.DeepEquals(request["plan"], JsonSerializer.SerializeToNode(host.InspectedPlan, json)));
            Assert.IsTrue(JsonNode.DeepEquals(request["plots"], JsonSerializer.SerializeToNode(plots, json)));
            var production = JsonSerializer.Deserialize<PilotReply>(
                File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "categorical-review-writer-reply.json")), json)!;
            production.ChartInspection = production.ChartInspection! with
            {
                PlanIdentity = intent.PlanIdentity, TargetIdentity = intent.TargetIdentity, WorkbookIdentity = intent.WorkbookIdentity
            };
            return Task.FromResult<PilotReply?>(production);
        };
        await state.WriteResultsAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        var decided = state.WorksheetChartDecisions.Single();
        Assert.AreEqual("Editable Excel column chart", decided.Outcome);
        StringAssert.Contains(decided.Fidelity!, "linked helper cells");
        Assert.AreEqual(8, host.InspectedCharts.Last().Plots.Single().Scatter!.HelperPositions);
        StringAssert.Contains(decided.Fidelity!, "Helper range G37:H40.");
        CollectionAssert.AreEqual(new[] { "Source worksheet Categories", "Frequency · categories G38:G39, values H38:H39" },
            decided.Bindings.ToArray());
        host.InspectPlots = null;
        Assert.AreEqual(0, workbook.Writes);
        state.DismissEmptyConfirmation();
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreSame(retained, state.PreparedDocument);
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "J100", "Categories");
        host.Occupancy = OutputOccupancy.Occupied;
        await state.WriteResultsAsync();
        Assert.IsTrue(state.Inspection!.ConfirmationRequired);
        Assert.IsTrue(state.HasInspectedChartDecisions);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync(false);
        Assert.AreEqual("output.cancelled", state.Code);
        Assert.AreEqual(0, workbook.Writes);
        host.Occupancy = OutputOccupancy.Empty;
        await state.InspectAsync();
        var intent = state.Inspection!.Intent;
        await state.WriteAsync();
        Assert.AreSame(intent, workbook.Intent);
        Assert.AreEqual(1, workbook.Writes, state.Code);
        Console.WriteLine($"{decided.Outcome} | {decided.Fidelity} | route=office.columns | late=0 | invalid=0 | dismissed=0 | final={workbook.Writes}");
    }

    [TestMethod]
    public async Task OrderedBindingsRejectSwappedHelpersAndUnrelatedReportCells()
    {
        const string tableId = "table-regression-diagnostic-rows";
        const string observed = "plot-regression-observed-fitted";
        const string residual = "plot-regression-residual-fitted";
        const string picture = "picture";
        const string linked = "helper-only";
        var data = new object[,] { { "Fitted response", "Observed response", "Response residual" },
            { 2d, 3d, 1d }, { 4d, 3d, -1d }, { 5d, 5d, 0d } };
        var (target, plan, _) = MixedChartPublicationTests.Output(new OutputDocument([
            new OutputTableArtifact(tableId, new ResultTableOutputModel(data, headerTopRows: 1)),
            new OutputTableArtifact("unrelated", new ResultTableOutputModel(data, headerTopRows: 1))]));
        var first = new NativeWorksheetSeries("Observed", [2, 4, 5], [3, 3, 5], "#25486E", false, true, false);
        var second = first with { Name = "Residual", Y = [1, -1, 0] };
        var additional = first with { Name = "Reference", Connect = true, Markers = false };
        WorksheetPlot Plot(string id, NativeWorksheetSeries[]? series, int row) =>
            new WorksheetPlot(id, id, id, "<svg/>", 420, 280, new(row, 7, row, 7))
            {
                Placement = ChartPlacement.Below, ReviewRoute = true, SizeInPoints = true, AllowStaticImage = true,
                LegacyImageOnly = series is null, HelperAllowance = 16,
                Scatter = series is null ? null : new("X", "Y", 0, 6, -2, 6, series)
            };
        WorksheetPlot[] plots = [Plot(observed, [first], 30), Plot(picture, null, 31),
            Plot(residual, [second, additional], 32), Plot(linked, [first], 33)];
        var intent = new WriteIntent("plan", "target", target.ToTarget(), plan.Tables.Select(table =>
            new WriteRegion(table.ArtifactId, table.Bounds)).Concat(plots.Select(plot => new WriteRegion(plot.ArtifactId, plot.Bounds))),
            workbookIdentity: "fixture");
        var expected = PortableChartTests.ChartReply(plan, intent, plots);
        var dataRow = plan.Tables[0].Bounds.StartRow + 1;
        var helperRow = plan.Tables[^1].Bounds.EndRow + 86;
        OutputRectangle Range(int row, int column) => new(row, column, row + 2, column);
        var x = Range(dataRow, 7);
        var observedLink = new PilotSeriesBinding(x, Range(dataRow, 8), TableArtifactId: tableId);
        var residualLink = new PilotSeriesBinding(x, Range(dataRow, 9), TableArtifactId: tableId);
        var firstBlock = new OutputRectangle(helperRow, 7, helperRow + 3, 8);
        var nextBlock = new OutputRectangle(helperRow + 5, 7, helperRow + 8, 8);
        var mixedSource = new PilotChartSeriesSource("report-and-helpers", firstBlock, tableId,
            [residualLink, new(Range(helperRow + 1, 7), Range(helperRow + 1, 8))]);
        var helperSource = new PilotChartSeriesSource("helpers", nextBlock, null,
            [new(Range(helperRow + 6, 7), Range(helperRow + 6, 8))]);
        var sources = new Dictionary<string, PilotChartSeriesSource>
        {
            [observed] = new("report", null, tableId, [observedLink]),
            [residual] = mixedSource, [linked] = helperSource
        };
        expected.ChartSeriesSources = sources;
        expected.ChartDataBounds = [firstBlock, nextBlock];

        bool Accepts() => WorksheetChartBindings.Matches(plots, plan, intent, expected, true);
        Assert.IsTrue(Accepts(), "A report-only plot and picture consume no backing, and two charts can share fitted report cells.");
        sources[residual] = mixedSource with { HelperBounds = nextBlock, Series = [residualLink, helperSource.Series![0]] };
        sources[linked] = helperSource with { HelperBounds = firstBlock, Series = [mixedSource.Series![1]] };
        expected.ChartDataBounds = [nextBlock, firstBlock];
        Assert.IsFalse(Accepts(), "Swapped equal-area and equal-shape blocks in both maps.");
        sources[linked] = helperSource;
        expected.ChartDataBounds = [nextBlock, nextBlock];
        Assert.IsFalse(Accepts(), "Duplicated block in both maps.");
        sources[residual] = mixedSource;
        expected.ChartDataBounds = [firstBlock, nextBlock];
        var decoy = plan.Tables[1].Bounds.StartRow + 1;
        sources[observed] = sources[observed] with { TableArtifactId = "unrelated",
            Series = [new(Range(decoy, 7), Range(decoy, 8), TableArtifactId: "unrelated")] };
        Assert.IsFalse(Accepts(), "An existing table with the same headers and values is still unrelated.");
        sources[observed] = new("report", null, tableId, [observedLink]);
        sources[residual] = mixedSource with { Series = [residualLink with { Y = observedLink.Y }, mixedSource.Series![1]] };
        Assert.IsFalse(Accepts(), "A wrong series column in the correct table.");
        sources[residual] = mixedSource;
        Assert.IsTrue(Accepts(), "Valid reinspection can use the same retained report.");
        Assert.IsFalse(WorksheetChartBindings.Matches(plots.Select(plot => plot with { HelperAllowance = 15 }).ToArray(),
            plan, intent, expected, true), "The two helpers share the remaining allowance.");
        Assert.IsFalse(WorksheetChartBindings.Matches([], plan, intent, new PilotReply { ChartDataBounds = [firstBlock] }, true),
            "A table-only response cannot retain chart backing.");
        sources[picture] = helperSource;
        Assert.IsFalse(Accepts(), "Pictures have no native source entry.");

        const string weightedResidual = "plot-regression-weighted-residual-fitted";
        const string weightedColumn = "Weighted residual (√weight × response residual)";
        var worksheet = SpecificationBuilderTests.Source(["Y", "X"], [5, 1], [8, 2], [7, 3], [10, 4], [14, 5],
            [10, 6], [18, 7], [14, 8], [24, 9], [16, 10]);
        using var draft = LinearModelWorkflowTests.NewDraft();
        draft.DiagnosticPlots = true;
        draft.FittedOutput = true;
        var book = new AnalysisPilotTests.Workbook(worksheet);
        var host = new PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true));
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.LinearModel), draft, book, host);
        await LinearModelWorkflowTests.Validate(state, draft, worksheet, "'X'", [1]);
        draft.DisplayedWeightMethod = LinearModelWeightMethod.AbsoluteResidualSd;
        draft.SetWeightingPredictors([1]);
        draft.AuxiliaryIntercept = false;
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var analysis = state.PreparedDocument;
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "Diagnostics");
        var wrongTable = true;
        host.InspectPlots = (inspectedPlots, reply, _) =>
        {
            var response = reply!;
            var output = host.InspectedPlan!;
            var table = output.Tables.Single(item => item.ArtifactId == tableId);
            OutputRectangle Column(string name)
            {
                var cell = table.Cells.Take(table.ColumnCount).Single(cell => cell.Value.TextValue == name);
                return new(table.Bounds.StartRow + 1, table.Bounds.StartColumn + cell.Column,
                    table.Bounds.EndRow, table.Bounds.StartColumn + cell.Column);
            }
            var helperRow = response.PlotBounds![^1].EndRow + 2;
            var helper = new OutputRectangle(helperRow, 7, helperRow + 2, 8);
            var weightedHelper = new OutputRectangle(helperRow + 4, 7, helperRow + 6, 8);
            response.ChartDataBounds = [helper, weightedHelper];
            response.ChartSeriesSources = inspectedPlots.ToDictionary(plot => plot.ArtifactId, plot =>
            {
                var (xName, yName) = plot.ArtifactId switch
                {
                    observed => ("Fitted response", "Observed response"),
                    residual => ("Fitted response", "Response residual"),
                    weightedResidual => ("Fitted response", weightedColumn),
                    _ => ("Leverage", "Cook distance")
                };
                var tableKey = wrongTable && plot.ArtifactId == observed ? output.Tables[0].ArtifactId : tableId;
                var report = new PilotSeriesBinding(Column(xName), Column(yName), TableArtifactId: tableKey);
                if (plot.ArtifactId is not (residual or weightedResidual))
                    return new PilotChartSeriesSource("report", null, tableKey, [report]);
                var reference = plot.ArtifactId == residual ? helper : weightedHelper;
                return new PilotChartSeriesSource("report-and-helpers", reference, tableKey,
                    [report, new(new(reference.StartRow + 1, 7, reference.EndRow, 7),
                        new(reference.StartRow + 1, 8, reference.EndRow, 8))]);
            });
            return Task.FromResult(reply);
        };
        await state.WriteResultsAsync();
        Assert.AreEqual("host.invalid-response", state.Code);
        Assert.IsNull(state.Inspection);
        Assert.IsFalse(state.HasInspectedChartDecisions);
        Assert.IsFalse(state.ShowsEmptyConfirmation);
        await state.WriteAsync();
        Assert.AreEqual(0, book.Writes);
        wrongTable = false;
        await state.WriteResultsAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Assert.AreEqual(4, host.Plots.Count);
        Assert.IsTrue(host.Plots.All(plot => state.WorksheetChartDecisions.Single(item => item.ArtifactId == plot.ArtifactId)
            .Outcome == "Editable Excel XY chart"));
        var weighted = state.WorksheetChartDecisions.Single(item => item.ArtifactId == weightedResidual);
        Assert.IsTrue(weighted.Bindings.Any(line => line.StartsWith(weightedColumn + " · X ", StringComparison.Ordinal)),
            string.Join(" | ", weighted.Bindings));
        StringAssert.Contains(weighted.Fidelity!, "both the written result table and linked helper cells");
        var bindings = state.WorksheetChartDecisions.Single(item => item.ArtifactId == observed).Bindings;
        Assert.IsTrue(bindings.Contains("Result table Fitted observations and source mapping"), string.Join(" | ", bindings));
        Console.WriteLine(string.Join(" | ", bindings));
        Console.WriteLine(string.Join(" | ", state.WorksheetChartDecisions.Single(item => item.ArtifactId == residual).Bindings));
        StringAssert.Contains(state.WorksheetChartDecisions.Single(item => item.ArtifactId == residual).Fidelity!,
            "both the written result table and linked helper cells");
        Assert.AreEqual(0, book.Writes);
        await state.WriteAsync();
        Assert.AreEqual(1, book.Writes);
        Assert.AreSame(analysis, state.PreparedDocument);
    }

    [TestMethod]
    [DataRow("en")]
    [DataRow("sk")]
    public async Task CategoricalCapabilityAndIntrinsicGeometryHaveDistinctLocalizedReasons(string locale)
    {
        using var preferences = Preferences();
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser(locale), preferences);
        await strings.InitializeAsync();
        var source = MixedChartPublicationTests.Worksheet(2, 2, [["Group"], ["Red"], ["Blue"], ["Red"]]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var fullProbe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true) { Columns = true };
        var host = new PortableChartTests.ChartHost(fullProbe);
        using var draft = new DistributionPlotDraft(SpreadsheetAnalysisKind.CategoricalHistogram);
        draft.Update(options => options.DiscreteFrequencies = true);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.CategoricalHistogram),
            draft, workbook, host, strings: strings);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Categories");
        await state.WriteResultsAsync();
        Assert.AreEqual("office.columns", host.Plots.Single().Renderer);
        Assert.AreEqual(0, workbook.Writes);

        host.Probe = fullProbe with { Columns = false };
        await state.InspectAsync();
        var decision = state.WorksheetChartDecisions.Single();
        Assert.AreEqual(strings["ChartReviewOmitted"], decision.Outcome);
        Assert.AreEqual(0, workbook.Writes);
        Console.WriteLine($"{locale} | {decision.Outcome} | {decision.Reason}");
        var capability = locale == "sk"
            ? "Toto prostredie Excelu v tomto umiestnení nepodporuje upraviteľné stĺpcové grafy."
            : "This Excel environment does not support editable column charts at this destination.";
        StringAssert.Contains(decision.Reason!, capability);
        StringAssert.Contains(await RenderReview(state, strings), capability);
        var permission = locale == "sk"
            ? "Môžete povoliť statický obrázok alebo zapísať dostupné výsledky bez tohto grafu."
            : "You can allow a static picture or write the available results without this plot.";
        StringAssert.Contains(decision.Reason!, permission);
        Assert.IsTrue(state.OffersImageFallback);

        var retained = state.PreparedDocument!;
        var (_, fit, survival, _) = MixedChartPublicationTests.Example(false);
        var category = retained.Artifacts.OfType<OutputPlotArtifact>().Single();
        var mixed = new OutputDocument([.. retained.Artifacts, fit, survival]);
        var (target, plan, prefix) = MixedChartPublicationTests.Output(mixed);
        PortableWorksheetCharts.Plan Plan(OfficeChartProbe probe, bool image,
            IReadOnlyDictionary<string, string>? exclusions = null) =>
            PortableWorksheetCharts.Prepare(prefix, target, plan, "mixed-review", probe, 10000, image, strings,
                ChartPlacement.Below, default, exclusions);
        var withoutColumn = Plan(host.Probe, false);
        Assert.IsFalse(withoutColumn.Plots.Any(plot => plot.ArtifactId == category.Id));
        Assert.AreEqual("office.xy", withoutColumn.Plots.Single(plot => plot.ArtifactId == fit.Id).Renderer);
        Assert.AreEqual("office.xy", Plan(fullProbe, false).Plots.Single(plot => plot.ArtifactId == survival.Id).Renderer);
        var withoutLegend = Plan(fullProbe with { LegendEntries = false }, false);
        Assert.IsFalse(withoutLegend.Plots.Any(plot => plot.ArtifactId == survival.Id));
        var legend = state.DescribeCharts([new(survival.Id, "Kaplan–Meier", true, null)], withoutLegend, null).Single();
        StringAssert.Contains(legend.Reason!, locale == "sk"
            ? "Toto prostredie Excelu nedokáže upraviť jednotlivé položky legendy, ktoré tento upraviteľný graf vyžaduje."
            : "This Excel environment cannot format the individual legend entries required by this editable chart.");
        Console.WriteLine($"{locale} | {legend.Outcome} | {legend.Reason}");

        host.Probe = host.Probe with { Image = false };
        await state.InspectAsync();
        Assert.IsFalse(state.OffersImageFallback);
        var unavailable = await RenderReview(state, strings);
        StringAssert.Contains(unavailable, capability);
        StringAssert.Contains(unavailable, strings["ChartReviewImageUnsupported"]);
        Assert.IsFalse(unavailable.Contains(permission, StringComparison.Ordinal));
        Assert.AreEqual(0, workbook.Writes);

        host.Probe = fullProbe;
        await state.InspectAsync();
        state.SetAllowChartImage(true);
        var attempts = 0;
        host.InspectPlots = (plots, reply, _) => Task.FromResult(++attempts == 1
            ? new PilotReply { Code = "output.chart-columns-unavailable", ChartArtifactId = category.Id }
            : reply);
        await state.WriteResultsAsync();
        Assert.AreEqual(2, attempts);
        Assert.AreEqual("office.png", host.Plots.Single().Renderer);
        var picture = state.WorksheetChartDecisions.Single();
        Assert.AreEqual(strings["ChartReviewPicture"], picture.Outcome);
        Assert.AreEqual(capability, picture.Reason);
        Assert.IsFalse((await RenderReview(state, strings)).Contains(permission, StringComparison.Ordinal));
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes);
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreSame(retained, state.PreparedDocument);
        Assert.AreEqual(1, workbook.Reads);
        Console.WriteLine($"{locale} | {picture.Outcome} | {picture.Reason} | {attempts} inspections | writes={workbook.Writes}");
    }

    private static OfficePreferenceSession Preferences() => new(new OfficePreferenceStore(new OfficePreferenceTests.Storage
    {
        Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
    }));

    private static async Task<string> RenderReview(AnalysisPilotState state, OfficeStrings strings)
    {
        await using var services = new ServiceCollection().AddLogging().AddSingleton(strings).BuildServiceProvider();
        await using var renderer = new HtmlRenderer(services, services.GetRequiredService<ILoggerFactory>());
        return await renderer.Dispatcher.InvokeAsync(async () => WebUtility.HtmlDecode(
            (await renderer.RenderComponentAsync<WorksheetChartReview>(ParameterView.FromDictionary(
                new Dictionary<string, object?> { [nameof(WorksheetChartReview.State)] = state }))).ToHtmlString()));
    }
}
