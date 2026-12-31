using System.Text.Json;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class ChartSizeExportTests
{
    [TestMethod]
    public async Task ResizedCategoryRetiresLateReviewAndKeepsTheRetainedResult()
    {
        var source = MixedChartPublicationTests.Worksheet(2, 2, [["Group"], ["Red"], ["Blue"], ["Red"]]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true) { Columns = true });
        using var draft = new DistributionPlotDraft(SpreadsheetAnalysisKind.CategoricalHistogram);
        draft.Update(options => options.DiscreteFrequencies = true);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.CategoricalHistogram), draft, workbook, host);
        await state.RunAsync();
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "Categories");
        var retained = state.PreparedDocument;
        var plot = state.Plots.Single();
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        CollectionAssert.AreEqual(new[] { "G37:H40", "G38:G39", "H38:H39" },
            Addresses(state.WorksheetChartDecisions.Single()));
        var ready = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        host.InspectPlots = async (_, reply, _) => { ready.SetResult(); await release.Task; return reply; };
        var late = state.InspectAsync();
        await ready.Task.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.IsTrue(state.SetChartSize(plot, "640", "360"));
        release.SetResult();
        await late;
        Assert.IsNull(state.Inspection);
        Assert.IsFalse(state.AllowChartImage);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);

        var json = new JsonSerializerOptions(JsonSerializerDefaults.Web);
        var packet = Environment.GetEnvironmentVariable("BESH_1008_EVIDENCE");
        host.InspectPlots = (plots, reply, _) =>
        {
            Assert.AreEqual((480d, 270d), ChartViewport.WorksheetPoints(plots.Single()));
            var request = new { plan = host.InspectedPlan, intent = host.InspectedCharts.Last().Intent, plots };
            using var expected = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "resized-category-request.json")));
            var actual = JsonSerializer.SerializeToElement(request, json);
            Assert.IsTrue(JsonElement.DeepEquals(expected.RootElement.GetProperty("plan"), actual.GetProperty("plan")));
            Assert.IsTrue(JsonElement.DeepEquals(expected.RootElement.GetProperty("plots"), actual.GetProperty("plots")));
            if (packet is not null)
            {
                File.WriteAllText(Path.Combine(packet, "resized-category-request.json"), actual.GetRawText());
                var response = Path.Combine(packet, "resized-category-reply.json");
                if (File.Exists(response))
                {
                    var writerReply = JsonSerializer.Deserialize<PilotReply>(File.ReadAllText(response), json)!;
                    writerReply.ChartInspection = PortableChartTests.InspectionIdentity(host.InspectedCharts.Last().Intent,
                        writerReply.ObservationIdentity!, plots);
                    var measured = writerReply.PlotDimensions;
                    Assert.IsTrue(WorksheetChartBindings.Matches(plots, host.InspectedPlan!, host.InspectedCharts.Last().Intent, writerReply, false));
                    writerReply.PlotDimensions = [new(480.1, 270.05)];
                    Assert.IsTrue(WorksheetChartBindings.Matches(plots, host.InspectedPlan!, host.InspectedCharts.Last().Intent, writerReply, false));
                    writerReply.PlotDimensions = [new(480.101, 270.05)];
                    Assert.IsFalse(WorksheetChartBindings.Matches(plots, host.InspectedPlan!, host.InspectedCharts.Last().Intent, writerReply, false));
                    writerReply.PlotDimensions = measured;
                    return Task.FromResult<PilotReply?>(writerReply);
                }
            }
            return Task.FromResult<PilotReply?>(reply);
        };
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        // 13 + ceil((270+12)/14) - 1 = 33. The backing starts two rows later.
        var decision = state.WorksheetChartDecisions.Single();
        StringAssert.Contains(decision.Dimensions!, "480 × 270");
        CollectionAssert.AreEqual(new[] { "G35:H38", "G36:G37", "H36:H37" }, Addresses(decision));
        Console.WriteLine(decision.Dimensions + " | " + string.Join(" | ", Addresses(decision)));
        foreach (var invalid in new[] { "NaN", "0", "-1", "6001", "2147483648" })
            Assert.IsFalse(state.SetChartSize(plot, invalid, "360"));
        host.InspectPlots = (plots, reply, _) =>
        {
            reply!.PlotDimensions = [new(481, 270)];
            return Task.FromResult<PilotReply?>(reply);
        };
        await state.InspectAsync();
        Assert.AreEqual("host.invalid-response", state.Code);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);

        Assert.IsTrue(ChartViewport.TryCreate(6000, 224, out _));
        Assert.IsFalse(ChartViewport.TryCreate(6001, 224, out _));
        host.InspectPlots = null;
        Assert.IsTrue(state.SetChartSize(plot, "860", "490"));
        Assert.AreEqual((860d, 490d), (state.PreviewPlot(plot)!.Width, state.PreviewPlot(plot)!.Height));
        state.ResetChartSize(plot);
        Assert.IsNull(state.ChartSize(plot));
        await state.InspectAsync();
        CollectionAssert.AreEqual(new[] { "G37:H40", "G38:G39", "H38:H39" },
            Addresses(state.WorksheetChartDecisions.Single()));
        Assert.AreSame(retained, state.PreparedDocument);
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);

        static string[] Addresses(WorksheetChartDecision chart)
        {
            var text = string.Join(" ", new[] { chart.Fidelity }.Concat(chart.Bindings));
            return System.Text.RegularExpressions.Regex.Matches(text, @"[A-Z]+[0-9]+:[A-Z]+[0-9]+")
                .Select(match => match.Value).ToArray();
        }
    }

    [TestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public async Task InspectedDimensionsAreRequiredAndCredible(bool cdf)
    {
        var data = cdf ? new object[][] { ["Value"], [1], [1], [2], [4] }
            : [["Group"], ["Red"], ["Blue"], ["Red"]];
        var workbook = new AnalysisPilotTests.Workbook(MixedChartPublicationTests.Worksheet(2, 2, data));
        var host = new PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true) { Columns = true });
        using var categories = new DistributionPlotDraft(SpreadsheetAnalysisKind.CategoricalHistogram);
        categories.Update(options => options.DiscreteFrequencies = true);
        using var curves = new DistributionCurveDraft(new DistributionCurveOptions(SpreadsheetAnalysisKind.CumulativeDistributionPlot)
        {
            Mode = CumulativeDistributionPlotMode.EmpiricalOnly, ExtendEmpirical = false
        });
        Assert.IsTrue(curves.SetDimension(true, "640"));
        Assert.IsTrue(curves.SetDimension(false, "360"));
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(cdf ? AnalysisIds.CumulativeDistributionPlot : AnalysisIds.CategoricalHistogram),
            cdf ? curves : categories, workbook, host);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var retained = state.PreparedDocument;
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "'Input'!J6", "Dimensions");
        state.SetChartPlacement(ChartPlacement.Below);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);

        foreach (var result in new (string Name, PilotPlotDimensions[]? Observed)[]
        {
            ("missing", null), ("empty", []), ("surplus", [new(640, 360), new(640, 360)]),
            ("null pair", [null!]), ("NaN", [new(double.NaN, 360)]), ("infinite", [new(640, double.PositiveInfinity)]),
            ("zero", [new(0, 0)]), ("negative", [new(-1, -1)]), ("tiny proportional", [new(1, cdf ? .5625 : 44d / 78)])
        })
        {
            var retired = host.RetiredOutputs;
            host.InspectPlots = (_, reply, _) =>
            {
                reply!.PlotDimensions = result.Observed;
                return Task.FromResult<PilotReply?>(reply);
            };
            await state.InspectAsync();
            Assert.AreEqual("host.invalid-response", state.Code, result.Name);
            Assert.AreEqual(retired + 1, host.RetiredOutputs, result.Name);
            Assert.IsNull(state.Inspection, result.Name);
            Assert.IsFalse(state.ShowsEmptyConfirmation, result.Name);
            Assert.IsFalse(state.HasInspectedChartDecisions, result.Name);
            await state.WriteAsync();
            Assert.AreEqual(0, workbook.Writes);
        }

        host.InspectPlots = (plots, reply, _) =>
        {
            var intent = host.InspectedCharts.Last().Intent;
            var plan = host.InspectedPlan!;
            if (cdf)
            {
                Assert.IsTrue(plots.Single().SizeInPoints);
                Check(new(640, 360), true);
                Check(new(640.1, 360), true);
                Check(new(640.101, 360), false);
                Check(new(480, 270), false);
                reply!.PlotDimensions = [new(640, 360)];
            }
            else
            {
                Assert.IsFalse(plots.Single().ExactSize);
                Check(new(300, 300d * 44 / 78), true);
                Check(new(420, 420d * 44 / 78), true);
                Check(new(290, 290d * 44 / 78), false);
                // 720×150 has a 576pt available-space threshold and a 540pt desired width.
                // With enough available width the writer returns 540×112.5.
                var wide = plots.Single() with { Width = 720, Height = 150 };
                Check(new(540, 112.5), true, [wide]);
                Check(new(539, 539d * 150 / 720), false, [wide]);
                reply!.PlotDimensions = [new(420, 420d * 44 / 78)];
            }
            return Task.FromResult<PilotReply?>(reply);

            void Check(PilotPlotDimensions dimensions, bool valid, IReadOnlyList<WorksheetPlot>? candidates = null)
            {
                reply!.PlotDimensions = [dimensions];
                Assert.AreEqual(valid, WorksheetChartBindings.Matches(candidates ?? plots, plan, intent, reply, false),
                    $"{dimensions.Width:R} × {dimensions.Height:R}");
            }
        };
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Assert.AreSame(retained, state.PreparedDocument);
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task RetainedSvgReflowsUnequalViewportAndPreservesEscapedCategoryText()
    {
        var source = MixedChartPublicationTests.Worksheet(2, 2,
            [["Group"], ["Žilina & <Sever>"], ["Blue"], ["Žilina & <Sever>"]]);
        using var draft = new DistributionPlotDraft(SpreadsheetAnalysisKind.CategoricalHistogram);
        draft.Update(options => options.DiscreteFrequencies = true);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true) { Columns = true });
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.CategoricalHistogram), draft, workbook, host);
        await state.RunAsync();
        var artifact = state.Plots.Single();
        var small = PortableWorksheetCharts.Preview(artifact, null, null, default, out _, new(640, 360))!;
        var tall = PortableWorksheetCharts.Preview(artifact, null, null, default, out _, new(640, 650))!;
        XNamespace ns = "http://www.w3.org/2000/svg";
        var first = XElement.Parse(small.Svg);
        var second = XElement.Parse(tall.Svg);
        Assert.AreEqual("0 0 640 360", (string?)first.Attribute("viewBox"));
        Assert.AreEqual("0 0 640 650", (string?)second.Attribute("viewBox"));
        StringAssert.Contains(small.Svg, "Žilina &amp; &lt;Sever&gt;");
        // At the 640/780 scale, 650px provides 792 design units. The plot is 792-126 units tall with a 4-unit clip allowance on each edge.
        var smallClip = first.Descendants(ns + "clipPath").Single().Element(ns + "rect")!;
        var tallClip = second.Descendants(ns + "clipPath").Single().Element(ns + "rect")!;
        Assert.AreEqual(674d, (double)tallClip.Attribute("height")!, .001);
        Assert.IsTrue((double)tallClip.Attribute("height")! > (double)smallClip.Attribute("height")!);
        var payload = new { small.ArtifactId, small.Caption, small.Description, small.Svg, small.Width, small.Height, small.SizeInPoints };
        var actual = JsonSerializer.SerializeToElement(payload, new JsonSerializerOptions(JsonSerializerDefaults.Web));
        using var expected = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "retained-chart-export.json")));
        Assert.IsTrue(JsonElement.DeepEquals(expected.RootElement, actual));
        if (Environment.GetEnvironmentVariable("BESH_1008_EVIDENCE") is { } packet)
            File.WriteAllText(Path.Combine(packet, "retained-chart.json"), actual.GetRawText());
    }
}
