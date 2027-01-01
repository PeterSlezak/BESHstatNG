using System.Xml.Linq;
using BESHStat.OfficeAddin.Components.OptionEditors;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using static BESHStat.OfficeAddin.Tests.PolarWorkflowTests;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class PolarPaneTests
{
    [TestMethod]
    public async Task MeasuredSceneAndManagedWorksheetPayloadRequireFreshPermission()
    {
        var desc = AnalysisCatalog.GetById(AnalysisIds.PolarPlot);
        Assert.AreEqual("Graphics", desc.Category);
        Assert.AreEqual(75, (int)desc.LegacyKind!.Value);
        StringAssert.EndsWith(desc.HelpUrl, "/polar-plot/");
        Assert.AreEqual(typeof(PolarEditor), new AnalysisEditorRegistry().Create(desc)!.ComponentType);
        var mixedGroups = Worked.Select((row, i) => i == 0 ? row : [row[0], row[1], Equals(row[2], "A") ? (object)1d : "1"]).ToArray();
        var raw = Transport(mixedGroups);
        var host = new PolarHost();
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        using var draft = new PolarDraft { Rotation = PolarRotation.Counterclockwise, Radial = "0.5", Angular = "45" };
        using var strings = await SankeyWorkflowTests.Strings("en-US");
        await using var state = new AnalysisPilotState(desc, draft, workbook, host, strings: strings);
        SelectRanges(state, 8);
        await state.ValidateAsync();
        Assert.IsTrue(state.Preview?.Valid == true, state.Code);
        Assert.AreEqual(0, raw.Writes);
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(24, raw.PayloadCells);
        var retained = state.PreparedDocument;
        var plot = state.Plots.Single();
        var original = state.PreviewPlot(plot);
        Assert.IsNotNull(original, state.VectorLabelNotice(plot));
        Assert.AreEqual((560d, 560d), (original.Width, original.Height));
        var originalMeasurement = Measure(original);

        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "Polar result");
        state.SetChartPlacement(ChartPlacement.Below);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Assert.AreEqual(0, host.InspectedCharts.Count);
        StringAssert.Contains(state.WorksheetChartDecisions.Single().Reason!, "numeric polar axes");
        state.SetTablesOnly(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Assert.AreEqual(0, host.InspectedCharts.Count);
        Assert.AreSame(retained, state.PreparedDocument);

        state.SetAllowChartImage(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        Capture("worksheet-default.json", original, host);
        Assert.IsTrue(state.SetChartSize(plot, "932", "437"));
        Assert.IsNull(state.Inspection);
        await state.WriteAsync();
        Assert.AreEqual(0, raw.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        var resized = state.PreviewPlot(plot)!;
        var resizedMeasurement = Measure(resized);
        var planned = host.InspectedCharts.Last().Plots.Single();
        Assert.AreEqual("office.png", planned.Renderer);
        Assert.IsTrue(planned.ExactSize);
        Assert.IsTrue(planned.AllowStaticImage);
        Assert.IsNull(planned.Scatter);
        Assert.AreEqual(0, state.WorksheetChartDecisions.Single().Bindings.Count);
        Assert.AreEqual((699d, 327.75d), ChartViewport.WorksheetPoints(planned));
        Capture("worksheet-resized.json", resized, host);

        host.InspectPlots = (_, reply, _) =>
        {
            reply!.PlotDimensions = [new(698, 327.75)];
            return Task.FromResult<PilotReply?>(reply);
        };
        await state.InspectAsync();
        Assert.AreEqual("host.invalid-response", state.Code);
        await state.WriteAsync();
        Assert.AreEqual(0, raw.Writes);
        host.InspectPlots = null;
        state.ResetChartSize(plot);
        Assert.AreEqual(original.Svg, state.PreviewPlot(plot)!.Svg);
        SaveText("restored.svg", state.PreviewPlot(plot)!.Svg);

        Assert.IsTrue(state.SetChartSize(plot, "420", "224"));
        var boundary = state.PreviewPlot(plot);
        if (boundary is null) Assert.AreEqual("PolarDrawingFit", state.VectorLabelNotice(plot));
        else Measure(boundary);
        draft.Title = new string('W', 120);
        Assert.IsNull(state.PreviewPlot(plot));
        Assert.AreEqual("PolarDrawingFit", state.VectorLabelNotice(plot));
        Assert.AreSame(retained, state.PreparedDocument);
        draft.Title = "";
        state.ResetChartSize(plot);
        Assert.AreEqual(original.Svg, state.PreviewPlot(plot)!.Svg);

        Assert.IsTrue(state.SetChartSize(plot, "932", "437"));
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        raw.WriteReply = new()
        {
            State = OutputWriteState.Completed, Code = "output.completed", MutationMayHaveOccurred = true,
            ConfirmedWrittenIds = host.InspectedCharts.Last().Intent.Regions.Select(item => item.ArtifactId).ToList(),
            ConfirmationRequired = false
        };
        await state.WriteAsync();
        Assert.AreEqual(1, raw.Writes, state.Code);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome?.State, state.Code);
        Assert.AreEqual(24, raw.PayloadCells);
        Assert.AreSame(retained, state.PreparedDocument);
        draft.Zero = PolarZeroAngle.North;
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.AllowChartImage);
        Save("measured-geometry.json", new { originalMeasurement, resizedMeasurement,
            boundary = boundary is null ? "fit-refused" : "readable", worksheetPt = new[] {699d, 327.75d} });
    }

    [TestMethod]
    public async Task AlignedTruncationValidationOverlapAndStaleRefusalKeepPhysicalRows()
    {
        var mixedGroups = Worked.Select((row, i) => i == 0 ? row : [row[0], row[1], Equals(row[2], "A") ? (object)1d : "1"]).ToArray();
        var raw = Transport(mixedGroups);
        var host = new PolarHost();
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        using var draft = new PolarDraft();
        using var strings = await SankeyWorkflowTests.Strings("sk-SK");
        var settings = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "19" }).Snapshot;
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.PolarPlot), draft, workbook, host,
            preferences: settings, strings: strings);
        SelectRanges(state, 8);
        state.CategoryReference.Edit("'Input'!B2:B8");
        await state.RunAsync();
        Assert.AreEqual("polar.alignment", state.Code);
        Assert.AreEqual(0, raw.PayloadCells);
        SelectRanges(state, 8);
        await state.ValidateAsync();
        Assert.IsTrue(state.RequiresInputConsent, state.Code);
        Assert.AreEqual(18, raw.PayloadCells);
        Assert.AreEqual(3, host.Pinned.Count);
        Assert.IsTrue(host.Pinned.All(item => item.Snapshot.StartRow == 1 && item.Snapshot.RowCount == 6));
        StringAssert.Contains(state.InputTruncationNotice!, "prvých 6 z 8");
        await state.ConfirmReducedInputAsync(true);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsTrue(state.Preview?.Valid == true, state.Code);
        Assert.IsFalse(state.RequiresInputConsent);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(18, raw.PayloadCells);
        var groups = state.Plots.Single().Data.Polar.Groups;
        CollectionAssert.AreEqual(new[] { 2, 4, 6 }, groups[0].Rows);
        CollectionAssert.AreEqual(new[] { 3, 5 }, groups[1].Rows);

        state.SetTablesOnly(true);
        await state.InspectAsync();
        Assert.IsTrue(state.ShowsEmptyConfirmation, state.Code);
        host.CheckCode = "user.document-changed";
        await state.WriteAsync();
        Assert.AreEqual("output.consent-stale", state.Code);
        Assert.AreEqual(0, raw.Writes);
        Assert.IsNull(state.PreparedDocument);
        host.CheckCode = "workbook.ok";

        host.ResolveReply = reference =>
        {
            var letter = SpreadsheetRangeAddress.ColumnLetters(reference.StartColumn);
            var retained = SpreadsheetRangeReference.FromAddress($"{letter}1:{letter}8", "Input");
            retained.WorksheetId = "sheet-1";
            return new() { Code = "workbook.ok", Handle = letter, Reference = retained, OriginalReference = reference };
        };
        state.InputReference.Edit("'Input'!A:A");
        state.CategoryReference.Edit("'Input'!B:B");
        state.ValueReference.Edit("'Input'!A:A");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(34, raw.PayloadCells);
        Assert.AreEqual(2, host.Pinned.Count);
        Assert.IsTrue(host.Pinned.All(item => item.Snapshot.RowCount == 8));
        Assert.AreEqual(3, state.InputNotices.Count(notice => notice.Code == "input.columns-narrowed"));
        Assert.AreEqual(7, state.Plots.Single().Data.Polar.Groups.Sum(group => group.Rows.Length));
    }

    private static object Measure(BlockedPlotPreview chart)
    {
        var scene = XElement.Parse(chart.Svg);
        var (cx, cy, r) = Circle(scene);
        var rings = Layer(scene, "polar-rings").Elements().ToArray();
        Assert.AreEqual(4, rings.Length);
        for (var i = 0; i < rings.Length; i++)
        {
            Near(cx, Attribute(rings[i], "cx"));
            Near(cy, Attribute(rings[i], "cy"));
            Near(r * (i + 1) / 4, Attribute(rings[i], "r"));
        }
        var spoke = Layer(scene, "polar-spokes").Elements().ToArray();
        Assert.AreEqual(8, spoke.Length);
        var cardinals = new[] { (cx + r, cy), (cx, cy - r), (cx - r, cy), (cx, cy + r) };
        for (int i = 0; i < 4; i++)
        {
            Near(cx, Attribute(spoke[2 * i], "x1")); Near(cy, Attribute(spoke[2 * i], "y1"));
            Near(cardinals[i].Item1, Attribute(spoke[2 * i], "x2")); Near(cardinals[i].Item2, Attribute(spoke[2 * i], "y2"));
        }
        foreach (var (row, x, y) in new[] { (2, 1d, 0d), (3, 0d, .5), (4, -1d, 0d), (5, 0d, -.5),
            (6, Math.Sqrt(.5), Math.Sqrt(.5)), (7, 0d, 0d), (8, 1d, 0d) })
        {
            var p = Mark(scene, row);
            Near(cx + x * r, p.X); Near(cy - y * r, p.Y);
        }
        var labels = Layer(scene, "polar-angle-labels").Elements().ToArray();
        CollectionAssert.AreEqual(new[] { "0°", "45°", "90°", "135°", "180°", "225°", "270°", "315°" }, labels.Select(l => l.Value).ToArray());
        var radial = Layer(scene, "polar-radius-labels").Elements().ToArray();
        CollectionAssert.AreEqual(new[] { "0", "0.5", "1", "1.5", "2" }, radial.Select(l => l.Value).ToArray());
        var legend = Layer(scene, "polar-legend").Elements()
            .SelectMany(item => item.Elements().Where(e => e.Name.LocalName == "text")).ToArray();
        CollectionAssert.AreEqual(new[] { "1 (number)", "1 (text)" }, LegendCaptions(scene));
        var legendBoxes = legend.Select(label =>
        {
            var block = PortableChartLabelText.Measure(label.Value, 12, 16, default);
            var x = Attribute(label, "x");
            var y = Attribute(label, "y");
            Assert.IsTrue(x > cx + r && x + block.Width < chart.Width && y < chart.Height);
            return new { label.Value, x, y, estimatedWidth = block.Width, height = block.Height };
        }).ToArray();
        return new { chart.Width, chart.Height, cx, cy, radius = r, k = r / 2, cardinals = cardinals.Select(x => new[] { x.Item1, x.Item2 }),
            ticks = labels.Concat(radial).Select(l => new { l.Value, x = Attribute(l, "x"), y = Attribute(l, "y") }),
            legend = legendBoxes };
    }

    private static void SelectRanges(AnalysisPilotState state, int finalRow)
    {
        state.InputReference.Edit($"'Input'!A1:A{finalRow}");
        state.CategoryReference.Edit($"'Input'!B1:B{finalRow}");
        state.ValueReference.Edit($"'Input'!C1:C{finalRow}");
    }

    private static void Capture(string name, BlockedPlotPreview chart, PolarHost host)
    {
        var (intent, plots) = host.InspectedCharts.Last();
        Save(name, new { plan = host.InspectedPlan, intent, plots,
            export = new { chart.Caption, chart.ArtifactId, chart.Description, chart.Svg, chart.Width, chart.Height, chart.SizeInPoints } });
    }

    private static WorkbookAdapterTests.Transport Transport(object?[][] source) => new()
    {
        ReadReference = reference => (new RangeMetadata
        {
            WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName, Address = reference.Address,
            StartRow = reference.StartRow, StartColumn = reference.StartColumn,
            RowCount = reference.RowCount, ColumnCount = reference.ColumnCount
        }, Enumerable.Range(reference.StartRow - 1, reference.RowCount).Select(row =>
            Enumerable.Range(reference.StartColumn - 1, reference.ColumnCount).Select(column =>
            {
                var cell = Cell(source[row][column]);
                return new CellReply { Kind = cell.Kind, TextValue = cell.TextValue, NumberValue = cell.NumberValue,
                    NumberFormat = cell.NumberFormat, NativeErrorCode = cell.NativeErrorCode };
            }).ToList()).ToList())
    };

    private sealed class PolarHost() : PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true)),
        IWorksheetPrefixSourceHost
    {
        internal IReadOnlyList<PhysicalSource> Pinned { get; private set; } = [];
        public Task<PilotReply?> PinWorksheetPrefixesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token)
        {
            Pinned = sources;
            return Task.FromResult<PilotReply?>(new() { Code = "workbook.ok", SourceToken = "pinned-polar", SessionIdentity = "session-polar",
                WorkbookIdentity = "workbook-polar", WorkbookDisplayName = "Polar.xlsx" });
        }
    }
}
