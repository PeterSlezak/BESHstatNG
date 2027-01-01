using System.Globalization;
using System.Text;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

public sealed partial class JitterPlotTests
{
    private const string LongTitle = "Grouped measurements before and after treatment for each participant at the final scheduled assessment";

    [TestMethod]
    public void JP1MeasurementTicksRepresentTheirPositionsAcrossCulturesAndResize()
    {
        var cases = new (string Name, double[] Values, double Low, double High)[]
        {
            ("large", [100000, 100001], 99999.94, 100001.06),
            ("negative", [-100001, -100000], -100001.06, -99999.94),
            ("narrow", [.00100000001, .00100000002], .0010000000094, .0010000000206),
            ("zero", [0, 0], -1, 1),
            ("constant", [40, 40], 36, 44),
            ("mixed", [-31, 0, 24], -34.3, 27.3)
        };
        var evidence = new List<object>();
        var errors = new List<string>();
        foreach (var (name, values, min, max) in cases)
        foreach (var language in new[] { "en", "sk" })
        foreach (var horizontal in new[] { false, true })
        {
            var orientation = horizontal ? "horizontal" : "vertical";
            var document = Worker(Read(values.Select(value => new object?[] { value }).ToArray()), null,
                Options(language, ("orientation", orientation)));
            var first = Preview(document);
            var resized = Preview(document, new(910, 528));
            Assert.AreEqual(first.Svg, Preview(document).Svg);
            foreach (var view in new[] { first, resized })
            {
                var root = XElement.Parse(view.Svg);
                var ticks = Role(root, "measurement-tick");
                var grid = Role(root, "measurement-grid");
                var axis = horizontal ? "x1" : "y1";
                var positions = grid.Select(line => Number(line, axis)).ToArray();
                var tickMarks = Role(root, "measurement-tick-mark");
                var tickCoordinates = tickMarks.Select(line => Number(line, axis)).ToArray();
                var culture = CultureInfo.GetCultureInfo(language == "sk" ? "sk-SK" : "en-US");
                var labels = ticks.Select(tick => tick.Value).ToArray();
                var decoded = labels.Select(label => double.Parse(label, NumberStyles.Float, culture)).ToArray();
                var context = $"{name}-{language}-{orientation}-{view.Width}";
                evidence.Add(new { context, expected = new[] { min, max }, labels, decoded, positions, tickCoordinates });
                if (!positions.SequenceEqual(tickCoordinates))
                    errors.Add(context + " has mismatched tick marks and gridlines");
                if (name == "large") SaveText($"jp1-{context}.svg", view.Svg);
                if (ticks.Length < 2 || ticks.Length != grid.Length || positions[0] == positions[^1])
                {
                    errors.Add(context + " has incomplete ticks/gridlines");
                    continue;
                }
                var span = max - min;
                for (var index = 0; index < decoded.Length; index++)
                {
                    var expected = min + span * ((positions[index] - positions[0]) / (positions[^1] - positions[0]));
                    var label = ticks[index];
                    if (horizontal ? (string?)label.Attribute("text-anchor") != "middle" || Math.Abs(Number(label, "x") - tickCoordinates[index]) > 1e-8
                        : Math.Abs(Number(label, "y") - positions[index] - 4.32) > 1e-8)
                        errors.Add(context + " has a label detached from its tick");
                    if (!double.IsFinite(decoded[index]) || Math.Abs(expected - decoded[index]) > span * 2e-7 ||
                        (index > 0 && decoded[index] <= decoded[index - 1]) || (decoded[index] == 0 && labels[index].StartsWith('-')))
                        errors.Add($"{context}: {labels[index]} represents {decoded[index]:R} at expected {expected:R}");
                }
                var markers = Role(root, "observation");
                for (var index = 0; index < values.Length; index++)
                {
                    var expected = positions[0] + (positions[^1] - positions[0]) * ((values[index] - min) / span);
                    if (Math.Abs(Number(markers[index], horizontal ? "cx" : "cy") - expected) > 1e-6)
                        errors.Add(context + " changed the measurement coordinate");
                }
            }
        }
        Save("jp1-ticks.json", evidence);
        Assert.AreEqual(0, errors.Count, string.Join("\n", errors.Take(15)));
    }

    [TestMethod]
    public void JP2DenseLayoutsWithholdUnusablePicturesAndKeepRetainedChart()
    {
        var evidence = new List<object>();
        var errors = new List<string>();
        foreach (var (count, viewport) in new (int, ChartViewport?)[] { (60, null), (20, new(420, 224)) })
        {
            var document = TreatmentDocument(count);
            var artifact = Plot(document);
            Assert.AreEqual(count, Chart(document).Series.Count);
            var preview = GraphicsSvg.Preview(artifact, null, viewport, default, out var notice);
            var groupLabels = preview is null ? [] : Role(XElement.Parse(preview.Svg), "group-label");
            var key = preview is null ? [] : Role(XElement.Parse(preview.Svg), "group-key");
            var verticalSteps = groupLabels.Select(t => Number(t, "y")).Zip(groupLabels.Skip(1), (a, b) => Math.Abs(a - Number(b, "y")));
            evidence.Add(new { count, viewport, notice, drawnGroups = groupLabels.Length, key = key.Select(x => x.Value),
                labelSpacing = verticalSteps.DefaultIfEmpty().Min(), retainedGroups = Chart(document).Series.Count });
            if (preview is not null)
            {
                SaveText($"jp2-{count}-requested.svg", preview.Svg);
                var identity = VisibleGroups(preview);
                if (!identity.SequenceEqual(Chart(document).Series.Select(s => s.Name)) ||
                    LayoutErrors(preview).Count > 0)
                    errors.Add($"{count}: rendered a crowded graphic or incomplete key");
            }
            else if (notice is null)
                errors.Add($"{count}: no fit explanation");

            var (target, plan, prefix) = MixedChartPublicationTests.Output(document);
            var routes = PortableWorksheetCharts.Prepare(prefix, target, plan, "jp2",
                new("workbook.ok", "OfficeOnline", true, true, true), 0, false, null, ChartPlacement.Below, default,
                chartSize: _ => viewport);
            Assert.AreEqual(count <= 24 ? 1 : 0, routes.Plots.Count);
            if (count <= 24) Assert.AreEqual("office.xy", routes.Plots.Single().Renderer);
            var pictures = PortableWorksheetCharts.Prepare(prefix, target, plan, "jp2-image",
                new("workbook.ok", "OfficeOnline", false, true, false), 0, true, null, ChartPlacement.Below, default,
                chartSize: _ => viewport);
            if (preview is null)
            {
                Assert.AreEqual(0, pictures.Plots.Count);
                // The larger sample also meets the existing worksheet renderer capacity refusal.
                Assert.AreEqual(count > 24 ? "PortableCurveDrawingLimit" : notice, pictures.Outcomes.Single().MessageKey);
            }
            var larger = Preview(document, count == 60 ? new(1000, 1450) : new(1000, 760));
            CollectionAssert.AreEqual(Chart(document).Series.Select(s => s.Name).ToArray(), VisibleGroups(larger));
            if (LayoutErrors(larger) is { Count: > 0 } fitErrors) errors.AddRange(fitErrors);
            SaveText($"jp2-{count}-recovered.svg", larger.Svg);
        }
        Save("jp2-density.json", evidence);
        Assert.AreEqual(0, errors.Count, string.Join("\n", errors.Take(20)));
    }

    [TestMethod]
    public void JP2TitleAndScalesFitWithReadableGroupIdentities()
    {
        var document = Worker(Read([["WWWWW Žilina", "gyp & <3"], [-10d, 6d], [10d, 0d]]), null,
            Options("sk", ("title", LongTitle), ("counts", "true")));
        var preview = Preview(document);
        SaveText("jp2-title-sk.svg", preview.Svg);
        var root = XElement.Parse(preview.Svg);
        var titles = Role(root, "plot-title");
        var scale = Role(root, "measurement-title").Single();
        var axis = Role(root, "y-axis").Single();
        Save("jp2-title.json", new { titleLines = titles.Select(t => t.Value), scalePlacement = Number(scale, "y"),
            plotTop = Number(axis, "y2"), plotBottom = Number(axis, "y1"), textBounds = TextBounds(root), errors = LayoutErrors(preview) });
        Assert.AreEqual(LongTitle, string.Join(" ", titles.Select(t => t.Value.Trim())));
        Assert.IsTrue(Number(scale, "y") < Math.Min(Number(axis, "y1"), Number(axis, "y2")), "Vertical scale caption belongs near the Y scale.");
        Assert.AreEqual("Meranie", scale.Value);
        CollectionAssert.AreEqual(Chart(document).Series.Select(s => s.Name).ToArray(), VisibleGroups(preview));
        Assert.AreEqual(0, LayoutErrors(preview).Count, string.Join("\n", LayoutErrors(preview)));
    }

    [TestMethod]
    public void JP3MarkerDiameterUsesCssPixelsExactlyOnceAtEverySize()
    {
        var samples = new List<object>();
        var errors = new List<string>();
        foreach (var (size, radius) in new[] { (2, 1.3333333333333333), (5, 3.3333333333333333), (12, 8d) })
        foreach (var horizontal in new[] { false, true })
        {
            var orientation = horizontal ? "horizontal" : "vertical";
            var document = Worker(Read([["First", "Last"], [0d, 3d], [0d, 3d]]), null,
                Options("en", ("orientation", orientation), ("size", size.ToString(CultureInfo.InvariantCulture)),
                    ("layout", "CenteredStacks"), ("spread", ".45")));
            var original = Preview(document);
            Assert.AreEqual(original.Svg, Preview(document).Svg);
            var (target, plan, prefix) = MixedChartPublicationTests.Output(document);
            var native = PortableWorksheetCharts.Prepare(prefix, target, plan, "jp3",
                new("workbook.ok", "OfficeOnline", true, true, true), 0, false, null, ChartPlacement.Below, default)
                .Plots.Single().Scatter!;
            Assert.AreEqual(size, native.JitterMarkerSize);
            Assert.AreEqual(horizontal ? "y" : "x", native.JitterGroupAxis);
            foreach (var (view, key) in new[] { (original, "default"), (Preview(document, new(880, 560)), "resized"),
                         (Preview(document, new(3200, 2300)), "large"), (Preview(document), "restored") })
            {
                var root = XElement.Parse(view.Svg);
                var marks = Role(root, "observation");
                var radii = marks.Select(mark => Number(mark, "r")).ToArray();
                samples.Add(new { size, orientation, key, expectedRadius = radius, actualRadii = radii, view.Width, view.Height });
                if (radii.Length != 4 || radii.Any(actual => Math.Abs(actual - radius) > 1e-10))
                    errors.Add($"{size} pt / {orientation} / {key}: {string.Join(", ", radii)}");
                if (size == 12 && LayoutErrors(view) is { Count: > 0 } fitErrors) errors.AddRange(fitErrors);
                if (key == "default") Save($"jp3-{size}-{orientation}-export.json", Export(view));
            }
        }
        Save("jp3-marker-sizes.json", samples);
        Assert.AreEqual(0, errors.Count, string.Join("\n", errors.Take(20)));
    }

    [TestMethod]
    public async Task JP2ResizeRecoversRetainedReportAfterInitialLayoutRefusal()
    {
        var host = new JitterHost();
        var raw = new WorkbookAdapterTests.Transport
        {
            ReadReference = reference => (new RangeMetadata
            {
                WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName, Address = reference.Address,
                StartRow = reference.StartRow, StartColumn = reference.StartColumn,
                RowCount = reference.RowCount, ColumnCount = reference.ColumnCount
            }, Enumerable.Range(reference.StartRow, reference.RowCount).Select(row =>
                Enumerable.Range(reference.StartColumn, reference.ColumnCount).Select(column => new CellReply
                {
                    Kind = row == 1 ? SpreadsheetCellKind.Text : SpreadsheetCellKind.Number,
                    TextValue = row == 1 ? $"Treatment group {column:00}" : "", NumberValue = row == 1 ? 0 : column,
                    NumberFormat = "General", NativeErrorCode = ""
                }).ToList()).ToList())
        };
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        Assert.IsTrue(new AnalysisNavigationCatalog().TryGet(Method, out var descriptor));
        using var draft = (GraphicsDraft)new AnalysisEditorRegistry().Create(descriptor!)!.Draft;
        draft.Edit(draft.Profile.Settings.Single(setting => setting.Key == "orientation"), "horizontal");
        draft.Edit(draft.Profile.Settings.Single(setting => setting.Key == "size"), "12");
        using var strings = await SankeyWorkflowTests.Strings("sk-SK");
        await using var state = new AnalysisPilotState(descriptor!, draft, workbook, host, strings: strings);
        state.GraphicsReferences[0].Edit("'Input'!A1:T2");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var document = state.PreparedDocument!;
        var plot = state.Plots.Single();
        Assert.AreEqual(20, Chart(document).Series.Count);
        Assert.AreEqual(20, Cells(document, JitterChartPreparation.PointsId, 2).Length);
        Assert.IsNull(state.PreviewPlot(plot));
        Assert.AreEqual("JitterDrawingFit", state.VectorLabelNotice(plot));
        StringAssert.Contains(strings[state.VectorLabelNotice(plot)!], "Zväčšite");
        Assert.AreEqual(40, raw.PayloadCells);
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "G9", "Jitter JP2");
        state.SetChartPlacement(ChartPlacement.Below);
        Assert.IsTrue(state.SetChartSize(plot, "420", "224"));
        await state.InspectAsync();
        Assert.IsNotNull(state.Inspection, state.Code);
        var (intent, plots) = host.InspectedCharts.Last();
        var native = plots.Single();
        Assert.AreEqual("office.xy", native.Renderer);
        Assert.AreEqual(20, native.Scatter!.Series.Count);
        Assert.AreEqual("y", native.Scatter.JitterGroupAxis);
        Assert.AreEqual(12, native.Scatter.JitterMarkerSize);
        Assert.IsNull(state.PreviewPlot(plot));
        Save("jp2-small-native.json", new { plan = host.InspectedPlan, intent, plots });

        Assert.IsTrue(state.SetChartSize(plot, "1000", "760"));
        Assert.IsNull(state.Inspection);
        Assert.AreSame(document, state.PreparedDocument);
        var recovered = state.PreviewPlot(plot)!;
        Assert.AreEqual(20, Marks(recovered).Length);
        Assert.AreEqual(0, LayoutErrors(recovered).Count);
        await state.InspectAsync();
        Assert.IsNotNull(state.Inspection, state.Code);
        Assert.AreEqual(760d, host.InspectedCharts.Last().Plots.Single().Height);
        state.ResetChartSize(plot);
        Assert.IsNull(state.Inspection);
        Assert.IsNull(state.PreviewPlot(plot));
        Assert.AreEqual("JitterDrawingFit", state.VectorLabelNotice(plot));
        Assert.AreSame(document, state.PreparedDocument);
        Assert.AreEqual(40, raw.PayloadCells);
        Assert.AreEqual(0, raw.Writes);
    }

    [TestMethod]
    public void JP2PictureKeyPreservesEveryTypedAndLiteralCaption()
    {
        object?[][] ids = [["ID"], [1d], ["1"], ["Treatment Žilina"], ["Treatment skupina"], ["=<b>&'"]];
        object?[][] values = [["Value"], [10d], [4d], [12d], [6d], [0d]];
        var document = Worker(Read(values, 1, 2), Read(ids),
            Options("sk", ("grouping", "id"), ("counts", "true")));
        var preview = Preview(document, new(480, 440));
        var root = XElement.Parse(preview.Svg);
        Assert.AreEqual(5, Role(root, "group-key").Length);
        CollectionAssert.AreEqual(new[] { "1", "2", "3", "4", "5" }, Role(root, "group-label").Select(node => node.Value).ToArray());
        var names = Chart(document).Series.Select(s => s.Name).ToArray();
        CollectionAssert.AreEqual(names, VisibleGroups(preview));
        Assert.AreEqual(5, names.Distinct(StringComparer.Ordinal).Count());
        Assert.IsTrue(names.All(name => name.EndsWith(" (n = 1)", StringComparison.Ordinal)));
        StringAssert.Contains(preview.Svg, "=&lt;b&gt;&amp;");
        Assert.AreEqual(0, LayoutErrors(preview).Count, string.Join("\n", LayoutErrors(preview)));
        SaveText("jp2-key-sk.svg", preview.Svg);
    }


    [TestMethod]
    public void OfficeSvgCentersJitterTextAtItsFinalPlotCoordinates()
    {
        const double tolerance = 1e-8;
        var errors = new List<string>();
        var evidence = new List<object>();
        foreach (var language in new[] { "en", "sk" })
        foreach (var horizontal in new[] { false, true })
        foreach (var grid in new[] { false, true })
        {
            var orientation = horizontal ? "horizontal" : "vertical";
            var document = Worker(Read([["WWWWW Žilina", "gyp & <3"], [-10d, 6d], [10d, 0d]]), null,
                Options(language, ("orientation", orientation), ("grid", grid ? "true" : "false"),
                    ("title", LongTitle), ("counts", "true"), ("spread", ".30")));
            var first = Preview(document);
            foreach (var view in new[] { first, Preview(document, new(910, 528)) })
            {
                var name = $"alignment-{language}-{orientation}-{(grid ? "grid" : "no-grid")}-{view.Width}";
                Check(view, name, horizontal, grid, Chart(document).Series.Select(s => s.Name).ToArray(), keyed: false);
            }
            Assert.AreEqual(first.Svg, Preview(document).Svg, "Restore must reproduce the original SVG.");
            if (!grid && horizontal)
            {
                var (target, plan, prefix) = MixedChartPublicationTests.Output(document);
                var pictures = PortableWorksheetCharts.Prepare(prefix, target, plan, "alignment-image",
                    new("workbook.ok", "OfficeOnline", false, true, false), 0, true, null, ChartPlacement.Below, default);
                Assert.AreEqual("office.png", pictures.Plots.Single().Renderer);
                Assert.AreEqual(first.Svg, pictures.Plots.Single().Svg);
                Save($"alignment-{language}-worksheet-picture.json", pictures.Plots.Single());
            }
        }

        object?[][] ids = [["ID"], [1d], ["1"], ["Treatment Žilina"], ["Treatment skupina"], ["=<b>&'"]];
        object?[][] values = [["Value"], [10d], [4d], [12d], [6d], [0d]];
        var keyedDocument = Worker(Read(values, 1, 2), Read(ids),
            Options("sk", ("grouping", "id"), ("counts", "true"), ("title", LongTitle)));
        Check(Preview(keyedDocument, new(480, 440)), "alignment-sk-vertical-keyed-480", false, true,
            Chart(keyedDocument).Series.Select(s => s.Name).ToArray(), keyed: true);
        Save("alignment-anchors.json", evidence);
        Assert.AreEqual(0, errors.Count, string.Join("\n", errors.Take(16)));

        void Check(BlockedPlotPreview view, string name, bool horizontal, bool grid, string[] captions, bool keyed)
        {
            SaveText(name + ".svg", view.Svg);
            var root = XElement.Parse(view.Svg);
            var box = ((string)root.Attribute("viewBox")!).Split(' ').Select(s => double.Parse(s, CultureInfo.InvariantCulture)).ToArray();
            var title = Role(root, "plot-title");
            Assert.AreEqual(LongTitle, string.Join(" ", title.Select(line => line.Value.Trim())), name);
            if (view.Width == 720) Assert.AreEqual(3, title.Length, name);
            foreach (var line in title) Center(line, box[0] + box[2] / 2);
            var xAxis = Role(root, "x-axis").Single();
            var (left, right) = (Number(xAxis, "x1"), Number(xAxis, "x2"));
            var measurement = Role(root, "measurement-title").Single();
            var ticks = Role(root, "measurement-tick");
            var marks = Role(root, "measurement-tick-mark");
            Assert.AreEqual(marks.Length, ticks.Length, name);
            Assert.AreEqual(grid ? ticks.Length : 0, Role(root, "measurement-grid").Length, name);
            var groups = Role(root, "group-label");
            CollectionAssert.AreEqual(captions, VisibleGroups(view), name);
            Assert.AreEqual(keyed ? captions.Length : 0, Role(root, "group-key").Length, name);
            if (keyed)
                CollectionAssert.AreEqual(Enumerable.Range(1, captions.Length).Select(i => i.ToString(CultureInfo.InvariantCulture)).ToArray(),
                    groups.Select(g => g.Value).ToArray(), name);
            if (horizontal)
            {
                Center(measurement, (left + right) / 2);
                for (var i = 0; i < ticks.Length; i++) Center(ticks[i], Number(marks[i], "x1"));
                Assert.IsTrue(Number(measurement, "y") > ticks.Max(t => Number(t, "y")), name);
            }
            else
            {
                // These slots are computed from the axes and the fixture's default 5 pt marker.
                var halo = (5 * 96d / 72 + .85) / 2;
                for (var i = 0; i < groups.Length; i++)
                    Center(groups[i], left + halo + (right - left - 2 * halo) * ((i + .5) / groups.Length));
                Assert.AreEqual(12d, Number(measurement, "x"), tolerance, name);
                Assert.IsTrue(Number(measurement, "y") < Number(Role(root, "y-axis").Single(), "y2"), name);
                for (var i = 0; i < ticks.Length; i++)
                    Assert.AreEqual(Number(marks[i], "y1") + 4.32, Number(ticks[i], "y"), tolerance, name);
            }
            foreach (var node in Role(root, "group-key").Concat(horizontal ? groups : ticks.Append(measurement)))
            {
                Assert.IsTrue((string?)node.Attribute("text-anchor") is null or "start", name);
                if (groups.Contains(node) || ticks.Contains(node)) Assert.IsTrue(Number(node, "x") < left, name);
            }

            void Center(XElement node, double expected)
            {
                var actual = Number(node, "x");
                var anchor = (string?)node.Attribute("text-anchor");
                var role = (string?)node.Attribute("data-role");
                evidence.Add(new { name, role, value = node.Value, expected, actual, anchor });
                if (anchor != "middle" || Math.Abs(actual - expected) > tolerance)
                    errors.Add($"{name} {role} {node.Value}: x={actual:R}, expected {expected:R}, anchor={anchor ?? "(default)"}");
            }
        }
    }

    private static OutputDocument TreatmentDocument(int count) => Worker(Read(
        [Enumerable.Range(1, count).Select(i => (object?)$"Treatment group {i:00}").ToArray(),
         Enumerable.Range(1, count).Select(i => (object?)(double)i).ToArray()]), null, Options("en", ("orientation", "horizontal")));

    private static string[] VisibleGroups(BlockedPlotPreview preview)
    {
        var root = XElement.Parse(preview.Svg);
        var key = Role(root, "group-key").Select(node => node.Value).ToArray();
        if (key.Length == 0) return Role(root, "group-label").Select(node => node.Value).ToArray();
        return key.Select((entry, index) => entry.StartsWith($"{index + 1} | ", StringComparison.Ordinal)
            ? entry[(entry.IndexOf('|') + 2)..] : entry).ToArray();
    }

    private static XElement[] Role(XElement root, string role) => root.Elements()
        .Where(node => (string?)node.Attribute("data-role") == role).ToArray();

    private static double Number(XElement node, string key) => (double)node.Attribute(key)!;

    private sealed record TextBox(string Role, string Value, double Left, double Right, double Top, double Bottom);

    // Independent Arial envelope for these Latin fixtures. Heights include accents and descenders.
    private static TextBox[] TextBounds(XElement root) => root.Elements().Where(node => node.Name.LocalName == "text")
        .Select(node =>
        {
            var size = Number(node, "font-size");
            var width = node.Value.EnumerateRunes().Sum(rune => rune.Value switch
            {
                'W' or 'M' or '@' or '%' => 1.04,
                'w' or 'm' => .86,
                _ when Rune.IsUpper(rune) => .8,
                _ when Rune.IsWhiteSpace(rune) => .32,
                _ when Rune.IsDigit(rune) => .59,
                _ when Rune.IsLetter(rune) => .63,
                _ => .55
            }) * size;
            var (x, y) = (Number(node, "x"), Number(node, "y"));
            var left = (string?)node.Attribute("text-anchor") switch
            {
                null or "start" => x,
                "middle" => x - width / 2,
                "end" => x - width,
                var anchor => throw new AssertFailedException($"Unexpected SVG text anchor: {anchor}")
            };
            return new TextBox((string)node.Attribute("data-role")!, node.Value, left, left + width, y - size, y + .24 * size);
        }).ToArray();

    private static List<string> LayoutErrors(BlockedPlotPreview preview)
    {
        var root = XElement.Parse(preview.Svg);
        var boxes = TextBounds(root);
        var errors = new List<string>();
        for (var i = 0; i < boxes.Length; i++)
        {
            var a = boxes[i];
            if (a.Left < 0 || a.Top < 0 || a.Right > preview.Width || a.Bottom > preview.Height)
                errors.Add($"Clipped {a.Role}: {a.Value}");
            foreach (var b in boxes.Skip(i + 1))
                if (a.Left < b.Right && b.Left < a.Right && a.Top < b.Bottom && b.Top < a.Bottom)
                    errors.Add($"Overlapping {a.Role}/{b.Role}: {a.Value} / {b.Value}");
        }
        var xAxis = Role(root, "x-axis").Single();
        var yAxis = Role(root, "y-axis").Single();
        foreach (var observation in Role(root, "observation"))
        {
            var (x, y) = (Number(observation, "cx"), Number(observation, "cy"));
            var ink = Number(observation, "r") + Number(observation, "stroke-width") / 2;
            if (x - ink < Number(xAxis, "x1") - 1e-8 || x + ink > Number(xAxis, "x2") + 1e-8 ||
                y - ink < Number(yAxis, "y2") - 1e-8 || y + ink > Number(yAxis, "y1") + 1e-8)
                errors.Add("Observation outline crosses the axes frame");
            if (boxes.Any(box => x + ink > box.Left && x - ink < box.Right && y + ink > box.Top && y - ink < box.Bottom))
                errors.Add("Observation reaches text");
        }
        return errors;
    }
}
