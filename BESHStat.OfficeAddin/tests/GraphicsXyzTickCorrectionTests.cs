using System.Buffers;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GraphicsXyzTickCorrectionTests
{
    private const double GeometryTolerance = 1e-8;
    private static readonly ChartViewport ReviewSize = new(932, 437);
    private static readonly double[][] Observations =
        [[0, 0, 0], [1, 0, 0], [0, 1, 0], [0, 0, 1], [1, 2, 3]];

    [TestMethod]
    public void EndOnViewRetainsAxesWithoutCoincidentNumericTicks()
    {
        var document = ReviewedInput();
        var plot = document.Artifacts.OfType<OutputPlotArtifact>().Single();
        var endOn = Preview(plot, Camera(90, 90), ReviewSize);
        var ticks = Elements(endOn, "xyz-tick-x");
        var labels = Elements(endOn, "xyz-tick-label-x");
        Save("xyz-end-on-932x437.svg", endOn.ToString(SaveOptions.DisableFormatting));
        Save("xyz-end-on-control.json", JsonSerializer.Serialize(new
        {
            source = Observations,
            camera = new { x = 90, z = 90, zoom = 0 },
            archivedTick = new[] { 356.39644012945, 138.595469255663, 347.911003236246, 138.595469255663 },
            archivedTickCount = 5,
            archivedLabels = new[] { "0.2", "1" },
            currentTicks = ticks.Select(tick => new[] { Number(tick, "x1"), Number(tick, "y1"),
                Number(tick, "x2"), Number(tick, "y2") }),
            currentLabels = labels.Select(label => label.Value)
        }, new JsonSerializerOptions { WriteIndented = true }));

        CollectionAssert.AreEqual(new[] { "X", "Y", "Z" }, Elements(endOn, "xyz-axis-key").Select(e => e.Value).ToArray());
        var bounds = document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == "xyz-axis-bounds").Model.Values;
        for (var i = 0; i < 3; i++)
        {
            Assert.AreEqual(0d, Convert.ToDouble(bounds[i + 1, 2], CultureInfo.InvariantCulture), GeometryTolerance);
            Assert.AreEqual(i + 1d, Convert.ToDouble(bounds[i + 1, 3], CultureInfo.InvariantCulture), GeometryTolerance);
        }
        Assert.AreEqual(5, Elements(endOn, "xyz-point").Length);
        Assert.IsTrue(Elements(endOn, "xyz-tick-label-y").Length > 0);
        Assert.IsTrue(Elements(endOn, "xyz-tick-label-z").Length > 0);
        Assert.AreEqual(0, ticks.Length, "The end-on X dimension has no distinct numeric tick positions.");
        Assert.AreEqual(0, labels.Length, "End-on X ticks must not carry competing numerical values.");

        // Rotation leaves (nx, ny, nz) mapped to (-ny, 1 - nz), independent of X.
        var expected = new[] { (.5, 1.5), (.5, 1.5), (0d, 1.5), (.5, 7d / 6), (-.5, .5) };
        for (var i = 0; i < expected.Length; i++)
        {
            var point = Elements(endOn, "xyz-point").Single(e => (int?)e.Attribute("data-source") == i + 9);
            var (sx, sy) = expected[i];
            var scale = 437d / 618;
            Assert.AreEqual((932 - 618 * scale) / 2 + scale * (34 + 240 * (sx + 1)), Number(point, "cx"), GeometryTolerance);
            Assert.AreEqual(scale * (76 + 240 * (2 - sy)), Number(point, "cy"), GeometryTolerance);
        }
    }

    [TestMethod]
    public void NearEndOnAndObliqueViewsKeepOnlyDistinctTruthfulTickLabels()
    {
        var plot = ReviewedInput().Artifacts.OfType<OutputPlotArtifact>().Single();
        var original = Preview(plot, null, null);
        var nearlyCollapsed = Preview(plot, Camera(89.99, 90), ReviewSize);
        Assert.AreEqual(0, Elements(nearlyCollapsed, "xyz-tick-x").Length,
            "The projected X extent is only 240 cos(89.99°), about 0.042 reference pixels.");
        Assert.AreEqual(0, Elements(nearlyCollapsed, "xyz-tick-label-x").Length);

        var foreshortened = Preview(plot, Camera(82, 90), ReviewSize);
        var narrowLabels = Elements(foreshortened, "xyz-tick-label-x");
        var narrowTicks = Elements(foreshortened, "xyz-tick-x");
        Assert.IsTrue(narrowLabels.Length > 0 && narrowLabels.Length < narrowTicks.Length);
        AssertDistinctTicks(narrowTicks);
        AssertTruthfulXLabels(foreshortened, 82, 90);

        var flat = Preview(plot, Camera(0, 0), ReviewSize);
        Assert.AreEqual(0, Elements(flat, "xyz-tick-z").Length);
        Assert.AreEqual(0, Elements(flat, "xyz-tick-label-z").Length);
        Assert.IsTrue(Elements(flat, "xyz-tick-label-x").Length > 0);
        Assert.IsTrue(Elements(flat, "xyz-tick-label-y").Length > 0);

        var oblique = Preview(plot, Camera(120, 60), ReviewSize);
        foreach (var axis in new[] { "x", "y", "z" })
        {
            var segments = Elements(oblique, "xyz-tick-" + axis);
            Assert.IsTrue(segments.Length > 1, axis);
            AssertDistinctTicks(segments);
            Assert.IsTrue(Elements(oblique, "xyz-tick-label-" + axis).Length > 0, axis);
        }
        AssertTruthfulXLabels(oblique, 120, 60);
        Assert.AreEqual(original.ToString(), Preview(plot, Camera(120, 60), null).ToString(),
            "Reset restores the original retained geometry and tick labels.");
        Save("xyz-foreshortened-932x437.svg", foreshortened.ToString(SaveOptions.DisableFormatting));
        Save("xyz-oblique-932x437.svg", oblique.ToString(SaveOptions.DisableFormatting));
        Save("xyz-end-on-z-932x437.svg", flat.ToString(SaveOptions.DisableFormatting));
    }

    private static void AssertDistinctTicks(XElement[] ticks)
    {
        for (var i = 1; i < ticks.Length; i++)
        {
            var dx = Number(ticks[i], "x1") - Number(ticks[i - 1], "x1");
            var dy = Number(ticks[i], "y1") - Number(ticks[i - 1], "y1");
            Assert.IsTrue(dx * dx + dy * dy > 1, "Consecutive visible numbers need visibly separate anchors.");
        }
    }

    private static void AssertTruthfulXLabels(XElement svg, double ax, double az)
    {
        var labels = Elements(svg, "xyz-tick-label-x");
        var segments = Elements(svg, "xyz-tick-x");
        var scale = 437d / 618;
        var dx = Math.Cos(az * Math.PI / 180);
        var dy = -Math.Sin(az * Math.PI / 180) * Math.Cos(ax * Math.PI / 180);
        var length = Math.Sqrt(dx * dx + dy * dy);
        dx /= length;
        dy /= length;
        Assert.AreEqual(5, segments.Length);
        var (x0, y0) = (Number(segments[0], "x2"), Number(segments[0], "y2"));
        var labelsSeen = new HashSet<double>();
        foreach (var label in labels)
        {
            var value = double.Parse(label.Value, CultureInfo.InvariantCulture);
            Assert.IsTrue(labelsSeen.Add(value));
            var textWidth = PortableChartLabelText.Measure(label.Value, 10, 11, default, 140).Width;
            // Undo text baseline and letter spacing offset to get the measured label box centre.
            var x = Number(label, "x") + scale * textWidth / 2;
            var y = Number(label, "y") - scale * 3.5;
            var along = (x - x0) * dx + (y - y0) * dy;
            var expected = (value - .2) * 240 * scale * length;
            Assert.AreEqual(expected, along, GeometryTolerance, "The label centre projects back to its own numeric tick.");
        }
    }

    private static OutputDocument ReviewedInput()
    {
        var axes = new[] { "X", "Y", "Z" };
        var ranges = Enumerable.Range(0, 3).Select(i =>
        {
            var letter = SpreadsheetRangeAddress.ColumnLetters(i + 2);
            return new SpreadsheetRangeData
            {
                WorksheetName = "Audit", WorksheetId = "audit", WorkbookName = "BESHStat control", WorkbookId = "review-1011",
                StartRow = 8, StartColumn = i + 2, RowCount = 6, ColumnCount = 1, Address = $"{letter}8:{letter}13",
                Rows = [[SpreadsheetCellValue.TextCell(axes[i])], .. Observations.Select(row =>
                    new List<SpreadsheetCellValue> { SpreadsheetCellValue.NumberCell(row[i]) })]
            };
        }).ToArray();
        var options = GraphicsWorkflow.Defaults(AnalysisIds.XYZ3DScatterplot);
        var request = GraphicsWorkerContract.Prepare(AnalysisIds.XYZ3DScatterplot,
            new([ranges[0], ranges[1], ranges[2], null, null]), options).EncodeStandalone();
        var decoded = GraphicsWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request)));
        return PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(GraphicsWorkerContract.Compute(decoded)));
    }

    private static GraphicsOptions Camera(double x, double z)
    {
        var options = GraphicsWorkflow.Defaults(AnalysisIds.XYZ3DScatterplot);
        options.Values["RotationX"] = x.ToString(CultureInfo.InvariantCulture);
        options.Values["RotationZ"] = z.ToString(CultureInfo.InvariantCulture);
        return options;
    }

    private static XElement Preview(OutputPlotArtifact plot, GraphicsOptions? view, ChartViewport? viewport)
    {
        var preview = GraphicsSvg.Preview(plot, view, viewport, default, out var notice);
        Assert.IsNotNull(preview, notice);
        return XElement.Parse(preview.Svg);
    }

    private static XElement[] Elements(XElement svg, string role) =>
        svg.Elements().Where(e => (string?)e.Attribute("data-role") == role).ToArray();
    private static double Number(XElement element, string name) =>
        double.Parse(element.Attribute(name)!.Value, CultureInfo.InvariantCulture);

    private static void Save(string name, string content)
    {
        if (Environment.GetEnvironmentVariable("BESH_GC_EVIDENCE") is not { Length: > 0 } directory) return;
        var path = Path.Combine(directory, "GC2");
        Directory.CreateDirectory(path);
        File.WriteAllText(Path.Combine(path, name), content);
    }
}
