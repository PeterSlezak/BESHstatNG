using System.Globalization;
using System.Text.Json;
using System.Xml.Linq;
using BESHStatNG.Core.CausalInference;
using BESHStatNG.Core.parametric;
using BESHStatNG.Core.StatisticalProcessControl;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class ChartFidelity1006Tests
{
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";

    [TestMethod]
    public void ComparisonKeepsUnequalBoundsAndAnUnavailableEndpoint()
    {
        var rows = new MultipleComparisonPlotData
        {
            ProcedureName = "Dunnett", Alpha = .05,
            Labels = ["Wide [1] vs Control [0]; Do not reject difference = 0; not equivalence",
                "Ťažký prípad [2] vs Control [0]; Reject difference = 0",
                "Zero [3] vs Control [0]; Numerically unresolved at decision boundary; stored strict decision: Do not reject difference = 0",
                "No estimate [4] vs Control [0]", "No limits [5] vs Control [0]; Do not reject difference = 0; not equivalence",
                "Open upper [6] vs Control [0]; Reject difference = 0"],
            Estimates = [1, 3, 0, double.NaN, 1, 3],
            LowerLimits = [-2, 2, 0, -1, double.NaN, 3], UpperLimits = [5, double.NaN, 0, double.NaN, double.NaN, double.PositiveInfinity]
        };
        string[] roles = ["circle: do not reject", "square: reject", "diamond: numerically unresolved",
            "estimate", "circle: do not reject", "square: reject"];
        OutputPlotArtifact RoundTrip(MultipleComparisonPlotData bounds)
        {
            var original = new OutputPlotArtifact("plot-dunnett", "dunnett", "Dunnett",
                OutputPlotData.FromComparison(bounds, roles), "Dunnett", "Treatment minus control");
            var document = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(new OutputDocument([original])));
            return (OutputPlotArtifact)document.Artifacts.Single();
        }
        var artifact = RoundTrip(rows);
        var stored = artifact.Data!.ComparisonData!;
        Assert.AreEqual(2d, stored.LowerLimits[1]);
        Assert.IsTrue(double.IsNaN(stored.UpperLimits[1]));
        Assert.IsTrue(double.IsNaN(stored.Estimates[3]));
        var preview = SupplementaryWorksheetPlots.Preview(artifact);
        Assert.IsNotNull(preview);
        var svg = XDocument.Parse(preview.Svg);
        var intervals = svg.Descendants(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "comparison-interval").ToArray();
        Assert.AreEqual(5, intervals.Length);
        var complete = intervals[0].Elements(Svg + "line").ToArray();
        var partial = intervals[1].Elements(Svg + "line").ToArray();
        var zero = intervals[2].Elements(Svg + "line").ToArray();
        Assert.AreEqual(3, complete.Length);
        Assert.AreEqual(1, partial.Length);
        Assert.AreEqual(1, zero.Length);
        var pixelsPerUnit = (Number(complete[0], "x2") - Number(complete[0], "x1")) / 7;
        Assert.IsTrue(pixelsPerUnit > 10);
        Assert.AreEqual(4 * pixelsPerUnit, Number(partial[0], "x1") - Number(complete[0], "x1"), 1e-8);
        Assert.AreEqual(2 * pixelsPerUnit, Number(zero[0], "x1") - Number(complete[0], "x1"), 1e-8);
        StringAssert.Contains(svg.ToString(), "Ťažký prípad");
        var visible = VisibleText(svg.Root!);
        StringAssert.Contains(visible, "Only the lower limit is available");
        StringAssert.Contains(visible, "Estimate unavailable");
        StringAssert.Contains(visible, "Limits unavailable");
        StringAssert.Contains(visible, "Upper limit unbounded");
        Assert.AreEqual("lower", (string?)partial[0].Attribute("data-endpoint"));
        Assert.AreEqual("coincident", (string?)zero[0].Attribute("data-endpoint"));
        Assert.AreEqual(2, svg.Descendants(Svg + "circle").Count());

        var axis = svg.Root!.Elements(Svg + "line").First();
        var reference = svg.Root!.Elements(Svg + "line").Single(line => line.Attribute("stroke-dasharray") is not null);
        Assert.AreEqual(Number(reference, "x1"), Number(zero[0], "x1"), 1e-8);
        foreach (var cap in intervals.SelectMany(group => group.Elements(Svg + "line")).Where(line => line.Attribute("data-endpoint") is not null))
        {
            Assert.IsTrue(Number(cap, "x1") >= Number(axis, "x1") && Number(cap, "x1") <= Number(axis, "x2"));
            Assert.IsTrue(Number(cap, "y1") >= Number(reference, "y1") && Number(cap, "y2") <= Number(axis, "y1"));
        }
        Assert.AreEqual(Svg + "text", intervals[3].ElementsAfterSelf().First().Name, "Bounds-only rows have no estimate marker.");

        var oppositePlot = RoundTrip(new MultipleComparisonPlotData
        {
            ProcedureName = rows.ProcedureName, Alpha = rows.Alpha, Labels = rows.Labels,
            Estimates = rows.Estimates, LowerLimits = [-2, double.NaN, 0, -1, double.NaN, 3],
            UpperLimits = [5, 2, 0, double.NaN, double.NaN, double.PositiveInfinity]
        });
        Assert.IsTrue(double.IsNaN(oppositePlot.Data!.ComparisonData!.LowerLimits[1]));
        Assert.AreEqual(2d, oppositePlot.Data.ComparisonData.UpperLimits[1]);
        var oppositeSvg = SupplementaryWorksheetPlots.Preview(oppositePlot)!.Svg;
        StringAssert.Contains(VisibleText(XElement.Parse(oppositeSvg)), "Only the upper limit is available");
        StringAssert.Contains(VisibleText(XElement.Parse(SupplementaryWorksheetPlots.Preview(artifact, slovak: true)!.Svg)), "iba dolná hranica");

        var values = new object?[rows.Estimates.Length + 1, 4];
        values[0, 0] = "Comparison"; values[0, 1] = "Estimate"; values[0, 2] = "Lower"; values[0, 3] = "Upper";
        for (var i = 0; i < rows.Estimates.Length; i++)
        {
            values[i + 1, 0] = rows.Labels[i];
            values[i + 1, 1] = double.IsFinite(rows.Estimates[i]) ? rows.Estimates[i] : null;
            values[i + 1, 2] = double.IsFinite(rows.LowerLimits[i]) ? rows.LowerLimits[i] : null;
            values[i + 1, 3] = double.IsPositiveInfinity(rows.UpperLimits[i]) ? "+∞" :
                double.IsFinite(rows.UpperLimits[i]) ? rows.UpperLimits[i] : null;
        }
        var table = new OutputTableArtifact("comparison-control", new BESHStatNG.Core.ResultTableOutputModel(values, 1));
        var (target, wire, prefix) = MixedChartPublicationTests.Output(new OutputDocument([table, artifact]));
        var probe = new OfficeChartProbe("workbook.ok", "PC", true, true, true);
        var refused = PortableWorksheetCharts.Prepare(prefix, target, wire, "comparison", probe, 0, false, null, ChartPlacement.Below, default);
        Assert.AreEqual("PortableChartImageDisabled", refused.Outcomes.Single().MessageKey);
        Assert.AreEqual(table.Id, wire.Tables.Single().ArtifactId);
        var permitted = PortableWorksheetCharts.Prepare(prefix, target, wire, "comparison", probe, 0, true, null, ChartPlacement.Below, default);
        Assert.AreEqual(PortableWorksheetCharts.ImageId, permitted.Plots.Single().Renderer);
        Assert.AreEqual(preview.Svg, permitted.Plots.Single().Svg);

        // Test coincident drawing against measured extents of all filled decision shapes.
        var coincident = RoundTrip(new MultipleComparisonPlotData
        {
            ProcedureName = rows.ProcedureName, Alpha = rows.Alpha, Labels = rows.Labels,
            Estimates = [0, 0, 0, double.NaN, 0, 0], LowerLimits = [0, 0, 0, double.NaN, 0, 0],
            UpperLimits = [0, 0, 0, double.NaN, 0, 0]
        });
        var marks = XDocument.Parse(SupplementaryWorksheetPlots.Preview(coincident)!.Svg)
            .Descendants(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "comparison-interval").Take(3).ToArray();
        CollectionAssert.AreEqual(new[] { "circle", "rect", "polygon" },
            marks.Select(group => group.ElementsAfterSelf().First().Name.LocalName).ToArray());
        foreach (var group in marks)
        {
            var cap = group.Elements(Svg + "line").Single();
            var marker = group.ElementsAfterSelf().First();
            var footprint = marker.Name.LocalName switch
            {
                "circle" => (Number(marker, "cy") - Number(marker, "r"), Number(marker, "cy") + Number(marker, "r")),
                "rect" => (Number(marker, "y"), Number(marker, "y") + Number(marker, "height")),
                _ => PolygonExtent(marker)
            };
            Assert.IsTrue(Number(cap, "y1") < footprint.Item1 - 1 && Number(cap, "y2") > footprint.Item2 + 1);
        }

        static (double, double) PolygonExtent(XElement polygon)
        {
            var ys = polygon.Attribute("points")!.Value.Split(' ')
                .Select(pair => double.Parse(pair.Split(',')[1], CultureInfo.InvariantCulture)).ToArray();
            return (ys.Min(), ys.Max());
        }
        SaveEvidence("interval-lower.svg", preview.Svg);
        SaveEvidence("interval-upper.svg", oppositeSvg);
        Console.WriteLine($"Lower-only and upper-only SVGs byte-identical: {preview.Svg == oppositeSvg}; coincident cap length {Number(zero[0], "y2") - Number(zero[0], "y1"):R}.");
        Assert.AreNotEqual(preview.Svg, oppositeSvg, "Opposite remaining endpoints need distinct drawings.");
        var invalid = OutputPlotData.FromComparison(new MultipleComparisonPlotData
        {
            ProcedureName = "Tukey-Kramer", Alpha = .05, Labels = ["A vs B"], Estimates = [0],
            LowerLimits = [1], UpperLimits = [-1]
        });
        Assert.IsFalse(invalid.ScatterGeometry!.Available);
        var absent = OutputPlotData.FromComparison(new MultipleComparisonPlotData
        {
            ProcedureName = "Tukey-Kramer", Alpha = .05, Labels = ["A vs B"], Estimates = [double.NaN],
            LowerLimits = [double.NaN], UpperLimits = [double.NaN]
        });
        Assert.IsFalse(absent.ScatterGeometry!.Available);
    }

    [TestMethod]
    public void PairedSpcPanelsSharePointBoundsAndLayerTheSameScopedSignal()
    {
        var input = MixedChartPublicationTests.Worksheet(9, 4,
            [["First", "Second", "Scope", "Reason", "Phase"],
             [0, 2, "", "", "I"], [20, 22, "estimation", "Sensor A", "I"], [2, 4, "rules", "Calibration", "I"],
             [-20, -18, "both", "Shutdown", "I"], [9, 11, "", "", "II"]]);
        foreach (var row in new[] { 1, 5 })
            foreach (var column in new[] { 2, 3 }) input.Rows[row][column] = SpreadsheetCellValue.BlankCell();
        var output = SpcWorksheetApplicationService.Run(input, new SpcWorksheetOptions
        {
            Chart = SpcChartType.XBarR, ExclusionScopeColumn = 3, ExclusionReasonColumn = 4, PhaseColumn = 5
        });
        var panels = ChartDocumentProjection.Capture("spc", output.Artifacts.OfType<OutputPlotArtifact>()).Charts;
        Assert.AreEqual(2, panels.Count);
        foreach (var panel in panels)
        {
            Assert.AreEqual(1d, panel.XAxis.Minimum);
            Assert.AreEqual(5d, panel.XAxis.Maximum);
            Assert.AreEqual(1d, panel.XAxis.MajorUnit);
            var centre = panel.Series.Single(s => s.Id == "centre").Points;
            Assert.IsTrue(centre.Any(p => p.X == 4.5 && p.Y is null));
            Assert.IsTrue(centre.Where(p => p.Y.HasValue).All(p => p.Y == 2));
        }
        var xbar = panels[0];
        var excluded = xbar.Series.Single(s => s.Id == "excluded");
        var signals = xbar.Series.Single(s => s.Id == "signals");
        CollectionAssert.AreEqual(new[] { 2d, 3, 4 }, excluded.Points.Select(p => p.X!.Value).ToArray());
        CollectionAssert.AreEqual(new[] { 2d, 5 }, signals.Points.Select(p => p.X!.Value).ToArray());
        Assert.AreEqual(21d, signals.Points[0].Y);
        Assert.AreEqual(signals.Points[0].Y, excluded.Points[0].Y);
        Assert.AreEqual(11, excluded.Points[0].SourceRow);
        var svg = XDocument.Parse(PortableChartSvg.Render(xbar)!.Svg);
        Assert.AreEqual(2, svg.Descendants(Svg + "g").Single(node => (string?)node.Attribute("data-id") == "signals")
            .Descendants(Svg + "path").Count(path => ((string?)path.Attribute("d"))?.EndsWith(" Z", StringComparison.Ordinal) == true));
    }

    [TestMethod]
    public void RetainedBiplotScalesSelectedAxesAndLinksFiniteScoresAndVectors()
    {
        var input = MixedChartPublicationTests.Worksheet(11, 1,
            [["X", "Y", "Group"], [-100, -1, "A"], [-100, 1, "a"], [100, -1, "A"], [100, 1, "a"],
             [-100, -1, 1], [-100, 1, "1"], [100, -1, 1], [100, 1, "1"]]);
        var output = PcaApplicationService.Run(input, new PcaAnalysisOptions
        {
            Correlation = false, Retention = MultivariatePcaRetention.Fixed, FixedCount = 2,
            NumericColumnIndices = [0, 1], GroupColumnIndex = 2
        }).Output;
        // Eight observations with zero means and zero cross product give variances 80000/7 and 8/7.
        foreach (double scaling in new[] { 0d, .5d, 1d })
        {
            var retained = PcaReport.ReprojectPlots(output, 2, 1, scaling, default);
            var artifact = retained.Artifacts.OfType<OutputPlotArtifact>().Single(p => p.Id == PcaReport.BiplotId);
            var chart = ChartDocumentProjection.Capture("biplot", [artifact]).Charts.Single();
            var observations = chart.Series.Where(series => series.Id.StartsWith("scores-", StringComparison.Ordinal)).ToArray();
            CollectionAssert.AreEqual(new[] { "A", "a", "1", "1" }, observations.Select(item => item.Name).ToArray());
            CollectionAssert.AreEqual(new[] { 12, 14, 13, 15, 16, 18, 17, 19 },
                observations.SelectMany(s => s.Points).Select(p => p.SourceRow!.Value).ToArray());
            var xFactor = Math.Pow(8 / Math.Sqrt(7), 1 - scaling);
            var yFactor = Math.Pow(800 / Math.Sqrt(7), 1 - scaling);
            var points = observations.SelectMany(series => series.Points).OrderBy(point => point.SourceRow).ToArray();
            var ys = new[] { -100d, -100, 100, 100, -100, -100, 100, 100 };
            for (int i = 0; i < points.Length; i++)
            {
                Assert.AreEqual((i % 2 == 0 ? -1 : 1) / xFactor, points[i].X!.Value, 1e-12);
                Assert.AreEqual(ys[i] / yFactor, points[i].Y!.Value, 1e-12);
            }
            var vectors = chart.Series.Single(series => series.Id == "loading-vectors").Points;
            Assert.AreEqual(5, vectors.Count);
            Assert.AreEqual((0d, 0d), (vectors[0].X!.Value, vectors[0].Y!.Value));
            Assert.AreEqual(0d, vectors[1].X!.Value, 1e-12);
            Assert.AreEqual(yFactor, vectors[1].Y!.Value, 1e-12);
            Assert.IsNull(vectors[2].Y);
            Assert.AreEqual((0d, 0d), (vectors[3].X!.Value, vectors[3].Y!.Value));
            Assert.AreEqual(xFactor, vectors[4].X!.Value, 1e-12);
            Assert.AreEqual(0d, vectors[4].Y!.Value, 1e-12);
            var tips = chart.Series.Single(series => series.Id == "loading-tips").Points;
            Assert.AreEqual(2, tips.Count);
            Assert.AreEqual(0d, tips[0].X!.Value, 1e-12);
            Assert.AreEqual(yFactor, tips[0].Y!.Value, 1e-12);
            Assert.AreEqual(xFactor, tips[1].X!.Value, 1e-12);
            Assert.AreEqual(0d, tips[1].Y!.Value, 1e-12);
            Assert.AreEqual(2, chart.Dependencies.Count);
            var native = PortableWorksheetCharts.Compose(chart, legendEntries: true);
            Assert.IsNotNull(native);
            Assert.AreEqual(true, native.AutomaticXRange);
            Assert.AreEqual(true, native.AutomaticYRange);
            Assert.AreEqual(2, native.Series.Count(series => series.SeriesId == "loading-vectors" && series.Connect));
            Assert.IsTrue(native.Series.Where(series => series.SeriesId!.StartsWith("scores-", StringComparison.Ordinal))
                .All(series => series.Provenance!.Length == 2));
            if (scaling == 1d)
            {
                var document = new OutputDocument(retained.Artifacts.Where(item =>
                    item.Id is "pca-score-table" or "pca-loading-table" || item.Id == artifact.Id));
                var (target, wire, prefix) = MixedChartPublicationTests.Output(document);
                var probe = new OfficeChartProbe("workbook.ok", "PC", true, true, true);
                // Four 3-column score series, two 2-column vector runs and one 3-column tip series.
                const int helperPositions = (2 + 2) * (4 * 3 + 2 * 2 + 3);
                Assert.AreEqual(helperPositions, native.HelperPositions);
                var plan = PortableWorksheetCharts.Prepare(prefix, target, wire, "biplot",
                    probe, helperPositions, false, null, ChartPlacement.Below, default);
                Assert.AreEqual(PortableWorksheetCharts.NativeId, plan.Plots.Single().Renderer);
                var writerPayload = JsonSerializer.Serialize(new
                {
                    plan = wire, plot = plan.Plots.Single(), dependencies = chart.Dependencies.Select(dependency => dependency.TableId)
                }, new JsonSerializerOptions(JsonSerializerDefaults.Web) { WriteIndented = true });
                SaveEvidence("biplot-writer.json", writerPayload);
                using var checkedFixture = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "biplot-writer-fixture.json")));
                using var actual = JsonDocument.Parse(writerPayload);
                Assert.IsTrue(JsonElement.DeepEquals(checkedFixture.RootElement, actual.RootElement),
                    "The named worksheet writer mock must use the actual retained production serialization.");
                var shortPlan = PortableWorksheetCharts.Prepare(prefix, target, wire, "biplot",
                    probe, helperPositions - 1, false, null, ChartPlacement.Below, default);
                Assert.AreEqual(0, shortPlan.Plots.Count);
                Assert.AreEqual("PortableChartBudget", shortPlan.Outcomes.Single().MessageKey);
            }
        }
    }

    [TestMethod]
    public void BlandAltmanDirectionAndDemingFitRetainIndependentGeometry()
    {
        var options = new BlandAltmanAnalysisOptions(checkProportionalBias: false);
        foreach (bool swapped in new[] { false, true })
        {
            var input = MixedChartPublicationTests.Worksheet(12, 1, swapped
                ? [[2, 1], [5, 3], [9, 6]] : [[1, 2], [3, 5], [6, 9]]);
            var plot = BlandAltmanApplicationService.RunRange(input, options, default).PlotArtifact;
            var native = AgreementWorksheetPlots.Preview(plot)!.Scatter!;
            var sign = swapped ? -1 : 1;
            CollectionAssert.AreEqual(new[] { 1.5, 4, 7.5 }, native.Series[0].X);
            CollectionAssert.AreEqual(new[] { 1d * sign, 2d * sign, 3d * sign }, native.Series[0].Y);
            Assert.AreEqual(2d * sign, native.Series[1].Y[0], 1e-14);
            Assert.AreEqual(2d * sign - 1.96, native.Series[2].Y[0], 1e-14);
            Assert.AreEqual(2d * sign + 1.96, native.Series[3].Y[0], 1e-14);
            Assert.IsTrue(native.Series[2].Dashed && native.Series[3].Dashed);
            Assert.IsTrue(native.Series.Skip(4).All(series => series.Name.Contains("CI", StringComparison.Ordinal)));
        }
        var demingInput = MixedChartPublicationTests.Worksheet(12, 1, [[1, 3], [2, 5], [4, 9], [7, 15]]);
        var fit = DemingApplicationService.RunRange(demingInput, new(), default).PlotArtifact;
        var scatter = AgreementWorksheetPlots.Preview(fit)!.Scatter!;
        CollectionAssert.AreEqual(new[] { 1d, 2, 4, 7 }, scatter.Series[0].X);
        CollectionAssert.AreEqual(new[] { 3d, 5, 9, 15 }, scatter.Series[0].Y);
        Assert.IsTrue(scatter.Series.Skip(1).Any(series => series.X.Zip(series.Y).All(pair => Math.Abs(pair.Second - 2 * pair.First - 1) < 1e-10)));
        Assert.IsTrue(scatter.Series.Skip(1).Any(series => series.X.SequenceEqual(series.Y)));
    }

    [TestMethod]
    public void LoveKeepsUndefinedAndZeroRowsAndPublishesOnlyConsentedImage()
    {
        const string constant = "Konštantná premenná Ω 負 — veľmi dlhý názov bez konečného SMD";
        var source = MixedChartPublicationTests.Worksheet(11, 1,
            [["T", "X", "Score", "Y", constant, "Balanced"],
             [1, 2, .2, 8, 1, 1], [0, 1, .18, 5, 1, 1],
             [1, 0, .3, 0, 1, 1], [1, 4, .8, 13, 1, 3],
             [0, 3, .77, 9, 1, 3], [0, 1, .1, 0, 1, 1], [0, 2, .46, 100, 1, 2]]);
        source.Rows[3][1] = SpreadsheetCellValue.BlankCell();
        source.Rows[6][0] = SpreadsheetCellValue.BlankCell();
        foreach (var (threshold, culture) in new[] { (.10, "en"), (.25, "sk") })
        {
            var output = PsmWorkerContract.Compute(new(1, source, new PsmAnalysisOptions
            {
                ScoreMethod = PsmScoreMethod.Supplied, ScoreColumn = 2, OutcomeColumn = 3,
                Order = PsmMatchingOrder.AsInput, Culture = culture, SmdThreshold = threshold
            }, false));
            var artifact = output.Artifacts.OfType<OutputPlotArtifact>().SingleOrDefault(p => p.Id == "psm-love");
            Assert.IsNotNull(artifact, string.Join(" | ", output.Artifacts.OfType<OutputDiagnosticArtifact>()
                .Select(diagnostic => $"{diagnostic.Code}: {diagnostic.Message}")));
            var tables = output.Artifacts.OfType<OutputTableArtifact>().ToDictionary(table => table.Id);
            var pairAudit = tables["psm-pairs"];
            Assert.AreEqual(4, pairAudit.RowCount);
            Assert.AreEqual(12, Convert.ToInt32(pairAudit.ValueAt(2, 1)));
            Assert.AreEqual(13, Convert.ToInt32(pairAudit.ValueAt(2, 2)));
            Assert.AreEqual(15, Convert.ToInt32(pairAudit.ValueAt(3, 1)));
            Assert.AreEqual(16, Convert.ToInt32(pairAudit.ValueAt(3, 2)));
            var chart = ChartDocumentProjection.Capture("love", [artifact]).Charts.Single();
            var labelSeries = chart.Series.Single(s => s.Id == "covariate-labels");
            var labels = labelSeries.Points.Where(point => point.Y.HasValue).ToArray();
            Assert.AreEqual(labels.Length - 1, labelSeries.Points.Count(point => !point.Y.HasValue));
            var constantRow = labels.Single(p => p.Label == constant).Y;
            var xRow = labels.Single(p => p.Label == "X").Y;
            var zeroRow = labels.Single(p => p.Label == "Balanced").Y;
            foreach (var series in chart.Series.Where(s => s.Id.StartsWith("psm-channel", StringComparison.Ordinal)))
                Assert.IsFalse(series.Points.Any(p => p.Y == constantRow));
            Assert.AreEqual(1 / Math.Sqrt(1.5), chart.Series[0].Points.Single(p => p.Y == xRow).X!.Value, 1e-12);
            Assert.AreEqual(1 / Math.Sqrt(2), chart.Series[1].Points.Single(p => p.Y == xRow).X!.Value, 1e-12);
            Assert.AreEqual(0d, chart.Series[1].Points.Single(p => p.Y == zeroRow).X);
            Assert.AreEqual(threshold, chart.Series.Single(s => s.Id == "threshold").Points[0].X);
            var (target, wire, prefix) = MixedChartPublicationTests.Output(output);
            var probe = new OfficeChartProbe("workbook.ok", "PC", true, true, true);
            var refused = PortableWorksheetCharts.Prepare(prefix, target, wire, "love", probe, 10000, false, null, ChartPlacement.Below, default);
            Assert.AreEqual("PortableChartImageDisabled", refused.Outcomes.Single(p => p.ArtifactId == artifact.Id).MessageKey);
            Assert.IsTrue(wire.Tables.Any(item => item.ArtifactId == "psm-love-data"));
            var distribution = refused.Plots.Single(p => p.ArtifactId == "psm-score-distribution");
            Assert.AreEqual(PortableWorksheetCharts.NativeId, distribution.Renderer);
            var bins = tables["psm-overlap-bins"];
            var native = distribution.Scatter!;
            for (int i = 0; i < native.Series[0].X.Length; i++)
            {
                var lo = Convert.ToDouble(bins.ValueAt(i + 2, 1));
                var hi = Convert.ToDouble(bins.ValueAt(i + 2, 2));
                bool Contains(double value) => value >= lo && (value < hi || i + 3 == bins.RowCount && value == hi);
                for (int arm = 0; arm < 2; arm++)
                {
                    Assert.AreEqual((lo + hi) / 2, native.Series[arm].X[i], 1e-14);
                    var scores = arm == 0 ? new[] { .2, .8 } : new[] { .18, .77, .46 };
                    var expectedCount = scores.Count(Contains);
                    Assert.AreEqual(expectedCount, Convert.ToInt32(bins.ValueAt(i + 2, 3 + arm)));
                    Assert.AreEqual((double)expectedCount, native.Series[arm].Y[i], 1e-14);
                }
            }
            var consent = PortableWorksheetCharts.Prepare(prefix, target, wire, "love", probe, 10000, true, null, ChartPlacement.Below, default);
            var image = consent.Plots.Single(p => p.ArtifactId == artifact.Id);
            Assert.AreEqual(PortableWorksheetCharts.ImageId, image.Renderer);
            VerifyLoveRows(image.Svg, labels);
            var preview = PortableChartSvg.Render(chart)!;
            VerifyLoveRows(preview.Svg, labels);
            Assert.AreEqual(preview.Svg, image.Svg);
            SaveEvidence($"love-{culture}.svg", image.Svg);

            // Display names need not be unique. Clone the prepared geometry with a repeated
            // name to exercise layout without rerunning the matching design.
            var repeated = chart.Series.Select(series => new ChartSeries(series.Id, series.Name, series.Role, series.Connection,
                series.Marker, series.Points.Select(point => new ChartPoint(point.X, point.Y, point.CategoryKey,
                    point.Label == "Balanced" ? "X" : point.Label, point.SourceRow, point.Lower, point.Upper, point.ObservationKey)),
                colorKey: series.ColorKey, dashed: series.Dashed)).ToArray();
            var repeatedChart = new ChartDescription(chart.Id, chart.ArtifactId, chart.ReferenceKey, chart.Title, chart.Caption,
                chart.Purpose, chart.Description, chart.Kind, chart.Availability, chart.XAxis, chart.YAxis, repeated,
                showLegend: true, legend: chart.Legend, dependencies: chart.Dependencies);
            var compact = PortableChartSvg.Render(repeatedChart, new(620, 360))!;
            var repeatedLabels = repeated.Single(s => s.Id == "covariate-labels").Points.Where(p => p.Y.HasValue).ToArray();
            Assert.AreEqual(2, repeatedLabels.Count(p => p.Label == "X"));
            VerifyLoveRows(compact.Svg, repeatedLabels);
            SaveEvidence($"love-{culture}-compact.svg", compact.Svg);
        }
    }

    private static void VerifyLoveRows(string rendered, ChartPoint[] labels)
    {
        var svg = XDocument.Parse(rendered);
        var displayed = svg.Descendants(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "covariate-label").ToArray();
        CollectionAssert.AreEqual(labels.Select(p => p.Y!.Value).ToArray(), displayed.Select(node => Number(node, "data-row")).ToArray());
        CollectionAssert.AreEqual(labels.Select(p => p.Label!).ToArray(), displayed.Select(node => VisibleText(node)).ToArray());
        var generic = svg.Descendants(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "point-label").ToArray();
        var leaders = svg.Descendants(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "point-leaders").Sum(node => node.Elements().Count());
        var baselines = displayed.Select(node => Number(node.Elements(Svg + "text").First(), "y")).ToArray();
        Assert.IsTrue(baselines.Zip(baselines.Skip(1)).All(pair => pair.First < pair.Second));
        Assert.IsTrue(svg.Descendants(Svg + "g").Where(node => ((string?)node.Attribute("data-id"))?.StartsWith("psm-channel-", StringComparison.Ordinal) == true)
            .SelectMany(node => node.Descendants(Svg + "title")).Any(node => node.Value == "X"));
        Console.WriteLine($"Dedicated visible rows {displayed.Length}; generic groups {generic.Length}; generic rectangles {generic.Sum(node => node.Descendants(Svg + "rect").Count())}; generic visible text {generic.Sum(node => node.Descendants(Svg + "text").Count())}; leaders {leaders}.");
        Assert.AreEqual(0, generic.Length);
        Assert.AreEqual(0, leaders);
    }

    private static string VisibleText(XElement parent) =>
        string.Concat(parent.Elements(Svg + "text").Select(node => node.Value));

    [TestMethod]
    public void UndefinedLoveValuesStillLeaveRoomForAChangedGuideline()
    {
        var projection = new PsmLovePlotProjection([new PsmLovePlotRow
        {
            VariableName = "Konštanta", SmdBefore = double.NaN, SmdAfterMatching = double.NaN,
            SmdAfterWeighting = double.NaN, Threshold = .6
        }]);
        Assert.AreEqual(.75, projection.MaximumX, 1e-14);
        Assert.IsTrue(double.IsNaN(projection.Before[0]));
        Assert.IsNull(projection.BuildDataTable()[1, 2]);
    }

    [TestMethod]
    public void VerticalIntervalLeavesMissingCapBlankAndKeepsGenuineZero()
    {
        var series = new ChartSeries("estimates", "Estimates", ChartSeriesRole.Observation,
            ChartConnection.Disconnected, ChartMarker.Point,
            [new(0, 1, lower: -1, upper: 3), new(1, 1, lower: 0), new(2, 0, lower: 0, upper: 0),
             new(3, null, upper: 4), new(4, -2)]);
        var chart = new ChartDescription("intervals", "intervals", "intervals", "Intervals", "Intervals", "Intervals", "Observed endpoints",
            ChartKind.XY, ChartAvailability.Available,
            new(ChartScale.Linear, "Group", minimum: 0, maximum: 4),
            new(ChartScale.Linear, "Difference", minimum: -2, maximum: 4), [series]);
        var restored = PortableOutputCodec.ReadChartDocument(PortableOutputCodec.WriteChartDocument(new ChartDocument("interval-control", [chart]))).Charts.Single();
        Assert.IsNull(restored.Series[0].Points[3].Y);
        Assert.AreEqual(4d, restored.Series[0].Points[3].Upper);
        var svg = XDocument.Parse(PortableChartSvg.Render(restored)!.Svg);
        var marks = svg.Descendants(Svg + "g").Single(node => (string?)node.Attribute("data-id") == "estimates");
        var markers = marks.Elements(Svg + "circle").ToArray();
        var segments = marks.Elements(Svg + "line").ToArray();
        Assert.AreEqual(4, markers.Length);
        Assert.AreEqual(6, segments.Length);
        var scaleY = 290d / 6;
        Assert.AreEqual(4 * scaleY, Number(segments[0], "y1") - Number(segments[0], "y2"), .002);
        Assert.AreEqual(Number(markers[1], "cy") + scaleY, Number(segments[3], "y1"), .002);
        Assert.AreEqual(Number(markers[2], "cy"), Number(segments[4], "y1"), .002);
        var clip = svg.Descendants(Svg + "clipPath").Single().Element(Svg + "rect")!;
        var cap = segments[4];
        var marker = markers[2];
        Assert.IsTrue(cap.IsBefore(marker));
        Assert.IsTrue(Number(cap, "x1") < Number(marker, "cx") - Number(marker, "r") - 1);
        Assert.IsTrue(Number(cap, "x2") > Number(marker, "cx") + Number(marker, "r") + 1);
        Assert.IsTrue(Number(segments[1], "x1") > Number(clip, "x"));
        Assert.IsTrue(Number(segments[5], "y1") > Number(clip, "y"));
        CollectionAssert.AreEqual(new[] { "L", "U", "–" }, marks.Elements(Svg + "text").Select(node => node.Value).ToArray());
        var opposite = new ChartSeries("estimates", "Estimates", ChartSeriesRole.Observation,
            ChartConnection.Disconnected, ChartMarker.Point,
            [new(0, 1, lower: -1, upper: 3), new(1, 1, upper: 0), new(2, 0, lower: 0, upper: 0),
             new(3, null, upper: 4), new(4, -2)]);
        var oppositeChart = new ChartDescription(chart.Id, chart.ArtifactId, chart.ReferenceKey, chart.Title, chart.Caption,
            chart.Purpose, chart.Description, chart.Kind, chart.Availability, chart.XAxis, chart.YAxis, [opposite]);
        var oppositeSvg = XDocument.Parse(PortableChartSvg.Render(oppositeChart)!.Svg);
        SaveEvidence("vertical-lower.svg", svg.ToString());
        SaveEvidence("vertical-upper.svg", oppositeSvg.ToString());
        Console.WriteLine($"Vertical lower-only and upper-only SVGs identical: {XNode.DeepEquals(svg, oppositeSvg)}.");
        Assert.IsFalse(XNode.DeepEquals(svg, oppositeSvg), "Opposite remaining endpoints need distinct drawings.");
    }

    [TestMethod]
    public void OriginalSixRowMcaKeepsOnePhysicalScaleAndNamedContributions()
    {
        var input = MixedChartPublicationTests.Worksheet(1, 1,
            [["A", "B"], ["No", "No"], ["No", "No"], ["No", "Yes"], ["Yes", "No"], ["Yes", "Yes"], ["Yes", "Yes"]]);
        var result = MultivariateWorkerContract.Run(AnalysisIds.MultipleCorrespondenceAnalysis, input,
            new CorrespondenceAnalysisOptions { Multiple = true, Header = SpreadsheetHeaderMode.Required }, default);
        var plots = result.Artifacts.OfType<OutputPlotArtifact>().ToArray();
        var plot = plots.Single(p => p.Id == "mca-map");
        var map = ChartDocumentProjection.Capture("mca", [plot]).Charts.Single();
        var series = map.Series.Single(s => s.Role == ChartSeriesRole.Observation);
        Assert.AreEqual(4, series.Points.Count);
        foreach (var point in series.Points)
        {
            Assert.AreEqual(Math.Sqrt(2d / 3), Math.Abs(point.X!.Value), 1e-12);
            Assert.AreEqual(Math.Sqrt(1d / 3), Math.Abs(point.Y!.Value), 1e-12);
        }
        var rendered = XDocument.Parse(PortableChartSvg.Render(map, new(820, 437))!.Svg);
        var clip = rendered.Descendants(Svg + "clipPath").Single().Element(Svg + "rect")!;
        var xUnits = (map.XAxis.Maximum!.Value - map.XAxis.Minimum!.Value) / (Number(clip, "width") - 8);
        var yUnits = (map.YAxis.Maximum!.Value - map.YAxis.Minimum!.Value) / (Number(clip, "height") - 8);
        Assert.AreEqual(xUnits, yUnits, 2e-8);
        foreach (var contribution in plots.Where(p => p.Id.StartsWith("mca-category-contribution-", StringComparison.Ordinal)))
        {
            var chart = ChartDocumentProjection.Capture("contributions", [contribution]).Charts.Single();
            Assert.AreEqual(4, chart.XAxis.Categories.Select(label => label.Text).Distinct().Count());
            foreach (var point in chart.Series.Single().Points) Assert.AreEqual(.25, point.Y!.Value, 1e-12);
            Assert.IsNotNull(PortableWorksheetCharts.ComposeColumns(chart));
        }
    }

    private static void SaveEvidence(string name, string contents)
    {
        if (Environment.GetEnvironmentVariable("BESH_CF_EVIDENCE") is { Length: > 0 } directory)
            File.WriteAllText(Path.Combine(directory, name), contents);
    }

    private static double Number(XElement node, string key) =>
        double.Parse(node.Attribute(key)!.Value, CultureInfo.InvariantCulture);
}
