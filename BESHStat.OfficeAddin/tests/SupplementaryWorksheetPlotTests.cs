using System.Globalization;
using System.Xml.Linq;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Core.parametric;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SupplementaryWorksheetPlotTests
{
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";

    [TestMethod]
    public void MannWhitneyHistogramPreservesPreparedBinPercentagesAndMirrorsGroupTwo()
    {
        var input = MannWhitneyApplicationService.HistogramInput([[1d, 2, 2, 5], [2d, 4, 6]], ["One", "Two"]);
        var histogram = CategoricalHistogramCore.Compute(input.Item1, input.Item2, new()
        {
            PlotType = CategoricalHistogramPlotType.Comparative,
            BinningRule = CategoricalHistogramBinningRule.FreedmanDiaconis
        });
        var artifact = new OutputPlotArtifact("plot-histogram", "mann-whitney-comparative-histogram",
            "Comparison", "Comparative histogram", "Prepared histogram");

        var preview = SupplementaryWorksheetPlots.Preview(artifact, histogram);
        Assert.IsNotNull(preview);
        Assert.IsNull(preview.Scatter);
        var graphic = XElement.Parse(preview.Svg);
        var bars = graphic.Elements(Svg + "rect").Where(rect => rect.Element(Svg + "title") is not null).ToArray();
        Assert.AreEqual(histogram.BinCount * 2, bars.Length);
        var maximum = histogram.Series.SelectMany(series => series.PlotValues).Max();
        for (var bin = 0; bin < histogram.BinCount; bin++)
        {
            var upper = bars[bin * 2];
            var lower = bars[bin * 2 + 1];
            Assert.AreEqual(Value(upper, "x"), Value(lower, "x"));
            Assert.AreEqual(Value(upper, "width"), Value(lower, "width"));
            Assert.AreEqual(135 * histogram.Series[0].PlotValues[bin] / maximum, Value(upper, "height"), 1e-10);
            Assert.AreEqual(135 * histogram.Series[1].PlotValues[bin] / maximum, Value(lower, "height"), 1e-10);
            Assert.AreEqual(Value(lower, "y"), Value(upper, "y") + Value(upper, "height"), 1e-10);
        }
    }

    [TestMethod]
    public void StoredIntervalPlotsRetainLabeledRowsAndDecisionShapes()
    {
        var artifact = new OutputPlotArtifact("plot-dunnett", "dunnett", "Stored intervals",
            OutputPlotData.FromComparison(new MultipleComparisonPlotData
            {
                ProcedureName = "Dunnett", Alpha = .05, Labels = ["B / A", "C / A"],
                Estimates = [-2, 2], LowerLimits = [-3, -.5], UpperLimits = [-1, 4]
            }, ["square: reject", "diamond: numerically unresolved"]), "Dunnett", "Source estimate roles");
        var preview = SupplementaryWorksheetPlots.Preview(artifact);
        Assert.IsNotNull(preview);
        Assert.IsNull(preview.Scatter);
        var graphic = XElement.Parse(preview.Svg);
        var labels = graphic.Elements(Svg + "text").Where(text => text.Value.Contains(" / A", StringComparison.Ordinal)).ToArray();
        CollectionAssert.AreEqual(new[] { "B / A", "C / A" }, labels.Select(label => label.Value).ToArray());
        Assert.IsTrue(Value(labels[0], "y") < Value(labels[1], "y"));
        Assert.AreEqual(1, graphic.Elements(Svg + "polygon").Count());
    }

    [TestMethod]
    public void CatalystDunnettPreviewFitsStoredIdentitiesAndDecisionMarkers()
    {
        double[][] groups = [[50.7,51.5,49.2,53.1,52.7], [54.1,53.8,53.1,52.5,54.0],
            [52.7,53.9,57.0,54.1,52.5], [51.2,50.8,49.7,48.0,47.2]];
        string[] names = ["Control", "Catalyst 1", "Catalyst 2", "Catalyst 3"];
        var input = new AssumptionReportInput(groups, names);
        var result = OneWayAnovaApplicationService.Run(new GroupedNumericData(names, groups),
            new() { Dunnett = new(DunnettControlSelection.Choices(input)[0], true) });
        var artifact = result.Supplements.PlotArtifacts.Single(plot => plot.Id == "plot-dunnett");
        var preview = SupplementaryWorksheetPlots.Preview(artifact);
        Assert.IsNotNull(preview);
        var graphic = XElement.Parse(preview.Svg);
        var labels = graphic.Elements(Svg + "text").Select(text => text.Value)
            .Where(text => text.StartsWith("Catalyst ", StringComparison.Ordinal)).ToArray();
        CollectionAssert.AreEqual(new[]
        {
            "Catalyst 1 [admitted:1] vs Control [admitted:0]; Do not reject",
            "Catalyst 2 [admitted:2] vs Control [admitted:0]; Reject",
            "Catalyst 3 [admitted:3] vs Control [admitted:0]; Do not reject"
        }, labels);
        StringAssert.Contains(graphic.Element(Svg + "desc")!.Value, "not equivalence");
        Assert.AreEqual(2, graphic.Elements(Svg + "circle").Count());
        var zero = graphic.Elements(Svg + "line").Single(line => line.Attribute("stroke-dasharray") is not null);
        Assert.AreEqual(Value(zero, "x1"), Value(zero, "x2"));
        var geometry = artifact.Data!.ScatterGeometry!;
        var axis = graphic.Elements(Svg + "line").First();
        double X(double value) => Value(axis, "x1") + (Value(axis, "x2") - Value(axis, "x1")) *
            ((value - geometry.XMinimum) / (geometry.XMaximum - geometry.XMinimum));
        Assert.AreEqual(X(0), Value(zero, "x1"), 1e-10);
        var intervals = graphic.Descendants(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "comparison-interval")
            .Select(interval => interval.Elements(Svg + "line").Single(line => Value(line, "y1") == Value(line, "y2"))).ToArray();
        var retained = new OutputDocument(result.Supplements.Dunnett.Tables.Select(table =>
            (OutputArtifact)new OutputTableArtifact("dunnett-results-" + table.Artifact.Index,
                table.Artifact.Model, "Dunnett results")).Append(artifact));
        var (target, wire, prefix) = MixedChartPublicationTests.Output(retained);
        var probe = new OfficeChartProbe("workbook.ok", "PC", true, true, true);
        var refused = PortableWorksheetCharts.Prepare(prefix, target, wire, "dunnett", probe, 0, false, null, ChartPlacement.Below, default);
        Assert.AreEqual("PortableChartImageDisabled", refused.Outcomes.Single().MessageKey);
        Assert.AreEqual(0, refused.Plots.Count);
        Assert.IsTrue(wire.Tables.Count > 0);
        var allowed = PortableWorksheetCharts.Prepare(prefix, target, wire, "dunnett", probe, 0, true, null, ChartPlacement.Below, default);
        Assert.AreEqual(PortableWorksheetCharts.ImageId, allowed.Plots.Single().Renderer);
        Assert.AreEqual(preview.Svg, allowed.Plots.Single().Svg);
        Assert.IsNull(allowed.Plots.Single().Scatter);
        var rows = result.Supplements.Dunnett.Result.Comparisons;
        Assert.AreEqual(rows.Length, intervals.Length);
        for (var i = 0; i < rows.Length; i++)
        {
            Assert.AreEqual(X(rows[i].Lower), Value(intervals[i], "x1"), 1e-10);
            Assert.AreEqual(X(rows[i].Upper), Value(intervals[i], "x2"), 1e-10);
        }
    }

    [TestMethod]
    public void HsuPreviewAndConsentedImageRetainConstrainedBounds()
    {
        string[] groups = ["Low", "Middle", "High"];
        var result = OneWayAnovaApplicationService.Run(new GroupedNumericData(groups, [[1, 2, 3], [2, 3, 4], [6, 7, 8]]),
            new() { HsuMcb = new(BestDirection.HighestMean, true) });
        var hsu = result.Supplements.HsuMcb;
        var artifact = result.Supplements.PlotArtifacts.Single(plot => plot.Id == "plot-hsu");
        var preview = SupplementaryWorksheetPlots.Preview(artifact)!;
        var graphic = XElement.Parse(preview.Svg);
        var estimates = graphic.Elements(Svg + "circle").ToArray();
        var axis = graphic.Elements(Svg + "line").First();
        var geometry = artifact.Data!.ScatterGeometry!;
        double X(double value) => Value(axis, "x1") + (Value(axis, "x2") - Value(axis, "x1")) *
            ((value - geometry.XMinimum) / (geometry.XMaximum - geometry.XMinimum));
        CollectionAssert.AreEqual(groups, hsu.Result.Comparisons.Select(row => row.Group.Label).ToArray());
        var intervals = graphic.Elements(Svg + "g").Where(node => (string?)node.Attribute("data-role") == "comparison-interval").ToArray();
        double[] differences = [-5, -4, 4];
        for (int i = 0; i < differences.Length; i++)
        {
            var row = hsu.Result.Comparisons[i];
            Assert.AreEqual(differences[i], row.Estimate, 1e-12);
            Assert.AreEqual(X(differences[i]), Value(estimates[i], "cx"), 1e-9);
            Assert.IsTrue(row.Lower <= 0 && row.Upper >= 0);
            var endpoints = intervals[i].Elements(Svg + "line").Where(node => node.Attribute("data-endpoint") is not null).ToArray();
            Assert.AreEqual(X(row.Lower), Value(endpoints[0], "x1"), 1e-9);
            Assert.AreEqual(X(row.Upper), Value(endpoints[^1], "x1"), 1e-9);
        }
        var document = new OutputDocument(hsu.Tables.Select(table =>
            (OutputArtifact)new OutputTableArtifact("hsu-results-" + table.Artifact.Index, table.Artifact.Model, "Hsu MCB results")).Append(artifact));
        var (target, wire, prefix) = MixedChartPublicationTests.Output(document);
        var probe = new OfficeChartProbe("workbook.ok", "PC", true, true, true);
        var refused = PortableWorksheetCharts.Prepare(prefix, target, wire, "hsu", probe, 0, false, null, ChartPlacement.Below, default);
        Assert.AreEqual("PortableChartImageDisabled", refused.Outcomes.Single().MessageKey);
        Assert.AreEqual(0, refused.Plots.Count);
        Assert.IsTrue(wire.Tables.Count > 0);
        var permitted = PortableWorksheetCharts.Prepare(prefix, target, wire, "hsu", probe, 0, true, null, ChartPlacement.Below, default);
        Assert.AreEqual(PortableWorksheetCharts.ImageId, permitted.Plots.Single().Renderer);
        Assert.AreEqual(preview.Svg, permitted.Plots.Single().Svg);
    }

    [TestMethod]
    public void SymmetryRetainsAPhysicallySquareIdentityReference()
    {
        var geometry = SymmetryPlotSpec.Build(0, "One", [1d, 2, 4, 7, 11], AssumptionSymmetryMethod.CabilioMasaro);
        var artifact = new OutputPlotArtifact("plot-symmetry-group-1", "symmetry", "Stored distances",
            OutputPlotData.FromSymmetry(geometry), geometry.Plot.Title, "Paired tail distances");
        var preview = SupplementaryWorksheetPlots.Preview(artifact);
        Assert.IsNotNull(preview);
        Assert.IsNull(preview.Scatter);
        var graphic = XElement.Parse(preview.Svg);
        var identity = graphic.Elements(Svg + "line").Skip(2).First();
        Assert.AreEqual(Value(identity, "x2") - Value(identity, "x1"), Value(identity, "y1") - Value(identity, "y2"), 1e-10);
    }

    private static double Value(XElement element, string property) =>
        double.Parse(element.Attribute(property)!.Value, CultureInfo.InvariantCulture);
}
