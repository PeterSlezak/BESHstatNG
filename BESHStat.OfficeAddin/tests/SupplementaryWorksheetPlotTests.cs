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
