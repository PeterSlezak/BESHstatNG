using System.Buffers;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CdfPercentileLabelTests
{
    private static (OutputDocument Document, OutputPlotArtifact Plot, ChartDescription Chart) Worker(
        string[] labels, double[][] groups, string requests, CumulativeDistributionYScale scale)
    {
        var input = new GroupedNumericData(labels, groups);
        var options = new DistributionCurveOptions(SpreadsheetAnalysisKind.CumulativeDistributionPlot)
        {
            Mode = CumulativeDistributionPlotMode.EmpiricalOnly,
            YScale = scale,
            ExtendEmpirical = false,
            ShowPercentileLines = true,
            ShowPercentileLabels = true,
            PercentilesText = requests
        };
        var request = DistributionCurveWorkerContract.Prepare(input, options);
        var document = DistributionCurveWorkerContract.Compute(DistributionCurveWorkerContract.DecodeFragments(
            new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone()))));
        Assert.IsFalse(document.Artifacts.OfType<OutputDiagnosticArtifact>()
            .Any(item => item.Severity == OutputDiagnosticSeverity.Fault));
        document = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(document));
        var plot = document.Artifacts.OfType<OutputPlotArtifact>().Single();
        var chart = ChartDocumentProjection.Capture("percentile-label", [plot]);
        var frames = PortableOutputCodec.WriteChartDocument(chart);
        var decoded = PortableOutputCodec.ReadChartDocument(frames);
        CollectionAssert.AreEqual(frames.ToArray(), PortableOutputCodec.WriteChartDocument(decoded).ToArray());
        return (document, plot, decoded.Charts.Single());
    }

    private static ChartPoint[] References(ChartDescription chart) => chart.Series
        .Where(series => series.Id.Contains("-percentile-", StringComparison.Ordinal))
        .Select(series => series.Points.Single(point => point.Label is not null))
        .ToArray();

    [DataTestMethod]
    [DataRow(CumulativeDistributionYScale.Probability)]
    [DataRow(CumulativeDistributionYScale.Percent)]
    public async Task ExactTinyPercentilesSurviveWorkerTableChartPreviewAndPermittedImage(CumulativeDistributionYScale scale)
    {
        double[] requested = [.0001, 25, 50, 75, 99.9999];
        double[] expectedX = [.0001, .0001, .0002, .0003, .0004];
        string[] en = ["0.0001% = 0.0001", "25% = 0.0001", "50% = 0.0002", "75% = 0.0003", "99.9999% = 0.0004"];
        string[] sk = ["0,0001% = 0,0001", "25% = 0,0001", "50% = 0,0002", "75% = 0,0003", "99,9999% = 0,0004"];
        var (document, plot, chart) = Worker(["Rada"], [[.0001, .0002, .0003, .0004]],
            "0.0001; 25; 50; 75; 99.9999", scale);
        var table = document.Artifacts.OfType<OutputTableArtifact>().Last().Model;
        var first = table.TitleRows + table.HeaderTopRows;
        Assert.AreEqual(requested.Length, table.RowCount - first);
        for (var i = 0; i < requested.Length; i++)
        {
            Assert.AreEqual("Rada", table.Values[first + i, 0]);
            Assert.AreEqual(requested[i], (double)table.Values[first + i, 1]);
            Assert.AreEqual(expectedX[i], (double)table.Values[first + i, 2]);
        }

        var points = References(chart);
        var expectedY = requested.Select(p => scale == CumulativeDistributionYScale.Percent
            ? 100 * (p / 100) : p / 100).ToArray();
        CollectionAssert.AreEqual(expectedX, points.Select(p => p.X!.Value).ToArray());
        CollectionAssert.AreEqual(expectedY, points.Select(p => p.Y!.Value).ToArray());
        CollectionAssert.AreEqual(en, points.Select(p => p.Label).ToArray());

        using var session = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
            { Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false }));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), session);
        await strings.InitializeAsync();
        var localized = DistributionCurveText.Localize(chart, strings);
        Assert.IsNotNull(localized);
        var localizedPoints = References(localized);
        CollectionAssert.AreEqual(sk, localizedPoints.Select(p => p.Label).ToArray());
        CollectionAssert.AreEqual(expectedX, localizedPoints.Select(p => p.X!.Value).ToArray());
        CollectionAssert.AreEqual(expectedY, localizedPoints.Select(p => p.Y!.Value).ToArray());
        CollectionAssert.AreEqual(en, References(chart).Select(p => p.Label).ToArray());

        var appearance = new CdfWorksheetAppearance(640, 360);
        var previewEn = PortableWorksheetCharts.Preview(plot, null, appearance);
        var previewSk = PortableWorksheetCharts.Preview(plot, strings, appearance);
        Assert.IsNotNull(previewEn);
        Assert.IsNotNull(previewSk);
        AssertRenderedLabels(previewEn.Svg, en);
        AssertRenderedLabels(previewSk.Svg, sk);

        var (target, plan, prefix) = MixedChartPublicationTests.Output(document);
        var probe = new OfficeChartProbe("workbook.ok", "OfficeOnline", true, true, true);
        var allowed = PortableWorksheetCharts.Prepare(prefix, target, plan, "tiny-cdf", probe,
            10000, true, strings, ChartPlacement.Below, default, cdfAppearance: appearance);
        var image = allowed.Plots.Single();
        Assert.AreEqual("office.png", image.Renderer);
        Assert.AreEqual(previewSk.Svg, image.Svg);
        Assert.AreEqual((640d, 360d), (image.Width, image.Height));
        var refused = PortableWorksheetCharts.Prepare(prefix, target, plan, "tiny-cdf", probe,
            10000, false, strings, ChartPlacement.Below, default, cdfAppearance: appearance);
        Assert.AreEqual(0, refused.Plots.Count);
        Assert.AreEqual("chart.fallback-disabled", refused.Diagnostic);
    }

    [TestMethod]
    public void AdjacentPercentileRequestsRetainInteriorValuesAndTiedQuantilesStayTied()
    {
        const double edge = 99.99999999999999;
        double[] requests = [0.00010000001, 0.00010000002, 25.00000000001, 25.00000000002, edge];
        var (_, _, chart) = Worker(["Group"], [[-0.0002, 0, 3, 5]],
            string.Join("; ", requests.Select(value => value.ToString("R", CultureInfo.InvariantCulture))),
            CumulativeDistributionYScale.Percent);
        var labels = References(chart).Select(point => point.Label!.Split("% = ", StringSplitOptions.None)).ToArray();
        var percents = labels.Select(parts => double.Parse(parts[0], CultureInfo.InvariantCulture)).ToArray();
        CollectionAssert.AreEqual(requests, percents);
        Assert.IsTrue(percents.All(p => p > 0 && p < 100));
        CollectionAssert.AreEqual(new[] { "-0.0002", "-0.0002", "0", "0", "5" },
            labels.Select(parts => parts[1]).ToArray());
    }

    [TestMethod]
    public void LargeCloseValuesAdaptPrecisionWithoutChangingOrdinaryLabels()
    {
        double[] input = [-0.0001, -0d, 7, 1000000000000d, 1000000000000.1, 1000000000000.2];
        var (_, _, chart) = Worker(["Values"], [input], "15; 30; 50; 65; 80; 95",
            CumulativeDistributionYScale.Probability);
        var points = References(chart);
        var labels = points.Select(point => point.Label!.Split("% = ", StringSplitOptions.None)[1]).ToArray();
        CollectionAssert.AreEqual(new[] { "-0.0001", "0", "7" }, labels[..3]);
        CollectionAssert.AreEqual(input, labels.Select(label => double.Parse(label, CultureInfo.InvariantCulture)).ToArray());
        Assert.AreEqual(labels.Length, labels.Distinct(StringComparer.Ordinal).Count());
        CollectionAssert.AreEqual(input, points.Select(point => point.X!.Value).ToArray());
    }

    [TestMethod]
    public async Task SlovakLocalizesNumericSuffixAndKeepsPunctuationInSourceNames()
    {
        const string first = "=Ž.1: 25% = 9.5";
        const string second = "Č.2";
        var fallbackSlovak = (CultureInfo)CultureInfo.GetCultureInfo("sk").Clone();
        fallbackSlovak.NumberFormat.NumberDecimalSeparator = ".";
        Assert.AreEqual(first + ": 0,0001% = -0,0001",
            CdfPercentileLabelFormatter.Localize(first + ": 0.0001% = -0.0001", first, fallbackSlovak));
        var (_, plot, chart) = Worker([first, second], [[-.0001, -.0001, 0, 2], [.0002, 1, 3, 5]],
            "50", CumulativeDistributionYScale.Probability);
        CollectionAssert.AreEqual(new[] { first + ": 50% = -0.0001", second + ": 50% = 1" },
            References(chart).Select(point => point.Label).ToArray());
        using var session = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
            { Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false }));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), session);
        await strings.InitializeAsync();
        var preview = PortableWorksheetCharts.Preview(plot, strings);
        Assert.IsNotNull(preview);
        AssertRenderedLabels(preview.Svg, [first + ": 50% = -0,0001", second + ": 50% = 1"]);
    }

    private static void AssertRenderedLabels(string svg, string[] expected)
    {
        var text = XDocument.Parse(svg).Descendants().Where(node => node.Name.LocalName == "text")
            .Select(node => node.Value).ToArray();
        foreach (var label in expected)
            CollectionAssert.Contains(text, label);
    }
}
