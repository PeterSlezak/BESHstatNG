using System.Globalization;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class RocReportPublicationTests
{
    [DataTestMethod]
    [DataRow(126, true)]
    [DataRow(125, false)]
    [DataRow(98, false)]
    public void ChargesCompleteRocTablesAndBackingIndependently(int allowance, bool editable)
    {
        var (prefix, wire, charts) = Prepare(allowance);
        if (editable && Environment.GetEnvironmentVariable("BESH_ROC_REPORT_CAPTURE") is { } path)
            File.WriteAllText(path, PortableOutputCodec.WriteDocument(prefix.SourceDocument));
        Assert.AreEqual(98L, prefix.Requested);
        Assert.AreEqual(98L, prefix.Retained);
        Assert.IsNull(prefix.FirstOmittedTable);
        CollectionAssert.AreEqual(new[] { OutputDocument.DistributionRocSummaryTableId, OutputDocument.DistributionRocCutoffsTableId, "table-2" },
            wire.Tables.Select(table => table.ArtifactId).ToArray());
        var summary = prefix.Document.Artifacts.OfType<OutputTableArtifact>().First().Model;
        Assert.AreEqual("=Pozitívne", summary.Values[1, 1]);
        Assert.AreEqual("@Negatívne", summary.Values[3, 1]);
        Assert.AreEqual("score ≥ c → positive; score < c → negative", summary.Values[6, 1]);
        Assert.AreEqual(.75, summary.Values[7, 1]);
        if (editable)
        {
            var chart = charts.Plots.Single();
            Assert.AreEqual("office.xy", chart.Renderer);
            Assert.AreEqual(28, chart.Scatter!.HelperPositions);
        }
        else
        {
            Assert.AreEqual(0, charts.Plots.Count);
            Assert.AreEqual("chart.helper-budget", charts.Outcomes.Single().Diagnostic);
        }
    }

    [DataTestMethod]
    [DataRow(13, 7, 2)]
    [DataRow(12, 7, 1)]
    public void PrefixBeforeClassifierContextCannotPublishCurveEvenWithImagePermission(int allowance, int row, int column)
    {
        var (prefix, wire, charts) = Prepare(allowance, allowImage: true);
        Assert.AreEqual((long)allowance, prefix.Retained);
        Assert.AreEqual(OutputDocument.DistributionRocSummaryTableId, prefix.FirstOmittedTable);
        Assert.AreEqual((row, column), (prefix.FirstOmittedRow, prefix.FirstOmittedColumn));
        Assert.IsTrue(wire.Tables.All(table => table.ArtifactId != OutputDocument.DistributionRocCutoffsTableId));
        Assert.IsFalse(prefix.Document.Artifacts.OfType<OutputTableArtifact>().Any(table =>
            table.Model.Values.Cast<object>().Any(value => Equals(value, "Wilcoxon AUC"))));
        Assert.AreEqual(0, charts.Plots.Count);
        Assert.AreEqual("chart.dependency-omitted", charts.Outcomes.Single().Diagnostic);
    }

    private static (WorksheetOutputPrefix Prefix, OfficeOutputPlan Wire, PortableWorksheetCharts.Plan Charts) Prepare(
        int allowance, bool allowImage = false)
    {
        var input = new GroupedNumericData(["=Pozitívne", "@Negatívne"], [[.9, .7, .4], [.7, .3]]);
        var options = new DistributionCurveOptions(SpreadsheetAnalysisKind.RocCurve);
        var document = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(AnalysisIds.RocCurve, input, options));
        var target = TargetPlanner.Create(new SpreadsheetOutputTarget
        {
            Destination = SpreadsheetOutputDestination.NewWorksheet, StartRow = 9, StartColumn = 7, WorksheetName = "Results"
        }, HostCapabilityProfiles.WindowsExcelDna());
        var data = OfficePreferenceTests.Snapshot().ToData();
        data.WorksheetOutputCells = allowance.ToString(CultureInfo.InvariantCulture);
        var preferences = PreferenceSnapshot.Normalize(data).Snapshot;
        var wire = OutputPlanPresentation.Prepare(document, target.ToTarget(), .05, preferences, true, out var prefix);
        var charts = PortableWorksheetCharts.Prepare(prefix, target, wire, "roc-report",
            new("workbook.ok", "OfficeOnline", true, true, true), allowance - prefix.Retained, allowImage, null, ChartPlacement.Below, default);
        return (prefix, wire, charts);
    }
}
