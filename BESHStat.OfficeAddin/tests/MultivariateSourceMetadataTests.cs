using System.Buffers;
using System.Globalization;
using System.Text;
using BESHStatNG.Core.parametric;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class MultivariateSourceMetadataTests
{
    private const string Named = "=Mária's Source 08.02.xlsx";
    private const string Sheet = "Mária's údaje";
    private const string Address = "C9:D13";

    [DataTestMethod]
    [DataRow("en-US", Named, Named)]
    [DataRow("en-US", "", "Unavailable")]
    [DataRow("sk-SK", Named, Named)]
    [DataRow("sk-SK", " \u00a0", "Unavailable")]
    public void PcaSourceMetadataSurvivesTypedWorkerAndRetainedWorksheetPlan(string locale, string name, string expected)
    {
        var oldCulture = CultureInfo.CurrentCulture;
        var oldUiCulture = CultureInfo.CurrentUICulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(locale);
            var source = Range(name, 3, Address, [[1d, 9], [3d, 8], [5d, 10], [7d, 12], [9d, 11]]);
            var options = new PcaAnalysisOptions { Header = SpreadsheetHeaderMode.None, IncludePlots = false };
            var detached = RoundTrip(source, options);
            Assert.AreEqual(name, detached.First.WorkbookName);
            Assert.AreEqual(source.WorkbookId, detached.First.WorkbookId);
            Assert.AreEqual(source.SelectionRevision, detached.First.SelectionRevision);
            Assert.AreEqual(source.WorksheetId, detached.First.WorksheetId);
            Assert.AreEqual(9, detached.First.StartRow);
            Assert.AreEqual(3, detached.First.StartColumn);
            var typed = MultivariateWorkerContract.Run(AnalysisIds.Pca, source, options, default);
            var worker = MultivariateWorkerContract.Compute(detached);
            Assert.AreEqual(PortableOutputCodec.WriteDocument(typed), PortableOutputCodec.WriteDocument(worker));
            source.WorkbookName = "Later workbook name";
            var summary = worker.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == "pca-summary").Model.Values;
            Assert.AreEqual("Source workbook", summary[10, 0]);
            Assert.AreEqual(expected, summary[10, 1]);
            Assert.AreEqual(Sheet, summary[11, 1]);
            Assert.AreEqual(Address, summary[12, 1]);
            var semantic = OutputSemanticPlanner.Create(worker, null, .05);
            foreach (var targetName in new[] { "First results", "Results again" })
            {
                var target = new SpreadsheetOutputTarget
                {
                    Destination = SpreadsheetOutputDestination.NewWorksheet, WorksheetName = targetName, StartRow = 3, StartColumn = 4
                };
                var layout = OutputLayoutPlanner.Create(worker, target, semanticPlan: semantic);
                var plan = OfficeOutputPlanAdapter.Prepare(worker, semantic, layout);
                var table = plan.Tables.Single(item => item.ArtifactId == "pca-summary");
                var value = table.Cells.Single(cell => cell.Row == 10 && cell.Column == 1).Value;
                Assert.AreEqual("text", value.Kind);
                Assert.AreEqual(expected, value.TextValue);
            }
        }
        finally
        {
            CultureInfo.CurrentCulture = oldCulture;
            CultureInfo.CurrentUICulture = oldUiCulture;
        }
    }

    [TestMethod]
    public void PairedHotellingWorkerRetainsBothSourceRangesWithExistingUnaffectedLayout()
    {
        var first = Range("", 3, Address, [[1d, 9], [3d, 8], [5d, 10], [7d, 12], [9d, 11]]);
        var second = Range("", 5, "E9:F13", [[4d, 8], [5d, 10], [4d, 10], [3d, 9], [4d, 13]]);
        var ranges = new SpreadsheetRangeSetData { Ranges = [first, second] };
        var options = new HotellingAnalysisOptions(HotellingMeanTestMode.Paired, .05, SpreadsheetHeaderMode.None);
        var detached = RoundTrip(ranges, options);
        Assert.IsNotNull(detached.Second);
        Assert.AreEqual("", detached.First.WorkbookName);
        Assert.AreEqual("", detached.Second.WorkbookName);
        Assert.AreEqual(first.WorkbookId, detached.Second.WorkbookId);
        Assert.AreEqual(first.SelectionRevision, detached.Second.SelectionRevision);
        Assert.AreEqual(first.Address, detached.First.Address);
        Assert.AreEqual(second.Address, detached.Second.Address);
        Assert.AreEqual(5, detached.Second.StartColumn);
        var document = MultivariateWorkerContract.Compute(detached);
        var tables = document.Artifacts.OfType<OutputTableArtifact>().ToDictionary(table => table.Id);
        var coordinates = tables["table-hotelling-coordinates"];
        // The paired differences have means (1, 0), sample variances (12.5, 4.5)
        // and a simultaneous T² critical value of (8/3) times the F(2,3) quantile.
        var critical = 4 * (Math.Pow(.05, -2d / 3) - 1);
        for (int i = 0; i < 2; i++)
        {
            var mean = 1d - i;
            var margin = Math.Sqrt(critical * (i == 0 ? 12.5 : 4.5) / 5);
            Assert.AreEqual(mean, Convert.ToDouble(coordinates.ValueAt(i + 2, 5)), 1e-12);
            Assert.AreEqual(mean - margin, Convert.ToDouble(coordinates.ValueAt(i + 2, 8)), 1e-9);
            Assert.AreEqual(mean + margin, Convert.ToDouble(coordinates.ValueAt(i + 2, 9)), 1e-9);
        }
        foreach (var (id, source) in new[] { ("table-hotelling-first-source", first), ("table-hotelling-second-source", second) })
        {
            var audit = tables[id].Model.Values.Cast<object>().ToArray();
            CollectionAssert.Contains(audit, Sheet);
            CollectionAssert.Contains(audit, source.Address);
            CollectionAssert.DoesNotContain(audit, "Unavailable");
        }
    }

    private static MultivariateWorkerRequest RoundTrip(SpreadsheetAnalysisInput input, SpreadsheetAnalysisOptions options)
    {
        var request = MultivariateWorkerContract.Prepare(input, options);
        return MultivariateWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone())));
    }

    private static SpreadsheetRangeData Range(string name, int col, string address, double[][] rows) =>
        new()
        {
            WorkbookId = "opaque workbook id", WorkbookName = name, WorksheetId = "physical sheet id", WorksheetName = Sheet,
            SelectionRevision = "source lease token", Address = address, StartRow = 9, StartColumn = col, RowCount = rows.Length, ColumnCount = 2,
            Rows = rows.Select(row => row.Select(value => SpreadsheetCellValue.NumberCell(value)).ToList()).ToList()
        };
}
