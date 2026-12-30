using System.Buffers;
using System.Text;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class AncovaWorkerTests
{
    [TestMethod]
    public void AncovaPagedRequestKeepsPhysicalInputReferencesAndNativeSeries()
    {
        var source = Control();
        var options = new AncovaOptions(0, 3, [1], heterogeneous: true, reference: [100],
            output: AncovaOutput.JohnsonNeyman | AncovaOutput.MeansChart | AncovaOutput.FitChart | AncovaOutput.ResidualChart);
        var request = AncovaWorkerContract.Prepare(source, options, false);
        var wire = new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(request.EncodeStandalone()));
        var captured = AncovaWorkerContract.DecodeFragments(wire);
        Assert.AreEqual("Trials '26", captured.Source.WorksheetName);
        Assert.AreEqual(100, captured.Options.Reference[0]);
        var report = AncovaWorkerContract.Compute(captured);
        var plots = report.Artifacts.OfType<OutputPlotArtifact>().ToArray();
        Assert.AreEqual(3, plots.Length);
        var response = PortableWorksheetCharts.Compose(plots.Single(p => p.Id == "ancova-response").Data.PreparedXY, true);
        Assert.IsNotNull(response);
        Assert.AreEqual(4, response.Series.Count);
        CollectionAssert.AreEqual(new[] { 98d, 102d }, response.Series[1].X.ToArray());
        CollectionAssert.AreEqual(new[] { 8d, 12d }, response.Series[1].Y.ToArray());
        CollectionAssert.AreEqual(new[] { 4d, 16d }, response.Series[3].Y.ToArray());
        var intervals = PortableWorksheetCharts.Compose(plots.Single(p => p.Id == "ancova-adjusted").Data.PreparedXY, true);
        Assert.IsNotNull(intervals);
        Assert.AreEqual(7, intervals.Series.Count);
        Assert.IsTrue(intervals.Series.Skip(1).All(s => s.X.Length == 2));
    }

    [TestMethod]
    public void AncovaSlovakWorkerPreservesNumbersAndLocalizesReportsAndCharts()
    {
        var source = Control();
        source.Rows[1][3] = SpreadsheetCellValue.TextCell("Common");
        for (var i = 2; i < 6; i++) source.Rows[i][3] = SpreadsheetCellValue.TextCell("Common");
        var documents = new[] { "en-US", "sk-SK" }.Select(culture =>
        {
            var options = new AncovaOptions(0, 3, [1], heterogeneous: true, reference: [1e8],
                output: AncovaOutput.JohnsonNeyman | AncovaOutput.MarginalComparisons | AncovaOutput.FitChart |
                    AncovaOutput.Residuals | AncovaOutput.Coefficients,
                numericCulture: "sk-SK", reportCulture: culture);
            return AncovaWorkerContract.Compute(AncovaWorkerContract.DecodeFragments(new(
                Encoding.UTF8.GetBytes(AncovaWorkerContract.Prepare(source, options, false).EncodeStandalone()))));
        }).ToArray();
        var english = documents[0].Artifacts.OfType<OutputTableArtifact>().ToDictionary(table => table.Id);
        var slovak = documents[1].Artifacts.OfType<OutputTableArtifact>().ToDictionary(table => table.Id);
        Assert.AreEqual("Jednofaktorové", slovak["table-ancova-model"].Model.Values[3, 1]);
        Assert.AreEqual("Common", slovak["table-ancova-a-means"].Model.Values[2, 0]);
        Assert.AreEqual("Pôvodné p", slovak["table-ancova-a-pairs"].Model.Values[1, 6]);
        Assert.AreEqual("Pozorované odozvy a regresné priamky", documents[1].Artifacts.OfType<OutputPlotArtifact>().Single().Caption);
        CollectionAssert.AreEqual(english.Keys.ToArray(), slovak.Keys.ToArray());
        var numeric = 0;
        foreach (var (id, left) in english)
        {
            var right = slovak[id];
            for (var row = 0; row < left.RowCount; row++)
            for (var column = 0; column < left.ColumnCount; column++)
                if (left.Model.Values[row, column] is double or int)
                {
                    Assert.AreEqual(left.Model.Values[row, column], right.Model.Values[row, column], $"{id}[{row},{column}]");
                    numeric++;
                }
        }
        Assert.IsTrue(numeric > 100);
        Assert.AreEqual(98.84732271625673, (double)slovak["table-ancova-jn-boundaries"].Model.Values[2, 0], 1e-10);
        Assert.AreEqual(101.15267728374327, (double)slovak["table-ancova-jn-boundaries"].Model.Values[3, 0], 1e-10);
    }

    [TestMethod]
    public void AncovaValidationAndRunRejectTheSameWorksheetError()
    {
        var source = Control();
        source.Rows[2][1] = SpreadsheetCellValue.ErrorCell("#N/A", "native-code");
        var options = new AncovaOptions(0, 3, [1]);
        foreach (var review in new[] { true, false })
        {
            var report = AncovaWorkerContract.Run(source, options, review, CancellationToken.None);
            var fault = report.Artifacts.OfType<OutputDiagnosticArtifact>().Single();
            Assert.AreEqual("ancova.cell-error", fault.Code);
            StringAssert.Contains(fault.Message, "native-code");
            StringAssert.Contains(fault.Message, "Worksheet row 14");
        }
    }

    private static SpreadsheetRangeData Control()
    {
        var source = new SpreadsheetRangeData
        {
            WorksheetName = "Trials '26", StartColumn = 2, StartRow = 12, ColumnCount = 4,
            RowCount = 11, Address = "B12:E22"
        };
        source.Rows.Add(new[] { "Y", "X", "X", "Group" }.Select(SpreadsheetCellValue.TextCell).ToList());
        int[] response = [9, 8, 10, 10, 13, 5, 6, 10, 12, 17];
        for (var i = 0; i < response.Length; i++)
            source.Rows.Add([SpreadsheetCellValue.NumberCell(response[i]), SpreadsheetCellValue.NumberCell(98 + i % 5),
                SpreadsheetCellValue.ErrorCell("#N/A"), SpreadsheetCellValue.TextCell(i < 5 ? "G1" : "G2")]);
        return source;
    }
}
