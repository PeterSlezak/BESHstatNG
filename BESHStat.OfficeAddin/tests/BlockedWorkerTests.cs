using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class BlockedWorkerTests
{
    [TestMethod]
    [DataRow(false, 3)]
    [DataRow(true, 3)]
    [DataRow(false, 2)]
    public void ReplayedWideInputRetainsRowsAndMatchesPreparedHandler(bool friedman, int treatments)
    {
        double?[][] sample = [[8, 7, 5], [10, 8, 9], [7, 6, 4], [12, 10, 8], [9, 9, 6], [11, 7, 7], [5, null, 2]];
        var source = new SpreadsheetRangeData
        {
            WorksheetId = "sheet", WorksheetName = "Input", WorkbookId = "book",
            StartRow = 10, StartColumn = 4, Address = treatments == 2 ? "D10:E17" : "D10:F17",
            RowCount = 8, ColumnCount = treatments, Rows =
            [
                new[] { "Before", "Week1", "Week2" }.Take(treatments).Select(SpreadsheetCellValue.TextCell).ToList(),
                ..sample.Select(row => row.Take(treatments).Select(value => value is double number
                    ? SpreadsheetCellValue.NumberCell(number) : SpreadsheetCellValue.BlankCell()).ToList())
            ]
        };
        SpreadsheetAnalysisOptions options = friedman
            ? new FriedmanAnalysisOptions(.07, true, true, true, true, true)
            : new RepeatedMeasuresAnovaAnalysisOptions(.07);
        var id = friedman ? AnalysisIds.Friedman : AnalysisIds.RepeatedMeasuresAnova;
        var policy = new BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks, 1, 2);
        var preview = BlockedSubjectCompilation.CompileWide(source, SpreadsheetHeaderMode.Required, policy, UnexpectedNumericCellPolicy.Warn);
        Assert.IsTrue(preview.Success);
        Assert.AreEqual(11, preview.Data.Cell(0, 0).ResponseSource.WorksheetRow);
        Assert.AreEqual(6, preview.Data.IncludedSubjects.Count);
        var direct = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(id, preview.Data, options));
        var packet = BlockedWorkerContract.Decode(BlockedWorkerContract.Capture(source, SpreadsheetHeaderMode.Required,
            UnexpectedNumericCellPolicy.Warn, options));
        var executions = 0;
        var background = BlockedWorkerContract.Compute(packet, () => executions++);
        Assert.AreEqual(1, executions);
        Assert.AreEqual(PortableOutputCodec.WriteDocument(direct), PortableOutputCodec.WriteDocument(background));
    }
}
