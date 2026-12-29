using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class DiscriminantReviewDiagnosticsTests
{
    [DataTestMethod]
    [DataRow("en-US", "Conflicting worksheet positions", "try more folds", "Validation split 1", "Effective seed 0")]
    [DataRow("sk-SK", "Konfliktné pozície na hárku", "skúste viac častí", "V časti validácie 1", "Použitý zárodok 0")]
    public async Task CollisionCoordinatesAndClassCapacityRemedyAreLocalized(
        string locale, string collisionCaption, string capacityRemedy, string splitCaption, string seedCaption)
    {
        var storage = new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(),
            SavedForceEnglish = false
        };
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(storage));
        using var text = new OfficeStrings(new OfficePreferenceTests.Browser(locale), preferences);
        await text.InitializeAsync();
        var source = new SpreadsheetRangeData
        {
            WorkbookId = "synthetic-book", WorksheetId = "synthetic-sheet", WorksheetName = "Input",
            StartRow = 12, StartColumn = 8, RowCount = 9, ColumnCount = 2, Address = "H12:I20",
            Rows = [[SpreadsheetCellValue.TextCell("Class"), SpreadsheetCellValue.TextCell("Predictor")]]
        };
        foreach (var row in Enumerable.Range(13, 8))
            source.Rows.Add([row == 13 ? SpreadsheetCellValue.NumberCell(1) :
                SpreadsheetCellValue.TextCell(row <= 15 ? "1" : "Another class"), SpreadsheetCellValue.NumberCell(row)]);

        var options = new DiscriminantInputAnalysisOptions { GroupingColumnIndex = 0 };
        var collision = DiscriminantInputApplicationService.Prepare(source, options).Validation.Issues
            .First(issue => issue.Code == "discriminant.class-collision");
        var collisionMessage = text.InputIssueMessage(collision.Code, collision.Message);
        StringAssert.Contains(collisionMessage, collisionCaption);
        StringAssert.Contains(collisionMessage, "H13, H14");
        Assert.AreEqual(14, collision.WorksheetRow);
        Assert.AreEqual(8, collision.WorksheetColumn);

        source.Rows[1][0] = SpreadsheetCellValue.TextCell("1");
        options.Model.Validation = DiscriminantValidationMode.KFold;
        options.Model.Folds = 2;
        var impossible = DiscriminantInputApplicationService.Prepare(source, options).Validation.Issues.Single();
        Assert.AreEqual("discriminant.fold-count", impossible.Code);
        StringAssert.Contains(text.InputIssueMessage(impossible.Code, impossible.Message), capacityRemedy);

        for (int row = 1; row < source.Rows.Count; row++)
            source.Rows[row][0] = SpreadsheetCellValue.TextCell(row % 2 == 1 ? "A" : "B");
        options.Model.Seed = 0;
        Assert.IsTrue(DiscriminantInputApplicationService.Prepare(source, options).Validation.IsValid);
        var report = MultivariateWorkerContract.Run(AnalysisIds.DiscriminantAnalysis, source, options, default);
        var split = report.Artifacts.OfType<OutputDiagnosticArtifact>().Single();
        Assert.AreEqual("discriminant.fit-split", split.Code);
        var splitMessage = text.InputIssueMessage(split.Code, split.Message);
        StringAssert.Contains(splitMessage, splitCaption);
        StringAssert.Contains(splitMessage, seedCaption);
    }
}
