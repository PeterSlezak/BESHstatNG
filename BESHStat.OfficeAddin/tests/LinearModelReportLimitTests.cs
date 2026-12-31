using System.Globalization;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class LinearModelReportLimitTests
{
    internal const string WeightTableId = "table-linear-model-observation-weights";

    [TestMethod]
    public void ReorderedOverlappingTrainingAreasResolveOnlyUniquePhysicalColumns()
    {
        const string sheet = "Peter's inputs, December";
        var shapes = LinearModelTrainingAreas.Parse("'Peter''s inputs, December'!D1:D11, A1:B11, B1:B11", null);
        Assert.AreEqual(2, shapes.Length);
        Assert.AreEqual(sheet, shapes[0].WorksheetName);
        CollectionAssert.AreEqual(new[] { "A1:B11", "D1:D11" }, shapes.Select(area => area.Address).ToArray());
        Assert.AreEqual(33, shapes.Sum(area => area.RowCount * area.ColumnCount));
        var entered = LinearModelTrainingAreas.Parse("A1:B11,D1:D11", sheet);
        CollectionAssert.AreEqual(shapes.Select(area => area.QualifiedAddress).ToArray(),
            entered.Select(area => area.QualifiedAddress).ToArray());
        Assert.ThrowsException<ArgumentException>(() => LinearModelTrainingAreas.Parse("A1:B11,D2:D12", sheet));
        Assert.ThrowsException<ArgumentException>(() => LinearModelTrainingAreas.Parse("A1:B11,Other!D1:D11", sheet));
        Assert.ThrowsException<ArgumentException>(() => LinearModelTrainingAreas.Parse("A1:B11,,D1:D11", sheet));
    }

    [TestMethod]
    [DataRow(1111, false)]
    [DataRow(1111, true)]
    [DataRow(5001, false)]
    [DataRow(5001, true)]
    public async Task PagedWeightReportUsesTheGlobalOutputPrefix(int count, bool residuals)
    {
        var input = SpecificationBuilderTests.Source(new[] { new object?[] { "y", "x", "z" } }.Concat(
            Enumerable.Range(1, count).Select(i => new object?[] { 5 + 2.0 * i + (i % 7 - 3) * (1 + i * .01), i, i })).ToArray());
        var model = new SpreadsheetModelParseOptions { Header = SpreadsheetHeaderMode.Required,
            ResponseColumnIndex = 0, PredictorColumnIndices = [1], IncludeIntercept = true };
        var weights = new LinearModelWeightOptions(LinearModelWeightMethod.AbsoluteResidualSd, predictors: [2],
            includeAuxiliaryIntercept: false);
        var options = new LinearModelAnalysisOptions(.05, LinearModelSumOfSquares.TypeIII, residuals, false,
            weights, LinearModelCovariance.HC3, true).WithDiagnostics(new(false, true));
        var request = BasicRegressionWorkerContract.Decode(BasicRegressionWorkerContract.Capture(input, model, options));
        var report = BasicRegressionWorkerContract.Compute(request);
        var operation = Guid.NewGuid().ToString("N");
        var receipt = new OutputDiagnosticArtifact(CompetingRiskResultPages.WorksheetReceiptId, OutputDiagnosticSeverity.Warning,
            "basic-regression", operation, "execution");
        var pages = CompetingRiskResultPages.Encode(new OutputDocument(report.Artifacts.Append(receipt)), receipt.Id).ToArray();
        var decoded = await CompetingRiskResultPages.ReadAsync(pages.Length, index => ValueTask.FromResult(pages[index].Document),
            receipt.Id, operation, workflow: "basic-regression");
        var table = decoded.Artifacts.OfType<OutputTableArtifact>().SingleOrDefault(item => item.Id == WeightTableId);
        Assert.IsNotNull(table, "A valid LM report must include the complete observation table.");
        Assert.AreEqual(count + 1, table.RowCount);
        Assert.AreEqual(9, table.ColumnCount);
        Assert.IsTrue(pages.Length > 10);
        Assert.IsFalse(decoded.Artifacts.OfType<OutputDiagnosticArtifact>().Any(item => item.Severity == OutputDiagnosticSeverity.Fault));
        for (var i = 1; i <= count; i++)
        {
            Assert.AreEqual(input.StartRow + i, Convert.ToInt32(table.Model.Values[i, 0], CultureInfo.InvariantCulture));
            Assert.IsTrue(table.Model.Values[i, 6] is double w && double.IsFinite(w) && w > 0);
        }

        var tables = decoded.Artifacts.OfType<OutputTableArtifact>().ToArray();
        var before = tables.TakeWhile(item => item != table).Sum(item => (long)item.RowCount * item.ColumnCount);
        var total = tables.Sum(item => (long)item.RowCount * item.ColumnCount);
        var target = new SpreadsheetOutputTarget { StartRow = 1, StartColumn = 1, WorksheetName = "Output" };
        const int boundary = 12 * 9 + 7;
        var limited = WorksheetOutputPrefix.Create(decoded, target, before + boundary);
        Assert.AreEqual(WeightTableId, limited.FirstOmittedTable);
        Assert.AreEqual(13, limited.FirstOmittedRow);
        Assert.AreEqual(8, limited.FirstOmittedColumn);
        Assert.AreEqual(before + boundary, limited.Retained);
        var plan = OfficeOutputPlanAdapter.PrepareWorksheetPrefix(limited, OutputSemanticPlanner.Create(limited.Document, null, .05), false);
        var tablePlan = plan.Tables.Single(item => item.ArtifactId == WeightTableId);
        Assert.AreEqual(12 * 9, tablePlan.Cells.Count);
        var tail = plan.Tables.Single(item => item.ArtifactId == WeightTableId + "-partial-row");
        Assert.AreEqual(7, tail.Cells.Count);
        Assert.AreEqual(tablePlan.Bounds.EndRow + 1, tail.Bounds.StartRow);
        Assert.AreEqual(0, tablePlan.Cells.Count(cell => cell.Row == 13 && cell.Column == 8));
        var full = WorksheetOutputPrefix.Create(decoded, target, total);
        Assert.IsNull(full.FirstOmittedTable);
        var fullPlan = OfficeOutputPlanAdapter.PrepareWorksheetPrefix(full, OutputSemanticPlanner.Create(full.Document, null, .05), false);
        Assert.AreEqual(total, fullPlan.Tables.Sum(item => (long)item.Cells.Count));
    }
}
