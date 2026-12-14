using System.Text.Json;
using System.Text.Json.Serialization;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class OfficeNumericInputTests
{
    internal static async Task<OfficePreferenceSession> StrictPreferences()
    {
        var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, unexpectedCells: UnexpectedNumericCellPolicy.Error));
        return preferences;
    }

    internal static SpreadsheetRangeData DirtyRange(bool literalDate = false)
    {
        var date = literalDate ? SpreadsheetCellValue.TextCell("1/2/1900") : SpreadsheetCellValue.NumberCell(2);
        date.NumberFormat = literalDate ? "@" : "m/d/yyyy";
        return new()
        {
            WorksheetId = "sheet-1", WorksheetName = "Hárok 1", WorkbookId = "synthetic",
            Address = "A8:C13", StartRow = 8, StartColumn = 1, RowCount = 6, ColumnCount = 3,
            Rows =
            [
                new[] { "A", "B", "C" }.Select(SpreadsheetCellValue.TextCell).ToList(),
                .. new[] { new[] { 1, 2, 4 }, new[] { 2, 3, 5 }, new[] { 2, 4, 5 }, new[] { 3, 4, 6 } }
                    .Select(row => row.Select(value => SpreadsheetCellValue.NumberCell(value)).ToList()),
                [SpreadsheetCellValue.ErrorCell("#VALUE!"), date, SpreadsheetCellValue.TextCell("a")]
            ]
        };
    }

    [TestMethod]
    public async Task ScreenshotInputAndRegisteredDefaults()
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        await preferences.InitializeAsync();
        var registry = new AnalysisEditorRegistry(preferences);
        foreach (var id in new[] { AnalysisIds.OneWayAnova, AnalysisIds.KruskalWallis,
            AnalysisIds.DescriptiveStatistics, AnalysisIds.UnpairedTTest, AnalysisIds.MannWhitney })
        {
            var editor = registry.Create(AnalysisCatalog.GetById(id))!;
            using var draft = editor.Draft;
            var options = draft.Snapshot();
            Console.WriteLine(JsonSerializer.Serialize(options, options.GetType()));
        }
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.OneWayAnova);
        using var anova = (AnovaOptionDraft)registry.Create(descriptor)!.Draft;
        var workbook = new AnalysisPilotTests.Workbook(DirtyRange());
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(descriptor, anova, workbook, host, preferenceSession: preferences);
        state.InputReference.Edit("'Hárok 1'!A8:C13");
        await state.RunAsync();
        Console.WriteLine(JsonSerializer.Serialize(new { state.Code, state.Preview, state.Metrics, state.Tables }));
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(anova.IncludeWelch);
        Assert.IsFalse(anova.IncludeDunnett || anova.IncludeHsuMcb || anova.IncludeCochranC);
        CollectionAssert.AreEqual(new[] { 4, 5, 4 }, state.Preview!.GroupCounts.ToArray());
        Assert.AreEqual(13, state.Preview.Numbers);
        Assert.AreEqual(0, state.UnexpectedCellWarningCount);
        Assert.AreEqual(305d / 26d, state.Metrics.Single(m => m.Name == "FStatistic").Value, 1e-10);
        Assert.AreEqual(0.00238380362993459, state.Metrics.Single(m => m.Name == "PValue").Value, 1e-10);
        var report = Report(state.PreparedDocument!);
        Console.WriteLine(report);
        Assert.IsFalse(report.Contains("Cochran", StringComparison.Ordinal));
        var numeric = new GroupedNumericData(["A", "B", "C"], [[1, 2, 2, 3], [2, 3, 4, 4, 2], [4, 5, 5, 6]]);
        var ordinary = OutputDocument.FromPreparedAnalysis(SharedAnalysisApplicationService.RunDocument(
            AnalysisIds.OneWayAnova, numeric, new OneWayAnovaAnalysisOptions()));
        var fullTable = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().First().Model;
        var classicTable = ordinary.Artifacts.OfType<OutputTableArtifact>().Single().Model;
        for (var row = 0; row < classicTable.RowCount; row++)
            for (var column = 0; column < classicTable.ColumnCount; column++)
                Assert.AreEqual(classicTable.Values[row, column], fullTable.Values[row, column]);
        Assert.AreEqual(2d, Convert.ToDouble(fullTable.Values[1, 2]));
        Assert.AreEqual(10d, Convert.ToDouble(fullTable.Values[2, 2]));
        var descriptive = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().Select(table => table.Model)
            .Single(model => Equals(model.Values[0, 0], "Descriptive Statistics"));
        CollectionAssert.AreEqual(new[] { 2d, 3d, 5d },
            Enumerable.Range(1, 3).Select(column => Convert.ToDouble(descriptive.Values[3, column])).ToArray());

        host.Occupancy = OutputOccupancy.Occupied;
        await state.WriteResultsAsync();
        Assert.IsTrue(state.CanWrite);
        await SetPolicy(preferences, UnexpectedNumericCellPolicy.Warn);
        Assert.IsNull(state.PreparedDocument);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        await state.ValidateAsync();
        Assert.AreEqual("workbook.ok", state.Code);
        Assert.AreEqual(2, state.UnexpectedCellWarningCount);
        CollectionAssert.AreEqual(new[] { (6, 1, 13, 1), (6, 3, 13, 3) }, state.Preview!.Issues.Select(
            issue => (issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn)).ToArray());
        Assert.IsTrue(state.Preview.Issues.All(issue => issue.Severity == SpreadsheetValidationSeverity.Warning));
        await state.RunAsync();
        Assert.AreEqual(report, Report(state.PreparedDocument!));
        host.Occupancy = OutputOccupancy.Empty;
        await state.WriteResultsAsync();
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(2, state.UnexpectedCellWarningCount);

        await SetPolicy(preferences, UnexpectedNumericCellPolicy.Error);
        var previousPins = host.Pins;
        await state.RunAsync();
        Assert.AreEqual("input.validation-failed", state.Code);
        CollectionAssert.AreEqual(new[] { "cell.excel-error", "cell.not-numeric" },
            state.Preview!.Issues.Select(issue => issue.Code).ToArray());
        Assert.AreEqual(previousPins, host.Pins);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanWrite);

        workbook.Range = DirtyRange(literalDate: true);
        await state.RunAsync();
        CollectionAssert.AreEqual(new[] { 1, 2, 3 }, state.Preview!.Issues.Select(issue => issue.WorksheetColumn).ToArray());
        await SetPolicy(preferences, UnexpectedNumericCellPolicy.Warn);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(3, state.UnexpectedCellWarningCount);
        CollectionAssert.AreEqual(new[] { 4, 4, 4 }, state.Preview!.GroupCounts.ToArray());
        state.Reset();
        Assert.AreEqual(UnexpectedNumericCellPolicy.Warn, preferences.UnexpectedCells);
        Assert.IsNull(state.Preview);
    }

    [TestMethod]
    public async Task CochranUsesAdmittedReplicationAndStaleComparisonsRequireNewChoices()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.OneWayAnova);
        using var draft = (AnovaOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var workbook = new AnalysisPilotTests.Workbook(DirtyRange());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, new AnalysisPilotTests.Host());
        state.InputReference.Edit("'Hárok 1'!A8:C13");
        draft.IncludeCochranC = true;
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsFalse(draft.CochranEqualReplication);
        Assert.IsFalse(state.Plots.Any(p => p.Id == "plot-cochran"));
        Assert.IsTrue(state.Metrics.Any(m => m.Name == "WelchFStatistic"));
        workbook.Range = DirtyRange(literalDate: true);
        draft.IncludeDunnett = draft.IncludeHsuMcb = true;
        await state.ValidateAsync();
        Assert.IsTrue(draft.CochranEqualReplication);
        Assert.IsFalse(draft.ControlSelectionCurrent);
        draft.SelectControl(AnovaOptionDraft.ControlIdentity(draft.ControlChoices[0]));
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.Plots.Any(p => p.Id == "plot-cochran" && p.Data?.Available == true));
        StringAssert.Contains(Report(state.PreparedDocument!), "Cochran C variance-outlier test");
        workbook.Range.Rows[2][1] = SpreadsheetCellValue.NumberCell(20);
        await state.RunAsync();
        Assert.AreEqual("options.dunnett-control-stale", state.Code);
        Assert.IsNull(state.PreparedDocument);
        state.Reset();
        Assert.IsFalse(draft.IncludeCochranC || draft.IncludeDunnett || draft.IncludeHsuMcb);
        Assert.IsTrue(draft.IncludeWelch && draft.IncludeDescriptive && draft.IncludeBoxPlot);
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.OneWayAnova)]
    [DataRow(AnalysisIds.KruskalWallis)]
    [DataRow(AnalysisIds.DescriptiveStatistics)]
    [DataRow(AnalysisIds.UnpairedTTest)]
    [DataRow(AnalysisIds.MannWhitney)]
    [DataRow(AnalysisIds.UnivariateOutliers)]
    public async Task RegisteredMethodsUseSameAdmissionAcrossModes(string id)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        await SetPolicy(preferences, UnexpectedNumericCellPolicy.Ignore, .04);
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = new AnalysisEditorRegistry(preferences).Create(descriptor)!.Draft;
        var input = DirtyRange();
        var workbook = new AnalysisPilotTests.Workbook(input)
        {
            ResolveRange = reference => reference.StartColumn == 1
                ? IndependentColumn(input, 0) : IndependentColumn(input, 1)
        };
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host, preferenceSession: preferences);
        if (state.IndependentSamples)
        {
            state.CategoryReference.Edit("'Hárok 1'!A8:A13");
            state.ValueReference.Edit("'Hárok 1'!B8:B13");
        }
        else
        {
            workbook.ResolveRange = null;
            state.InputReference.Edit("'Hárok 1'!A8:C13");
        }
        Assert.AreEqual(.04, draft.ValidatedAlpha);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var ignored = Report(state.PreparedDocument!);
        Assert.AreEqual(0, state.UnexpectedCellWarningCount);
        await SetPolicy(preferences, UnexpectedNumericCellPolicy.Warn, .04);
        await state.RunAsync();
        Assert.AreEqual(state.IndependentSamples ? 1 : 2, state.UnexpectedCellWarningCount);
        Assert.AreEqual(ignored, Report(state.PreparedDocument!));
        await SetPolicy(preferences, UnexpectedNumericCellPolicy.Error, .04);
        await state.RunAsync();
        Assert.AreEqual("input.validation-failed", state.Code);
        Assert.IsNull(state.PreparedDocument);
    }

    [TestMethod]
    public void LongResponsesKeepCategoryOrderPhysicalPairingAndOverhangSeparate()
    {
        var workbookRange = DirtyRange();
        SpreadsheetRangeData Column(int start, int column, params SpreadsheetCellValue[] cells) => new()
        {
            StartRow = start, StartColumn = column, RowCount = cells.Length, ColumnCount = 1,
            WorksheetName = workbookRange.WorksheetName, WorksheetId = workbookRange.WorksheetId, WorkbookId = workbookRange.WorkbookId,
            Rows = cells.Select(cell => new List<SpreadsheetCellValue> { cell }).ToList()
        };
        var categories = Column(7, 3, SpreadsheetCellValue.TextCell("overhang"),
            SpreadsheetCellValue.BooleanCell(true), SpreadsheetCellValue.NumberCell(5), SpreadsheetCellValue.BooleanCell(true),
            SpreadsheetCellValue.NumberCell(5), SpreadsheetCellValue.BooleanCell(true), SpreadsheetCellValue.NumberCell(5));
        var values = Column(8, 11, SpreadsheetCellValue.TextCell("numeric-looking 2"),
            SpreadsheetCellValue.NumberCell(4), SpreadsheetCellValue.NumberCell(2), SpreadsheetCellValue.NumberCell(5),
            SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.ErrorCell("#N/A"), SpreadsheetCellValue.TextCell("overhang"));
        var policy = new GroupedInputPolicy(SpreadsheetGroupedOrientation.LongFormat, SpreadsheetHeaderMode.None,
            new(MinimumObservations: 1), UnexpectedNumericCellPolicy.Warn);
        var parsed = GroupedInput.Parse([categories, values], policy);
        Assert.IsTrue(parsed.Valid);
        CollectionAssert.AreEqual(new[] { "True", "5" }, parsed.Data!.GroupNames);
        CollectionAssert.AreEqual(new[] { 2d, 3d }, parsed.Data.Groups[0]);
        CollectionAssert.AreEqual(new[] { 4d, 5d }, parsed.Data.Groups[1]);
        CollectionAssert.AreEqual(new[] { (1, 8, 11), (6, 13, 11) }, parsed.SkippedObservations.Select(
            issue => (issue.SelectedRow, issue.WorksheetRow, issue.WorksheetColumn)).ToArray());
        CollectionAssert.AreEqual(new[] { 9, 10, 11, 12 }, SourcedGroupedNumericData.SourcesOf(parsed.Data)
            .Select(source => source.WorksheetRow).Order().ToArray());
        Assert.AreEqual(2, parsed.Notices.Count);
        categories.Rows[4][0] = SpreadsheetCellValue.ErrorCell("#VALUE!");
        parsed = GroupedInput.Parse([categories, values], policy);
        Assert.IsFalse(parsed.Valid);
        Assert.IsTrue(parsed.Issues.Any(i => i.Code == "groups.category-error" && i.WorksheetRow == 11 && i.WorksheetColumn == 3));
    }

    [DataTestMethod]
    [DataRow(UnexpectedNumericCellPolicy.Ignore)]
    [DataRow(UnexpectedNumericCellPolicy.Warn)]
    [DataRow(UnexpectedNumericCellPolicy.Error)]
    public void WideRowsKeepHeaderRulesAndEnforceMinimumAfterAdmission(UnexpectedNumericCellPolicy mode)
    {
        var original = DirtyRange();
        var transposed = new SpreadsheetRangeData
        {
            StartRow = 28, StartColumn = 9, RowCount = original.ColumnCount, ColumnCount = original.RowCount,
            Rows = Enumerable.Range(0, original.ColumnCount).Select(column => original.Rows.Select(row => row[column]).ToList()).ToList()
        };
        var policy = new GroupedInputPolicy(SpreadsheetGroupedOrientation.GroupsInRows, SpreadsheetHeaderMode.Auto, new(), mode);
        var parsed = GroupedInput.Parse([transposed], policy);
        Assert.AreEqual(mode != UnexpectedNumericCellPolicy.Error, parsed.Valid);
        Assert.IsTrue(parsed.Issues.Any(issue => issue.Code == "header.inferred" && issue.Severity == SpreadsheetValidationSeverity.Information));
        if (parsed.Valid)
            CollectionAssert.AreEqual(new[] { (28, 14), (30, 14) }, parsed.SkippedObservations.Select(
                issue => (issue.WorksheetRow, issue.WorksheetColumn)).ToArray());
        transposed.Rows[0][1] = transposed.Rows[0][2] = transposed.Rows[0][3] = SpreadsheetCellValue.BlankCell();
        parsed = GroupedInput.Parse([transposed], policy with { Header = SpreadsheetHeaderMode.Required });
        Assert.IsFalse(parsed.Valid);
        Assert.IsTrue(parsed.Issues.Any(issue => issue.Code == "groups.too-few-observations"));
        transposed.Rows[0][0] = SpreadsheetCellValue.NumberCell(1);
        parsed = GroupedInput.Parse([transposed], policy);
        Assert.IsTrue(parsed.Issues.Any(issue => issue.Code == "header.ambiguous"));
    }

    private static SpreadsheetRangeData IndependentColumn(SpreadsheetRangeData input, int index) => new()
    {
        WorksheetId = input.WorksheetId, WorksheetName = input.WorksheetName, WorkbookId = input.WorkbookId,
        Address = index == 0 ? "A8:A13" : "B8:B13", StartRow = input.StartRow, StartColumn = index + 1,
        RowCount = input.RowCount, ColumnCount = 1, Rows = input.Rows.Select(row => new List<SpreadsheetCellValue> { row[index] }).ToList()
    };

    private static async Task SetPolicy(OfficePreferenceSession session, UnexpectedNumericCellPolicy policy, double alpha = .05) =>
        Assert.IsTrue(await session.SaveAsync(OfficePreferenceTests.Snapshot(alpha), sessionOnly: true, unexpectedCells: policy));

    private static string Report(OutputDocument output) => JsonSerializer.Serialize(output.Artifacts.OfType<OutputTableArtifact>().Select(table =>
    {
        var model = table.Model;
        return new { table.Id, table.RowCount, table.ColumnCount, Values = model.Values.Cast<object>().ToArray(),
            model.PvalueCells, model.PvalueColumns };
    }), new JsonSerializerOptions { NumberHandling = JsonNumberHandling.AllowNamedFloatingPointLiterals });
}
