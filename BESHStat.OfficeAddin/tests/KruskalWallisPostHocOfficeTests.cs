using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.nonparametric;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class KruskalWallisPostHocOfficeTests
{
    private static readonly double[][] Tied = [[1, 2, 2], [2, 3, 4], [4, 4, 5]];
    private static readonly double[][] Unequal = [[1, 1, 2, 2, 3], [2, 3, 3, 4], [4, 5, 6, 6, 7, 9], [7, 8, 8, 9, 10]];
    public TestContext TestContext { get; set; } = default!;

    private static SpreadsheetRangeData Range(double[][] groups)
    {
        int rows = groups.Max(group => group.Length) + 1;
        var cells = new List<List<SpreadsheetCellValue>> { groups.Select((_, index) =>
            SpreadsheetCellValue.TextCell(((char)('A' + index)).ToString())).ToList() };
        cells.AddRange(Enumerable.Range(0, rows - 1).Select(row => groups.Select(group =>
            row < group.Length ? SpreadsheetCellValue.NumberCell(group[row]) : SpreadsheetCellValue.BlankCell()).ToList()));
        return new SpreadsheetRangeData
        {
            WorkbookId = "book-physical", WorksheetId = "sheet-1", WorksheetName = "Input",
            Address = $"A1:{(char)('A' + groups.Length - 1)}{rows}", StartRow = 1, StartColumn = 1,
            RowCount = rows, ColumnCount = groups.Length, Rows = cells
        };
    }

    private static KruskalWallisOptionDraft Draft(KruskalWallisPostHocMethod method, KruskalWallisAdjustment? adjustment = null) =>
        new(new KruskalWallisAnalysisOptions { PostHoc = new(method, adjustment) });

    private static OfficeOutputCell Cell(OfficeOutputTable table, int row, int column) =>
        table.Cells.Single(cell => cell.Row == row && cell.Column == column);

    [TestMethod]
    [DataRow(KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Holm, 8, .038923099477, true)]
    [DataRow(KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Bonferroni, 8, .053464815648, false)]
    [DataRow(KruskalWallisPostHocMethod.ConoverIman, KruskalWallisAdjustment.Holm, 9, .00006658117644, true)]
    [DataRow(KruskalWallisPostHocMethod.ConoverIman, KruskalWallisAdjustment.Bonferroni, 9, .00009750555885527855, true)]
    [DataRow(KruskalWallisPostHocMethod.Dscf, KruskalWallisAdjustment.Holm, 7, .064647067412, false)]
    public async Task ActualPilotPublishesTheSelectedNumericFamily(KruskalWallisPostHocMethod method,
        KruskalWallisAdjustment adjustment, int probabilityColumn, double expected, bool significant)
    {
        using var draft = Draft(method, method == KruskalWallisPostHocMethod.Dscf ? null : adjustment);
        var input = Range(Unequal);
        var host = new AnalysisPilotTests.Host();
        var workbook = new AnalysisPilotTests.Workbook(input);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.KruskalWallis), draft, workbook, host);
        state.InputReference.Edit("'Input'!" + input.Address);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(2, state.Tables.Count);
        var prepared = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().ToArray();
        Assert.AreEqual(2, prepared.Length);
        await state.WriteResultsAsync();
        Assert.AreEqual("output.completed", state.Code);
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(1, workbook.Writes);
        var table = workbook.Plan!.Tables[1];
        int body = prepared[1].TitleRows + prepared[1].HeaderTopRows;
        Assert.AreEqual(6, table.RowCount - body);
        CollectionAssert.AreEqual(new[] { "AB", "AC", "AD", "BC", "BD", "CD" }, Enumerable.Range(body, 6)
            .Select(row => Cell(table, row, 0).Value.TextValue + Cell(table, row, 1).Value.TextValue).ToArray());
        var p = Cell(table, body + 4, probabilityColumn);
        Assert.AreEqual("number", p.Value.Kind);
        Assert.IsTrue(p.IsPValue);
        double actual = p.Value.NumberValue!.Value;
        TestContext.WriteLine($"{method} {adjustment} B–D absolute error {Math.Abs(actual - expected):G17}");
        Assert.AreEqual(expected, actual, method == KruskalWallisPostHocMethod.Dscf ? 1e-8 : 1e-10);
        Assert.AreEqual(significant, p.IsSignificant);
        Assert.AreEqual(significant ? "Significant" : "Not significant", Cell(table, body + 4, probabilityColumn + 1).Value.TextValue);
        if (method == KruskalWallisPostHocMethod.Dunn)
        {
            var raw = Cell(table, body + 4, probabilityColumn - 1);
            Assert.AreEqual(.008910802608, raw.Value.NumberValue!.Value, 1e-10);
            Assert.IsFalse(raw.IsSignificant);
        }
    }

    [TestMethod]
    public async Task OutputPrefixAndDestinationRetryRetainTheFullHolmFamily()
    {
        using var draft = Draft(KruskalWallisPostHocMethod.Dunn, KruskalWallisAdjustment.Holm);
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage()));
        await preferences.InitializeAsync();
        var input = Range(Unequal);
        var host = new AnalysisPilotTests.Host();
        var workbook = new AnalysisPilotTests.Workbook(input);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.KruskalWallis),
            draft, workbook, host, preferenceSession: preferences);
        state.InputReference.Edit("'Input'!" + input.Address);
        await state.RunAsync();
        var original = state.PreparedDocument!;
        var tables = original.Artifacts.OfType<OutputTableArtifact>().ToArray();
        int body = tables[1].TitleRows + tables[1].HeaderTopRows;
        // The first pair's adjusted probability depends on other comparisons, including C–D.
        var prefixBudget = tables[0].RowCount * tables[0].ColumnCount + (body + 1) * tables[1].ColumnCount;
        var config = preferences.Effective.ToData();
        config.WorksheetOutputCells = prefixBudget.ToString(System.Globalization.CultureInfo.InvariantCulture);
        Assert.IsTrue(await preferences.SaveAsync(PreferenceSnapshot.Normalize(config).Snapshot, sessionOnly: true));
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Short report");
        await state.WriteResultsAsync();
        Assert.AreEqual("output.completed", state.Code);
        Assert.IsNotNull(state.OutputTruncationNotice);
        Assert.AreEqual(body + 1, workbook.Plan!.Tables[1].RowCount);
        var p = Cell(workbook.Plan.Tables[1], body, 8).Value.NumberValue!.Value;
        Assert.AreEqual(.49598078142, p, 1e-10);

        config.WorksheetOutputCells = "100000";
        Assert.IsTrue(await preferences.SaveAsync(PreferenceSnapshot.Normalize(config).Snapshot, sessionOnly: true));
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "E9", "Full report");
        await state.WriteResultsAsync();
        Assert.AreEqual("output.completed", state.Code);
        Assert.IsNull(state.OutputTruncationNotice);
        Assert.AreEqual(body + 6, workbook.Plan!.Tables[1].RowCount);
        Assert.AreEqual(p, Cell(workbook.Plan.Tables[1], body, 8).Value.NumberValue!.Value);
        Assert.AreSame(original, state.PreparedDocument);
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(1, host.Pins);
        Assert.AreEqual(2, workbook.Writes);
    }

    [TestMethod]
    public async Task MethodAdjustmentAlphaAndDataRetireTheReportAndConoverGate()
    {
        using var draft = Draft(KruskalWallisPostHocMethod.Dunn);
        var input = Range(Tied);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var workbook = new AnalysisPilotTests.Workbook(input);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.KruskalWallis), draft, workbook, host);
        state.InputReference.Edit("'Input'!" + input.Address);
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsNotNull(state.Inspection);
        draft.Adjustment = KruskalWallisAdjustment.Holm;
        Assert.IsNull(state.PreparedDocument);
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        await state.RunAsync();
        draft.PostHocMethod = KruskalWallisPostHocMethod.ConoverIman;
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual(2, state.Tables.Count);
        Assert.IsFalse(state.WarningCodes.Contains("kruskal-wallis.post-hoc.family-unavailable"));
        draft.SetAlpha(".01");
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual(2, state.Tables.Count);
        Assert.IsTrue(state.WarningCodes.Contains("kruskal-wallis.post-hoc.family-unavailable"));
        await state.WriteResultsAsync();
        Assert.IsNotNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual("output.completed", state.Code);
        Assert.IsTrue(workbook.Plan!.Tables[1].Cells.Any(cell =>
            cell.Value.TextValue?.Contains("Unavailable", StringComparison.OrdinalIgnoreCase) == true));
        draft.PostHocMethod = KruskalWallisPostHocMethod.None;
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual(1, state.Tables.Count);
        state.InputReference.Edit("'Input'!B1:D4");
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
    }
}
