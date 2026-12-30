using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class VarianceSymmetryWorkflowTests
{
    private static IAnalysisDescriptor Homogeneity => AnalysisCatalog.GetById(AnalysisIds.HomogeneityOfVariance);
    private static IAnalysisDescriptor Symmetry => AnalysisCatalog.GetById(AnalysisIds.Symmetry);
    private static readonly JsonSerializerOptions CaptureSettings = new() { PropertyNamingPolicy = JsonNamingPolicy.CamelCase };

    [TestMethod]
    public async Task HomogeneityInheritsCochranAlphaAndKeepsOtherOptionsIndependent()
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(.7), sessionOnly: true));
        using var draft = (HomogeneityOptionDraft)new AnalysisEditorRegistry(preferences).Create(Homogeneity)!.Draft;
        var defaults = (HomogeneityAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(HomogeneityMethods.All, defaults.Methods);
        Assert.IsTrue(defaults.IncludeDescriptive && defaults.IncludeBoxPlot);
        Assert.IsFalse(defaults.IncludeCochranC);
        Assert.IsTrue(draft.IsValid);
        draft.IncludeCochranC = true;
        Assert.IsFalse(draft.IsValid);
        draft.SetAlpha(".01");
        Assert.IsTrue(draft.AlphaInherited);
        Assert.IsFalse(draft.IsValid, "The standalone editor does not accept a local alpha override.");
        await using var state = new AnalysisPilotState(Homogeneity, draft, new AnalysisPilotTests.Workbook(Wide()), new AnalysisPilotTests.Host(),
            preferenceSession: preferences);
        Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(.01), sessionOnly: true));
        Assert.IsTrue(draft.IsValid);
        Assert.AreEqual(.01, ((HomogeneityAnalysisOptions)draft.Snapshot()).Alpha);
        draft.Homogeneity = (HomogeneityMethods)16;
        Assert.IsFalse(draft.IsValid);
        state.Reset();
        Assert.AreEqual(HomogeneityMethods.All, draft.Homogeneity);
        Assert.IsTrue(draft.IncludeDescriptive && draft.IncludeBoxPlot && draft.AlphaInherited);
        Assert.IsFalse(draft.IncludeCochranC);
        Assert.AreEqual(SpreadsheetHeaderMode.Auto, state.Header);
    }

    [DataTestMethod]
    [DataRow(SpreadsheetOutputDestination.CurrentWorksheet, .05)]
    [DataRow(SpreadsheetOutputDestination.NewWorksheet, .01)]
    public async Task GappedWideHomogeneityWritesTheNativeBlockLayoutAndEveryPValue(SpreadsheetOutputDestination destination, double alpha)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(alpha), sessionOnly: true));
        using var draft = (HomogeneityOptionDraft)new AnalysisEditorRegistry(preferences).Create(Homogeneity)!.Draft;
        draft.IncludeCochranC = true;
        var source = Wide();
        var workbook = new AnalysisPilotTests.Workbook(source);
        bool occupied = destination == SpreadsheetOutputDestination.CurrentWorksheet;
        var host = new AnalysisPilotTests.Host { Occupancy = occupied ? OutputOccupancy.Occupied : OutputOccupancy.Empty };
        await using var state = new AnalysisPilotState(Homogeneity, draft, workbook, host, preferenceSession: preferences);
        state.InputReference.Edit("Input!A8:C15");
        await state.ValidateAsync();
        Assert.IsTrue(state.Preview!.Valid, state.Code);
        Assert.IsTrue(draft.CochranEqualReplication);
        CollectionAssert.AreEqual(new[] { 6, 6, 6 }, state.Preview.GroupCounts.ToArray());
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var cochran = state.Plots.Single(p => p.Data is { Kind: "cochran", Available: true }).Data!.CochranPlot;
        Assert.AreEqual(alpha, cochran.Source.Alpha);
        Assert.IsTrue(state.Plots.Any(p => p.Data is { Kind: "box", Available: true }));
        await InspectAndWrite(state, workbook, destination, occupied);
        var cells = workbook.Plan!.Tables[0].Cells;
        var pValues = cells.Where(cell => cell.IsPValue).ToArray();
        CollectionAssert.AreEqual(new[] { 3, 6, 9, 13 }, pValues.Select(cell => cell.Row).ToArray());
        CollectionAssert.AreEqual(new[] { 1, 1, 1, 1 }, pValues.Select(cell => cell.Column).ToArray());
        CollectionAssert.AreEqual(new[] { "Fligner-Killeen", "Levene", "Squared Ranks", "Bartlett" },
            cells.Where(cell => cell.Column == 0 && cell.Row is 1 or 4 or 7 or 10).Select(cell => cell.Value.TextValue).ToArray());
        AssertOmnibus(cells, [1.634586143613344, 1.409883720930233, 7.297550306621271, 3.848085519638490],
            [.441625486448508, .274738297901741, .026022983431343, .146015461847036]);
        Assert.IsTrue(pValues.All(cell => cell.NumberFormat == workbook.Plan.PvalueNumberFormat));
        Assert.AreEqual(alpha == .05 ? 1 : 0, pValues.Count(cell => cell.IsSignificant));
        Assert.AreEqual(SpreadsheetCellKind.Blank, source.Rows[3][0].Kind);
        Assert.AreEqual(12d, source.Rows[7][1].NumberValue);
        Capture(occupied ? "HOMOGENEITY-CURRENT" : "HOMOGENEITY-NEW", state, workbook.Plan, source);
    }

    [TestMethod]
    public async Task UnequalGroupsKeepOmnibusOutputWhenSelectedCochranIsUnavailable()
    {
        using var draft = (HomogeneityOptionDraft)new AnalysisEditorRegistry().Create(Homogeneity)!.Draft;
        draft.IncludeCochranC = true;
        draft.IncludeBoxPlot = draft.IncludeDescriptive = false;
        var source = Range(8, 1, "A8:C15", [
            [Word("A"), Word("B"), Word("C")],
            [Number(1), Number(0), Number(3)], [Number(2), Number(2), Number(4)],
            [Number(2), Number(4), Number(5)], [Number(4), Number(6), Number(8)],
            [Number(6), Number(8), Blank()], [Blank(), Number(10), Blank()], [Blank(), Number(12), Blank()]
        ]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Homogeneity, draft, workbook, new AnalysisPilotTests.Host());
        state.InputReference.Edit("Input!A8:C15");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsFalse(draft.CochranEqualReplication);
        CollectionAssert.AreEqual(new[] { 5, 7, 4 }, state.Preview!.GroupCounts.ToArray());
        var cochran = state.Plots.Single(p => p.Data?.Kind == "cochran").Data!.CochranPlot;
        Assert.IsFalse(cochran.Available);
        Assert.IsFalse(cochran.Source.Available);
        StringAssert.Contains(cochran.Source.Diagnostic, "equal");
        await InspectAndWrite(state, workbook, SpreadsheetOutputDestination.CurrentWorksheet, false);
        AssertOmnibus(workbook.Plan!.Tables[0].Cells, [3.996532124678013, 2.150749847746651, 4.396867364991995, 3.016114899403651],
            [.135570149744175, .155986645485717, .110976847279261, .221339523775035]);
        Capture("HOMOGENEITY-UNEQUAL", state, workbook.Plan, source);
    }

    [TestMethod]
    public async Task UnavailableBartlettRetainsTheReportLabelsAndWarning()
    {
        using var draft = (HomogeneityOptionDraft)new AnalysisEditorRegistry().Create(Homogeneity)!.Draft;
        draft.Homogeneity = HomogeneityMethods.Bartlett;
        draft.IncludeBoxPlot = draft.IncludeDescriptive = false;
        var source = Range(8, 1, "A8:B11", [
            [Word("A"), Word("B")], [Number(1), Number(2)], [Number(2), Number(2)], [Number(3), Number(2)]
        ]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Homogeneity, draft, workbook, new AnalysisPilotTests.Host());
        state.InputReference.Edit("Input!A8:B11");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.WarningCodes.Contains("ASSUMPTION_INFERENCE_UNAVAILABLE"));
        await InspectAndWrite(state, workbook, SpreadsheetOutputDestination.CurrentWorksheet, false);
        var cells = workbook.Plan!.Tables.Single().Cells;
        CollectionAssert.AreEqual(new[] { "K-squared", "df", "P-value" },
            cells.Where(cell => cell.Column == 0 && cell.Row >= 2).Select(cell => cell.Value.TextValue).ToArray());
        Assert.IsTrue(cells.Where(cell => cell.Column == 1 && cell.Row >= 2).All(cell => cell.Value.Kind == "blank"));
        Assert.AreEqual(4, cells.Single(cell => cell.IsPValue).Row);
    }

    [TestMethod]
    public async Task NoHomogeneitySelectionDoesNotPrepareAnEmptyWritePlan()
    {
        using var draft = (HomogeneityOptionDraft)new AnalysisEditorRegistry().Create(Homogeneity)!.Draft;
        draft.Homogeneity = HomogeneityMethods.None;
        draft.IncludeBoxPlot = draft.IncludeDescriptive = false;
        var workbook = new AnalysisPilotTests.Workbook(Wide());
        await using var state = new AnalysisPilotState(Homogeneity, draft, workbook, new AnalysisPilotTests.Host());
        state.InputReference.Edit("Input!A8:C15");
        await state.RunAsync();
        Assert.AreEqual("options.homogeneity-no-output", state.Code);
        Assert.IsFalse(state.CanInspect);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, workbook.Writes);
        draft.IncludeBoxPlot = true;
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.Tables.Count > 0);
        Assert.IsTrue(state.Plots.Any(p => p.Data is { Kind: "box", Available: true }));
    }

    [DataTestMethod]
    [DataRow(UnexpectedNumericCellPolicy.Warn, AssumptionSymmetryMethod.MiaoGelGastwirth, SpreadsheetOutputDestination.NewWorksheet)]
    [DataRow(UnexpectedNumericCellPolicy.Ignore, AssumptionSymmetryMethod.CabilioMasaro, SpreadsheetOutputDestination.CurrentWorksheet)]
    [DataRow(UnexpectedNumericCellPolicy.Error, AssumptionSymmetryMethod.MiaoGelGastwirth, SpreadsheetOutputDestination.CurrentWorksheet)]
    public async Task OffsetLongSymmetryKeepsPhysicalOriginsAndSameLabelTypes(
        UnexpectedNumericCellPolicy cellPolicy, AssumptionSymmetryMethod method, SpreadsheetOutputDestination destination)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, unexpectedCells: cellPolicy));
        using var draft = (SymmetryOptionDraft)new AnalysisEditorRegistry(preferences).Create(Symmetry)!.Draft;
        draft.Method = method;
        var categories = Enumerable.Range(7, 16).Select(row => row switch
        {
            7 => new[] { Word("overhang") },
            _ when row % 2 == 0 => [Number(1)],
            _ => [Word("1")]
        }).ToArray();
        var numericDate = Number(1);
        numericDate.NumberFormat = "yyyy-mm-dd";
        var ids = Range(7, 3, "C7:C22", categories);
        var observations = Range(8, 11, "K8:K23", [
            [Number(BitConverter.Int64BitsToDouble(long.MinValue))], [Number(0)], [Number(1)], [numericDate], [Number(1)], [Number(1)], [Number(2)], [Number(2)],
            [Number(3)], [Number(4)], [Number(7)], [Number(10)], [Number(12)], [Word("1/2/1900")],
            [SpreadsheetCellValue.ErrorCell("#VALUE!")], [Number(999)]
        ]);
        var workbook = new AnalysisPilotTests.Workbook(observations) { ResolveRange = range => range.StartColumn == 3 ? ids : observations };
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(Symmetry, draft, workbook, host, preferenceSession: preferences);
        state.SetInterpretation(SpreadsheetGroupedOrientation.LongFormat, SpreadsheetHeaderMode.None);
        state.CategoryReference.Edit("Input!C7:C22");
        state.ValueReference.Edit("Input!K8:K23");
        await state.ValidateAsync();
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        if (cellPolicy == UnexpectedNumericCellPolicy.Error)
        {
            Assert.AreEqual("input.validation-failed", state.Code);
            Assert.IsFalse(state.CanInspect);
            Assert.AreEqual(0, workbook.Writes);
            return;
        }

        Assert.AreEqual("analysis.completed", state.Code);
        CollectionAssert.AreEqual(new[] { 7, 6 }, state.Preview!.GroupCounts.ToArray());
        var warnings = state.Preview.Issues.Where(issue => issue.Severity == SpreadsheetValidationSeverity.Warning).ToArray();
        CollectionAssert.AreEqual(cellPolicy == UnexpectedNumericCellPolicy.Warn ? new[] { 21, 22 } : [],
            warnings.Select(issue => issue.WorksheetRow).ToArray());
        Assert.IsTrue(warnings.All(issue => issue.WorksheetColumn == 11));
        var plots = state.Plots.Where(plot => plot.Data is { Kind: "symmetry", Available: true }).ToArray();
        Assert.AreEqual(2, plots.Length);
        var first = plots.Select(plot => plot.Data!.SymmetryPlot).Single(plot => plot.Sources.All(source => source.GroupIndex == 0));
        var second = plots.Select(plot => plot.Data!.SymmetryPlot).Single(plot => plot.Sources.All(source => source.GroupIndex == 1));
        CollectionAssert.AreEqual(new[] { 8, 10, 12, 14, 16, 18, 20 }, first.Sources.Select(source => source.WorksheetRow).Order().ToArray());
        CollectionAssert.AreEqual(new[] { 9, 11, 13, 15, 17, 19 }, second.Sources.Select(source => source.WorksheetRow).Order().ToArray());
        Assert.IsTrue(first.Sources.Concat(second.Sources).All(source => source.WorksheetColumn == 11));
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits(first.Observations[0]));
        CollectionAssert.AreEqual(new[] { 10d, 5d, 1d }, first.Plot.Series[0].XValues);
        CollectionAssert.AreEqual(new[] { 2d, 1d, 1d }, first.Plot.Series[0].YValues);
        CollectionAssert.AreEqual(new[] { 8.5d, 2.5d, .5d }, second.Plot.Series[0].XValues);
        CollectionAssert.AreEqual(new[] { 1.5d, .5d, .5d }, second.Plot.Series[0].YValues);
        await InspectAndWrite(state, workbook, destination, false);
        var table = workbook.Plan!.Tables[0];
        var pvalues = table.Cells.Where(cell => cell.IsPValue).ToArray();
        Assert.AreEqual(2, pvalues.Length);
        var mgg = method == AssumptionSymmetryMethod.MiaoGelGastwirth;
        double[] expectedP = mgg ? [.093643175235510, .096314484831641] : [.163602459556601, .187258419607795];
        double[] expectedStatistic = mgg ? [1.676485289592978, 1.662989762226627] : [1.393057314849696, 1.318732912279465];
        for (int group = 0; group < 2; group++)
        {
            var p = pvalues[group];
            Assert.AreEqual(expectedP[group], p.Value.NumberValue!.Value, 2e-12);
            Assert.AreEqual(expectedStatistic[group], table.Cells.Single(cell => cell.Row == p.Row - 1 && cell.Column == p.Column).Value.NumberValue!.Value, 2e-12);
            Assert.AreEqual("1", table.Cells.Single(cell => cell.Row == p.Row - 2 && cell.Column == p.Column).Value.TextValue);
        }
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits(observations.Rows[0][0].NumberValue));
        Capture(mgg ? "SYMMETRY-NEW" : "SYMMETRY-CURRENT", state, workbook.Plan, ids, observations);
    }

    [DataTestMethod]
    [DataRow(false, false)] [DataRow(true, false)] [DataRow(false, true)] [DataRow(true, true)]
    public async Task SymmetrySupplementsAreIndependentAndSmallGroupKeepsItsQualifiedReport(bool descriptive, bool plot)
    {
        using var draft = (SymmetryOptionDraft)new AnalysisEditorRegistry().Create(Symmetry)!.Draft;
        draft.IncludeDescriptive = descriptive;
        draft.IncludeSymmetryPlot = plot;
        var source = Range(8, 1, "A8:B15", [
            [Word("Skewed"), Word("Singleton")], [Number(0), Number(2)], [Number(1), Blank()], [Number(1), Blank()],
            [Number(2), Blank()], [Number(3), Blank()], [Number(7), Blank()], [Number(12), Blank()]
        ]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Symmetry, draft, workbook, new AnalysisPilotTests.Host());
        state.InputReference.Edit("Input!A8:B15");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(descriptive ? 2 : 1, state.Tables.Count);
        Assert.IsTrue(state.WarningCodes.Contains("ASSUMPTION_SYMMETRY_ZERO_DISPERSION"));
        Assert.AreEqual(plot ? 2 : 0, state.Plots.Count);
        if (plot)
        {
            Assert.AreEqual(1, state.Plots.Count(p => p.Data!.Available));
            Assert.AreEqual(1, state.Plots.Count(p => !p.Data!.Available));
        }
        await InspectAndWrite(state, workbook, SpreadsheetOutputDestination.NewWorksheet, false);
        var probabilities = workbook.Plan!.Tables[0].Cells.Where(cell => cell.IsPValue).ToArray();
        Assert.AreEqual(.093643175235510, probabilities[0].Value.NumberValue!.Value, 2e-12);
        Assert.AreEqual(1d, probabilities[1].Value.NumberValue!.Value);
        if (descriptive && plot) Capture("SYMMETRY-UNAVAILABLE", state, workbook.Plan, source);
        draft.Method = (AssumptionSymmetryMethod)15;
        Assert.IsFalse(draft.IsValid);
        draft.Reset();
        Assert.AreEqual(AssumptionSymmetryMethod.MiaoGelGastwirth, draft.Method);
        Assert.IsTrue(draft.IncludeDescriptive && draft.IncludeSymmetryPlot);
    }

    [TestMethod]
    public async Task UnavailableSymmetryInferenceLeavesItsNeighborWritable()
    {
        using var draft = (SymmetryOptionDraft)new AnalysisEditorRegistry().Create(Symmetry)!.Draft;
        draft.IncludeDescriptive = false;
        var source = Range(8, 1, "A8:B15", [
            [Word("Skewed"), Word("Beyond numeric range")], [Number(0), Number(1e308)], [Number(1), Number(1e308)],
            [Number(1), Number(6e307)], [Number(2), Blank()], [Number(3), Blank()], [Number(7), Blank()], [Number(12), Blank()]
        ]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Symmetry, draft, workbook, new AnalysisPilotTests.Host());
        state.InputReference.Edit("Input!A8:B15");
        await state.ValidateAsync();
        Assert.IsTrue(state.Preview!.Valid, state.Code);
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.WarningCodes.Contains("ASSUMPTION_INFERENCE_UNAVAILABLE"));
        Assert.AreEqual(2, state.Plots.Count);
        await InspectAndWrite(state, workbook, SpreadsheetOutputDestination.CurrentWorksheet, false);
        var table = workbook.Plan!.Tables.Single();
        var probabilities = table.Cells.Where(cell => cell.IsPValue).ToArray();
        Assert.AreEqual(2, probabilities.Length);
        Assert.AreEqual(.093643175235510, probabilities[0].Value.NumberValue!.Value, 2e-12);
        Assert.AreEqual("blank", probabilities[1].Value.Kind);
        var witness = table.Cells.Single(cell => cell.Row == probabilities[1].Row - 1 && cell.Column == probabilities[1].Column);
        Assert.AreEqual("blank", witness.Value.Kind);
        Assert.AreEqual(1e308, source.Rows[1][1].NumberValue);
        Capture("SYMMETRY-INFERENCE-UNAVAILABLE", state, workbook.Plan, source);
    }

    [DataTestMethod]
    [DataRow("source")] [DataRow("role")] [DataRow("option")] [DataRow("preference")] [DataRow("target")]
    public async Task ChangingInspectedVarianceInputsOrTargetCannotSubmitAnOldWrite(string changed)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        using var draft = (HomogeneityOptionDraft)new AnalysisEditorRegistry(preferences).Create(Homogeneity)!.Draft;
        draft.IncludeCochranC = true;
        var workbook = new AnalysisPilotTests.Workbook(Wide());
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(Homogeneity, draft, workbook, host, preferenceSession: preferences);
        state.InputReference.Edit("Input!A8:C15");
        await state.RunAsync();
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!N2", "Variance results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        switch (changed)
        {
            case "source":
                workbook.Range.Rows[1][0] = Number(10);
                host.CheckCode = "user.document-changed";
                break;
            case "role":
                state.SetInterpretation(SpreadsheetGroupedOrientation.LongFormat, SpreadsheetHeaderMode.None);
                break;
            case "option":
                draft.IncludeCochranC = false;
                break;
            case "preference":
                Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(.01), sessionOnly: true));
                break;
            case "target":
                state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!N3", "Variance results");
                break;
        }
        await state.WriteAsync();
        Assert.IsFalse(state.CanWrite);
        Assert.AreEqual(0, workbook.Writes);
        if (changed == "source") Assert.AreEqual("output.consent-stale", state.Code);
    }

    internal static SpreadsheetRangeData Wide() => Range(8, 1, "A8:C15", [
        [Word("A"), Word("B"), Word("C")],
        [Number(1), Number(1), Number(3)], [Number(2), Number(1), Number(4)],
        [Blank(), Number(2), Number(5)], [Number(3), Number(4), Blank()], [Number(5), Number(8), Number(6)],
        [Number(6), Blank(), Number(7)], [Number(7), Number(12), Number(8)]
    ]);

    private static SpreadsheetCellValue Number(double x) => SpreadsheetCellValue.NumberCell(x);
    private static SpreadsheetCellValue Word(string value) => SpreadsheetCellValue.TextCell(value);
    private static SpreadsheetCellValue Blank() => SpreadsheetCellValue.BlankCell();

    private static SpreadsheetRangeData Range(int row, int column, string address, SpreadsheetCellValue[][] cells) => new()
    {
        WorkbookId = "book-1", WorksheetId = "sheet-1", WorksheetName = "Input", Address = address, StartRow = row, StartColumn = column,
        RowCount = cells.Length, ColumnCount = cells[0].Length, Rows = cells.Select(c => c.ToList()).ToList()
    };

    private static void AssertOmnibus(IReadOnlyList<OfficeOutputCell> cells, double[] statistics, double[] pValues)
    {
        for (int i = 0; i < pValues.Length; i++)
        {
            var statistic = cells.Single(cell => cell.Row == 2 + i * 3 && cell.Column == 1);
            var p = cells.Single(cell => cell.Row == (i == 3 ? 13 : 3 + i * 3) && cell.Column == 1);
            Assert.AreEqual("number", statistic.Value.Kind);
            Assert.AreEqual(statistics[i], statistic.Value.NumberValue!.Value, 2e-12);
            Assert.AreEqual("number", p.Value.Kind);
            Assert.IsTrue(p.IsPValue);
            Assert.AreEqual(pValues[i], p.Value.NumberValue!.Value, 2e-12);
        }
        Assert.AreEqual("K-squared", cells.Single(cell => cell.Row == 11 && cell.Column == 0).Value.TextValue);
        Assert.AreEqual("df", cells.Single(cell => cell.Row == 12 && cell.Column == 0).Value.TextValue);
        var df = cells.Single(cell => cell.Row == 12 && cell.Column == 1);
        Assert.AreEqual("number", df.Value.Kind);
        Assert.AreEqual(2d, df.Value.NumberValue);
        Assert.IsFalse(df.IsPValue);
    }

    private static async Task InspectAndWrite(AnalysisPilotState state, AnalysisPilotTests.Workbook workbook,
        SpreadsheetOutputDestination destination, bool occupied)
    {
        var document = state.PreparedDocument!;
        var encoded = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)));
        state.SetDestination(destination,
            destination == SpreadsheetOutputDestination.CurrentWorksheet ? "Input!N2" : "N2", "Assumption results");
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        if (occupied)
        {
            await state.WriteAsync(false);
            Assert.AreEqual(OutputWriteState.CancelledByUser, state.WriteOutcome!.State);
            Assert.IsFalse(state.WriteOutcome.MutationMayHaveOccurred);
            await state.InspectAsync();
        }
        int reads = workbook.Reads;
        await state.WriteAsync(occupied ? true : null);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(destination, workbook.Intent!.Destination);
        Assert.AreEqual(reads, workbook.Reads);
        Assert.AreSame(document, state.PreparedDocument);
    }

    private static void Capture(string scenario, AnalysisPilotState state, OfficeOutputPlan plan, params SpreadsheetRangeData[] inputs)
    {
        Console.WriteLine(scenario + "_DOCUMENT=" + PortableOutputCodec.WriteDocument(state.PreparedDocument!));
        Console.WriteLine(scenario + "_PLAN=" + JsonSerializer.Serialize(plan, CaptureSettings));
        Console.WriteLine(scenario + "_INPUTS=" + JsonSerializer.Serialize(inputs, CaptureSettings));
    }
}
