using System.Globalization;
using BESHStat.OfficeAddin.Components.OptionEditors;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class NormalityWorkflowTests
{
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById(AnalysisIds.NormalityTests);

    [TestMethod]
    public void DirectExecutionPublishesFivePrimaryTests()
    {
        var regular = Enumerable.Range(1, 10).Select(i => (double)i).ToArray();
        var tail = Enumerable.Range(1, 9).Select(i => (double)i).Append(30d).ToArray();
        var input = new GroupedNumericData(["Regular", "Right tail"], [regular, tail]);
        var report = SharedAnalysisApplicationService.Run(AnalysisIds.NormalityTests, input,
            new NormalityAnalysisOptions(.05, false, false));
        var model = report.PrimaryTable;
        Assert.AreEqual(16, model.RowCount);
        Assert.AreEqual("Shapiro–Francia test", model.Values[10, 0]);
        Assert.AreEqual("Cramér–von Mises test", model.Values[13, 0]);
        Assert.AreEqual(.0009240118010129455, (double)model.Values[12, 2], 1e-10);
        Assert.AreEqual(.001656683994558712, (double)model.Values[15, 2], 1e-10);
        Console.WriteLine("WORKED_EXAMPLE " + string.Join(" | ", Enumerable.Range(0, model.RowCount)
            .Select(r => string.Join(", ", Enumerable.Range(0, model.ColumnCount)
                .Select(c => Convert.ToString(model.Values[r, c], CultureInfo.InvariantCulture))))));
    }


    [TestMethod]
    public async Task RegisteredEditorInheritsAlphaAndIgnoresInactiveSettings()
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(0.08), sessionOnly: true));
        var editor = new AnalysisEditorRegistry(preferences).Create(Descriptor)!;
        Assert.AreEqual(typeof(NormalityOptions), editor.ComponentType);
        using var draft = (NormalityOptionDraft)editor.Draft;
        Assert.IsTrue(draft.IncludeDescriptive && draft.IncludeBoxPlot && !draft.IncludeKs);
        Assert.AreEqual(0.08d, ((NormalityAnalysisOptions)draft.Snapshot()).Alpha);
        var slovak = CultureInfo.GetCultureInfo("sk-SK");
        draft.SetMean("1,25", slovak);
        draft.SetSd("0", slovak);
        draft.IncludeKs = true;
        draft.Mode = KolmogorovSmirnovNormalityMode.FixedNormal;
        Assert.IsFalse(draft.IsValid);
        draft.SetSd("2,5", slovak);
        var fixedKs = ((NormalityAnalysisOptions)draft.Snapshot()).KolmogorovSmirnov;
        Assert.AreEqual(1.25, fixedKs.Mean);
        Assert.AreEqual(2.5, fixedKs.StandardDeviation);
        draft.Mode = KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo;
        draft.SetSd("invalid", slovak);
        Assert.IsTrue(draft.IsValid);
        Assert.AreEqual(9999, ((NormalityAnalysisOptions)draft.Snapshot()).KolmogorovSmirnov.Replicates);
        draft.SetLocalAlpha("0,10", slovak);
        Assert.AreEqual(0.1, ((NormalityAnalysisOptions)draft.Snapshot()).Alpha);
        draft.Reset();
        Assert.AreEqual(0.08d, ((NormalityAnalysisOptions)draft.Snapshot()).Alpha);
        Assert.IsTrue(draft.AlphaInherited && draft.IncludeDescriptive && draft.IncludeBoxPlot && !draft.IncludeKs);
    }

    [DataTestMethod]
    [DataRow(UnexpectedNumericCellPolicy.Ignore)]
    [DataRow(UnexpectedNumericCellPolicy.Warn)]
    [DataRow(UnexpectedNumericCellPolicy.Error)]
    public async Task DefaultRefittedKsUsesTypedInterleavedCategoriesAndOriginalValueSelection(UnexpectedNumericCellPolicy policy)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(.08), sessionOnly: true, unexpectedCells: policy));
        using var draft = (NormalityOptionDraft)new AnalysisEditorRegistry(preferences).Create(Descriptor)!.Draft;
        draft.IncludeKs = true;
        SpreadsheetRangeData Column(int start, int column, string address, params SpreadsheetCellValue[] cells) => new()
        {
            StartRow = start, StartColumn = column, RowCount = cells.Length, ColumnCount = 1, Address = address,
            WorkbookId = "book-1", WorkbookName = "Book", WorksheetName = "Input", WorksheetId = "sheet-1",
            Rows = cells.Select(cell => new List<SpreadsheetCellValue> { cell }).ToList()
        };
        var id = SpreadsheetCellValue.NumberCell(1);
        var textId = SpreadsheetCellValue.TextCell("1");
        var dated = SpreadsheetCellValue.NumberCell(2);
        dated.NumberFormat = "yyyy-mm-dd";
        var categories = Column(7, 3, "C7:C20", SpreadsheetCellValue.TextCell("overhang"), id, textId,
            id, textId, id, id, textId, id, textId, id, textId, id, textId);
        var values = Column(8, 11, "K8:K21", SpreadsheetCellValue.NumberCell(2),
            SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.ErrorCell("#VALUE!"), dated,
            SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.NumberCell(4), SpreadsheetCellValue.TextCell("a"),
            SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(1),
            SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.NumberCell(4),
            SpreadsheetCellValue.NumberCell(99));
        var workbook = new AnalysisPilotTests.Workbook(values) {
            ResolveRange = reference => reference.StartColumn == 3 ? categories : values
        };
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host, preferenceSession: preferences);
        state.SetInterpretation(SpreadsheetGroupedOrientation.LongFormat, SpreadsheetHeaderMode.None);
        state.CategoryReference.Edit("Input!C7:C20");
        state.ValueReference.Edit("Input!K8:K21");
        await state.ValidateAsync();
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        if (policy == UnexpectedNumericCellPolicy.Error)
        {
            Assert.AreEqual("input.validation-failed", state.Code);
            Assert.IsFalse(state.CanWrite);
            Assert.IsNull(state.PreparedDocument);
            return;
        }
        Assert.AreEqual("analysis.completed", state.Code);
        CollectionAssert.AreEqual(new[] { 5, 5 }, state.Preview!.GroupCounts.ToArray());
        var groups = state.Plots.Where(plot => plot.Data?.Kind == "ks").ToArray();
        CollectionAssert.AreEqual(new[] { "plot-ks-group-1", "plot-ks-group-2" }, groups.Select(plot => plot.Id).ToArray());
        CollectionAssert.AreEqual(new[] { 8, 13, 15, 17, 19 }, groups[0].Data!.Sources.Select(location => location.WorksheetRow).ToArray());
        CollectionAssert.AreEqual(new[] { 9, 11, 16, 18, 20 }, groups[1].Data!.Sources.Select(location => location.WorksheetRow).ToArray());
        for (int group = 0; group < groups.Length; group++)
        {
            var data = groups[group].Data!;
            Assert.IsTrue(data.Sources.All(s => s.WorksheetColumn == 11 && s.SelectedColumn == 1 &&
                s.SelectedRow == s.WorksheetRow - 7 && s.WorkbookId == "book-1" && s.WorksheetId == "sheet-1"));
            var plot = PortableOutputCodec.ReadKolmogorovSmirnovPlot(data.Payload);
            var expected = group == 0 ? new[] { 2d, 4d, 0d, 1d, 3d } : new[] { 3d, 2d, 1d, 0d, 4d };
            CollectionAssert.AreEqual(expected, plot.Statistic.OriginalValues);
            Assert.AreEqual("1", plot.GroupLabel);
            var fitted = plot.FittedResult;
            Assert.AreEqual(9999, fitted.B);
            Assert.AreEqual(2731263u, fitted.Seed);
            Assert.AreEqual(.08, fitted.Alpha);
            Assert.AreEqual(expected.Average(), fitted.Mean!.Value);
            Assert.AreEqual(Math.Sqrt(expected.Sum(x => (x - expected.Average()) * (x - expected.Average())) / (expected.Length - 1)), fitted.StandardDeviation!.Value, 1e-14);
            Assert.AreEqual((fitted.Exceedances!.Value + 1d) / (fitted.B + 1d), fitted.PValue!.Value);
            Assert.IsTrue(fitted.UncertaintyLower.HasValue && fitted.UncertaintyUpper.HasValue);
            Assert.AreEqual(fitted.UncertaintyLower.Value <= fitted.Alpha && fitted.Alpha <= fitted.UncertaintyUpper.Value, fitted.NearAlpha);
        }
        Assert.AreEqual(policy == UnexpectedNumericCellPolicy.Warn ? 2 : 0, state.UnexpectedCellWarningCount);
        var document = state.PreparedDocument!;
        Console.WriteLine("NORMALITY_LONG_REFITTED_DOCUMENT=" + PortableOutputCodec.WriteDocument(document));
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!N2", "Normality results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        values.Rows[0][0] = SpreadsheetCellValue.NumberCell(20);
        host.CheckCode = "user.document-changed"; // Observation of the pin check from the recording host.
        await state.WriteAsync(true);
        Assert.IsFalse(state.CanWrite);
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsNotNull(document);
        draft.Reset();
        Assert.IsFalse(draft.IncludeKs);
        Assert.AreEqual(.08, draft.ValidatedAlpha);
    }

    [DataTestMethod]
    [DataRow(0, 0)] [DataRow(1, 0)] [DataRow(2, 0)] [DataRow(1, 1)]
    public async Task ObservationsAndKsReachConsentedTableWriter(int preference, int destination)
    {
        var policy = (UnexpectedNumericCellPolicy)preference;
        using var options = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await options.SaveAsync(options.Effective, sessionOnly: true, unexpectedCells: policy));
        using var draft = (NormalityOptionDraft)new AnalysisEditorRegistry(options).Create(Descriptor)!.Draft;
        draft.IncludeKs = true;
        draft.Mode = KolmogorovSmirnovNormalityMode.FixedNormal;
        var source = OfficeNumericInputTests.DirtyRange();
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host, preferenceSession: options);
        state.InputReference.Edit("'Hárok 1'!A8:C13");
        await state.ValidateAsync();
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        if (policy == UnexpectedNumericCellPolicy.Error)
        {
            Assert.AreEqual("input.validation-failed", state.Code);
            Assert.IsNull(state.PreparedDocument);
            Assert.IsFalse(state.CanWrite);
            return;
        }
        Assert.AreEqual("analysis.completed", state.Code);
        CollectionAssert.AreEqual(new[] { 4, 5, 4 }, state.Preview!.GroupCounts.ToArray());
        Assert.AreEqual(policy == UnexpectedNumericCellPolicy.Warn ? 2 : 0, state.UnexpectedCellWarningCount);
        var prepared = state.PreparedDocument!;
        var doc = PortableOutputCodec.WriteDocument(prepared);
        Assert.AreEqual(doc, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(doc)));
        Assert.AreEqual(3, state.Plots.Count(plot => plot.Data?.Kind == "ks"));
        Assert.AreEqual(1, state.Plots.Count(plot => plot.Data?.Kind == "box"));
        var groups = state.Plots.Where(plot => plot.Data?.Kind == "ks").ToArray();
        CollectionAssert.AreEqual(new[] { 4, 5, 4 }, groups.Select(plot => plot.Data!.Sources.Count).ToArray());
        CollectionAssert.AreEqual(new[] { 2d, 3d, 5d }, groups.Select(plot =>
            PortableOutputCodec.ReadKolmogorovSmirnovPlot(plot.Data!.Payload).Statistic.OriginalValues.Average()).ToArray());
        CollectionAssert.AreEqual(new[] { 9, 10, 11, 12, 13 }, groups[1].Data!.Sources.Select(source => source.WorksheetRow).ToArray());
        Assert.IsTrue(groups[1].Data!.Sources.All(source => source.WorksheetColumn == 2));
        if (policy == UnexpectedNumericCellPolicy.Warn)
        {
            CollectionAssert.AreEqual(new[] { (13, 1), (13, 3) }, state.Preview.Issues.Where(issue => issue.Severity == SpreadsheetValidationSeverity.Warning).Select(
                issue => (issue.WorksheetRow, issue.WorksheetColumn)).ToArray());
        }
        Assert.AreEqual(7, state.Tables.Count);
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        state.SetDestination((SpreadsheetOutputDestination)destination, destination == 0 ? "'Hárok 1'!J1" : "J1", "Normality results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        await state.WriteAsync(true);
        Assert.AreSame(prepared, state.PreparedDocument);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(7, workbook.Plan!.Tables.Count);
        if (policy == UnexpectedNumericCellPolicy.Warn && destination == 0)
        {
            Console.WriteLine("NORMALITY_OFFICE_DOCUMENT=" + doc);
            Console.WriteLine("NORMALITY_OFFICE_PLAN=" + System.Text.Json.JsonSerializer.Serialize(workbook.Plan,
                new System.Text.Json.JsonSerializerOptions { PropertyNamingPolicy = System.Text.Json.JsonNamingPolicy.CamelCase }));
        }
        draft.IncludeKs = false;
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanWrite);
    }
}
