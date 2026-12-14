using System.Globalization;
using System.Text.Json;
using BESHStat.OfficeAddin.Components.OptionEditors;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class UnivariateOutliersWorkflowTests
{
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById(AnalysisIds.UnivariateOutliers);

    [TestMethod]
    public async Task OutlierDraftInheritsAlphaAndIgnoresInactiveEdits()
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(.08), sessionOnly: true));
        var editor = new AnalysisEditorRegistry(preferences).Create(Descriptor)!;
        Assert.AreEqual(typeof(UnivariateOutliersEditor), editor.ComponentType);
        using var draft = (UnivariateOutliersOptionDraft)editor.Draft;
        var defaults = (UnivariateOutliersOptions)draft.Snapshot();
        Assert.AreEqual(AssumptionOutlierMethod.Grubbs, defaults.Method);
        Assert.AreEqual(.08, defaults.Alpha);
        Assert.AreEqual(SpreadsheetHeaderMode.Auto, defaults.Header);
        Assert.IsTrue(defaults.IncludeDescriptive && defaults.IncludeBoxPlot && draft.AlphaInherited);

        draft.SetLocalAlpha("0,02", CultureInfo.GetCultureInfo("sk-SK"));
        Assert.AreEqual(.02, ((UnivariateOutliersOptions)draft.Snapshot()).Alpha);
        Assert.IsFalse(draft.AlphaInherited);
        draft.SetAlpha("0.0009");
        Assert.IsFalse(draft.IsValid);
        draft.SetAlpha("0.999");
        Assert.IsTrue(draft.IsValid);
        draft.SetAlpha("invalid");
        Assert.IsFalse(draft.IsValid);

        draft.Method = AssumptionOutlierMethod.None;
        Assert.IsTrue(draft.IsValid);
        var revision = draft.Revision;
        draft.SetAlpha("0.05");
        draft.SetLocalAlpha("0,10", CultureInfo.GetCultureInfo("sk-SK"));
        Assert.AreEqual(revision, draft.Revision);
        Assert.AreEqual(.05, ((UnivariateOutliersOptions)draft.Snapshot()).Alpha);
        draft.Method = (AssumptionOutlierMethod)(-1);
        Assert.IsFalse(draft.IsValid);
        Assert.ThrowsException<InvalidOperationException>(() => draft.Snapshot());
        draft.Reset();
        Assert.AreEqual(AssumptionOutlierMethod.Grubbs, draft.Method);
        Assert.AreEqual(.08, ((UnivariateOutliersOptions)draft.Snapshot()).Alpha);
        Assert.IsTrue(draft.IncludeDescriptive && draft.IncludeBoxPlot && draft.AlphaInherited);
    }

    [DataTestMethod]
    [DataRow(SpreadsheetOutputDestination.CurrentWorksheet)]
    [DataRow(SpreadsheetOutputDestination.NewWorksheet)]
    public async Task GappedWideDataAndGrubbsAnnotationReachTheConsentedWriter(SpreadsheetOutputDestination destination)
    {
        using var draft = (UnivariateOutliersOptionDraft)new AnalysisEditorRegistry().Create(Descriptor)!.Draft;
        var source = WideInput(formulaLikeLabel: destination == SpreadsheetOutputDestination.NewWorksheet);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var occupied = destination == SpreadsheetOutputDestination.CurrentWorksheet;
        var host = new AnalysisPilotTests.Host { Occupancy = occupied ? OutputOccupancy.Occupied : OutputOccupancy.Empty };
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        state.InputReference.Edit("Input!A8:C15");
        await state.ValidateAsync();
        Assert.IsTrue(state.Preview!.Valid, state.Code);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, workbook.Writes);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        CollectionAssert.AreEqual(new[] { 6, 6, 1 }, state.Preview!.GroupCounts.ToArray());
        var document = state.PreparedDocument!;
        var annotation = Annotation(document);
        var flags = ObservationRows(annotation, "Confirmed outlier");
        Assert.AreEqual(1, flags.Length);
        AssertRow(annotation, flags[0], "group-1", "A", 1, 100d, 9, 1, "A9");
        var plot = GrubbsGroup(state, 0);
        Assert.AreEqual(0, plot.Result.SelectedIndex!.Value);
        Assert.AreEqual(2.040828456291166, plot.Result.ObservedStatistic, 1e-12);
        Assert.AreEqual(1.887145117783934, plot.Result.CriticalStatistic, 1e-12);
        CollectionAssert.AreEqual(new[] { 9, 10, 12, 13, 14, 15 }, plot.Sources.Select(s => s.WorksheetRow).ToArray());
        CollectionAssert.AreEqual(Enumerable.Range(0, 6).ToArray(), plot.Sources.Select(s => s.ObservationIndex).ToArray());
        Assert.AreEqual(5, plot.Sources[2].SelectedRow);
        Assert.IsTrue(plot.Sources.All(s => s.WorksheetColumn == 1 && s.WorkbookId == "book-1" && s.WorksheetId == "sheet-1"));

        var encoded = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(encoded, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(encoded)));
        state.SetDestination(destination, destination == SpreadsheetOutputDestination.CurrentWorksheet ? "Input!N2" : "N2", "Outlier results");
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        var reads = workbook.Reads;
        if (occupied)
        {
            await state.WriteAsync(false);
            Assert.AreEqual(OutputWriteState.CancelledByUser, state.WriteOutcome!.State);
            Assert.IsFalse(state.WriteOutcome.MutationMayHaveOccurred);
            Assert.AreSame(document, state.PreparedDocument);
            await state.InspectAsync();
        }
        await state.WriteAsync(occupied ? true : null);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(destination, workbook.Intent!.Destination);
        Assert.AreEqual(reads, workbook.Reads);
        Assert.AreSame(document, state.PreparedDocument);
        Assert.AreEqual(occupied ? 2 : 1, workbook.Writes);
        Assert.AreEqual(100d, source.Rows[1][0].NumberValue);
        Assert.AreEqual(SpreadsheetCellKind.Blank, source.Rows[3][0].Kind);
        var wire = workbook.Plan!.Tables.Single(table => table.ArtifactId == annotation.Id);
        Assert.IsTrue(wire.Cells.Any(cell => cell.Value.Kind == "text" && cell.Value.TextValue == "Confirmed outlier"));
        Assert.IsTrue(wire.Cells.Any(cell => cell.Value.Kind == "number" && cell.Value.NumberValue == 100d));
        Assert.IsFalse(wire.Cells.Any(cell => cell.IsPValue));
        var capture = occupied ? "WIDE" : "NEW";
        Console.WriteLine("OUTLIERS_" + capture + "_OFFICE_DOCUMENT=" + encoded);
        Console.WriteLine("OUTLIERS_" + capture + "_OFFICE_PLAN=" + JsonSerializer.Serialize(workbook.Plan,
            new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
        draft.IncludeBoxPlot = false;
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanWrite);
    }

    [DataTestMethod]
    [DataRow(true, true, SpreadsheetOutputDestination.CurrentWorksheet)]
    [DataRow(true, false, SpreadsheetOutputDestination.NewWorksheet)]
    [DataRow(false, true, SpreadsheetOutputDestination.NewWorksheet)]
    [DataRow(false, false, SpreadsheetOutputDestination.CurrentWorksheet)]
    public async Task RosnerMaskingWritesBothFinalRowsThroughTheConsentedWideRoute(
        bool descriptive, bool box, SpreadsheetOutputDestination destination)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(OfficePreferenceTests.Snapshot(.05), sessionOnly: true));
        using var draft = (UnivariateOutliersOptionDraft)new AnalysisEditorRegistry(preferences).Create(Descriptor)!.Draft;
        draft.Method = AssumptionOutlierMethod.Rosner;
        draft.IncludeDescriptive = descriptive;
        draft.IncludeBoxPlot = box;
        Assert.IsTrue(draft.IsValid && draft.AlphaInherited);

        var source = RosnerWideInput();
        var workbook = new AnalysisPilotTests.Workbook(source);
        var current = destination == SpreadsheetOutputDestination.CurrentWorksheet;
        var host = new AnalysisPilotTests.Host { Occupancy = current ? OutputOccupancy.Occupied : OutputOccupancy.Empty };
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host, preferenceSession: preferences);
        state.InputReference.Edit("Input!A8:B39");
        await state.ValidateAsync();
        Assert.IsTrue(state.Preview!.Valid, state.Code);
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        CollectionAssert.AreEqual(new[] { 30, 1 }, state.Preview!.GroupCounts.ToArray());
        var document = state.PreparedDocument!;
        var annotation = Annotation(document);
        var flags = ObservationRows(annotation, "Confirmed outlier");
        Assert.AreEqual(2, flags.Length);
        AssertRow(annotation, flags[0], "group-1", "Masking", 1, 8, 9, 1, "A9");
        AssertRow(annotation, flags[1], "group-1", "Masking", 2, -8.1, 11, 1, "A11");
        AssertRosnerStep(annotation, flags[0], 2, 3.1003645812062923, 2.892704711228970);
        AssertRosnerStep(annotation, flags[1], 1, 2.8050984353920883, 2.9084730597409667);
        Assert.AreEqual(0, ObservationRows(annotation, "Ambiguous candidate").Length);
        Assert.IsTrue(ObservationRows(annotation, "Candidate, not flagged").Length > 0);
        var summaries = ObservationRows(annotation, "Group summary");
        Assert.AreEqual(2, summaries.Length);
        Assert.AreEqual("Rejected", annotation.Model.Values[summaries[0], Column(annotation, "Group decision")]);
        Assert.AreEqual(2, annotation.Model.Values[summaries[0], Column(annotation, "Reported rejections")]);
        Assert.AreEqual("Inference unavailable", annotation.Model.Values[summaries[1], Column(annotation, "Group decision")]);
        Assert.AreEqual(box ? 1 : 0, state.Plots.Count);
        Assert.IsFalse(state.Plots.Any(plot => plot.Data?.Kind == "grubbs"));

        await WriteRosnerPreview(state, workbook, document, destination, current);
        Assert.AreEqual(8d, source.Rows[1][0].NumberValue);
        Assert.AreEqual(SpreadsheetCellKind.Blank, source.Rows[2][0].Kind);
        Assert.AreEqual(-8.1d, source.Rows[3][0].NumberValue);
        if (descriptive && box)
            CaptureRosner("WIDE", document, workbook.Plan!);

        draft.SetAlpha(".1");
        Assert.IsFalse(draft.AlphaInherited);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanWrite);
        draft.Reset();
        Assert.AreEqual(AssumptionOutlierMethod.Grubbs, draft.Method);
        Assert.IsTrue(draft.IncludeDescriptive && draft.IncludeBoxPlot && draft.AlphaInherited);
    }

    [DataTestMethod]
    [DataRow(UnexpectedNumericCellPolicy.Ignore)]
    [DataRow(UnexpectedNumericCellPolicy.Warn)]
    [DataRow(UnexpectedNumericCellPolicy.Error)]
    public async Task RosnerThresholdInOffsetLongInputWritesResponseIdentities(UnexpectedNumericCellPolicy policy)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, unexpectedCells: policy));
        using var draft = (UnivariateOutliersOptionDraft)new AnalysisEditorRegistry(preferences).Create(Descriptor)!.Draft;
        draft.Method = AssumptionOutlierMethod.Rosner;
        draft.IncludeBoxPlot = false;
        draft.SetAlpha(".05");
        var ids = Enumerable.Range(7, 64).Select(row => row switch
        {
            7 => SpreadsheetCellValue.TextCell("overhang"),
            _ when row % 2 == 0 => Number(1),
            _ => SpreadsheetCellValue.TextCell("1")
        }).ToArray();
        var values = Enumerable.Range(8, 63).Select(row => row switch
        {
            8 => Number(7.3),
            10 => Number(-8.3),
            68 => SpreadsheetCellValue.ErrorCell("#VALUE!"),
            70 => SpreadsheetCellValue.TextCell("1/2/1900"),
            _ when row % 2 == 0 => Number((row - 12) / 2 % 7 - 3),
            9 or 11 => Number(-3),
            _ => SpreadsheetCellValue.BlankCell()
        }).ToArray();
        values[12].NumberFormat = "yyyy-mm-dd";
        var categories = Column(7, 3, "C7:C70", ids);
        var responses = Column(8, 11, "K8:K70", values);
        var workbook = new AnalysisPilotTests.Workbook(responses) {
            ResolveRange = reference => reference.StartColumn == 3 ? categories : responses
        };
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host, preferenceSession: preferences);
        state.SetInterpretation(SpreadsheetGroupedOrientation.LongFormat, SpreadsheetHeaderMode.None);
        state.CategoryReference.Edit("Input!C7:C70");
        state.ValueReference.Edit("Input!K8:K70");
        await state.ValidateAsync();
        Assert.IsNull(state.PreparedDocument);
        await state.RunAsync();
        if (policy == UnexpectedNumericCellPolicy.Error)
        {
            Assert.AreEqual("input.validation-failed", state.Code);
            Assert.IsNull(state.PreparedDocument);
            Assert.IsFalse(state.CanInspect);
            Assert.AreEqual(0, workbook.Writes);
            return;
        }

        Assert.AreEqual("analysis.completed", state.Code);
        CollectionAssert.AreEqual(new[] { 30, 2 }, state.Preview!.GroupCounts.ToArray());
        var document = state.PreparedDocument!;
        var annotation = Annotation(document);
        var flags = ObservationRows(annotation, "Confirmed outlier");
        Assert.AreEqual(2, flags.Length);
        AssertRow(annotation, flags[0], "group-1", "1", 1, 7.3, 8, 11, "K8");
        AssertRow(annotation, flags[1], "group-1", "1", 2, -8.3, 10, 11, "K10");
        AssertRosnerStep(annotation, flags[0], 2, 2.917200235954208, 2.892704711228970);
        var summary = ObservationRows(annotation, "Group summary");
        Assert.AreEqual(2, summary.Length);
        Assert.AreEqual("group-2", annotation.Model.Values[summary[1], Column(annotation, "Group ID")]);
        Assert.AreEqual("1", annotation.Model.Values[summary[1], Column(annotation, "Group")]);
        Assert.AreEqual("Inference unavailable", annotation.Model.Values[summary[1], Column(annotation, "Group decision")]);
        var warnedRows = state.Preview.Issues.Where(issue => issue.Severity == SpreadsheetValidationSeverity.Warning)
            .Select(issue => (issue.WorksheetRow, issue.WorksheetColumn)).ToArray();
        CollectionAssert.AreEqual(policy == UnexpectedNumericCellPolicy.Warn ? new[] { (68, 11), (70, 11) } : [],
            warnedRows);

        await WriteRosnerPreview(state, workbook, document, SpreadsheetOutputDestination.NewWorksheet, false);
        if (policy == UnexpectedNumericCellPolicy.Warn)
            CaptureRosner("LONG", document, workbook.Plan!);
        host.CheckCode = "spec.source-stale";
        await state.InspectAsync();
        Assert.IsFalse(state.CanWrite);
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow(UnexpectedNumericCellPolicy.Ignore, false)]
    [DataRow(UnexpectedNumericCellPolicy.Warn, false)]
    [DataRow(UnexpectedNumericCellPolicy.Error, false)]
    [DataRow(UnexpectedNumericCellPolicy.Warn, true)]
    public async Task AlignedLongInputKeepsPhysicalRowsAndDiscriminatesTypedCategories(
        UnexpectedNumericCellPolicy policy, bool literalDate)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, unexpectedCells: policy));
        using var draft = (UnivariateOutliersOptionDraft)new AnalysisEditorRegistry(preferences).Create(Descriptor)!.Draft;
        var numeric = Number(1);
        var text = SpreadsheetCellValue.TextCell("1");
        var categories = Column(7, 3, "C7:C20", SpreadsheetCellValue.TextCell("overhang"), numeric, text,
            numeric, text, numeric, numeric, text, numeric, text, numeric, text, numeric, text);
        var date = literalDate ? SpreadsheetCellValue.TextCell("1/2/1900") : Number(2);
        date.NumberFormat = literalDate ? "@" : "yyyy-mm-dd";
        var values = Column(8, 11, "K8:K21", Number(80), Number(3), SpreadsheetCellValue.ErrorCell("#VALUE!"), date,
            SpreadsheetCellValue.BlankCell(), Number(4), SpreadsheetCellValue.TextCell("unexpected"), Number(0),
            Number(1), Number(1), Number(0), Number(3), Number(4), Number(99));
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
            Assert.IsNull(state.PreparedDocument);
            Assert.IsFalse(state.CanInspect);
            Assert.AreEqual(0, workbook.Writes);
            return;
        }
        Assert.AreEqual("analysis.completed", state.Code);
        CollectionAssert.AreEqual(new[] { 5, literalDate ? 4 : 5 }, state.Preview!.GroupCounts.ToArray());
        var expectedWarnings = policy != UnexpectedNumericCellPolicy.Warn ? Array.Empty<int>() :
            literalDate ? new[] { 10, 11, 14 } : new[] { 10, 14 };
        CollectionAssert.AreEqual(expectedWarnings, state.Preview.Issues.Where(issue => issue.Severity == SpreadsheetValidationSeverity.Warning)
            .Select(issue => issue.WorksheetRow).ToArray());
        Assert.IsTrue(state.Preview.Issues.All(issue => issue.WorksheetColumn == 11));
        var document = state.PreparedDocument!;
        var annotation = Annotation(document);
        var flags = ObservationRows(annotation, "Confirmed outlier");
        Assert.AreEqual(1, flags.Length);
        AssertRow(annotation, flags[0], "group-1", "1", 1, 80d, 8, 11, "K8");
        var first = GrubbsGroup(state, 0);
        var second = GrubbsGroup(state, 1);
        CollectionAssert.AreEqual(new[] { 8, 13, 15, 17, 19 }, first.Sources.Select(s => s.WorksheetRow).ToArray());
        CollectionAssert.AreEqual(literalDate ? new[] { 9, 16, 18, 20 } : new[] { 9, 11, 16, 18, 20 },
            second.Sources.Select(s => s.WorksheetRow).ToArray());
        Assert.IsTrue(first.Sources.Concat(second.Sources).All(s =>
            s.WorksheetColumn == 11 && s.SelectedColumn == 1 && s.SelectedRow == s.WorksheetRow - 7));
        Assert.AreEqual(0, first.Result.SelectedIndex!.Value);
        Assert.IsFalse(second.Result.SelectedIndex.HasValue);

        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!AH2", "Outlier results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        values.Rows[0][0] = Number(79);
        host.CheckCode = "user.document-changed";
        await state.WriteAsync(true);
        Assert.AreEqual("output.consent-stale", state.Code);
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsNull(state.PreparedDocument);
        if (policy == UnexpectedNumericCellPolicy.Warn && !literalDate)
            Console.WriteLine("OUTLIERS_LONG_OFFICE_DOCUMENT=" + PortableOutputCodec.WriteDocument(document));
    }

    [DataTestMethod]
    [DataRow(false, false)]
    [DataRow(false, true)]
    [DataRow(true, false)]
    [DataRow(true, true)]
    public async Task NoneKeepsOnlyRequestedSupplementsAndNoFlags(bool descriptive, bool box)
    {
        using var draft = (UnivariateOutliersOptionDraft)new AnalysisEditorRegistry().Create(Descriptor)!.Draft;
        draft.Method = AssumptionOutlierMethod.None;
        draft.IncludeDescriptive = descriptive;
        draft.IncludeBoxPlot = box;
        await using var state = new AnalysisPilotState(Descriptor, draft, new AnalysisPilotTests.Workbook(WideInput()),
            new AnalysisPilotTests.Host());
        state.InputReference.Edit("Input!A8:C15");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(1 + (descriptive ? 1 : 0) + (box ? 1 : 0), state.Tables.Count);
        var annotation = Annotation(state.PreparedDocument!);
        Assert.AreEqual(0, ObservationRows(annotation, "Confirmed outlier").Length);
        Assert.AreEqual(3, ObservationRows(annotation, "Group summary").Length);
        Assert.IsFalse(state.Plots.Any(p => p.Data?.Kind == "grubbs"));
        Assert.AreEqual(box, state.Plots.Any(p => p.Data?.Kind == "box"));
        state.Reset();
        Assert.AreEqual(AssumptionOutlierMethod.Grubbs, draft.Method);
        Assert.AreEqual(SpreadsheetHeaderMode.Auto, state.Header);
        Assert.IsNull(state.PreparedDocument);
    }

    [DataTestMethod]
    [DataRow(UnexpectedNumericCellPolicy.Ignore)]
    [DataRow(UnexpectedNumericCellPolicy.Warn)]
    [DataRow(UnexpectedNumericCellPolicy.Error)]
    public async Task NonfiniteObservationsAreFatalUnderEveryNumericPolicy(UnexpectedNumericCellPolicy policy)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, unexpectedCells: policy));
        using var draft = (UnivariateOutliersOptionDraft)new AnalysisEditorRegistry(preferences).Create(Descriptor)!.Draft;
        var source = WideInput();
        source.Rows[2][0].NumberValue = double.PositiveInfinity;
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host, preferenceSession: preferences);
        state.InputReference.Edit("Input!A8:C15");
        await state.RunAsync();
        Assert.AreEqual("input.validation-failed", state.Code);
        var issue = state.Preview!.Issues.Single(i => i.Code == "cell.invalid-value");
        Assert.AreEqual(SpreadsheetValidationSeverity.Error, issue.Severity);
        Assert.AreEqual((3, 1, 10, 1), (issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn));
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanInspect);
        Assert.AreEqual(0, host.Pins);
        Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow("alpha")]
    [DataRow("selection")]
    [DataRow("preference")]
    public async Task ChangesRetireInspectedOutlierOutputWithoutSubmittingAWrite(string change)
    {
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        using var draft = (UnivariateOutliersOptionDraft)new AnalysisEditorRegistry(preferences).Create(Descriptor)!.Draft;
        var workbook = new AnalysisPilotTests.Workbook(WideInput());
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host, preferenceSession: preferences);
        state.InputReference.Edit("Input!A8:C15");
        await state.RunAsync();
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!N2", "Outlier results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        switch (change)
        {
            case "alpha":
                draft.SetAlpha("0.04");
                break;
            case "selection":
                state.InputReference.Edit("Input!A8:C14");
                break;
            case "preference":
                Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true,
                    unexpectedCells: UnexpectedNumericCellPolicy.Warn));
                break;
            default:
                Assert.Fail($"Unexpected test fixture: {change}");
                break;
        }
        Assert.IsNull(state.PreparedDocument);
        Assert.IsNull(state.Inspection);
        Assert.IsFalse(state.CanWrite);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
    }

    internal static SpreadsheetRangeData WideInput(bool formulaLikeLabel = false) => new()
    {
        StartRow = 8, StartColumn = 1, RowCount = 8, ColumnCount = 3, Address = "A8:C15",
        WorkbookId = "book-1", WorkbookName = "Book", WorksheetName = "Input", WorksheetId = "sheet-1",
        Rows = [
            [SpreadsheetCellValue.TextCell("A"), SpreadsheetCellValue.TextCell(formulaLikeLabel ? "=1+1" : "B"), SpreadsheetCellValue.TextCell("C")],
            [Number(100), Number(2), Number(18)],
            [Number(2), Number(3), SpreadsheetCellValue.BlankCell()],
            [SpreadsheetCellValue.BlankCell(), Number(4), SpreadsheetCellValue.BlankCell()],
            [Number(2), Number(5), SpreadsheetCellValue.BlankCell()],
            [Number(2), Number(6), SpreadsheetCellValue.BlankCell()],
            [Number(3), Number(7), SpreadsheetCellValue.BlankCell()],
            [Number(4), SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.BlankCell()]
        ]
    };

    private static SpreadsheetRangeData Column(int row, int column, string address, params SpreadsheetCellValue[] cells) => new()
    {
        StartRow = row, StartColumn = column, RowCount = cells.Length, ColumnCount = 1, Address = address,
        WorkbookId = "book-1", WorkbookName = "Book", WorksheetName = "Input", WorksheetId = "sheet-1",
        Rows = cells.Select(cell => new List<SpreadsheetCellValue> { cell }).ToList()
    };

    private static SpreadsheetCellValue Number(double value) => SpreadsheetCellValue.NumberCell(value);

    internal static SpreadsheetRangeData RosnerWideInput()
    {
        var rows = new List<List<SpreadsheetCellValue>> {
            new() { SpreadsheetCellValue.TextCell("Masking"), SpreadsheetCellValue.TextCell("Small") },
            new() { Number(8), Number(2) },
            new() { SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.BlankCell() },
            new() { Number(-8.1), SpreadsheetCellValue.BlankCell() }
        };
        for (var index = 0; index < 28; index++)
            rows.Add([Number(index % 7 - 3), SpreadsheetCellValue.BlankCell()]);
        return new SpreadsheetRangeData {
            StartRow = 8, StartColumn = 1, RowCount = rows.Count, ColumnCount = 2, Address = "A8:B39",
            WorkbookId = "book-1", WorkbookName = "Book", WorksheetName = "Input", WorksheetId = "sheet-1", Rows = rows
        };
    }

    private static void AssertRosnerStep(OutputTableArtifact annotation, int row, int step, double statistic, double critical)
    {
        Assert.AreEqual("Rosner", annotation.Model.Values[row, Column(annotation, "Method")]);
        Assert.AreEqual(step, annotation.Model.Values[row, Column(annotation, "Step")]);
        Assert.AreEqual(statistic, (double)annotation.Model.Values[row, Column(annotation, "Statistic")], 1e-12);
        Assert.AreEqual(critical, (double)annotation.Model.Values[row, Column(annotation, "Critical")], 1e-12);
    }

    private static async Task WriteRosnerPreview(AnalysisPilotState state, AnalysisPilotTests.Workbook workbook,
        OutputDocument document, SpreadsheetOutputDestination destination, bool occupied)
    {
        var payload = PortableOutputCodec.WriteDocument(document);
        var restored = PortableOutputCodec.ReadDocument(payload);
        Assert.AreEqual(payload, PortableOutputCodec.WriteDocument(restored));
        state.SetDestination(destination,
            destination == SpreadsheetOutputDestination.CurrentWorksheet ? "Input!N2" : "N2", "Outlier results");
        await state.WriteAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        if (occupied)
        {
            await state.WriteAsync(false);
            Assert.AreEqual(OutputWriteState.CancelledByUser, state.WriteOutcome!.State);
            Assert.IsFalse(state.WriteOutcome.MutationMayHaveOccurred);
            await state.InspectAsync();
        }
        var reads = workbook.Reads;
        await state.WriteAsync(occupied ? true : null);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(destination, workbook.Intent!.Destination);
        Assert.AreEqual(reads, workbook.Reads);
        Assert.AreSame(document, state.PreparedDocument);
        var written = workbook.Plan!.Tables.Single(table => table.ArtifactId == Annotation(restored).Id);
        Assert.AreEqual(2, written.Cells.Count(cell => cell.Value.TextValue == "Confirmed outlier"));
    }

    private static void CaptureRosner(string layout, OutputDocument document, OfficeOutputPlan plan)
    {
        Console.WriteLine("OUTLIERS_ROSNER_" + layout + "_OFFICE_DOCUMENT=" + PortableOutputCodec.WriteDocument(document));
        Console.WriteLine("OUTLIERS_ROSNER_" + layout + "_OFFICE_PLAN=" +
            JsonSerializer.Serialize(plan, new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
    }

    private static GrubbsPlotSpec GrubbsGroup(AnalysisPilotState state, int groupIndex) =>
        state.Plots.Where(plot => plot.Data is { Kind: "grubbs", Payload.Length: > 0 }).Select(plot => PortableOutputCodec.ReadGrubbs(plot.Data!.Payload))
            .Single(plot => plot.Sources.Count > 0 && plot.Sources[0].GroupIndex == groupIndex);

    private static OutputTableArtifact Annotation(OutputDocument document) =>
        document.Artifacts.OfType<OutputTableArtifact>()
            .Single(table => Equals("Outlier row annotations", table.Model.Values[0, 0]));

    private static int Header(OutputTableArtifact table) =>
        Enumerable.Range(0, table.Model.RowCount).Single(row => Equals(table.Model.Values[row, 0], "Group ID"));
    private static int Column(OutputTableArtifact table, string name) =>
        Enumerable.Range(0, table.Model.ColumnCount).Single(col => Equals(table.Model.Values[Header(table), col], name));
    private static int[] ObservationRows(OutputTableArtifact table, string status) =>
        Enumerable.Range(Header(table) + 1, table.Model.RowCount - Header(table) - 1)
            .Where(row => Equals(table.Model.Values[row, Column(table, "Status")], status)).ToArray();

    private static void AssertRow(OutputTableArtifact table, int row, string groupId, string label,
        int ordinal, double value, int worksheetRow, int worksheetColumn, string cell)
    {
        object Atom(string heading) => table.Model.Values[row, Column(table, heading)];
        Assert.AreEqual(groupId, Atom("Group ID"));
        Assert.AreEqual(label, Atom("Group"));
        Assert.AreEqual(ordinal, Atom("Admitted ordinal"));
        Assert.AreEqual(value, Atom("Raw value"));
        Assert.AreEqual("book-1", Atom("Workbook ID"));
        Assert.AreEqual("sheet-1", Atom("Worksheet ID"));
        Assert.AreEqual("Input", Atom("Worksheet"));
        Assert.AreEqual(worksheetRow, Atom("Worksheet row"));
        Assert.AreEqual(worksheetColumn, Atom("Worksheet column"));
        Assert.AreEqual(cell, Atom("Cell"));
    }
}
