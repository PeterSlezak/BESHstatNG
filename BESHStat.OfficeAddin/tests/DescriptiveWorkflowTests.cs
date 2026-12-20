using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Text.Json;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Components.OptionEditors;
using BESHStat.OfficeAddin.Infrastructure;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class DescriptiveWorkflowTests
{
    public TestContext TestContext { get; set; } = default!;
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById(AnalysisIds.DescriptiveStatistics);
    private sealed class Ready : IOfficeHostReadiness
    {
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken = default, bool retry = false) => Task.FromResult(new HostStatus(HostState.Excel, "office.excel-ready"));
        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }
    private static SpreadsheetRangeData Wide(bool single = false) => new() {
        WorkbookId = "book-physical", WorksheetId = "sheet-1", WorksheetName = "Input", Address = single ? "B5:B10" : "B5:C10",
        StartRow = 5, StartColumn = 2, RowCount = 6, ColumnCount = single ? 1 : 2,
        Rows = Enumerable.Range(0, 6).Select(r => (single ? new[] { r == 0 ? SpreadsheetCellValue.TextCell("A 雪") : SpreadsheetCellValue.NumberCell(r) }
            : new[] { r == 0 ? SpreadsheetCellValue.TextCell("A 雪") : SpreadsheetCellValue.NumberCell(r),
                r == 0 ? SpreadsheetCellValue.TextCell("A 雪") : r < 5 ? SpreadsheetCellValue.NumberCell(new[] { 2d, 2d, 5d, 9d }[r - 1]) : new SpreadsheetCellValue() }).ToList()).ToList()
    };
    private static object? Cell(OutputTableArtifact table, string label, int column)
    {
        var m = table.Model;
        for (int r = 0; r < m.RowCount; r++) if (Equals(m.Values[r, 0], label)) return m.Values[r, column];
        throw new AssertFailedException("Missing prepared row " + label);
    }
    private static void EditRange(AnalysisPilotState state, bool single = false) => state.InputReference.Edit(single ? "'Input'!B5:B10" : "'Input'!B5:C10");
    private static DescriptiveStatisticsApplicationResult Captured(AnalysisPilotState state)
    {
        var result = (AnalysisResultDocument)typeof(AnalysisPilotState).GetField("result", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(state)!;
        DescriptiveStatisticsApplicationResult detail = null!; Assert.IsTrue(result.TryGetDetail(ref detail)); return detail;
    }

    [TestMethod]
    public void RegisteredEditorKeepsOldTypesAndAddsExactDescriptiveTypeAndDefaults()
    {
        using var navigation = new AnalysisNavigationState(new AnalysisNavigationCatalog(), new());
        navigation.SelectGroup(Descriptor.Category); Assert.IsTrue(navigation.Select(Descriptor.Id));
        Assert.AreEqual(typeof(DescriptiveOptions), navigation.Editor!.ComponentType);
        using var draft = (DescriptiveOptionDraft)navigation.Editor.Draft;
        Assert.AreEqual(16, DescriptiveOptionDraft.Choices.Count);
        CollectionAssert.AreEqual(Enum.GetValues<DescriptiveStatistic>(), ((DescriptiveStatisticsAnalysisOptions)draft.Snapshot()).Summary.Statistics.ToArray());
        Assert.IsTrue(draft.IncludeBoxPlot); Assert.AreEqual(1, draft.InputConstraints.MinimumGroups); Assert.AreEqual(1, draft.InputConstraints.MinimumObservations);
        var snapshot = (DescriptiveStatisticsAnalysisOptions)draft.Snapshot(); draft.SetStatistic(DescriptiveStatistic.Mean, false); draft.IncludeBoxPlot = false;
        Assert.IsTrue(snapshot.Summary.Statistics.Contains(DescriptiveStatistic.Mean)); Assert.IsTrue(snapshot.IncludeBoxPlot);
        draft.Reset(); Assert.IsTrue(draft.IncludeBoxPlot); Assert.IsTrue(DescriptiveOptionDraft.Choices.All(draft.Selected));
        using var oldAnova = new AnovaOptionDraft(new()); using var oldKw = new KruskalWallisOptionDraft(new());
        Assert.AreEqual(2, oldAnova.InputConstraints.MinimumGroups); Assert.AreEqual(2, oldKw.InputConstraints.MinimumObservations);
        Assert.IsFalse(oldAnova.IncludeDescriptive || oldAnova.IncludeBoxPlot || oldKw.IncludeDescriptive || oldKw.IncludeBoxPlot);
    }

    [DataTestMethod]
    [DataRow(0)] [DataRow(1)] [DataRow(2)] [DataRow(3)] [DataRow(4)] [DataRow(5)] [DataRow(6)] [DataRow(7)]
    [DataRow(8)] [DataRow(9)] [DataRow(10)] [DataRow(11)] [DataRow(12)] [DataRow(13)] [DataRow(14)] [DataRow(15)] [DataRow(16)]
    public async Task EveryDescriptiveChoiceRetiresPreparedValuesPlanAndConsent(int choice)
    {
        using var draft = new DescriptiveOptionDraft(new()); var workbook = new AnalysisPilotTests.Workbook(Wide()); var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host); EditRange(state);
        await state.RunAsync(); Assert.AreEqual("analysis.completed", state.Code); await state.InspectAsync(); Assert.IsTrue(state.CanWrite, state.Code);
        var snapshot = (DescriptiveStatisticsAnalysisOptions)draft.Snapshot();
        if (choice == 16) draft.IncludeBoxPlot = false; else draft.SetStatistic((DescriptiveStatistic)choice, false);
        Assert.IsNull(state.PreparedDocument); Assert.IsNull(state.Inspection); Assert.IsFalse(state.Current || state.CanWrite); Assert.AreEqual(0, state.ValueTables.Count);
        await state.WriteAsync(true); Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual(16, snapshot.Summary.Statistics.Count); Assert.IsTrue(snapshot.IncludeBoxPlot);
        await state.RunAsync(); Assert.AreEqual("analysis.completed", state.Code); Assert.IsTrue(state.Current);
    }

    [DataTestMethod]
    [DataRow(0)] [DataRow(1)]
    public async Task DefaultPreparedValuesPMetadataAndBoxSourcesPassActualPassiveWriter(int destination)
    {
        using var draft = new DescriptiveOptionDraft(new()); var workbook = new AnalysisPilotTests.Workbook(Wide()); var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host); EditRange(state); await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code); Assert.IsTrue(state.Preview!.Valid);
        CollectionAssert.AreEqual(new[] { 5, 4 }, state.Preview.GroupCounts.ToArray()); Assert.AreEqual(2, state.Tables.Count);
        Assert.AreEqual(2, state.ValueTables.Count); var summary = state.ValueTables[0];
        Assert.IsInstanceOfType<int>(Cell(summary, "Valid Data", 1)); Assert.AreEqual(5, Cell(summary, "Valid Data", 1));
        Assert.AreEqual(3d, Cell(summary, "Mean", 1)); Assert.AreEqual(4.5d, Cell(summary, "Mean", 2)); Assert.AreEqual(2.5d, Cell(summary, "Variance", 1));
        var plot = state.Plots.Single(); Assert.AreEqual("box", plot.Data!.Kind); Assert.IsTrue(plot.Data.Available);
        Assert.AreEqual(9, plot.Data.Sources.Count); Assert.AreEqual(10, plot.Data.Sources.Single(s => s.GroupIndex == 0 && s.ObservationIndex == 4).WorksheetRow);
        Assert.AreEqual(2, plot.Data.Sources[0].WorksheetColumn);
        var document = state.PreparedDocument!; var bytes = PortableOutputCodec.WriteDocument(document);
        state.SetDestination((SpreadsheetOutputDestination)destination, destination == 0 ? "'Input'!J1" : "J1", "Descriptive results");
        await state.InspectAsync(); Assert.IsTrue(state.CanWrite, state.Code); Assert.AreSame(document, state.PreparedDocument);
        await state.WriteAsync(); Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State); Assert.AreEqual(1, workbook.Writes);
        var plan = workbook.Plan!; var p = plan.Tables[0].Cells.Where(c => c.IsPValue).ToArray(); Assert.AreEqual(2, p.Length);
        Assert.IsTrue(p.All(c => c.Value.Kind == "number" && c.NumberFormat == plan.PvalueNumberFormat));
        foreach (var cell in p) Assert.AreEqual(BitConverter.DoubleToInt64Bits((double)Cell(summary, "Two-sided p-value", cell.Column)!), BitConverter.DoubleToInt64Bits(cell.Value.NumberValue!.Value));
        Assert.AreEqual(bytes, PortableOutputCodec.WriteDocument(document)); await Replay(plan, document);
    }

    [TestMethod]
    public async Task SingleColumnAndSingletonKeepUnavailableValuesInExplicitErrorTransport()
    {
        var input = Wide(single: true); input.Rows = input.Rows.Take(2).ToList(); input.RowCount = 2; input.Address = "B5:B6";
        using var draft = new DescriptiveOptionDraft(new()); var workbook = new AnalysisPilotTests.Workbook(input); var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host); state.InputReference.Edit("'Input'!B5:B6"); await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code); CollectionAssert.AreEqual(new[] { 1 }, state.Preview!.GroupCounts.ToArray());
        Assert.AreEqual(1d, Cell(state.ValueTables[0], "Mean", 1)); Assert.IsTrue(double.IsNaN((double)Cell(state.ValueTables[0], "Variance", 1)!));
        await state.InspectAsync(); Assert.IsTrue(state.CanWrite, state.Code); await state.WriteAsync();
        var plan = workbook.Plan!; Assert.AreEqual(2, plan.SchemaVersion);
        Assert.IsTrue(plan.Tables.SelectMany(t => t.Cells).Any(c => c.Value.Kind == "portable-error"));
        Assert.IsTrue(plan.Tables.SelectMany(t => t.Cells).Where(c => c.Value.Kind == "portable-error").All(c => !c.IsSignificant));
        await Replay(plan, state.PreparedDocument!);
    }

    [TestMethod]
    public async Task BoxOnlyHasDataAndNoTablesOrWriteAndEmptySelectionHasTruthfulDiagnostic()
    {
        using var draft = new DescriptiveOptionDraft(new(Array.Empty<DescriptiveStatistic>(), includeBoxPlot: true));
        var workbook = new AnalysisPilotTests.Workbook(Wide(single: true)); var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host); EditRange(state, single: true); await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code); Assert.AreEqual(0, state.Tables.Count); Assert.AreEqual(1, state.Plots.Count); Assert.IsTrue(state.Plots[0].Data!.Available);
        Assert.IsFalse(state.CanInspect); await state.InspectAsync(); await state.WriteAsync(); Assert.AreEqual(0, host.Inspections); Assert.AreEqual(0, workbook.Writes);
        draft.IncludeBoxPlot = false; await state.RunAsync(); Assert.AreEqual("options.descriptive-no-output", state.Code); Assert.IsNull(state.PreparedDocument);
        draft.SetStatistic(DescriptiveStatistic.Mean, true); await state.RunAsync(); Assert.AreEqual("analysis.completed", state.Code); Assert.AreEqual(1, state.Tables.Count); Assert.AreEqual(0, state.Plots.Count);
    }

    [DataTestMethod]
    [DataRow("none")] [DataRow("invalid")] [DataRow("cancel")] [DataRow("document")] [DataRow("destination")] [DataRow("decline")] [DataRow("partial")]
    public async Task GuardedDescriptiveWorkflowRejectsStaleConsentAndRetainsUncertainWrite(string action)
    {
        using var draft = new DescriptiveOptionDraft(new()); var workbook = new AnalysisPilotTests.Workbook(Wide()); var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        using var preferences = await OfficeNumericInputTests.StrictPreferences();
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host, preferenceSession: preferences); EditRange(state); await state.RunAsync(); await state.InspectAsync(); Assert.IsTrue(state.CanWrite, state.Code);
        switch (action) {
            case "none": foreach (var s in DescriptiveOptionDraft.Choices) draft.SetStatistic(s, false); draft.IncludeBoxPlot = false; await state.RunAsync(); Assert.AreEqual("options.descriptive-no-output", state.Code); break;
            case "invalid": workbook.Range.Rows[2][0] = SpreadsheetCellValue.TextCell("bad"); await state.RunAsync(); Assert.AreEqual("input.validation-failed", state.Code); break;
            case "cancel": state.Cancel(); break;
            case "document": host.ChangeDocument(); break;
            case "destination": state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "'Input'!K1", "Results"); break;
            case "decline": await state.WriteAsync(false); Assert.AreEqual(OutputWriteState.CancelledByUser, state.WriteOutcome!.State); Assert.IsFalse(workbook.Consent!.Approved); break;
            case "partial": workbook.Uncertain = true; await state.WriteAsync(true); Assert.IsTrue(state.RequiresRecovery); Assert.AreEqual(OutputWriteState.PartiallyWritten, state.WriteOutcome!.State); break;
        }
        Assert.IsFalse(state.CanWrite); await state.WriteAsync(true); Assert.AreEqual(action is "decline" or "partial" ? 1 : 0, workbook.Writes);
        if (action is "none" or "invalid" or "cancel" or "document") Assert.IsNull(state.PreparedDocument);
    }

    [TestMethod]
    public async Task LongFormatNonadjacentRolesRemainPairedByPhysicalRowAndWideMissingnessIsIndependent()
    {
        SpreadsheetRangeData Column(int column, SpreadsheetCellValue[] cells) => new() {
            WorkbookId = "book-physical", WorksheetId = "sheet-1", WorksheetName = "Input", Address = column == 2 ? "B5:B11" : "E5:E11",
            StartRow = 5, StartColumn = column, RowCount = cells.Length, ColumnCount = 1, Rows = cells.Select(c => new List<SpreadsheetCellValue> { c }).ToList()
        };
        var category = Column(2, new[] { "ID", "A 雪", "B", "A 雪", "A 雪", "B", "A 雪" }.Select(SpreadsheetCellValue.TextCell).ToArray());
        var values = Column(5, [SpreadsheetCellValue.TextCell("Value"), SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(2), new(), SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.NumberCell(4), SpreadsheetCellValue.NumberCell(5)]);
        var workbook = new AnalysisPilotTests.Workbook(category) { ResolveRange = reference => reference.StartColumn == 2 ? category : values }; var host = new AnalysisPilotTests.Host();
        using var draft = new DescriptiveOptionDraft(new([DescriptiveStatistic.Count, DescriptiveStatistic.Mean], includeBoxPlot: true));
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        state.SetInterpretation(SpreadsheetGroupedOrientation.LongFormat, SpreadsheetHeaderMode.Required);
        state.CategoryReference.Edit("'Input'!B5:B11"); state.ValueReference.Edit("'Input'!E5:E11"); await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code); CollectionAssert.AreEqual(new[] { 3, 2 }, state.Preview!.GroupCounts.ToArray());
        Assert.AreEqual(3d, Cell(state.ValueTables[0], "Mean", 1)); Assert.AreEqual(3d, Cell(state.ValueTables[0], "Mean", 2));
        var sources = state.Plots[0].Data!.Sources; CollectionAssert.AreEqual(new[] { 6, 9, 11 }, sources.Where(s => s.GroupIndex == 0).Select(s => s.WorksheetRow).ToArray());
        Assert.IsTrue(sources.All(s => s.WorksheetColumn == 5 && s.WorkbookId == "book-physical")); Assert.AreEqual(2, host.Sources!.Count);
        Assert.AreEqual(SpreadsheetGroupedOrientation.LongFormat, Captured(state).Options.Orientation); Assert.AreEqual(SpreadsheetHeaderMode.Required, Captured(state).Options.Header);
        var wide = Wide(); wide.Rows[2][0] = new();
        var parsed = GroupedInput.Parse([wide], new(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.Required, new(MinimumGroups: 1, MinimumObservations: 1)));
        Assert.IsTrue(parsed.Valid); CollectionAssert.AreEqual(new[] { 4, 4 }, parsed.Data!.GroupCounts);
        CollectionAssert.AreEqual(new[] { 6, 8, 9, 10 }, SourcedGroupedNumericData.SourcesOf(parsed.Data).Where(s => s.GroupIndex == 0).Select(s => s.WorksheetRow).ToArray());
    }

    [DataTestMethod]
    [DataRow(SpreadsheetHeaderMode.None)] [DataRow(SpreadsheetHeaderMode.Required)] [DataRow(SpreadsheetHeaderMode.Auto)]
    public async Task OneVariableHeaderModesUseExistingParserWithoutAnovaCardinality(SpreadsheetHeaderMode header)
    {
        var range = Wide(single: true);
        if (header == SpreadsheetHeaderMode.None) { range.Rows.RemoveAt(0); range.StartRow++; range.RowCount--; range.Address = "B6:B10"; }
        using var draft = new DescriptiveOptionDraft(new([DescriptiveStatistic.Count, DescriptiveStatistic.Mean], includeBoxPlot: false));
        var workbook = new AnalysisPilotTests.Workbook(range); var host = new AnalysisPilotTests.Host(); await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        state.SetInterpretation(SpreadsheetGroupedOrientation.GroupsInColumns, header); state.InputReference.Edit("'Input'!" + range.Address); await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code); Assert.AreEqual(5, Cell(state.ValueTables[0], "Valid Data", 1)); Assert.AreEqual(3d, Cell(state.ValueTables[0], "Mean", 1));
        Assert.AreEqual(header, Captured(state).Options.Header); Assert.AreEqual(SpreadsheetGroupedOrientation.GroupsInColumns, Captured(state).Options.Orientation);
    }

    [TestMethod]
    public async Task ActualRenderedEditorEventsExposeEveryChoiceRetirePreviewAndAllowBoxOnly()
    {
        var workbook = new AnalysisPilotTests.Workbook(Wide()); var host = new AnalysisPilotTests.Host();
        await using var services = AnalysisComponentTests.Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).AddSingleton<IOfficeHostReadiness>(new Ready()).BuildServiceProvider();
        await using var renderer = new AnalysisComponentTests.EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.DescriptiveStatistics);
        Assert.IsFalse(renderer.Has("id", "analysis-alpha"));
        foreach (var statistic in DescriptiveOptionDraft.Choices) { var id = DescriptiveOptionDraft.ControlId(statistic); Assert.IsTrue(renderer.Labelled(id)); Assert.AreEqual(true, renderer.Attribute("id", id, "checked")); }
        Assert.IsTrue(renderer.Labelled("descriptive-box")); Assert.AreEqual(true, renderer.Attribute("id", "descriptive-box", "checked"));
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!B5:C10" });
        await renderer.ClickText("Run analysis"); Assert.IsTrue(renderer.Has("data-prepared-table", "table-0")); Assert.AreEqual(0, workbook.Writes);
        foreach (var statistic in DescriptiveOptionDraft.Choices) {
            await renderer.Change(DescriptiveOptionDraft.ControlId(statistic), false);
            Assert.IsFalse(renderer.Has("data-prepared-table", "table-0")); Assert.IsFalse(renderer.Has("text", "Write results"));
        }
        await renderer.ClickText("Run analysis"); Assert.IsFalse(renderer.Has("data-prepared-table", "table-0")); Assert.IsFalse(renderer.Has("text", "Write results"));
        await renderer.Change("descriptive-box", false); Assert.IsTrue(renderer.Has("id", "descriptive-output-error"));
        await renderer.ClickText("Run analysis"); StringAssert.Contains((string)renderer.Attribute("id", "pilot-status", "text")!, "options.descriptive-no-output"); Assert.AreEqual(0, workbook.Writes);
        await renderer.ClickText("Reset form"); Assert.AreEqual(true, renderer.Attribute("id", "descriptive-mean", "checked")); Assert.AreEqual(true, renderer.Attribute("id", "descriptive-box", "checked"));
    }

    [DataTestMethod]
    [DataRow(true)] [DataRow(false)]
    public async Task DescriptiveResourceLabelsFollowActualForceEnglishFlow(bool forceEnglish)
    {
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage())); await preferences.InitializeAsync();
        await preferences.SaveAsync(preferences.Effective, sessionOnly: true, forceEnglish: forceEnglish);
        using var text = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), preferences); await text.InitializeAsync();
        foreach (var statistic in DescriptiveOptionDraft.Choices) Assert.AreNotEqual(DescriptiveOptionDraft.LabelKey(statistic), text[DescriptiveOptionDraft.LabelKey(statistic)]);
        Assert.AreEqual(forceEnglish ? "Mean" : "Priemer", text["DescriptiveStatMean"]);
        Assert.AreEqual(forceEnglish ? "Select at least one statistic or box plot data before running." : "Pred spustením vyberte aspoň jednu štatistiku alebo údaje krabicového grafu.", text.ActionMessage("options.descriptive-no-output"));
        foreach (var key in new[] { "DescriptiveStatisticsOptions", "DescriptiveOptionalOutputs", "DescriptiveShapiroHint", "DescriptiveBoxData", "DescriptiveBoxOnly", "DescriptiveRawPreview", "DescriptiveInputMinimum" }) Assert.AreNotEqual(key, text[key]);
    }

    [TestMethod]
    public async Task RenderedDescriptiveHelpLinkUsesVersionedCanonicalTargetWithoutWorkbookCalls()
    {
        var browser = new OfficePreferenceTests.Browser(); var workbook = new AnalysisPilotTests.Workbook(Wide()); var host = new AnalysisPilotTests.Host();
        await using var services = AnalysisComponentTests.Services().AddSingleton<IOfficeWorkspaceBrowser>(browser)
            .AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).AddSingleton<IOfficeHostReadiness>(new Ready()).BuildServiceProvider();
        await using var renderer = new AnalysisComponentTests.EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.DescriptiveStatistics);
        var help = services.GetRequiredService<OfficeHelp>(); var target = help.Method(AnalysisIds.DescriptiveStatistics);
        Assert.AreEqual("https://www.beshstat.eu/beshstatng/help/latest/methods/descriptive-statistics/", target.LatestUrl);
        Assert.AreEqual(GeneratedMethodMetadata.SiteBaseUrl + "/v" + help.Version.ProductVersion + "/methods/descriptive-statistics/", target.VersionCandidateUrl);
        Assert.AreEqual(HelpLaunchTarget.ResolverUrl + "?version=" + help.Version.ProductVersion + "&route=DescriptiveStatistics", target.ResolverCandidateUrl);
        Assert.AreEqual(HelpLaunchTarget.SafeOpenUrl(target.Url), renderer.Attribute("id", "method-help", "href"));
        Assert.AreEqual("_blank", renderer.Attribute("id", "method-help", "target")); Assert.AreEqual("noopener noreferrer", renderer.Attribute("id", "method-help", "rel"));
        // HelpAction is a native hyperlink with no intercepted onclick. Check the
        // rendered production target and real launch service through a passive fake;
        // this does not claim a browser click, navigation or page publication.
        Assert.AreEqual("requested", await help.OpenAsync(target)); Assert.AreEqual(target.Url, browser.Url);
        Assert.AreEqual(0, workbook.Reads); Assert.AreEqual(0, workbook.Writes); Assert.AreEqual(0, host.Pins);
    }

    private static SpreadsheetRangeData MixedSignedZeroRange()
    {
        var rows = new List<List<SpreadsheetCellValue>> { new() { SpreadsheetCellValue.TextCell("constant zero ties") } };
        for (int i = 0; i < 40; i++) {
            if (i == 20) rows.Add([new()]);
            rows.Add([SpreadsheetCellValue.NumberCell(i % 2 == 0 ? BitConverter.Int64BitsToDouble(long.MinValue) : 0d)]);
        }
        // These are typed fake-adapter cells, not a claim that real Excel stores
        // a negative-zero cell. The interior blank must not compact source rows.
        return new() { WorkbookId = "book-physical", WorksheetId = "sheet-1", WorksheetName = "Input", Address = "B5:B46",
            StartRow = 5, StartColumn = 2, RowCount = 42, ColumnCount = 1, Rows = rows };
    }

    private static void AssertMixedSignedZeroBoxDocument(OutputDocument document)
    {
        Assert.AreEqual(0, document.Artifacts.OfType<OutputTableArtifact>().Count());
        var plot = document.Artifacts.OfType<OutputPlotArtifact>().Single();
        Assert.IsNotNull(plot.Data); Assert.AreEqual("box", plot.Data.Kind);
        Assert.IsTrue(plot.Data.TransportAvailable); Assert.IsTrue(plot.Data.Available);
        Assert.IsFalse(string.IsNullOrWhiteSpace(plot.Data.Payload));
        Assert.AreEqual("", plot.Data.Diagnostic);
        var stored = plot.Data.BoxPlot; CollectionAssert.AreEqual(new[] { "constant zero ties" }, stored.Labels);
        var aggregate = stored.Groups.Single().Aggregate; Assert.AreEqual(40, aggregate.N);
        var segments = stored.Groups.Single().Segments;
        foreach (var segment in new[] { segments.Blank, segments.Median, segments.Q3, segments.Q3Minus, segments.MedianMinus })
            Assert.AreEqual(0L, BitConverter.DoubleToInt64Bits(segment));
        var expected = Enumerable.Range(0, 40).Select(i => i % 2 == 0 ? long.MinValue : 0L).ToArray();
        var raw = aggregate.RawValues; CollectionAssert.AreEqual(expected, raw.Select(BitConverter.DoubleToInt64Bits).ToArray());
        var sorted = aggregate.SortedValues; var order = aggregate.SortedToInput;
        CollectionAssert.AreEquivalent(Enumerable.Range(0, 40).ToArray(), order);
        for (int i = 0; i < 40; i++) Assert.AreEqual(BitConverter.DoubleToInt64Bits(sorted[i]), BitConverter.DoubleToInt64Bits(raw[order[i]]));
        Assert.AreEqual(40, plot.Data.Sources.Count);
        foreach (var source in plot.Data.Sources) {
            int i = source.ObservationIndex;
            Assert.AreEqual(0, source.GroupIndex); Assert.IsTrue(i >= 0 && i < 40);
            Assert.AreEqual(2 + i + (i >= 20 ? 1 : 0), source.SelectedRow); Assert.AreEqual(1, source.SelectedColumn);
            Assert.AreEqual(6 + i + (i >= 20 ? 1 : 0), source.WorksheetRow); Assert.AreEqual(2, source.WorksheetColumn);
            Assert.AreEqual("book-physical", source.WorkbookId); Assert.AreEqual("sheet-1", source.WorksheetId); Assert.AreEqual("B5:B46", source.Address);
        }
        CollectionAssert.AreEquivalent(Enumerable.Range(0, 40).ToArray(), plot.Data.Sources.Select(s => s.ObservationIndex).ToArray());
        var boxWire = PortableOutputCodec.WriteBox(stored);
        Assert.AreEqual(boxWire, PortableOutputCodec.WriteBox(PortableOutputCodec.ReadBox(boxWire)));
    }

    [TestMethod]
    public async Task MixedSignedZeroBoxOnlyKeepsPayloadWithoutTablesThenRecoversToMeanOnly()
    {
        using var draft = new DescriptiveOptionDraft(new(Array.Empty<DescriptiveStatistic>(), includeBoxPlot: true));
        var workbook = new AnalysisPilotTests.Workbook(MixedSignedZeroRange()); var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host); state.InputReference.Edit("'Input'!B5:B46"); await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code); Assert.IsTrue(state.Current); Assert.AreEqual(0, state.FaultCodes.Count);
        CollectionAssert.AreEqual(new[] { 40 }, state.Preview!.GroupCounts.ToArray()); Assert.AreEqual(1, state.Preview.Blanks);
        Assert.AreEqual(0, state.Tables.Count); Assert.AreEqual(0, state.ValueTables.Count); Assert.AreEqual(1, state.Plots.Count);
        Assert.AreEqual(0, Captured(state).Options.Summary.Statistics.Count); Assert.IsTrue(Captured(state).Options.IncludeBoxPlot);
        var document = state.PreparedDocument!; AssertMixedSignedZeroBoxDocument(document);
        var wire = PortableOutputCodec.WriteDocument(document); var restored = PortableOutputCodec.ReadDocument(wire);
        AssertMixedSignedZeroBoxDocument(restored); Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(restored));
        Assert.IsFalse(state.CanInspect || state.CanWrite); Assert.IsNull(state.Inspection);
        await state.InspectAsync(); await state.WriteResultsAsync(); await state.WriteAsync();
        Assert.AreEqual(0, host.Inspections); Assert.AreEqual(0, workbook.Writes); Assert.IsNull(workbook.Plan);
        await ReplayBoxOnly(document);

        draft.IncludeBoxPlot = false; Assert.IsNull(state.PreparedDocument); Assert.IsNull(state.Inspection);
        await state.RunAsync(); Assert.AreEqual("options.descriptive-no-output", state.Code); Assert.IsNull(state.PreparedDocument);
        draft.SetStatistic(DescriptiveStatistic.Mean, true); await state.RunAsync(); Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(1, state.Tables.Count); Assert.AreEqual(1, state.ValueTables.Count); Assert.AreEqual(0, state.Plots.Count);
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits((double)Cell(state.ValueTables.Single(), "Mean", 1)!));
        Assert.IsFalse(Captured(state).Options.IncludeBoxPlot);
        CollectionAssert.AreEqual(new[] { DescriptiveStatistic.Mean }, Captured(state).Options.Summary.Statistics.ToArray());
        await state.InspectAsync(); Assert.IsTrue(state.CanWrite, state.Code); Assert.IsNotNull(state.Inspection);
        draft.SetStatistic(DescriptiveStatistic.Count, true);
        Assert.IsNull(state.PreparedDocument); Assert.IsNull(state.Inspection); Assert.IsFalse(state.Current || state.CanWrite);
        await state.WriteAsync(true); Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow("input")] [DataRow("workbook")] [DataRow("cancel")]
    public async Task MixedSignedZeroBoxOnlyRetiresDocumentWhenItsContextChanges(string change)
    {
        using var draft = new DescriptiveOptionDraft(new(Array.Empty<DescriptiveStatistic>(), includeBoxPlot: true));
        var workbook = new AnalysisPilotTests.Workbook(MixedSignedZeroRange()); var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host); state.InputReference.Edit("'Input'!B5:B46"); await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code); AssertMixedSignedZeroBoxDocument(state.PreparedDocument!);
        switch (change) {
            case "input": state.InputReference.Edit("'Input'!B5:B45"); break;
            case "workbook": host.ChangeDocument(); break;
            case "cancel": state.Cancel(); break;
            default: Assert.Fail("Unknown retirement context"); break;
        }
        Assert.IsNull(state.PreparedDocument); Assert.IsNull(state.Inspection); Assert.IsFalse(state.Current || state.CanInspect || state.CanWrite);
        Assert.AreEqual(0, state.Tables.Count); Assert.AreEqual(0, state.Plots.Count);
        await state.WriteAsync(true); Assert.AreEqual(0, workbook.Writes); Assert.AreEqual(0, host.Inspections);
    }

    [DataTestMethod]
    [DataRow(true)] [DataRow(false)]
    public async Task RenderedMixedSignedZeroBoxOnlyShowsFlatGeometryAndHostLimitsInBothLanguages(bool forceEnglish)
    {
        var workbook = new AnalysisPilotTests.Workbook(MixedSignedZeroRange()); var host = new AnalysisPilotTests.Host();
        await using var services = AnalysisComponentTests.Services().AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser("sk-SK"))
            .AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).AddSingleton<IOfficeHostReadiness>(new Ready()).BuildServiceProvider();
        var preferences = services.GetRequiredService<OfficePreferenceSession>(); await preferences.InitializeAsync();
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, forceEnglish: forceEnglish));
        var text = services.GetRequiredService<OfficeStrings>(); await text.InitializeAsync();
        Assert.AreEqual(forceEnglish ? "Mean" : "Priemer", text["DescriptiveStatMean"]);
        await using var renderer = new AnalysisComponentTests.EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.DescriptiveStatistics);
        foreach (var statistic in DescriptiveOptionDraft.Choices) await renderer.Change(DescriptiveOptionDraft.ControlId(statistic), false);
        StringAssert.Contains((string)renderer.Attribute("for", "descriptive-mean", "text")!, text["DescriptiveStatMean"]);
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!B5:B46" }); await renderer.ClickText(text["RunAnalysis"]);
        StringAssert.Contains((string)renderer.Attribute("id", "pilot-status", "text")!, "analysis.completed");
        Assert.AreEqual(1, renderer.Count("class", "plot-data")); var plotText = (string)renderer.Attribute("class", "plot-data", "text")!;
        StringAssert.Contains(plotText, forceEnglish ? "Chart preview" : "Náhľad grafu");
        StringAssert.Contains(plotText, text["PlotGeometryAvailable"]);
        Assert.IsFalse(plotText.Contains(text["PlotDataAvailable"], StringComparison.Ordinal));
        Assert.IsFalse(plotText.Contains(text["PlotGeometryUnavailable"], StringComparison.Ordinal));
        Assert.IsTrue(renderer.Has("text", text["DescriptiveBoxOnly"]));
        Assert.IsFalse(renderer.Has("data-prepared-table", "table-0")); Assert.IsFalse(renderer.Has("text", "Write results")); Assert.IsFalse(renderer.Has("text", "Inspect output destination"));
        Assert.AreEqual(0, host.Inspections); Assert.AreEqual(0, workbook.Writes);
        await renderer.Change("descriptive-box", false); Assert.AreEqual(0, renderer.Count("class", "plot-data"));
        Assert.IsTrue(renderer.Has("id", "descriptive-output-error"));
        StringAssert.Contains((string)renderer.Attribute("id", "descriptive-output-error", "text")!, text["DescriptiveSelectOutput"]);
        await renderer.ClickText(text["RunAnalysis"]); StringAssert.Contains((string)renderer.Attribute("id", "pilot-status", "text")!, "options.descriptive-no-output");
        await renderer.Change("descriptive-mean", true); await renderer.ClickText(text["RunAnalysis"]);
        StringAssert.Contains((string)renderer.Attribute("id", "pilot-status", "text")!, "analysis.completed");
        Assert.IsTrue(renderer.Has("data-prepared-table", "table-0")); Assert.AreEqual(0, renderer.Count("class", "plot-data"));
        Assert.IsTrue(renderer.Has("text", text["WriteResults"])); Assert.AreNotEqual(true, renderer.Attribute("id", "descriptive-box", "checked"));
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!B5:B45" });
        Assert.IsFalse(renderer.Has("data-prepared-table", "table-0")); Assert.IsFalse(renderer.Has("text", "Write results"));
        Assert.AreEqual(0, host.Inspections); Assert.AreEqual(0, workbook.Writes);
    }

    private async Task ReplayBoxOnly(OutputDocument document)
    {
        var directory = Path.Combine(TestContext.TestRunDirectory ?? Path.GetTempPath(), "descriptive-box-only-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(directory);
        var file = Path.Combine(directory, "prepared-box-only-document.json"); await File.WriteAllTextAsync(file, PortableOutputCodec.WriteDocument(document)); TestContext.AddResultFile(file);
        var root = new DirectoryInfo(AppContext.BaseDirectory); while (root is not null && !File.Exists(Path.Combine(root.FullName, "BESHStatNG.sln"))) root = root.Parent;
        var start = new ProcessStartInfo("node") { WorkingDirectory = root!.FullName, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true, UseShellExecute = false };
        start.ArgumentList.Add(Path.Combine(root.FullName, "BESHStat.OfficeAddin/tests/helpers/descriptiveBoxOnlyTransport.mjs")); start.ArgumentList.Add(file);
        using var process = Process.Start(start)!; var output = process.StandardOutput.ReadToEndAsync(); var error = process.StandardError.ReadToEndAsync(); await process.WaitForExitAsync();
        var log = Path.Combine(directory, "passive-box-only-node.log"); await File.WriteAllTextAsync(log, "exit=" + process.ExitCode + "\n" + await output + await error);
        foreach (var path in Directory.GetFiles(directory)) if (path != file) TestContext.AddResultFile(path);
        Assert.AreEqual(0, process.ExitCode, await error); StringAssert.Contains(await output, "\"status\":\"PASS\"");
    }

    private async Task Replay(OfficeOutputPlan plan, OutputDocument document)
    {
        var directory = Path.Combine(TestContext.TestRunDirectory ?? Path.GetTempPath(), "descriptive-transport-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(directory);
        var file = Path.Combine(directory, "prepared-plan.json"); await File.WriteAllTextAsync(file, JsonSerializer.Serialize(plan, new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase })); TestContext.AddResultFile(file);
        var documentFile = Path.Combine(directory, "prepared-document.json"); await File.WriteAllTextAsync(documentFile, PortableOutputCodec.WriteDocument(document)); TestContext.AddResultFile(documentFile);
        var root = new DirectoryInfo(AppContext.BaseDirectory); while (root is not null && !File.Exists(Path.Combine(root.FullName, "BESHStatNG.sln"))) root = root.Parent;
        var start = new ProcessStartInfo("node") { WorkingDirectory = root!.FullName, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true, UseShellExecute = false };
        start.ArgumentList.Add(Path.Combine(root.FullName, "BESHStat.OfficeAddin/tests/helpers/groupedSupplementaryTransport.mjs")); start.ArgumentList.Add(file); start.ArgumentList.Add(""); start.ArgumentList.Add(documentFile);
        using var process = Process.Start(start)!; var output = process.StandardOutput.ReadToEndAsync(); var error = process.StandardError.ReadToEndAsync(); await process.WaitForExitAsync();
        var log = Path.Combine(directory, "passive-node.log"); await File.WriteAllTextAsync(log, "exit=" + process.ExitCode + "\n" + await output + await error); TestContext.AddResultFile(log);
        Assert.AreEqual(0, process.ExitCode, await error); StringAssert.Contains(await output, "\"status\":\"PASS\"");
    }
}
