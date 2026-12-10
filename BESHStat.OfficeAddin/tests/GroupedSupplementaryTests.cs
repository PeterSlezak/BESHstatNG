using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Text.Json;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Infrastructure;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.parametric;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GroupedSupplementaryTests
{
    public TestContext TestContext { get; set; } = default!;
    private static readonly JsonSerializerOptions WireOptions = new() { PropertyNamingPolicy = JsonNamingPolicy.CamelCase };
    private sealed class Ready : IOfficeHostReadiness
    {
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken = default, bool retry = false) => Task.FromResult(new HostStatus(HostState.Excel, "office.excel-ready"));
        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }
    private static SpreadsheetRangeData Ordinary(bool unicode = false)
    {
        var names = unicode ? new[] { "A \u96ea", "\u017dlt\u00fd", "A \u96ea" } : new[] { "A", "B", "C" };
        return new() {
            WorkbookId = "book-physical", WorksheetId = "sheet-1", WorksheetName = "Input", Address = "A1:C4", StartRow = 1, StartColumn = 1, RowCount = 4, ColumnCount = 3,
            Rows = [names.Select(SpreadsheetCellValue.TextCell).ToList(),
                new[] { 1d, 2d, 5d }.Select(SpreadsheetCellValue.NumberCell).ToList(),
                new[] { 2d, 3d, 6d }.Select(SpreadsheetCellValue.NumberCell).ToList(),
                new[] { 3d, 4d, 7d }.Select(SpreadsheetCellValue.NumberCell).ToList()]
        };
    }
    private static GroupedSupplementaryDraft Draft(string id) => id == AnalysisIds.OneWayAnova ? new AnovaOptionDraft(new()) : new KruskalWallisOptionDraft(new());
    private static void Enable(GroupedSupplementaryDraft draft)
    { draft.IncludeDescriptive = true; draft.IncludeBoxPlot = true; draft.Homogeneity = HomogeneityMethods.All; }
    private static void AssertNoOverlap(OfficeOutputPlan plan)
    {
        for (int i = 0; i < plan.Tables.Count; i++)
            for (int j = i + 1; j < plan.Tables.Count; j++) Assert.IsFalse(plan.Tables[i].Bounds.Intersects(plan.Tables[j].Bounds));
    }

    [TestMethod]
    public void ExistingDraftDefaultsResetAndSnapshotsKeepIndependentOptInOptions()
    {
        using var anova = new AnovaOptionDraft(new()); using var kw = new KruskalWallisOptionDraft(new());
        var original = (OneWayAnovaAnalysisOptions)anova.Snapshot(); var originalKw = (KruskalWallisAnalysisOptions)kw.Snapshot();
        Assert.IsFalse(original.IncludeWelch || original.IncludeFisherLsd || original.IncludeBonferroni || original.IncludeTukeyKramer || original.IncludeGamesHowell);
        Assert.IsTrue(originalKw.IncludeDunnComparisons);
        foreach (var draft in new GroupedSupplementaryDraft[] { anova, kw }) {
            Assert.AreEqual(HomogeneityMethods.None, draft.Homogeneity); Assert.IsFalse(draft.IncludeDescriptive || draft.IncludeBoxPlot);
            var before = draft.Revision; Enable(draft); Assert.IsTrue(draft.Revision > before);
        }
        anova.IncludeHsuMcb = true; anova.HsuDirection = BestDirection.LowestMean; anova.IncludeCochranC = true;
        var snapshot = (OneWayAnovaAnalysisOptions)anova.Snapshot(); anova.Reset(); kw.Reset();
        Assert.IsTrue(snapshot.IncludeDescriptive && snapshot.IncludeBoxPlot); Assert.AreEqual(HomogeneityMethods.All, snapshot.Homogeneity);
        Assert.AreEqual(BestDirection.LowestMean, snapshot.HsuMcb.Direction); Assert.IsTrue(snapshot.HsuMcb.SimultaneousBoundPlot); Assert.IsNotNull(snapshot.CochranC);
        Assert.IsNull(original.Dunnett); Assert.IsNull(original.HsuMcb); Assert.IsNull(original.CochranC);
        Assert.AreEqual(HomogeneityMethods.None, anova.Homogeneity); Assert.IsFalse(anova.IncludeHsuMcb || anova.IncludeCochranC); Assert.IsTrue(kw.IncludeDunnComparisons);
    }

    [DataTestMethod]
    [DataRow("anova.oneway", "descriptive")] [DataRow("anova.oneway", "box")] [DataRow("anova.oneway", "fligner")]
    [DataRow("anova.oneway", "levene")] [DataRow("anova.oneway", "squared")] [DataRow("anova.oneway", "bartlett")]
    [DataRow("nonparametric.kruskal-wallis", "descriptive")] [DataRow("nonparametric.kruskal-wallis", "box")] [DataRow("nonparametric.kruskal-wallis", "fligner")]
    [DataRow("nonparametric.kruskal-wallis", "levene")] [DataRow("nonparametric.kruskal-wallis", "squared")] [DataRow("nonparametric.kruskal-wallis", "bartlett")]
    public async Task EachSupplementaryOptionIndependentlyRetiresPreparedResultsAndConsent(string id, string option)
    {
        using var draft = Draft(id); var workbook = new AnalysisPilotTests.Workbook(Ordinary()); var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(id), draft, workbook, host);
        state.InputReference.Edit("'Input'!A1:C4"); await state.RunAsync(); await state.InspectAsync();
        Assert.IsNotNull(state.Inspection); var metrics = state.Metrics.Select(m => (m.Name, BitConverter.DoubleToInt64Bits(m.Value))).ToArray();
        switch (option) {
            case "descriptive": draft.IncludeDescriptive = true; break; case "box": draft.IncludeBoxPlot = true; break;
            case "fligner": draft.IncludeFlignerKilleen = true; break; case "levene": draft.IncludeLeveneMedian = true; break;
            case "squared": draft.IncludeSquaredRanks = true; break; case "bartlett": draft.IncludeBartlett = true; break;
        }
        Assert.IsFalse(state.Current); Assert.IsNull(state.Inspection); Assert.IsNull(state.PreparedDocument); Assert.AreEqual(0, state.Tables.Count);
        await state.WriteAsync(true); Assert.AreEqual(0, workbook.Writes);
        await state.RunAsync(); Assert.AreEqual("analysis.completed", state.Code);
        CollectionAssert.AreEqual(metrics, state.Metrics.Select(m => (m.Name, BitConverter.DoubleToInt64Bits(m.Value))).ToArray());
        Assert.IsTrue(state.Tables.Count > (id == AnalysisIds.OneWayAnova ? 1 : 2));
        Assert.AreEqual(option == "box" ? 1 : 0, state.Plots.Count);
        await state.InspectAsync(); Assert.IsTrue(state.CanWrite, "Supplementary inspection failed: " + state.Code); await state.WriteAsync(false); Assert.AreEqual(1, workbook.Writes); Assert.IsFalse(workbook.Consent!.Approved);
    }

    [DataTestMethod]
    [DataRow("anova.oneway", "", 0)] [DataRow("anova.oneway", "sk-SK", 1)]
    [DataRow("nonparametric.kruskal-wallis", "", 1)] [DataRow("nonparametric.kruskal-wallis", "sk-SK", 0)]
    public async Task ActualPilotSamePreparedDocumentSurvivesProductionPassiveWriter(string id, string culture, int destination)
    {
        var previous = CultureInfo.CurrentCulture; var previousUi = CultureInfo.CurrentUICulture;
        try {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture); CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(culture);
            using var draft = Draft(id); Enable(draft); if (draft is AnovaOptionDraft anova) { anova.IncludeWelch = true; anova.IncludeFisherLsd = true; anova.IncludeBonferroni = true; anova.IncludeTukeyKramer = true; anova.IncludeGamesHowell = true; anova.IncludeCochranC = true; }
            var workbook = new AnalysisPilotTests.Workbook(Ordinary(unicode: true)); var host = new AnalysisPilotTests.Host();
            await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(id), draft, workbook, host);
            state.InputReference.Edit("'Input'!A1:C4"); await state.RunAsync(); Assert.AreEqual("analysis.completed", state.Code);
            var document = state.PreparedDocument!; var exactDocument = PortableOutputCodec.WriteDocument(document);
            Assert.IsTrue(state.Plots.Count >= 1); Assert.IsTrue(state.Plots.All(p => p.Data is not null));
            Assert.IsTrue(state.Plots.Any(p => p.Data!.Kind == "box" && p.Data.Available));
            if (id == AnalysisIds.OneWayAnova) {
                Assert.AreEqual(13d, state.Metrics.Single(m => m.Name == AnalysisMetricNames.FStatistic).Value, 1e-12);
                Assert.AreEqual(.006591796875, state.Metrics.Single(m => m.Name == AnalysisMetricNames.PValue).Value, 1e-12);
            }
            state.SetDestination((SpreadsheetOutputDestination)destination, destination == 0 ? "'Input'!J1" : "J1", "Supplementary");
            await state.InspectAsync(); Assert.IsTrue(state.CanWrite, "Supplementary inspection failed: " + state.Code); Assert.AreSame(document, state.PreparedDocument); Assert.AreEqual(exactDocument, PortableOutputCodec.WriteDocument(document));
            await state.WriteAsync(); Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
            var plan = workbook.Plan!; AssertNoOverlap(plan); Assert.AreEqual(state.Tables.Count, plan.Tables.Count);
            Assert.IsTrue(plan.Tables.All(t => !t.AutoFit));
            await RunPassiveWriter(plan, document: document);
        } finally { CultureInfo.CurrentCulture = previous; CultureInfo.CurrentUICulture = previousUi; }
    }

    [DataTestMethod]
    [DataRow(0)] [DataRow(1)]
    public async Task ActualPilotIsolatesOptionalPlotDocumentBudgetAndWritesFinitePreparedTables(int destination)
    {
        // All input labels and pair labels fit the existing worksheet cell limit.
        // Their repetition across the full lossless geometry reaches the separate
        // enclosing portable-document budget with only 48 admitted observations.
        var names = Enumerable.Range(0, 16).Select(g => ((char)('A' + g)) + new string('x', 1999)).ToArray();
        var range = new SpreadsheetRangeData {
            WorkbookId = "book-physical", WorksheetId = "sheet-1", WorksheetName = "Input", Address = "A1:P4",
            StartRow = 1, StartColumn = 1, RowCount = 4, ColumnCount = 16,
            Rows = [names.Select(SpreadsheetCellValue.TextCell).ToList(),
                Enumerable.Range(0, 16).Select(g => SpreadsheetCellValue.NumberCell(g + 1d)).ToList(),
                Enumerable.Range(0, 16).Select(g => SpreadsheetCellValue.NumberCell(g + 2d)).ToList(),
                Enumerable.Range(0, 16).Select(g => SpreadsheetCellValue.NumberCell(g + 3d)).ToList()]
        };
        using var draft = new AnovaOptionDraft(new()) { IncludeFisherLsd = true, IncludeBoxPlot = true };
        var workbook = new AnalysisPilotTests.Workbook(range); var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.OneWayAnova), draft, workbook, host);
        state.InputReference.Edit("'Input'!A1:P4"); await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code); Assert.IsTrue(state.Current); Assert.AreEqual(0, state.FaultCodes.Count);
        CollectionAssert.AreEqual(Enumerable.Repeat(3, 16).ToArray(), state.Preview!.GroupCounts.ToArray());

        // Inspect this operation's owning result without fitting or preparing again.
        var captured = (AnalysisResultDocument)typeof(AnalysisPilotState).GetField("result", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(state)!;
        OneWayAnovaApplicationResult detail = null!; Assert.IsTrue(captured.TryGetDetail(ref detail));
        var originalPlot = detail.Supplements.PlotArtifacts.Single(p => p.Data!.Kind == "comparison");
        Assert.IsTrue(originalPlot.Data!.TransportAvailable); Assert.IsTrue(originalPlot.Data.Available);
        Assert.AreEqual(120, originalPlot.Data.ComparisonData.Estimates.Length); Assert.AreEqual(241, originalPlot.Data.ScatterGeometry.Series.Count);
        Assert.IsTrue(originalPlot.Data.ComparisonData.Labels.All(label => label.Length < 32767));
        CollectionAssert.AreEqual(names, detail.Supplements.Input.Names);
        Assert.AreEqual(48, detail.Supplements.Input.Groups.Sum(group => group.Length));
        Assert.AreEqual(BitConverter.DoubleToInt64Bits(detail.FStatistic), BitConverter.DoubleToInt64Bits(state.Metrics.Single(m => m.Name == AnalysisMetricNames.FStatistic).Value));
        var full = new OutputDocument(captured.Tables.Select(t => (OutputArtifact)new OutputTableArtifact("table-" + t.Index, t.Model))
            .Concat(detail.Supplements.PlotArtifacts));
        var cap = Assert.ThrowsException<ArgumentException>(() => PortableOutputCodec.WriteDocument(full));
        CollectionAssert.Contains(new[] { "Semantic text budget exceeded.", "Serialized character/byte budget exceeded." }, cap.Message);

        var document = state.PreparedDocument!; var exactDocument = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(captured.Tables.Count, state.Tables.Count); Assert.AreEqual(3, state.Tables.Count);
        var unavailable = state.Plots.Single(p => p.Id == originalPlot.Id);
        Assert.IsNull(unavailable.Data); StringAssert.Contains(unavailable.Description, "portable transport limits");
        Assert.IsTrue(document.Artifacts.OfType<OutputDiagnosticArtifact>().Any(d => d.Code == "plot.transport-unavailable" && d.FieldPath == originalPlot.Id));
        Assert.IsTrue(state.Plots.Any(p => p.Data is { Kind: "box", Available: true }));
        Assert.AreEqual(120, originalPlot.Data.ComparisonData.Estimates.Length); // Full inference remains owned in memory.
        Assert.AreEqual(exactDocument, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(exactDocument)));

        state.SetDestination((SpreadsheetOutputDestination)destination, destination == 0 ? "'Input'!R1" : "R1", "Bounded supplementary");
        await state.InspectAsync(); Assert.IsTrue(state.CanWrite, state.Code); Assert.AreSame(document, state.PreparedDocument);
        await state.WriteAsync(); Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State); Assert.AreEqual(1, workbook.Writes);
        Assert.AreSame(document, state.PreparedDocument); Assert.AreEqual(exactDocument, PortableOutputCodec.WriteDocument(document));
        AssertNoOverlap(workbook.Plan!); Assert.AreEqual(state.Tables.Count, workbook.Plan!.Tables.Count); Assert.AreEqual(1, workbook.Plan.SchemaVersion);
        Assert.IsTrue(workbook.Plan.Tables.SelectMany(t => t.Cells).All(c => c.Value.Kind != "portable-error"));
        await RunPassiveWriter(workbook.Plan, document: document);
        Assert.AreEqual(120, originalPlot.Data.ComparisonData.Estimates.Length);
    }

    [TestMethod]
    public async Task ExplicitControlUsesLoadedIdentityAndRejectsChangedObservationsOrWorkbookWithoutStaleWrite()
    {
        using var draft = new AnovaOptionDraft(new()); var workbook = new AnalysisPilotTests.Workbook(Ordinary(unicode: true)); var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.OneWayAnova), draft, workbook, host);
        state.InputReference.Edit("'Input'!A1:C4"); draft.IncludeDunnett = true; await state.RunAsync(); Assert.AreEqual("options.dunnett-control-stale", state.Code); Assert.AreEqual(0, state.Tables.Count);
        Assert.AreEqual(3, draft.ControlChoices.Count); Assert.AreNotEqual(AnovaOptionDraft.ControlIdentity(draft.ControlChoices[0]), AnovaOptionDraft.ControlIdentity(draft.ControlChoices[2]));
        draft.SelectControl(AnovaOptionDraft.ControlIdentity(draft.ControlChoices[2])); Assert.IsTrue(draft.ControlSelectionCurrent);
        var selected = ((OneWayAnovaAnalysisOptions)draft.Snapshot()).Dunnett.Control; Assert.AreEqual(2, selected.Ordinal);
        await state.RunAsync(); Assert.AreEqual("analysis.completed", state.Code); await state.InspectAsync(); Assert.IsNotNull(state.Inspection);
        workbook.Range.Rows[2][1] = SpreadsheetCellValue.NumberCell(20); await state.RunAsync(); Assert.AreEqual("options.dunnett-control-stale", state.Code);
        Assert.IsNull(state.PreparedDocument); Assert.IsNull(state.Inspection); Assert.IsFalse(draft.ControlSelectionCurrent); await state.WriteAsync(true); Assert.AreEqual(0, workbook.Writes);
        var staleIdentity = AnovaOptionDraft.ControlIdentity(draft.ControlChoices[0]);
        host.ChangeDocument(); Assert.AreEqual(0, draft.ControlChoices.Count); draft.SelectControl(staleIdentity); Assert.AreEqual("", draft.SelectedControlIdentity);
    }

    [TestMethod]
    public void LongPhysicalSourceMappingPreservesGapsUnequalCountsCategoryOrderAndUnicode()
    {
        SpreadsheetRangeData Column(int startRow, int startColumn, params SpreadsheetCellValue[] cells) => new() {
            WorkbookId = "book", WorksheetId = "sheet", WorksheetName = "\u017dlt\u00fd", Address = startColumn == 2 ? "B8:B14" : "G8:G14",
            StartRow = startRow, StartColumn = startColumn, RowCount = cells.Length, ColumnCount = 1, Rows = cells.Select(c => new List<SpreadsheetCellValue> { c }).ToList() };
        var category = Column(8, 2, SpreadsheetCellValue.TextCell("Group"), SpreadsheetCellValue.TextCell("\u96ea"), SpreadsheetCellValue.TextCell("\u03b1"), SpreadsheetCellValue.TextCell("\u96ea"), SpreadsheetCellValue.TextCell("\u03b1"), SpreadsheetCellValue.TextCell("\u96ea"), SpreadsheetCellValue.TextCell("\u03b1"));
        var values = Column(8, 7, SpreadsheetCellValue.TextCell("Value"), SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.NumberCell(4), SpreadsheetCellValue.NumberCell(2), SpreadsheetCellValue.NumberCell(5));
        var parsed = GroupedInput.Parse([category, values], new(SpreadsheetGroupedOrientation.LongFormat, SpreadsheetHeaderMode.Required, new()));
        Assert.IsTrue(parsed.Valid); CollectionAssert.AreEqual(new[] { "\u96ea", "\u03b1" }, parsed.Data!.GroupNames); CollectionAssert.AreEqual(new[] { 2, 3 }, parsed.Data.GroupCounts);
        CollectionAssert.AreEqual(new[] { 9, 10, 12, 13, 14 }, SourcedGroupedNumericData.SourcesOf(parsed.Data).Select(s => s.WorksheetRow).ToArray());
        Assert.IsTrue(SourcedGroupedNumericData.SourcesOf(parsed.Data).All(s => s.WorksheetColumn == 7 && s.SelectedColumn == 1 && s.Address == "G8:G14" && s.WorksheetId == "sheet"));
        var a = SourcedGroupedNumericData.SourcesOf(parsed.Data).Where(s => s.GroupIndex == 0).ToArray(); CollectionAssert.AreEqual(new[] { 0, 1 }, a.Select(s => s.ObservationIndex).ToArray()); CollectionAssert.AreEqual(new[] { 9, 13 }, a.Select(s => s.WorksheetRow).ToArray());
    }

    [TestMethod]
    public async Task ActualEditorEventsExposeIndependentLocalizedOptionsAndConditionalLoadedControls()
    {
        var workbook = new AnalysisPilotTests.Workbook(Ordinary()); var host = new AnalysisPilotTests.Host();
        await using var services = AnalysisComponentTests.Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).AddSingleton<IOfficeHostReadiness>(new Ready()).BuildServiceProvider();
        await using var renderer = new AnalysisComponentTests.EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.OneWayAnova);
        foreach (var id in new[] { "anova-descriptive", "anova-box", "anova-fligner", "anova-levene", "anova-squared-ranks", "anova-bartlett", "anova-dunnett", "anova-hsu", "anova-cochran" }) { Assert.IsTrue(renderer.Labelled(id)); await renderer.Change(id, true); }
        Assert.IsTrue(renderer.Labelled("anova-control")); Assert.AreEqual(true, renderer.Attribute("id", "anova-control", "disabled")); Assert.IsTrue(renderer.Labelled("anova-hsu-direction"));
        await renderer.Change("anova-hsu-direction", ((int)BestDirection.LowestMean).ToString(CultureInfo.InvariantCulture));
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!A1:C4" }); await renderer.ClickText("Validate input (optional)");
        Assert.AreEqual(4, renderer.Options("anova-control").Count); Assert.AreNotEqual(true, renderer.Attribute("id", "anova-control", "disabled"));
        await renderer.Change("anova-control", renderer.Options("anova-control")[2].Value); Assert.AreEqual("false", renderer.Attribute("id", "anova-control", "aria-invalid"));
        await renderer.ClickText("Run analysis"); Assert.IsTrue(renderer.Has("text", "analysis.completed")); Assert.AreEqual(0, workbook.Writes);
        Assert.IsTrue(renderer.Has("text", "Plot data and geometry are prepared by the shared analysis. This Office version writes tables only; charts are not rendered."));
        Assert.IsTrue(renderer.Has("text", "Complete portable geometry available; chart not rendered."));
        await renderer.Change("anova-box", false); Assert.IsFalse(renderer.Has("text", "Write results")); Assert.AreEqual(0, workbook.Writes);
        await renderer.Choose(AnalysisIds.KruskalWallis); foreach (var id in new[] { "kw-dunn", "kw-descriptive", "kw-box", "kw-fligner", "kw-levene", "kw-squared-ranks", "kw-bartlett" }) Assert.IsTrue(renderer.Labelled(id));
        Assert.IsFalse(renderer.Has("id", "anova-control")); Assert.IsFalse(renderer.Has("id", "anova-hsu-direction"));
    }

    [DataTestMethod]
    [DataRow(true)] [DataRow(false)]
    public async Task SupplementaryResourcesFollowForceEnglishAndSlovakWithoutChangingDefaults(bool forceEnglish)
    {
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage())); await preferences.InitializeAsync();
        await preferences.SaveAsync(preferences.Effective, sessionOnly: true, forceEnglish: forceEnglish);
        using var text = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), preferences); await text.InitializeAsync();
        foreach (var key in new[] { "SupplementaryOutputs", "IncludeDescriptive", "IncludeBoxPlot", "IncludeDunnett", "ControlRequired", "IncludeHsu", "HighestMeanBest", "LowestMeanBest", "IncludeCochran", "CochranUnequal", "PlotDataAvailable", "PlotGeometryAvailable", "PlotGeometryUnavailable" }) Assert.AreNotEqual(key, text[key]);
        Assert.AreEqual(forceEnglish ? "Supplementary outputs" : "Doplnkov\u00e9 v\u00fdstupy", text["SupplementaryOutputs"]);
        using var draft = new AnovaOptionDraft(new()); Assert.IsFalse(draft.IncludeDescriptive || draft.IncludeBoxPlot || draft.IncludeDunnett || draft.IncludeHsuMcb || draft.IncludeCochranC);
    }

    [TestMethod]
    public void ExplicitV2ErrorUnionKeepsOriginalMetadataAndV1RefusalUnchanged()
    {
        var native = OutputCell.SpreadsheetError("#N/A", 2042, "Synthetic \u96ea");
        Assert.ThrowsException<ArgumentException>(() => OfficeOutputValue.FromCell(native));
        var value = OfficeOutputValue.FromCell(native, allowPortableErrors: true);
        Assert.AreEqual("portable-error", value.Kind); Assert.IsNull(value.NumberValue); Assert.IsNull(value.BooleanValue);
        using var decoded = JsonDocument.Parse(value.TextValue);
        Assert.AreEqual((int)OutputErrorKind.NotAvailable, decoded.RootElement.GetProperty("kind").GetInt32());
        Assert.AreEqual("spreadsheet.not-available", decoded.RootElement.GetProperty("code").GetString());
        Assert.AreEqual("#N/A", decoded.RootElement.GetProperty("original").GetString()); Assert.AreEqual(2042, decoded.RootElement.GetProperty("nativeCode").GetInt32());
        Assert.AreEqual("Synthetic \u96ea", decoded.RootElement.GetProperty("detail").GetString());
        var document = new OutputDocument([new OutputTableArtifact("undefined", new BESHStatNG.Core.ResultTableOutputModel(new object[,] { { double.NaN, double.PositiveInfinity, double.NegativeInfinity, null!, "\u96ea" } }))]);
        var target = new SpreadsheetOutputTarget { StartRow = 10, StartColumn = 2, WorksheetName = "Input" };
        Assert.ThrowsException<ArgumentException>(() => OutputPlanPresentation.Prepare(document, target, .05, PreferenceSnapshot.Defaults()));
        var original = PortableOutputCodec.WriteDocument(document);
        var plan = OutputPlanPresentation.Prepare(document, target, .05, PreferenceSnapshot.Defaults(), allowPortableErrors: true);
        Assert.AreEqual(2, plan.SchemaVersion); CollectionAssert.AreEqual(new[] { "portable-error", "portable-error", "portable-error", "blank", "text" }, plan.Tables.Single().Cells.Select(c => c.Value.Kind).ToArray());
        var codes = plan.Tables.Single().Cells.Take(3).Select(c => JsonDocument.Parse(c.Value.TextValue).RootElement.GetProperty("code").GetString()).ToArray();
        CollectionAssert.AreEqual(new[] { "number.nan", "number.positive-infinity", "number.negative-infinity" }, codes);
        Assert.IsTrue(plan.Tables.Single().Cells.Take(3).All(c => !c.IsSignificant)); Assert.AreEqual(original, PortableOutputCodec.WriteDocument(document));
        var finite = new OutputDocument([new OutputTableArtifact("finite", new BESHStatNG.Core.ResultTableOutputModel(new object[,] { { 1d } }))]);
        var old = OutputPlanPresentation.Prepare(finite, target, .05, PreferenceSnapshot.Defaults()); var additive = OutputPlanPresentation.Prepare(finite, target, .05, PreferenceSnapshot.Defaults(), true);
        Assert.AreEqual(1, additive.SchemaVersion); Assert.AreEqual(JsonSerializer.Serialize(old, WireOptions), JsonSerializer.Serialize(additive, WireOptions));
    }

    [DataTestMethod]
    [DataRow("cancel")] [DataRow("destination")] [DataRow("partial")] [DataRow("document")]
    public async Task SelectedSupplementaryOutputsRespectCancellationCapabilityAndTerminalOwnership(string route)
    {
        using var draft = new AnovaOptionDraft(new()); Enable(draft);
        var workbook = new AnalysisPilotTests.Workbook(Ordinary()); var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.OneWayAnova), draft, workbook, host);
        state.InputReference.Edit("'Input'!A1:C4"); await state.RunAsync(); await state.InspectAsync(); Assert.IsTrue(state.CanWrite, state.Code);
        if (route == "cancel") { state.Cancel(); Assert.IsNull(state.PreparedDocument); Assert.IsFalse(state.Current); }
        if (route == "destination") { state.SetDestination(SpreadsheetOutputDestination.NewWorkbook, "J1", "Results"); await state.InspectAsync(); Assert.IsFalse(state.CanWrite); }
        if (route == "document") { host.ChangeDocument(); Assert.IsNull(state.PreparedDocument); Assert.IsFalse(state.Current); }
        if (route == "partial") {
            workbook.Uncertain = true; await state.WriteAsync(); Assert.AreEqual(OutputWriteState.PartiallyWritten, state.WriteOutcome!.State); Assert.IsTrue(state.RequiresRecovery);
            state.Cancel(); await state.RunAsync(); await state.WriteAsync(); Assert.AreEqual(1, workbook.Writes); return;
        }
        await state.WriteAsync(); Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow("direction")] [DataRow("alpha")]
    public async Task InvalidConditionalOptionsFailBeforeProducingOrWritingAnySupplementaryReport(string defect)
    {
        using var draft = new AnovaOptionDraft(new()); draft.IncludeHsuMcb = true;
        if (defect == "direction") draft.HsuDirection = (BestDirection)0; else draft.SetAlpha("0.0000001");
        var workbook = new AnalysisPilotTests.Workbook(Ordinary());
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.OneWayAnova), draft, workbook, new AnalysisPilotTests.Host());
        state.InputReference.Edit("'Input'!A1:C4"); await state.RunAsync(); Assert.AreEqual(defect == "direction" ? "options.hsu-direction-invalid" : "options.mcp-alpha-domain", state.Code);
        Assert.IsNull(state.PreparedDocument); Assert.AreEqual(0, state.Tables.Count); await state.WriteResultsAsync(); Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task McpOnlyOfficeUsesFullPreparedGeometryWithUnchangedFiveTableEnvelopeAndLegacyV1Projection()
    {
        using var draft = new AnovaOptionDraft(new() { IncludeWelch = true, IncludeFisherLsd = true, IncludeBonferroni = true, IncludeTukeyKramer = true, IncludeGamesHowell = true });
        var workbook = new AnalysisPilotTests.Workbook(Ordinary()); var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.OneWayAnova), draft, workbook, host);
        state.InputReference.Edit("'Input'!A1:C4"); await state.RunAsync(); Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(5, state.Tables.Count); Assert.AreEqual(4, state.Plots.Count);
        foreach (var plot in state.Plots) { Assert.IsTrue(plot.Data!.Available); Assert.AreEqual("comparison", plot.Data.Kind); Assert.IsNotNull(plot.Data.ComparisonData); Assert.IsTrue(plot.Data.ScatterGeometry.Available); Assert.IsTrue(plot.Description.Length > 0); }
        using var prepared = JsonDocument.Parse(PortableOutputCodec.WriteDocument(state.PreparedDocument!)); Assert.AreEqual(2, prepared.RootElement.GetProperty("version").GetInt32());
        var grouped = GroupedNumericRangeParser.Parse(Ordinary()); var oldResult = SharedAnalysisApplicationService.RunDocument(AnalysisIds.OneWayAnova, grouped, draft.Snapshot());
        var legacy = OutputDocument.FromAnalysis(oldResult); Assert.AreEqual(5, legacy.Artifacts.Count); using var old = JsonDocument.Parse(PortableOutputCodec.WriteDocument(legacy)); Assert.AreEqual(1, old.RootElement.GetProperty("version").GetInt32());
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "'Input'!C6", "Results"); await state.InspectAsync(); Assert.IsTrue(state.CanWrite, state.Code); await state.WriteAsync();
        Assert.AreEqual("R6C3:R34C11", workbook.Plan!.UsedBounds.ToString()); Assert.AreEqual("R29C3:R34C8", workbook.Plan.Tables[4].Bounds.ToString()); Assert.AreEqual(1, workbook.Plan.SchemaVersion);
        draft.IncludeFisherLsd = false; Assert.AreEqual(0, state.Plots.Count); await state.WriteAsync(); Assert.AreEqual(1, workbook.Writes);
    }

    private async Task RunPassiveWriter(OfficeOutputPlan plan, OfficeOutputValue? probe = null, OutputDocument? document = null)
    {
        var directory = Path.Combine(TestContext.TestRunDirectory ?? Path.GetTempPath(), "grouped-supplementary-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(directory);
        var file = Path.Combine(directory, "prepared-plan.json"); await File.WriteAllTextAsync(file, JsonSerializer.Serialize(plan, WireOptions)); TestContext.AddResultFile(file);
        string? probeFile = null;
        if (probe is not null) { probeFile = Path.Combine(directory, "explicit-native-error-probe.json"); await File.WriteAllTextAsync(probeFile, JsonSerializer.Serialize(probe, WireOptions)); TestContext.AddResultFile(probeFile); }
        string? documentFile = null;
        if (document is not null) { documentFile = Path.Combine(directory, "prepared-document.json"); await File.WriteAllTextAsync(documentFile, PortableOutputCodec.WriteDocument(document)); TestContext.AddResultFile(documentFile); }
        var root = new DirectoryInfo(AppContext.BaseDirectory); while (root is not null && !File.Exists(Path.Combine(root.FullName, "BESHStatNG.sln"))) root = root.Parent;
        var start = new ProcessStartInfo("node") { WorkingDirectory = root!.FullName, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true, UseShellExecute = false };
        start.ArgumentList.Add(Path.Combine(root.FullName, "BESHStat.OfficeAddin/tests/helpers/groupedSupplementaryTransport.mjs")); start.ArgumentList.Add(file); if (probeFile is not null || documentFile is not null) start.ArgumentList.Add(probeFile ?? ""); if (documentFile is not null) start.ArgumentList.Add(documentFile);
        using var process = Process.Start(start)!; var output = process.StandardOutput.ReadToEndAsync(); var error = process.StandardError.ReadToEndAsync(); await process.WaitForExitAsync();
        var log = Path.Combine(directory, "passive-node.log"); await File.WriteAllTextAsync(log, "exit=" + process.ExitCode + "\n" + await output + await error); TestContext.AddResultFile(log);
        Assert.AreEqual(0, process.ExitCode, await error); StringAssert.Contains(await output, "\"status\":\"PASS\"");
    }

    [DataTestMethod]
    [DataRow(0)] [DataRow(1)]
    public async Task MixedNonfiniteBlankUnicodeAndNativeErrorScalarKeepExactPreparedTransport(int destination)
    {
        var matrix = new object[,] {
            { "NaN", double.NaN, null! }, { "+Infinity", double.PositiveInfinity, "\u96ea" },
            { "-Infinity", double.NegativeInfinity, "\ud83d\udc08" }, { "Literal error text", "#N/A", "=1+1" },
            { "Signed zero", BitConverter.Int64BitsToDouble(long.MinValue), true }
        };
        var document = new OutputDocument([new OutputTableArtifact("mixed-undefined", new BESHStatNG.Core.ResultTableOutputModel(matrix))]);
        var original = PortableOutputCodec.WriteDocument(document);
        var target = new SpreadsheetOutputTarget { Destination = (SpreadsheetOutputDestination)destination, WorksheetName = destination == 0 ? "Input" : "Mixed undefined", StartRow = 10, StartColumn = 2 };
        var plan = OutputPlanPresentation.Prepare(document, target, .05, PreferenceSnapshot.Defaults(), allowPortableErrors: true);
        Assert.AreEqual(2, plan.SchemaVersion); Assert.AreEqual(15, plan.Tables.Single().Cells.Count);
        CollectionAssert.AreEqual(new[] { "number.nan", "number.positive-infinity", "number.negative-infinity" }, plan.Tables.Single().Cells.Where(c => c.Value.Kind == "portable-error").Select(c => JsonDocument.Parse(c.Value.TextValue).RootElement.GetProperty("code").GetString()).ToArray());
        Assert.AreEqual(long.MinValue, BitConverter.DoubleToInt64Bits(plan.Tables.Single().Cells.Single(c => c.Row == 4 && c.Column == 1).Value.NumberValue!.Value));
        await RunPassiveWriter(plan, document: document);
        Assert.AreEqual(original, PortableOutputCodec.WriteDocument(document));
        // Native errors are scalar-contract probes: the original raw ResultTable whitelist
        // deliberately excludes OutputCell instances. Do not invent a statistical producer.
        var native = OfficeOutputValue.FromCell(OutputCell.SpreadsheetError("#N/A", 2042, "Synthetic \u96ea \ud83d\udc08"), true);
        using var metadata = JsonDocument.Parse(native.TextValue);
        Assert.AreEqual("#N/A", metadata.RootElement.GetProperty("original").GetString()); Assert.AreEqual(2042, metadata.RootElement.GetProperty("nativeCode").GetInt32());
        await RunPassiveWriter(plan, native, document);
        Assert.AreEqual(original, PortableOutputCodec.WriteDocument(document));
    }

    [DataTestMethod]
    [DataRow(false)] [DataRow(true)]
    public void ExplicitNestedPlotIntentRoundTripsAndResetRestoresAutomaticEditorDefaults(bool plot)
    {
        var grouped = GroupedNumericRangeParser.Parse(Ordinary());
        var input = new AssumptionReportInput(grouped.Groups, grouped.GroupNames);
        var control = DunnettControlSelection.Choices(input)[1];
        using var draft = new AnovaOptionDraft(new() {
            Dunnett = new DunnettOptions(control, plot), HsuMcb = new HsuMcbOptions(BestDirection.LowestMean, plot), CochranC = new CochranCOptions(plot)
        });
        var captured = (OneWayAnovaAnalysisOptions)draft.Snapshot();
        Assert.AreSame(control, captured.Dunnett.Control); Assert.AreEqual(BestDirection.LowestMean, captured.HsuMcb.Direction);
        Assert.AreEqual(plot, captured.Dunnett.SimultaneousCiPlot); Assert.AreEqual(plot, captured.HsuMcb.SimultaneousBoundPlot); Assert.AreEqual(plot, captured.CochranC.VariancePlot);
        draft.IncludeDunnett = false; draft.IncludeHsuMcb = false; draft.IncludeCochranC = false;
        draft.IncludeDunnett = true; draft.IncludeHsuMcb = true; draft.IncludeCochranC = true;
        var toggled = (OneWayAnovaAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(plot, toggled.Dunnett.SimultaneousCiPlot); Assert.AreEqual(plot, toggled.HsuMcb.SimultaneousBoundPlot); Assert.AreEqual(plot, toggled.CochranC.VariancePlot);
        draft.Reset(); Assert.IsFalse(draft.IncludeDunnett || draft.IncludeHsuMcb || draft.IncludeCochranC);
        draft.IncludeDunnett = true; draft.IncludeHsuMcb = true; draft.IncludeCochranC = true;
        var reset = (OneWayAnovaAnalysisOptions)draft.Snapshot();
        Assert.IsTrue(reset.Dunnett.SimultaneousCiPlot && reset.HsuMcb.SimultaneousBoundPlot && reset.CochranC.VariancePlot);
        Assert.AreEqual(plot, captured.Dunnett.SimultaneousCiPlot); Assert.AreEqual(plot, captured.HsuMcb.SimultaneousBoundPlot); Assert.AreEqual(plot, captured.CochranC.VariancePlot);
        using var fresh = new AnovaOptionDraft(new()); fresh.IncludeDunnett = true; fresh.IncludeHsuMcb = true; fresh.IncludeCochranC = true;
        var automatic = (OneWayAnovaAnalysisOptions)fresh.Snapshot();
        Assert.IsTrue(automatic.Dunnett.SimultaneousCiPlot && automatic.HsuMcb.SimultaneousBoundPlot && automatic.CochranC.VariancePlot);
    }
}
