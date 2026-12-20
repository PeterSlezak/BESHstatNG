using System.Globalization;
using System.Reflection;
using System.Text.Json;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Components.OptionEditors;
using BESHStat.OfficeAddin.Infrastructure;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;
namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class IndependentMeanWorkflowTests
{
    public TestContext TestContext { get; set; } = default!;
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById(AnalysisIds.UnpairedTTest);
    private sealed class Ready : IOfficeHostReadiness
    {
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken = default, bool retry = false) => Task.FromResult(new HostStatus(HostState.Excel, "office.excel-ready"));
        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }
    private static SpreadsheetRangeData Sample(bool first) => new() {
        WorkbookId = "book-physical", WorksheetId = "sheet-1", WorksheetName = "Input", Address = first ? "B5:B11" : "G20:G24",
        StartRow = first ? 5 : 20, StartColumn = first ? 2 : 7, RowCount = first ? 7 : 5, ColumnCount = 1,
        Rows = (first ? new double?[] { null, 1, null, 2, 3, 4, 5 } : new double?[] { null, 2, 2, 5, 9 }).Select((v,i) =>
            new List<SpreadsheetCellValue> { i == 0 ? SpreadsheetCellValue.TextCell("同") : v.HasValue ? SpreadsheetCellValue.NumberCell(v.Value) : SpreadsheetCellValue.BlankCell() }).ToList()
    };
    private static AnalysisPilotTests.Workbook Workbook() => new(Sample(true)) { ResolveRange = r => Sample(r.StartColumn == 2) };
    private static void Input(AnalysisPilotState state)
    { state.CategoryReference.Edit("'Input'!B5:B11"); state.ValueReference.Edit("'Input'!G20:G24"); }
    private static UnpairedTTestApplicationResult Captured(AnalysisPilotState state)
    {
        var result = (AnalysisResultDocument)typeof(AnalysisPilotState).GetField("result", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(state)!;
        UnpairedTTestApplicationResult detail = null!; Assert.IsTrue(result.TryGetDetail(ref detail)); return detail;
    }
    [TestMethod]
    public void ActualRegistrationAndDraftKeepImmutableDefaultsAndEveryOldMethodAvailable()
    {
        using var nav = new AnalysisNavigationState(new AnalysisNavigationCatalog(), new()); nav.SelectGroup(Descriptor.Category); nav.Select(Descriptor.Id);
        Assert.AreEqual(typeof(UnpairedTTestOptions), nav.Editor!.ComponentType);
        var draft = (UnpairedTTestOptionDraft)nav.Editor.Draft;
        var options = (UnpairedTTestAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(IndependentVariance.Welch, options.Variance); Assert.AreEqual(IndependentMeanHypothesis.TwoSidedDifference, options.Hypothesis);
        Assert.IsTrue(options.IncludeDescriptive && options.IncludeBoxPlot); Assert.AreEqual(.05, options.Alpha); Assert.IsFalse(options.Margin.HasValue);
        draft.Hypothesis = IndependentMeanHypothesis.NonInferiority; Assert.IsFalse(draft.IsValid); draft.MarginText = "NaN"; Assert.IsFalse(draft.IsValid);
        draft.MarginText = "6"; Assert.IsTrue(draft.IsValid); var captured = (UnpairedTTestAnalysisOptions)draft.Snapshot(); draft.MarginText = "4";
        Assert.AreEqual(6d, captured.Margin!.Value); Assert.AreEqual(IndependentMeanHypothesis.TwoSidedDifference, options.Hypothesis);
        draft.SetAlpha("0.5"); Assert.IsFalse(draft.IsValid); draft.Reset(); Assert.IsTrue(draft.IsValid); Assert.AreEqual("",draft.MarginText);
        foreach (var id in new[] { AnalysisIds.OneWayAnova, AnalysisIds.KruskalWallis, AnalysisIds.DescriptiveStatistics, AnalysisIds.UnpairedTTest }) Assert.IsTrue(new AnalysisEditorRegistry().Supports(AnalysisCatalog.GetById(id)));
    }
    [DataTestMethod]
    [DataRow(0, false, false, false)]
    [DataRow(0, false, false, true)]
    [DataRow(0, false, true, false)]
    [DataRow(0, false, true, true)]
    [DataRow(0, true, false, false)]
    [DataRow(0, true, false, true)]
    [DataRow(0, true, true, false)]
    [DataRow(0, true, true, true)]
    [DataRow(1, false, false, false)]
    [DataRow(1, false, false, true)]
    [DataRow(1, false, true, false)]
    [DataRow(1, false, true, true)]
    [DataRow(1, true, false, false)]
    [DataRow(1, true, false, true)]
    [DataRow(1, true, true, false)]
    [DataRow(1, true, true, true)]
    [DataRow(2, false, false, false)]
    [DataRow(2, false, false, true)]
    [DataRow(2, false, true, false)]
    [DataRow(2, false, true, true)]
    [DataRow(2, true, false, false)]
    [DataRow(2, true, false, true)]
    [DataRow(2, true, true, false)]
    [DataRow(2, true, true, true)]
    public async Task ProductionStateUsesTwoIndependentRangesOnePreparedResultAndExactWriterPlan(int mode, bool pooled, bool descriptive, bool box)
    {
        using var draft = new UnpairedTTestOptionDraft(new()) { Hypothesis = (IndependentMeanHypothesis)mode, Variance = pooled ? IndependentVariance.Pooled : IndependentVariance.Welch,
            MarginText = "6", IncludeDescriptive = descriptive, IncludeBoxPlot = box };
        var workbook = Workbook(); var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host); state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "J1", "Independent means"); Input(state); await state.RunAsync();
        Assert.AreEqual("analysis.completed",state.Code); Assert.IsTrue(state.CanInspect); Assert.AreEqual(2, workbook.Reads);
        CollectionAssert.AreEqual(new[] { 5,4 }, state.Preview!.GroupCounts.ToArray()); Assert.AreEqual(2,host.Sources!.Count);
        var captured = Captured(state); var doc = state.PreparedDocument!;
        Assert.AreEqual(mode == 0 ? -1.5 : 1.5, captured.Metrics["MeanDifference"]);
        CollectionAssert.AreEqual(new[] {6,8,9,10,11,21,22,23,24},captured.Input.Sources.Select(s=>s.WorksheetRow).ToArray());
        Assert.AreEqual(1+(descriptive?1:0)+(box?1:0),state.Tables.Count); Assert.AreEqual(box?1:0,state.Plots.Count);
        Assert.AreEqual(1+(descriptive?1:0)+(box?1:0),state.ValueTables.Count);
        await state.InspectAsync(); Assert.IsTrue(state.CanWrite,state.Code); Assert.AreSame(doc,state.PreparedDocument);
        await state.WriteAsync(); Assert.AreEqual(OutputWriteState.Completed,state.WriteOutcome!.State); Assert.AreEqual(1,workbook.Writes);
        Assert.AreEqual((int)SpreadsheetOutputDestination.NewWorksheet,workbook.Plan!.Target.Destination);
        Assert.AreSame(captured,Captured(state)); Assert.AreEqual(2,workbook.Reads);
        var root=Path.Combine(TestContext.TestRunDirectory!,$"unpaired-office-{mode}-{pooled}-{descriptive}-{box}"); Directory.CreateDirectory(root);
        foreach(var pair in new Dictionary<string,string> { ["document.json"]=PortableOutputCodec.WriteDocument(doc), ["plan.json"]=JsonSerializer.Serialize(workbook.Plan,new JsonSerializerOptions(JsonSerializerDefaults.Web)) }) {
            var path=Path.Combine(root,pair.Key); File.WriteAllText(path,pair.Value); TestContext.AddResultFile(path);
        }
    }
    [DataTestMethod]
    [DataRow("hypothesis")] [DataRow("variance")] [DataRow("alpha")] [DataRow("margin")] [DataRow("header")] [DataRow("role")] [DataRow("input")] [DataRow("destination")] [DataRow("workbook")] [DataRow("cancel")]
    public async Task EveryOptionRoleInputAndWorkbookChangeRetiresPreparedResultAndConsent(string edit)
    {
        using var draft = new UnpairedTTestOptionDraft(new()) { Hypothesis=IndependentMeanHypothesis.NonInferiority, MarginText="6" };
        var workbook=Workbook(); var host=new AnalysisPilotTests.Host { Occupancy=OutputOccupancy.Occupied };
        await using var state=new AnalysisPilotState(Descriptor,draft,workbook,host); Input(state); await state.RunAsync(); await state.InspectAsync(); Assert.IsTrue(state.CanWrite,state.Code);
        var completed = state.PreparedDocument;
        switch(edit) {
            case "hypothesis": draft.Hypothesis=IndependentMeanHypothesis.Equivalence; break;
            case "variance": draft.Variance=IndependentVariance.Pooled; break;
            case "alpha": draft.SetAlpha("NaN"); break;
            case "margin": draft.MarginText="Infinity"; break;
            case "header": state.SetInterpretation(state.Orientation,SpreadsheetHeaderMode.None); break;
            case "role": state.SetInterpretation(SpreadsheetGroupedOrientation.LongFormat,state.Header); break;
            case "input": state.CategoryReference.Edit("'Input'!B6:B11"); break;
            case "destination": state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet,"'Input'!K1","Results"); break;
            case "workbook": host.ChangeDocument(); break;
            case "cancel": state.Cancel(); break;
        }
        Assert.IsFalse(state.CanWrite); Assert.IsNull(state.Inspection);
        Assert.AreSame(edit == "destination" ? completed : null, state.PreparedDocument);
        await state.WriteAsync(true); Assert.AreEqual(0,workbook.Writes);
        if(edit is "alpha" or "margin" or "role") { await state.RunAsync(); Assert.IsFalse(state.CanWrite); Assert.IsNull(state.PreparedDocument); }
    }
    [DataTestMethod] [DataRow("decline")] [DataRow("accept")] [DataRow("partial")]
    public async Task ExistingGuardedWriterRetainsOverwriteAndPartialFailureProtection(string action)
    {
        using var draft=new UnpairedTTestOptionDraft(new()); var workbook=Workbook(); var host=new AnalysisPilotTests.Host { Occupancy=OutputOccupancy.Occupied };
        await using var state=new AnalysisPilotState(Descriptor,draft,workbook,host); Input(state); await state.RunAsync(); await state.InspectAsync(); Assert.IsTrue(state.CanWrite,state.Code);
        workbook.Uncertain=action=="partial"; await state.WriteAsync(action!="decline");
        Assert.AreEqual(action=="decline"?OutputWriteState.CancelledByUser:action=="partial"?OutputWriteState.PartiallyWritten:OutputWriteState.Completed,state.WriteOutcome!.State);
        Assert.AreEqual(action=="partial",state.RequiresRecovery); Assert.IsFalse(state.CanWrite);
    }
    [TestMethod]
    public async Task ActualRenderedEditorEventsExposeDirectionMarginDefaultsAndCanonicalHelp()
    {
        var browser=new OfficePreferenceTests.Browser(); var workbook=Workbook(); var host=new AnalysisPilotTests.Host();
        await using var services=AnalysisComponentTests.Services().AddSingleton<IOfficeWorkspaceBrowser>(browser).AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).AddSingleton<IOfficeHostReadiness>(new Ready()).BuildServiceProvider();
        await using var renderer=new AnalysisComponentTests.EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.UnpairedTTest);
        foreach(var id in new[]{"unpaired-hypothesis","unpaired-variance","unpaired-alpha","control-reference","experimental-reference"}) Assert.IsTrue(renderer.Labelled(id),id);
        Assert.AreEqual(true,renderer.Attribute("id","unpaired-descriptive","checked")); Assert.AreEqual(true,renderer.Attribute("id","unpaired-box","checked"));
        Assert.IsFalse(renderer.Has("id","unpaired-margin")); await renderer.Change("unpaired-hypothesis","1"); Assert.IsTrue(renderer.Labelled("unpaired-margin"));
        await renderer.Event("id","unpaired-margin","oninput",new Microsoft.AspNetCore.Components.ChangeEventArgs { Value="6" }); await renderer.Change("unpaired-variance","1");
        await renderer.Event("id","control-reference","oninput",new Microsoft.AspNetCore.Components.ChangeEventArgs { Value="'Input'!B5:B11" });
        await renderer.Event("id","experimental-reference","oninput",new Microsoft.AspNetCore.Components.ChangeEventArgs { Value="'Input'!G20:G24" });
        await renderer.ClickText("Run analysis"); Assert.IsTrue(renderer.Has("data-prepared-table","table-0"));
        await renderer.Event("id","unpaired-margin","oninput",new Microsoft.AspNetCore.Components.ChangeEventArgs { Value="NaN" }); Assert.IsFalse(renderer.Has("data-prepared-table","table-0")); Assert.AreEqual(0,workbook.Writes);
        var help=services.GetRequiredService<OfficeHelp>();var target=help.Method(AnalysisIds.UnpairedTTest);
        StringAssert.Contains(target.LatestUrl,"/methods/unpaired-two-sample-t-tests/");Assert.AreEqual(HelpLaunchTarget.SafeOpenUrl(target.Url),renderer.Attribute("id","method-help","href"));
        Assert.AreEqual("requested",await help.OpenAsync(target)); Assert.AreEqual(target.Url,browser.Url);
    }
    [DataTestMethod] [DataRow(false)] [DataRow(true)]
    public async Task BilingualControlsFollowProductionForceEnglishPreference(bool forceEnglish)
    {
        using var preferences=new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage())); await preferences.InitializeAsync();
        await preferences.SaveAsync(preferences.Effective,sessionOnly:true,forceEnglish:forceEnglish);
        using var text=new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"),preferences);await text.InitializeAsync();
        Assert.AreEqual(forceEnglish?"One-sided alpha":"Jednostranná alfa",text["IndependentTOneAlpha"]);
        foreach(var key in new[]{"IndependentTControl","IndependentTExperimental","IndependentTDifference","IndependentTWelch","IndependentTPooled","IndependentTMarginHint","IndependentTDirectionError"}) Assert.AreNotEqual(key,text[key]);
    }
}
