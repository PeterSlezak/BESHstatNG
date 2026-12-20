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
public sealed class MannWhitneyWorkflowTests
{
    public TestContext TestContext { get; set; } = default!;
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById(AnalysisIds.MannWhitney);
    private sealed class Ready : IOfficeHostReadiness
    {
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken=default,bool retry=false)=>Task.FromResult(new HostStatus(HostState.Excel,"office.excel-ready"));
        public ValueTask DisposeAsync()=>ValueTask.CompletedTask;
    }
    private static SpreadsheetRangeData Sample(bool first)=>new() {
        WorkbookId="book-physical",WorksheetId="sheet-1",WorksheetName="Input",Address=first?"B5:B11":"G20:G25",
        StartRow=first?5:20,StartColumn=first?2:7,RowCount=first?7:6,ColumnCount=1,
        Rows=(first?new double?[]{null,1,null,2,2,5,7}:new double?[]{null,2,4,6,8,10}).Select((v,i)=>new List<SpreadsheetCellValue>{i==0?SpreadsheetCellValue.TextCell("同"):v.HasValue?SpreadsheetCellValue.NumberCell(v.Value):SpreadsheetCellValue.BlankCell()}).ToList()
    };
    private static AnalysisPilotTests.Workbook Workbook()=>new(Sample(true)){ResolveRange=r=>Sample(r.StartColumn==2)};
    private static void Input(AnalysisPilotState state) {state.CategoryReference.Edit("'Input'!B5:B11");state.ValueReference.Edit("'Input'!G20:G25");}
    private static MannWhitneyApplicationResult Captured(AnalysisPilotState state)
    {
        var result=(AnalysisResultDocument)typeof(AnalysisPilotState).GetField("result",BindingFlags.Instance|BindingFlags.NonPublic)!.GetValue(state)!;
        MannWhitneyApplicationResult detail=null!;Assert.IsTrue(result.TryGetDetail(ref detail));return detail;
    }
    [TestMethod]
    public void ActualCatalogEditorAndImmutableDefaultsPreserveTheOldFourMethods()
    {
        using var nav=new AnalysisNavigationState(new AnalysisNavigationCatalog(),new());nav.SelectGroup(Descriptor.Category);nav.Select(Descriptor.Id);
        Assert.AreEqual(typeof(MannWhitneyEditor),nav.Editor!.ComponentType);var draft=(MannWhitneyOptionDraft)nav.Editor.Draft;
        var captured=(MannWhitneyOptions)draft.Snapshot();Assert.IsTrue(captured.IncludeShift&&captured.IncludeDescriptive&&captured.IncludeBoxPlot);Assert.AreEqual(.05,captured.Alpha);
        draft.IncludeShift=false;draft.IncludeDescriptive=false;draft.IncludeBoxPlot=false;Assert.IsTrue(captured.IncludeShift&&captured.IncludeDescriptive&&captured.IncludeBoxPlot);
        draft.SetAlpha("NaN");Assert.IsFalse(draft.IsValid);draft.Reset();Assert.IsTrue(draft.IsValid&&draft.IncludeShift&&draft.IncludeDescriptive&&draft.IncludeBoxPlot);
        foreach(var id in new[]{AnalysisIds.OneWayAnova,AnalysisIds.KruskalWallis,AnalysisIds.DescriptiveStatistics,AnalysisIds.UnpairedTTest,AnalysisIds.MannWhitney})Assert.IsTrue(new AnalysisEditorRegistry().Supports(AnalysisCatalog.GetById(id)));
    }
    [DataTestMethod]
    [DataRow(false,false,false)][DataRow(true,false,false)][DataRow(false,true,false)][DataRow(false,false,true)]
    [DataRow(true,true,false)][DataRow(true,false,true)][DataRow(false,true,true)][DataRow(true,true,true)]
    public async Task ProductionIndependentRangesKeepOneRankPreparationAndExactGuardedPlan(bool shift,bool descriptive,bool box)
    {
        using var draft=new MannWhitneyOptionDraft(new()){IncludeShift=shift,IncludeDescriptive=descriptive,IncludeBoxPlot=box};var workbook=Workbook();var host=new AnalysisPilotTests.Host();
        await using var state=new AnalysisPilotState(Descriptor,draft,workbook,host);state.SetDestination(SpreadsheetOutputDestination.NewWorksheet,"J1","Rank results");Input(state);await state.RunAsync();
        Assert.AreEqual("analysis.completed",state.Code);Assert.IsTrue(state.CanInspect,state.Code);Assert.AreEqual(2,workbook.Reads);CollectionAssert.AreEqual(new[]{5,5},state.Preview!.GroupCounts.ToArray());
        var prepared=Captured(state);var doc=state.PreparedDocument!;Assert.IsNotNull(state.HistogramPayload);Assert.AreEqual(2,host.Sources!.Count);
        CollectionAssert.AreEqual(new[]{6,8,9,10,11,21,22,23,24,25},prepared.Input.Sources.Select(s=>s.WorksheetRow).ToArray());
        Assert.AreEqual(1+(shift?1:0)+(descriptive?1:0)+(box?1:0),state.Tables.Count);Assert.AreEqual(1+(box?1:0),state.Plots.Count);
        Assert.AreEqual(25d,prepared.Ranks.U1+prepared.Ranks.U2);Assert.AreEqual(55d,prepared.Ranks.RankSum1+prepared.Ranks.RankSum2);
        await state.InspectAsync();Assert.IsTrue(state.CanWrite,state.Code);Assert.AreSame(doc,state.PreparedDocument);await state.WriteAsync();Assert.AreEqual(OutputWriteState.Completed,state.WriteOutcome!.State);
        Assert.AreSame(prepared,Captured(state));Assert.AreEqual(2,workbook.Reads);Assert.AreEqual(1,workbook.Writes);Assert.AreEqual((int)SpreadsheetOutputDestination.NewWorksheet,workbook.Plan!.Target.Destination);
        var root=Path.Combine(TestContext.TestRunDirectory!,$"mann-whitney-office-{shift}-{descriptive}-{box}");Directory.CreateDirectory(root);
        foreach(var pair in new Dictionary<string,string>{["document.json"]=PortableOutputCodec.WriteDocument(doc),["plan.json"]=JsonSerializer.Serialize(workbook.Plan,new JsonSerializerOptions(JsonSerializerDefaults.Web)),["histogram.json"]=state.HistogramPayload!,["metrics.json"]=JsonSerializer.Serialize(((AnalysisResultDocument)typeof(AnalysisPilotState).GetField("result",BindingFlags.Instance|BindingFlags.NonPublic)!.GetValue(state)!).ToContractSnapshot(),new JsonSerializerOptions(JsonSerializerDefaults.Web))}) {
            var file=Path.Combine(root,pair.Key);File.WriteAllText(file,pair.Value);TestContext.AddResultFile(file);
        }
    }
    [DataTestMethod][DataRow("shift")][DataRow("descriptive")][DataRow("box")][DataRow("alpha")][DataRow("headers")][DataRow("arrangement")][DataRow("input")][DataRow("destination")][DataRow("workbook")][DataRow("cancel")]
    public async Task EveryChoiceSourceRoleAndDestinationRetiresResultPlanAndConsent(string edit)
    {
        using var draft=new MannWhitneyOptionDraft(new());var workbook=Workbook();var host=new AnalysisPilotTests.Host{Occupancy=OutputOccupancy.Occupied};await using var state=new AnalysisPilotState(Descriptor,draft,workbook,host);
        Input(state);await state.RunAsync();await state.InspectAsync();Assert.IsTrue(state.CanWrite,state.Code);
        var completed = state.PreparedDocument;
        var histogram = state.HistogramPayload;
        switch(edit) {
            case "shift":draft.IncludeShift=false;break;case "descriptive":draft.IncludeDescriptive=false;break;case "box":draft.IncludeBoxPlot=false;break;case "alpha":draft.SetAlpha("Infinity");break;
            case "headers":state.SetInterpretation(state.Orientation,SpreadsheetHeaderMode.None);break;case "arrangement":state.SetInterpretation(SpreadsheetGroupedOrientation.LongFormat,state.Header);break;
            case "input":state.CategoryReference.Edit("'Input'!B6:B11");break;case "destination":state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet,"'Input'!K1","Results");break;
            case "workbook":host.ChangeDocument();break;case "cancel":state.Cancel();break;
        }
        Assert.AreSame(edit == "destination" ? completed : null, state.PreparedDocument);
        Assert.IsFalse(state.CanWrite); await state.WriteAsync(); Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual(edit == "destination" ? histogram : null, state.HistogramPayload);
    }
    [DataTestMethod][DataRow(false)][DataRow(true)]
    public async Task OccupiedOutputRequiresCurrentConsentAndPartialWritesRemainUncertain(bool accept)
    {
        using var draft=new MannWhitneyOptionDraft(new()){IncludeShift=false,IncludeDescriptive=false,IncludeBoxPlot=false};var workbook=Workbook();var host=new AnalysisPilotTests.Host{Occupancy=OutputOccupancy.Occupied};await using var state=new AnalysisPilotState(Descriptor,draft,workbook,host);
        Input(state);await state.RunAsync();await state.InspectAsync();await state.WriteAsync(accept);Assert.AreEqual(1,workbook.Writes);
        if(!accept){Assert.AreEqual(OutputWriteState.CancelledByUser,state.WriteOutcome!.State);Assert.IsFalse(state.WriteOutcome.MutationMayHaveOccurred);Assert.AreEqual(false,workbook.Consent!.Approved);}
        if(accept){Assert.AreEqual(OutputWriteState.Completed,state.WriteOutcome!.State);workbook.Uncertain=true;await state.RunAsync();await state.InspectAsync();await state.WriteAsync(true);Assert.AreEqual(OutputWriteState.PartiallyWritten,state.WriteOutcome!.State);Assert.IsTrue(state.RequiresRecovery);}
    }
    [TestMethod]
    public async Task ActualRenderedEditorAndHelpEventsReachTheProductionMethod()
    {
        var browser=new OfficePreferenceTests.Browser();var workbook=Workbook();var host=new AnalysisPilotTests.Host();
        await using var services=AnalysisComponentTests.Services().AddSingleton<IOfficeWorkspaceBrowser>(browser).AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).AddSingleton<IOfficeHostReadiness>(new Ready()).BuildServiceProvider();
        await using var renderer=new AnalysisComponentTests.EventRenderer(services);await renderer.Mount<App>();await renderer.Choose(AnalysisIds.MannWhitney);
        foreach(var id in new[]{"mann-whitney-alpha","sample-one-reference","sample-two-reference"})Assert.IsTrue(renderer.Labelled(id),id);
        foreach(var id in new[]{"mann-whitney-shift","mann-whitney-descriptive","mann-whitney-box"})Assert.AreEqual(true,renderer.Attribute("id",id,"checked"));
        await renderer.Event("id","sample-one-reference","oninput",new Microsoft.AspNetCore.Components.ChangeEventArgs{Value="'Input'!B5:B11"});
        await renderer.Event("id","sample-two-reference","oninput",new Microsoft.AspNetCore.Components.ChangeEventArgs{Value="'Input'!G20:G25"});await renderer.ClickText("Run analysis");Assert.IsTrue(renderer.Has("data-prepared-table","table-0"));
        await renderer.Event("id","mann-whitney-alpha","oninput",new Microsoft.AspNetCore.Components.ChangeEventArgs{Value="NaN"});Assert.IsFalse(renderer.Has("data-prepared-table","table-0"));Assert.AreEqual(0,workbook.Writes);
        var help=services.GetRequiredService<OfficeHelp>();var target=help.Method(AnalysisIds.MannWhitney);StringAssert.Contains(target.LatestUrl,"/methods/mann-whitney-test/");Assert.AreEqual(HelpLaunchTarget.SafeOpenUrl(target.Url),renderer.Attribute("id","method-help","href"));Assert.AreEqual("requested",await help.OpenAsync(target));Assert.AreEqual(target.Url,browser.Url);
    }
    [DataTestMethod][DataRow(false)][DataRow(true)]
    public async Task BilingualMannWhitneyControlsRespectForceEnglish(bool forceEnglish)
    {
        using var prefs=new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage()));await prefs.InitializeAsync();await prefs.SaveAsync(prefs.Effective,sessionOnly:true,forceEnglish:forceEnglish);
        using var text=new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"),prefs);await text.InitializeAsync();Assert.AreEqual(forceEnglish?"Sample 1 / Group 1":"Vzorka 1 / Skupina 1",text["MannWhitneyFirst"]);
        foreach(var key in new[]{"MannWhitneyOptions","MannWhitneyAlpha","MannWhitneyShift","MannWhitneyDirection","MannWhitneyHistogramData","MannWhitneyInvalid"})Assert.AreNotEqual(key,text[key]);
    }
    [DataTestMethod][DataRow(false)][DataRow(true)]
    public async Task BothSupportedDestinationsWriteTheSamePreparedInference(bool newSheet)
    {
        using var draft=new MannWhitneyOptionDraft(new()){IncludeShift=false,IncludeDescriptive=false,IncludeBoxPlot=false};
        var workbook=Workbook();var host=new AnalysisPilotTests.Host();await using var state=new AnalysisPilotState(Descriptor,draft,workbook,host);
        var destination=newSheet?SpreadsheetOutputDestination.NewWorksheet:SpreadsheetOutputDestination.CurrentWorksheet;
        state.SetDestination(destination,newSheet?"J1":"'Input'!J30","Rank results");Input(state);await state.RunAsync();
        var prepared=Captured(state);await state.InspectAsync();Assert.IsTrue(state.CanWrite,state.Code);await state.WriteAsync();
        Assert.AreEqual(OutputWriteState.Completed,state.WriteOutcome!.State);Assert.AreSame(prepared,Captured(state));Assert.AreEqual((int)destination,workbook.Plan!.Target.Destination);
        Assert.AreEqual(newSheet?1:30,workbook.Plan.Target.StartRow);Assert.AreEqual(10,workbook.Plan.Target.StartColumn);
    }
    [TestMethod]
    public async Task ProductionLongInputAlignsSeparateCategoryAndValueRangesBeforeDeletingBlanks()
    {
        SpreadsheetRangeData Long(bool category)=>new(){WorkbookId="book-physical",WorksheetId="sheet-1",WorksheetName="Input",Address=category?"B5:B11":"G5:G11",StartRow=5,StartColumn=category?2:7,RowCount=7,ColumnCount=1,
            Rows=(category?new[]{"Group","A","B","","A","B","B"}.Select(s=>s.Length==0?SpreadsheetCellValue.BlankCell():SpreadsheetCellValue.TextCell(s)):new double?[]{null,1,2,null,3,4,5}.Select((v,i)=>i==0?SpreadsheetCellValue.TextCell("Value"):v.HasValue?SpreadsheetCellValue.NumberCell(v.Value):SpreadsheetCellValue.BlankCell())).Select(c=>new List<SpreadsheetCellValue>{c}).ToList()};
        using var draft=new MannWhitneyOptionDraft(new()){IncludeShift=false,IncludeDescriptive=false,IncludeBoxPlot=false};var workbook=new AnalysisPilotTests.Workbook(Long(true)){ResolveRange=r=>Long(r.StartColumn==2)};
        await using var state=new AnalysisPilotState(Descriptor,draft,workbook,new AnalysisPilotTests.Host());state.SetInterpretation(SpreadsheetGroupedOrientation.LongFormat,SpreadsheetHeaderMode.Required);
        state.CategoryReference.Edit("'Input'!B5:B11");state.ValueReference.Edit("'Input'!G5:G11");await state.RunAsync();Assert.AreEqual("analysis.completed",state.Code);
        var prepared=Captured(state);CollectionAssert.AreEqual(new[]{2,3},prepared.Input.Groups.Select(g=>g.Length).ToArray());
        CollectionAssert.AreEqual(new[]{6,7,9,10,11},prepared.Input.Sources.Select(s=>s.WorksheetRow).ToArray());Assert.AreEqual(2,workbook.Reads);
        state.SetInterpretation(SpreadsheetGroupedOrientation.GroupsInColumns,SpreadsheetHeaderMode.Required);Assert.IsNull(state.PreparedDocument);Assert.IsFalse(state.CanWrite);
    }

}
