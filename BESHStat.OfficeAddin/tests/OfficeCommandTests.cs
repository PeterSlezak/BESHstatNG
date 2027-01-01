using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Microsoft.AspNetCore.Components.Web;
using Microsoft.AspNetCore.Components;
using System.Text.Json;
using System.Xml.Linq;
using static BESHStat.OfficeAddin.Tests.OfficePreferenceTests;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class OfficeCommandTests
{
    internal sealed class Bridge : IOfficeCommandBridge
    {
        public Func<string,Task<string>>? Dispatch;
        public OfficeCommandRuntime Runtime = new(true,true,true,true);
        public Task<OfficeCommandRuntime> BindAsync(Func<string,Task<string>> dispatch) { Dispatch=dispatch;return Task.FromResult(Runtime); }
        public Task ReadyAsync()=>Task.CompletedTask;
        public Task ShowAboutAsync()=>Task.CompletedTask;
        public ValueTask DisposeAsync(){Dispatch=null;return ValueTask.CompletedTask;}
    }
    private sealed class Ready : BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness
    {
        public Task<BESHStat.OfficeAddin.Infrastructure.HostStatus> InitializeAsync(CancellationToken cancellationToken=default,bool retry=false) => Task.FromResult(new BESHStat.OfficeAddin.Infrastructure.HostStatus(BESHStat.OfficeAddin.Infrastructure.HostState.Excel,"office.excel-ready","OfficeOnline"));
        public ValueTask DisposeAsync()=>ValueTask.CompletedTask;
    }

    [DataTestMethod]
    [DataRow("en-US", "Column 1", "Row 1")]
    [DataRow("sk-SK", "Stĺpec 1", "Riadok 1")]
    public async Task TwoByTwoEditorKeepsLabeledCountCellsInTwoSemanticRows(string locale, string column, string row)
    {
        var storage = new Storage { Saved = PreferenceSnapshot.Defaults().ToData(), SavedForceEnglish = false };
        await using var services = AnalysisComponentTests.Services()
            .AddSingleton<IOfficeWorkspaceBrowser>(new Browser(locale)).AddSingleton<IOfficePreferenceStorage>(storage).BuildServiceProvider();
        await services.GetRequiredService<OfficeStrings>().InitializeAsync();
        await using var renderer = new HtmlRenderer(services, services.GetRequiredService<Microsoft.Extensions.Logging.ILoggerFactory>());
        using var draft = new TwoByTwoOptionDraft(new()) { A = "12", B = "3", C = "5", D = "20" };
        var html = await renderer.Dispatcher.InvokeAsync(async () =>
            (await renderer.RenderComponentAsync<BESHStat.OfficeAddin.Components.OptionEditors.TwoByTwoEditor>(
                ParameterView.FromDictionary(new Dictionary<string, object?> { ["Draft"] = draft }))).ToHtmlString());
        var table = XDocument.Parse(html[html.IndexOf("<table", StringComparison.Ordinal)..(html.IndexOf("</table>", StringComparison.Ordinal) + 8)]).Root!;
        Assert.AreEqual(column, table.Descendants("th").First().Value);
        var rows = table.Element("tbody")!.Elements("tr").ToArray();
        Assert.AreEqual(row, rows[0].Element("th")!.Value);
        Assert.AreEqual(2, rows.Length);
        for (var index = 0; index < rows.Length; index++)
        {
            var cells = rows[index].Elements("td").ToArray();
            Assert.AreEqual(2, cells.Length);
            for (var col = 0; col < cells.Length; col++)
            {
                var input = cells[col].Element("input")!;
                var id = "two-by-two-" + (char)('a' + index * 2 + col);
                Assert.AreEqual(id, (string?)input.Attribute("id"));
                Assert.AreEqual(id, (string?)cells[col].Element("label")!.Attribute("for"));
                Assert.AreEqual(new[] { "12", "3", "5", "20" }[index * 2 + col], (string?)input.Attribute("value"));
            }
        }
    }
    [DataTestMethod]
    [DataRow("sk-SK",true,"Export Chart","About BESHStatNG","Chart export is not yet implemented in this Office add-in.")]
    [DataRow("sk-SK",false,"Export grafu","O BESHStatNG","Export grafov v tomto doplnku Office zatiaľ nie je implementovaný.")]
    [DataRow("de-DE",false,"Export Chart","About BESHStatNG","Chart export is not yet implemented in this Office add-in.")]
    [DataRow("en-US",true,"Export Chart","About BESHStatNG","Chart export is not yet implemented in this Office add-in.")]
    public async Task HeaderAndExportPageUseLocalizedAccessibleLinksWithoutRedundantControls(string locale,bool forceEnglish,string exportLabel,string aboutLabel,string placeholder)
    {
        var browser=new Browser(locale);var storage=new Storage{Saved=PreferenceSnapshot.Defaults().ToData(),SavedForceEnglish=forceEnglish};
        var bridge=new Bridge();var workbook=new AnalysisPilotTests.Workbook(AnalysisPilotTests.Range(AnalysisPilotTests.Fixture("anova-base").RootElement));
        await using var services=AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge).AddSingleton<IOfficeWorkspaceBrowser>(browser)
            .AddSingleton<IOfficePreferenceStorage>(storage).AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready())
            .AddSingleton<IWorkbookAdapter>(workbook).BuildServiceProvider();
        await using var ui=new AnalysisComponentTests.EventRenderer(services);await ui.Mount<App>();
        var help=services.GetRequiredService<OfficeHelp>();
        Assert.AreEqual(4,ui.Count("role","tab"));Assert.AreEqual(exportLabel,ui.Attribute("id","export-tab","text"));
        Assert.IsTrue(ui.Has("class","visually-hidden") || ui.StaticMarkup.Contains("class=\"visually-hidden\""),"The semantic title must not consume pane space");
        Assert.AreEqual(1,ui.Count("id","retry-initialization"));
        Assert.IsTrue(ui.Has("id","host-availability"));
        await ui.Event("id","diagnostics-tab","onclick",new MouseEventArgs());
        Assert.AreNotEqual(true,ui.Attribute("id","diagnostics-panel","hidden"));
        Assert.AreEqual(true,ui.Attribute("id","analysis-panel","hidden"));
        await ui.Event("id","analysis-tab","onclick",new MouseEventArgs());
        Assert.AreEqual(aboutLabel,ui.Attribute("id","header-about","text"));Assert.AreEqual("dialog",ui.Attribute("id","header-about","aria-haspopup"));
        Assert.AreEqual(help.Home.Url,ui.Attribute("id","header-help","href"));Assert.AreEqual(help.Page("ExportChart").Url,ui.Attribute("id","export-help","href"));
        foreach(var id in new[]{"workspace-commands","command-analysis","command-options","command-log","command-about","command-help","command-export"})Assert.IsFalse(ui.Has("id",id));
        await ui.Event("id","export-tab","onclick",new MouseEventArgs());Assert.AreEqual("true",ui.Attribute("id","export-tab","aria-selected"));
        Assert.AreNotEqual(true,ui.Attribute("id","export-panel","hidden"));Assert.AreEqual(placeholder,ui.Attribute("id","export-placeholder","text"));
        foreach(var id in new[]{"header-help","export-help"}) {
            Assert.AreEqual("_blank",ui.Attribute("id",id,"target"));
            Assert.AreEqual("noopener noreferrer",ui.Attribute("id",id,"rel"));
        }
        Assert.IsNull(browser.Url,"Direct Help links must not call the asynchronous Office browser bridge.");
        await ui.Event("id","header-about","onclick",new MouseEventArgs());Assert.IsTrue(ui.Has("id","about-panel"));
        Assert.IsTrue(ui.Has("text",help.Version.DisplayLabel));StringAssert.Contains(ui.StaticMarkup,"BESHStatNG · ");
        StringAssert.Contains((string)ui.Attribute("id","about-license","text")!,"Apache License 2.0");
        await ui.Event("id","about-close","onclick",new MouseEventArgs());Assert.IsFalse(ui.Has("id","about-panel"));
        Assert.AreEqual("true",ui.Attribute("id","export-tab","aria-selected"));
        Assert.AreEqual("command.unavailable",await services.GetRequiredService<OfficeCommandCoordinator>().DispatchAsync("export",true));
        Assert.AreEqual("true",ui.Attribute("id","export-tab","aria-selected"));
        Assert.AreEqual(0,workbook.Reads);Assert.AreEqual(0,workbook.Writes);Assert.AreEqual(0,storage.Saves);
        browser.Result="blocked";
        Assert.IsFalse(ui.Has("text",services.GetRequiredService<OfficeStrings>()["HelpBlocked"]));
        Assert.AreEqual(help.Page("ExportChart").Url,ui.Attribute("id","export-help","href"));
    }
    [TestMethod]
    public async Task LedgerAndRegistryRetainAllOccurrencesButOnlyActualEditorsExecute()
    {
        await using var services=AnalysisComponentTests.Services().BuildServiceProvider();var registry=services.GetRequiredService<OfficeCommandRegistry>();
        Assert.AreEqual(GeneratedMethodMetadata.All.Count+6,registry.All.Count);
        Assert.AreEqual(94,GeneratedRibbonCommands.All.Count);Assert.AreEqual(13,GeneratedRibbonCommands.All.Where(r=>r.CommandId.StartsWith("method.")).Select(r=>r.Category).Distinct().Count());
        var editors=registry.All.Where(c=>c.Capability==OfficeCommandCapability.MethodEditor).Select(c=>c.AnalysisId).Order().ToArray();
        CollectionAssert.AreEqual(new[]{AnalysisIds.OneWayAnova,AnalysisIds.KruskalWallis,AnalysisIds.DescriptiveStatistics,AnalysisIds.UnpairedTTest,AnalysisIds.MannWhitney,AnalysisIds.NormalityTests,AnalysisIds.UnivariateOutliers,AnalysisIds.HomogeneityOfVariance,AnalysisIds.Symmetry,AnalysisIds.PairedTTest,AnalysisIds.SpearmanRankCorrelation,AnalysisIds.WilcoxonSignedRank,AnalysisIds.RepeatedMeasuresAnova,AnalysisIds.Friedman,
            AnalysisIds.KendallRankCorrelation,AnalysisIds.TheilSenSimpleRegression,AnalysisIds.CochranQ,AnalysisIds.SkillingsMack, AnalysisIds.LinearModel, AnalysisIds.PoissonLog, AnalysisIds.GaussianIdentity, AnalysisIds.NegativeBinomial2, AnalysisIds.BinomialGlm, AnalysisIds.GammaGlm, AnalysisIds.ZeroInflatedPoisson, AnalysisIds.KaplanMeier, AnalysisIds.SurvivalLogRank, AnalysisIds.CoxPh, AnalysisIds.Mmrm, AnalysisIds.Lmm, AnalysisIds.Gee, AnalysisIds.MultinomialLogit, AnalysisIds.OrdinalLogit,
            AnalysisIds.AalenJohansen,AnalysisIds.FineGray,AnalysisIds.TwoByTwoTable,AnalysisIds.Proportions,AnalysisIds.RxCTable,AnalysisIds.MantelHaenszel,
            AnalysisIds.PassingBablok,AnalysisIds.Icc,AnalysisIds.Deming,AnalysisIds.BlandAltman,AnalysisIds.Kappa,AnalysisIds.LinConcordance,
            AnalysisIds.SampleSizePairedTTest,AnalysisIds.SampleSizeUnpairedTTest,
            AnalysisIds.SampleSizeSingleProportion,AnalysisIds.SampleSizeIndependentProportions, AnalysisIds.SampleSizeLogRank, AnalysisIds.SampleSizeCox, AnalysisIds.SampleSizeIcc, AnalysisIds.SampleSizeBlandAltman, AnalysisIds.Histogram, AnalysisIds.CategoricalHistogram, AnalysisIds.BoxAndWhiskers, AnalysisIds.ViolinPlot, AnalysisIds.JitterPlot, AnalysisIds.ScatterPlotMatrix, AnalysisIds.XYZ3DScatterplot, AnalysisIds.DumbbellPlot, AnalysisIds.LadderPlot, AnalysisIds.BulletChart, AnalysisIds.ConvexHull, AnalysisIds.KiteChart, AnalysisIds.CumulativeDistributionPlot, AnalysisIds.PolarPlot, AnalysisIds.SankeyPlot, AnalysisIds.RocCurve, AnalysisIds.NormalPlot, AnalysisIds.Pca, AnalysisIds.Hotelling,
            AnalysisIds.CorrespondenceAnalysis, AnalysisIds.MultipleCorrespondenceAnalysis, AnalysisIds.KMeans, AnalysisIds.HierarchicalClustering,
            AnalysisIds.FactorAnalysis, AnalysisIds.DiscriminantAnalysis, AnalysisIds.Ancova, AnalysisIds.Manova, AnalysisIds.PkNca, AnalysisIds.ControlCharts, AnalysisIds.MultivariateControlCharts, AnalysisIds.PropensityScoreMatching}.Order().ToArray(),editors);
        foreach(var m in GeneratedMethodMetadata.All){Assert.IsTrue(registry.TryGet("method."+m.Key,out var command));Assert.IsTrue(command!.Sources.Count>0);}
        var native = GeneratedRibbonCommands.All.Where(source => source.WindowsId.Length > 0).ToArray();
        Assert.AreEqual(90, native.Length);
        Assert.AreEqual(native.Length, native.Select(source => source.WindowsId).Distinct(StringComparer.Ordinal).Count());
        CollectionAssert.AreEquivalent(new[] { "method.GaussianIdentityGLM", "method.NegativeBinomial2GLM", "method.BinomialGLM", "method.GammaGLM" },
            GeneratedRibbonCommands.All.Where(source => source.WindowsId.Length == 0).Select(source => source.CommandId).ToArray());
    }
    [DataTestMethod]
    [DataRow("export")] [DataRow("method.LinearRegression")] [DataRow("https://evil.example/")] [DataRow("OPTIONS")]
    public async Task UnsupportedForgedAndUnavailableCommandsCannotNavigate(string id)
    {
        await using var services=AnalysisComponentTests.Services().BuildServiceProvider();var commands=services.GetRequiredService<OfficeCommandCoordinator>();commands.Runtime=new(true,true,true,true);
        var calls=0;using var owner=commands.Participate(()=>true,c=>{calls++;return Task.FromResult(true);});
        Assert.AreNotEqual("command.navigated",await commands.DispatchAsync(id,true));Assert.AreEqual(0,calls);
    }
    [TestMethod]
    public async Task BusyRapidDisposedAndUnsupportedHostRejectionsNeverReplay()
    {
        await using var services=AnalysisComponentTests.Services().BuildServiceProvider();var commands=services.GetRequiredService<OfficeCommandCoordinator>();
        var ready=false;var calls=0;var release=new TaskCompletionSource<bool>();
        using var owner=commands.Participate(()=>ready,c=>{calls++;return release.Task;});
        Assert.AreEqual("command.busy",await commands.DispatchAsync("options"));ready=true;
        Assert.AreEqual("command.host-unsupported",await commands.DispatchAsync("options",true));
        var first=commands.DispatchAsync("options");Assert.AreEqual("command.busy",await commands.DispatchAsync("about"));release.SetResult(true);Assert.AreEqual("command.navigated",await first);Assert.AreEqual(1,calls);
        commands.Dispose();Assert.AreEqual("command.disposed",await commands.DispatchAsync("about"));
    }
    [TestMethod]
    public async Task RealAppCallbacksSelectEditorsUtilitiesAboutAndRetainSameMethodDraft()
    {
        var bridge=new Bridge();var browser=new Browser();var workbook=new AnalysisPilotTests.Workbook(AnalysisPilotTests.Range(AnalysisPilotTests.Fixture("anova-base").RootElement));
        await using var services=AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge).AddSingleton<IOfficeWorkspaceBrowser>(browser)
            .AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready()).AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(new AnalysisPilotTests.Host()).BuildServiceProvider();
        await using var ui=new AnalysisComponentTests.EventRenderer(services);await ui.Mount<App>();
        async Task<string> Dispatch(string id){var result="";await ui.Dispatcher.InvokeAsync(async()=>result=await bridge.Dispatch!(id));return result;}
        Assert.AreEqual("command.navigated",await Dispatch("method.OneWayANOVA"));Assert.AreEqual(AnalysisIds.OneWayAnova,ui.Attribute("id","analysis-method","value"));
        await ui.Event("id","analysis-alpha","oninput",new ChangeEventArgs{Value="0.125"});await Dispatch("method.OneWayANOVA");Assert.AreEqual("0.125",ui.Attribute("id","analysis-alpha","value"));
        await Dispatch("options");Assert.AreEqual("true",ui.Attribute("id","options-tab","aria-selected"));
        await Dispatch("diagnostics");Assert.AreEqual("true",ui.Attribute("id","diagnostics-tab","aria-selected"));
        await Dispatch("about");Assert.IsTrue(ui.Has("role","dialog"));await ui.Event("id","about-close","onclick",new MouseEventArgs());Assert.IsFalse(ui.Has("role","dialog"));
        await Dispatch("help");Assert.AreEqual(services.GetRequiredService<OfficeHelp>().Home.Url,browser.Url);
        await Dispatch("method.KruskalWallisTest");Assert.AreEqual(AnalysisIds.KruskalWallis,ui.Attribute("id","analysis-method","value"));Assert.AreEqual(0,workbook.Reads);Assert.AreEqual(0,workbook.Writes);
        await ui.ClickText("Retry initialization");Assert.AreEqual(AnalysisIds.KruskalWallis,ui.Attribute("id","analysis-method","value"));
        Assert.IsTrue(services.GetRequiredService<OfficePreferenceSession>().ForceEnglish);
    }
    [TestMethod]
    public async Task RenderedNormalityCommandShowsNativeDefaultsAndRunsThroughThePilot()
    {
        var bridge = new Bridge();
        var workbook = new AnalysisPilotTests.Workbook(OfficeNumericInputTests.DirtyRange());
        await using var services = AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge)
            .AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready())
            .AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(new AnalysisPilotTests.Host()).BuildServiceProvider();
        await using var ui = new AnalysisComponentTests.EventRenderer(services);
        await ui.Mount<App>();
        string? command = null;
        await ui.Dispatcher.InvokeAsync(async () => command = await bridge.Dispatch!("method.NormalityTests"));
        Assert.AreEqual("command.navigated", command);
        Assert.AreEqual(AnalysisIds.NormalityTests, ui.Attribute("id", "analysis-method", "value"));
        Assert.IsTrue(ui.Labelled("normality-mean"));
        Assert.IsTrue(ui.Labelled("normality-ks-mode"));
        Assert.AreEqual(true, ui.Attribute("id", "normality-ks-mode", "disabled"));
        await ui.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Hárok 1'!A8:C13" });
        await ui.ClickText("Run analysis");
        Assert.IsTrue(ui.Has("id", "output-start"), $"Normality run did not prepare writable table output. Workbook reads: {workbook.Reads}");
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow("en-US", "Paired t-test", "First measurement (A) range", "Second measurement (B) range")]
    [DataRow("sk-SK", "Párový t-test", "Rozsah prvého merania (A)", "Rozsah druhého merania (B)")]
    public async Task RenderedPairedCommandUsesOrderedReferenceControlsAndConsentedTables(
        string locale, string heading, string first, string second)
    {
        var bridge = new Bridge();
        var sources = PairedTTestWorkflowTests.WorkedPair();
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        var host = PairedTTestWorkflowTests.HostFor(sources);
        host.Occupancy = OutputOccupancy.Occupied;
        var storage = new Storage { Saved = PreferenceSnapshot.Defaults().ToData(), SavedForceEnglish = false };
        await using var services = AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge)
            .AddSingleton<IOfficeWorkspaceBrowser>(new Browser(locale)).AddSingleton<IOfficePreferenceStorage>(storage)
            .AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready())
            .AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).BuildServiceProvider();
        await using var ui = new AnalysisComponentTests.EventRenderer(services);
        await ui.Mount<App>();
        await ui.InitializationSettled();
        string? command = null;
        await ui.Dispatcher.InvokeAsync(async () => command = await bridge.Dispatch!("method.PairedSingleSampleTTests"));
        Assert.AreEqual("command.navigated", command);
        Assert.AreEqual(AnalysisIds.PairedTTest, ui.Attribute("id", "analysis-method", "value"));
        Assert.AreEqual(heading, ui.Attribute("id", "selected-analysis-title", "text"));
        Assert.AreEqual(first, ui.Attribute("for", "paired-first-reference", "text"));
        Assert.AreEqual(second, ui.Attribute("for", "paired-second-reference", "text"));
        Assert.IsFalse(ui.Has("id", "group-arrangement"));
        Assert.IsFalse(ui.Has("id", "analysis-alpha"));
        Assert.AreEqual(true, ui.Attribute("id", "paired-descriptive", "checked"));
        Assert.AreNotEqual(true, ui.Attribute("id", "paired-difference-box", "checked"));
        StringAssert.Contains(services.GetRequiredService<OfficeHelp>().Method(AnalysisIds.PairedTTest).Url, "route=PairedSingleSampleTTests");
        Assert.AreEqual(0, host.PairedReads);
        await ui.Event("id", "paired-first-reference", "oninput", new ChangeEventArgs { Value = "Input!A20:A26" });
        await ui.Event("id", "paired-second-reference", "oninput", new ChangeEventArgs { Value = "Input!K20:K26" });
        await ui.ClickText("Validate input (optional)");
        Assert.IsFalse(ui.Has("id", "output-start"));
        await ui.Change("paired-difference-box", true);
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["RunAnalysis"]);
        Assert.IsTrue(ui.Has("id", "output-start"));
        Assert.IsTrue(ui.Has("class", "plot-data"));
        await ui.Event("id", "output-start", "oninput", new ChangeEventArgs { Value = "Input!M2" });
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["InspectBlockedOutput"]);
        Assert.AreEqual(0, workbook.Writes);
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["DeclineOverwrite"]);
        Assert.AreEqual(false, workbook.Consent!.Approved);
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["WriteResults"]);
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["ApproveOverwrite"]);
        Assert.AreEqual(true, workbook.Consent!.Approved);
        Assert.AreEqual(2, workbook.Writes);
        Assert.AreEqual(2, host.PairedReads);
        Assert.AreEqual(0, workbook.Reads);
        var p = workbook.Plan!.Tables[0].Cells.Single(cell => cell.IsPValue);
        Assert.AreEqual(.2673671682073266, p.Value.NumberValue!.Value, 2e-12);
    }

    [DataTestMethod]
    [DataRow("en-US", "Spearman Rank Correlation", "Measurement X", "Measurement Y", "0.10")]
    [DataRow("sk-SK", "Spearmanova poradová korelácia", "Meranie X", "Meranie Y", "0,10")]
    public async Task RenderedSpearmanCommandUsesOrderedRangesAlphaAndConsentedTables(
        string locale, string heading, string first, string second, string alpha)
    {
        var bridge = new Bridge();
        var sources = PairedTTestWorkflowTests.WorkedPair();
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        var host = PairedTTestWorkflowTests.HostFor(sources);
        host.Occupancy = OutputOccupancy.Occupied;
        var storage = new Storage { Saved = PreferenceSnapshot.Defaults().ToData(), SavedForceEnglish = false };
        await using var services = AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge)
            .AddSingleton<IOfficeWorkspaceBrowser>(new Browser(locale)).AddSingleton<IOfficePreferenceStorage>(storage)
            .AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready())
            .AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).BuildServiceProvider();
        await using var ui = new AnalysisComponentTests.EventRenderer(services);
        await ui.Mount<App>();
        await ui.InitializationSettled();
        string? command = null;
        await ui.Dispatcher.InvokeAsync(async () => command = await bridge.Dispatch!("method.SpearmanRankCorrelation"));
        Assert.AreEqual("command.navigated", command);
        Assert.AreEqual(AnalysisIds.SpearmanRankCorrelation, ui.Attribute("id", "analysis-method", "value"));
        Assert.AreEqual(heading, ui.Attribute("id", "selected-analysis-title", "text"));
        Assert.AreEqual(first, ui.Attribute("for", "paired-first-reference", "text"));
        Assert.AreEqual(second, ui.Attribute("for", "paired-second-reference", "text"));
        Assert.IsFalse(ui.Has("id", "group-arrangement"));
        Assert.IsFalse(ui.Has("id", "paired-difference-box"));
        Assert.AreEqual(true, ui.Attribute("id", "spearman-descriptives", "checked"));
        StringAssert.Contains(services.GetRequiredService<OfficeHelp>().Method(AnalysisIds.SpearmanRankCorrelation).Url, "route=SpearmanRankCorrelation");
        await ui.Change("analysis-alpha", alpha);
        await ui.Event("id", "paired-first-reference", "oninput", new ChangeEventArgs { Value = "Input!A20:A26" });
        await ui.Event("id", "paired-second-reference", "oninput", new ChangeEventArgs { Value = "Input!K20:K26" });
        await ui.ClickText("Validate input (optional)");
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["RunAnalysis"]);
        Assert.IsFalse(ui.Has("class", "plot-data"));
        await ui.Event("id", "output-start", "oninput", new ChangeEventArgs { Value = "Input!M2" });
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["InspectBlockedOutput"]);
        Assert.AreEqual(0, workbook.Writes);
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["ApproveOverwrite"]);
        Assert.AreEqual(true, workbook.Consent!.Approved);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(2, workbook.Plan!.Tables.Count);
        var exact = workbook.Plan.Tables[0].Cells.Single(cell => cell.IsPValue && cell.Row == 7);
        Assert.AreEqual(2d / 24, exact.Value.NumberValue!.Value, 2e-13);
    }

    [DataTestMethod]
    [DataRow("en-US", "Univariate Outliers", "Outlier test")]
    [DataRow("sk-SK", "Jednorozmerné odľahlé hodnoty", "Test odľahlých hodnôt")]
    public async Task RenderedOutlierCommandNavigatesValidatesAndWritesOnlyAfterConsent(
        string locale, string heading, string methodLabel)
    {
        var bridge = new Bridge();
        var browser = new Browser(locale);
        var storage = new Storage { Saved = PreferenceSnapshot.Defaults().ToData(), SavedForceEnglish = false };
        var workbook = new AnalysisPilotTests.Workbook(UnivariateOutliersWorkflowTests.WideInput());
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var services = AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge)
            .AddSingleton<IOfficeWorkspaceBrowser>(browser).AddSingleton<IOfficePreferenceStorage>(storage)
            .AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready())
            .AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).BuildServiceProvider();
        await using var ui = new AnalysisComponentTests.EventRenderer(services);
        await ui.Mount<App>();
        string? command = null;
        await ui.Dispatcher.InvokeAsync(async () => command = await bridge.Dispatch!("method.UnivariateOutliers"));
        Assert.AreEqual("command.navigated", command);
        Assert.AreEqual(AnalysisIds.UnivariateOutliers, ui.Attribute("id", "analysis-method", "value"));
        Assert.AreEqual(heading, ui.Attribute("id", "selected-analysis-title", "text"));
        Assert.AreEqual(methodLabel, ui.Attribute("for", "outlier-method", "text"));
        Assert.AreEqual("Grubbs", ui.Attribute("id", "outlier-method", "value"));
        Assert.AreEqual(true, ui.Attribute("id", "outlier-descriptives", "checked"));
        Assert.AreEqual(true, ui.Attribute("id", "outlier-box", "checked"));
        Assert.AreEqual(0, workbook.Reads);
        var help = services.GetRequiredService<OfficeHelp>();
        Assert.AreEqual(help.Method(AnalysisIds.UnivariateOutliers).Url, ui.Attribute("id", "method-help", "href"));
        StringAssert.Contains(help.Method(AnalysisIds.UnivariateOutliers).Url, "route=UnivariateOutliers");
        StringAssert.Contains(GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.UnivariateOutliers).HelpUrl, "univariate-outliers");

        await ui.Event("id", "analysis-alpha", "onchange", new ChangeEventArgs { Value = "invalid" });
        await ui.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "Input!A8:C15" });
        await ui.ClickText("Validate input (optional)");
        Assert.AreEqual(0, workbook.Reads);
        await ui.Event("id", "outlier-method", "onchange", new ChangeEventArgs { Value = "None" });
        Assert.AreEqual(true, ui.Attribute("id", "analysis-alpha", "disabled"));
        await ui.ClickText("Reset form");
        Assert.AreEqual("Grubbs", ui.Attribute("id", "outlier-method", "value"));
        Assert.AreNotEqual(true, ui.Attribute("id", "analysis-alpha", "disabled"));

        await ui.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "Input!A8:C15" });
        await ui.ClickText("Validate input (optional)");
        Assert.IsFalse(ui.Has("id", "output-start"));
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["RunAnalysis"]);
        Assert.IsTrue(ui.Has("id", "output-start"));
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["InspectBlockedOutput"]);
        Assert.AreEqual(0, workbook.Writes);
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["DeclineOverwrite"]);
        Assert.IsFalse(workbook.Consent!.Approved);
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["InspectBlockedOutput"]);
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["ApproveOverwrite"]);
        Assert.IsTrue(workbook.Consent!.Approved);
        Assert.AreEqual(2, workbook.Writes);
        Assert.IsTrue(workbook.Plan!.Tables.SelectMany(table => table.Cells).Any(cell => cell.Value.TextValue == "Confirmed outlier"));
    }

    [TestMethod]
    public async Task RenderedOutlierCommandSelectsRosnerAndWritesBothMaskedObservations()
    {
        var bridge = new Bridge();
        var workbook = new AnalysisPilotTests.Workbook(UnivariateOutliersWorkflowTests.RosnerWideInput());
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var services = AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge)
            .AddSingleton<IOfficeWorkspaceBrowser>(new Browser())
            .AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready())
            .AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).BuildServiceProvider();
        await using var ui = new AnalysisComponentTests.EventRenderer(services);
        await ui.Mount<App>();
        await ui.Dispatcher.InvokeAsync(async () => await bridge.Dispatch!("method.UnivariateOutliers"));
        Assert.AreEqual("Grubbs", ui.Attribute("id", "outlier-method", "value"));
        Assert.AreEqual("Rosner generalized ESD (up to 10 outliers)", ui.Options("outlier-method").Single(option => option.Value == "Rosner").Label);
        await ui.Event("id", "outlier-method", "onchange", new ChangeEventArgs { Value = "Rosner" });
        Assert.AreEqual("Rosner", ui.Attribute("id", "outlier-method", "value"));
        await ui.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "Input!A8:B39" });
        await ui.Event("id", "analysis-alpha", "onchange", new ChangeEventArgs { Value = "0.0009" });
        await ui.ClickText("Validate input (optional)");
        Assert.AreEqual(0, workbook.Reads);
        await ui.Event("id", "analysis-alpha", "onchange", new ChangeEventArgs { Value = "0.05" });
        await ui.ClickText("Validate input (optional)");
        Assert.IsFalse(ui.Has("id", "output-start"));
        await ui.ClickText("Run analysis");
        Assert.IsTrue(ui.Has("id", "output-start"));
        await ui.ClickText("Inspect output destination");
        Assert.AreEqual(0, workbook.Writes);
        await ui.ClickText("Yes, overwrite inspected output");
        Assert.AreEqual(1, workbook.Writes);
        Assert.IsTrue(workbook.Consent!.Approved);
        var cells = workbook.Plan!.Tables.SelectMany(table => table.Cells).Select(cell => cell.Value.TextValue).ToArray();
        Assert.AreEqual(2, cells.Count(value => value == "Confirmed outlier"));
        CollectionAssert.IsSubsetOf(new[] { "A9", "A11" }, cells);
    }

    [DataTestMethod]
    [DataRow("HomogeneityOfVariance", AnalysisIds.HomogeneityOfVariance, "en-US", "Homogeneity of Variance")]
    [DataRow("HomogeneityOfVariance", AnalysisIds.HomogeneityOfVariance, "sk-SK", "Homogenita rozptylov")]
    [DataRow("Symmetry", AnalysisIds.Symmetry, "en-US", "Symmetry")]
    [DataRow("Symmetry", AnalysisIds.Symmetry, "sk-SK", "Symetria")]
    public async Task RenderedAssumptionRibbonOpensTheLocalEditorAndWritesItsInspectedTables(
        string key, string id, string locale, string heading)
    {
        var bridge = new Bridge();
        var browser = new Browser(locale);
        var storage = new Storage { Saved = Snapshot(.01).ToData(), SavedForceEnglish = false };
        var workbook = new AnalysisPilotTests.Workbook(VarianceSymmetryWorkflowTests.Wide());
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var services = AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge)
            .AddSingleton<IOfficeWorkspaceBrowser>(browser).AddSingleton<IOfficePreferenceStorage>(storage)
            .AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready())
            .AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).BuildServiceProvider();
        await using var ui = new AnalysisComponentTests.EventRenderer(services);
        await ui.Mount<App>();
        string? command = null;
        await ui.Dispatcher.InvokeAsync(async () => command = await bridge.Dispatch!("method." + key));
        Assert.AreEqual("command.navigated", command);
        Assert.AreEqual(id, ui.Attribute("id", "analysis-method", "value"));
        Assert.AreEqual(heading, ui.Attribute("id", "selected-analysis-title", "text"));
        StringAssert.Contains((string)ui.Attribute("id", "method-help", "href")!, $"route={key}");
        Assert.AreEqual(0, workbook.Reads);
        Assert.IsFalse(ui.Has("id", "analysis-alpha"));
        if (id == AnalysisIds.HomogeneityOfVariance)
        {
            foreach (var flag in new[] { "fligner", "levene", "squared-ranks", "bartlett", "descriptive", "box" })
                Assert.AreEqual(true, ui.Attribute("id", "homogeneity-" + flag, "checked"));
            Assert.AreNotEqual(true, ui.Attribute("id", "homogeneity-cochran", "checked"));
            await ui.Event("id", "homogeneity-cochran", "onchange", new ChangeEventArgs { Value = true });
            StringAssert.Contains((string)ui.Attribute("id", "homogeneity-cochran-alpha", "text")!, locale == "sk-SK" ? "0,01" : "0.01");
        }
        else
        {
            Assert.AreEqual("MiaoGelGastwirth", ui.Attribute("id", "symmetry-method", "value"));
            Assert.AreEqual(true, ui.Attribute("id", "symmetry-descriptive", "checked"));
            Assert.AreEqual(true, ui.Attribute("id", "symmetry-plot", "checked"));
            await ui.Event("id", "symmetry-method", "onchange", new ChangeEventArgs { Value = "CabilioMasaro" });
            Assert.AreEqual("CabilioMasaro", ui.Attribute("id", "symmetry-method", "value"));
        }
        await ui.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "Input!A8:C15" });
        await ui.ClickText("Validate input (optional)");
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsFalse(ui.Has("id", "output-start"));
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["RunAnalysis"]);
        Assert.IsTrue(ui.Has("id", "output-start"));
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["InspectBlockedOutput"]);
        Assert.AreEqual(0, workbook.Writes);
        await ui.ClickText(services.GetRequiredService<OfficeStrings>()["ApproveOverwrite"]);
        Assert.AreEqual(1, workbook.Writes);
        Assert.IsTrue(workbook.Consent!.Approved);
        var cells = workbook.Plan!.Tables[0].Cells;
        Assert.AreEqual(id == AnalysisIds.HomogeneityOfVariance ? 4 : 3, cells.Count(cell => cell.IsPValue));
        if (id == AnalysisIds.Symmetry)
            Assert.IsTrue(cells.Any(cell => cell.Value.TextValue == "Cabilio-Masaro"));
    }

    [DataTestMethod]
    [DataRow("OneWayRepeatedMeasuresANOVA", AnalysisIds.RepeatedMeasuresAnova)]
    [DataRow("FriedmanTest", AnalysisIds.Friedman)]
    public async Task RenderedBlockedCommandUsesItsOwnEditorAndExplicitValidationInspectionAndWrite(string key, string id)
    {
        var bridge = new Bridge();
        var workbook = new AnalysisPilotTests.Workbook(BlockedSubjectWorkflowTests.Wide());
        var host = new AnalysisPilotTests.Host();
        await using var services = AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge)
            .AddSingleton<IOfficePreferenceStorage>(new Storage { Saved = Snapshot(.1).ToData() })
            .AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready())
            .AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).BuildServiceProvider();
        await using var ui = new AnalysisComponentTests.EventRenderer(services);
        await ui.Mount<App>();
        string? command = null;
        await ui.Dispatcher.InvokeAsync(async () => command = await bridge.Dispatch!("method." + key));
        Assert.AreEqual("command.navigated", command);
        Assert.AreEqual(id, ui.Attribute("id", "analysis-method", "value"));
        StringAssert.Contains((string)ui.Attribute("id", "method-help", "href")!, $"route={key}");
        Assert.IsFalse(ui.Has("id", "group-arrangement"));
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual("0.1", ui.Attribute("id", "analysis-alpha", "value"));
        await ui.Event("id", "analysis-alpha", "onchange", new ChangeEventArgs { Value = "0.02" });
        Assert.AreEqual("0.02", ui.Attribute("id", "analysis-alpha", "value"));
        string[] enabled = id == AnalysisIds.RepeatedMeasuresAnova
            ? new[] { "rm-mauchly", "rm-greenhouse-geisser", "rm-huynh-feldt", "rm-tukey", "rm-descriptives", "rm-box" }
            : ["friedman-descriptives", "friedman-box"];
        foreach (var flag in enabled)
        {
            Assert.AreEqual(true, ui.Attribute("id", flag, "checked"), flag);
            await ui.Event("id", flag, "onchange", new ChangeEventArgs { Value = false });
            Assert.AreNotEqual(true, ui.Attribute("id", flag, "checked"), flag);
        }
        if (id == AnalysisIds.Friedman)
            foreach (var flag in new[] { "friedman-nemenyi", "friedman-critical-difference", "friedman-mean-rank" })
            {
                Assert.AreNotEqual(true, ui.Attribute("id", flag, "checked"), flag);
                await ui.Event("id", flag, "onchange", new ChangeEventArgs { Value = true });
                Assert.AreEqual(true, ui.Attribute("id", flag, "checked"), flag);
            }
        await ui.ClickText("Reset form");
        Assert.AreEqual("0.1", ui.Attribute("id", "analysis-alpha", "value"));
        foreach (var flag in enabled) Assert.AreEqual(true, ui.Attribute("id", flag, "checked"), flag);
        await ui.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Hárok 1'!B3:D11" });
        await ui.ClickText("Run analysis");
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual(0, host.Inspections);
        await ui.ClickText("Write results");
        Assert.IsTrue(ui.Has("id", "write-empty-heading"));
        Assert.AreEqual(0, workbook.Writes);
        await ui.ClickText("Write inspected results");
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, host.Plots.Count);
    }

    [TestMethod]
    public void ManifestResourcesCompactCommandsAndLedgerAreExact()
    {
        var root=new DirectoryInfo(AppContext.BaseDirectory);while(root is not null&&!File.Exists(Path.Combine(root.FullName,"BESHStatNG.sln")))root=root.Parent;
        var xml=XDocument.Load(Path.Combine(root!.FullName,"BESHStat.OfficeAddin/manifest-dev.xml"));XNamespace ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides",bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0",xsi="http://www.w3.org/2001/XMLSchema-instance";
        var controls=xml.Descendants().Where(e=>e.Name.LocalName is "Control" or "Item").ToArray();Assert.AreEqual(controls.Length,controls.Select(c=>(string?)c.Attribute("id")).Distinct().Count());
        Assert.AreEqual("BESHStatNG Office workspace",(string?)xml.Descendants().Single(e=>e.Name.LocalName=="DisplayName").Attribute("DefaultValue"));
        CollectionAssert.AreEqual(new[] { "Besh.Open", "Besh.btm3_6Ancova", "Besh.btn00_1About", "Besh.btn00_2Help", "Besh.btn00_3Settings", "Besh.btn00_4logShow" },
            controls.Select(c=>(string?)c.Attribute("id")).ToArray());
        Assert.AreEqual(1,xml.Descendants(ov+"Group").Count());
        Assert.IsTrue(controls.All(c=>(string?)c.Attribute(xsi+"type")=="Button"));
        Assert.AreEqual(1,xml.Descendants(ov+"Runtime").Count());Assert.AreEqual("long",(string?)xml.Descendants(ov+"Runtime").Single().Attribute("lifetime"));Assert.IsFalse(xml.Descendants(ov+"TaskpaneID").Any());
        Assert.IsFalse(xml.Descendants(ov+"Enabled").Any());
        Assert.AreEqual("ShowTaskpane",(string?)controls[0].Element(ov+"Action")?.Attribute(xsi+"type"));
        CollectionAssert.AreEqual(new[] { "BeshAncova", "BeshAbout", "BeshHelp", "BeshSettings", "BeshLog" },
            controls.Skip(1).Select(c=>c.Descendants(ov+"FunctionName").Single().Value).ToArray());
        var resources=xml.Descendants().Where(e=>e.Parent?.Name.LocalName is "Images" or "Urls" or "ShortStrings" or "LongStrings").Select(e=>(string?)e.Attribute("id")).ToHashSet();
        foreach(var attr in xml.Descendants().Attributes("resid")){Assert.IsTrue(resources.Contains(attr.Value),attr.Value);Assert.IsTrue(attr.Value.Length<=32);}
        foreach(var str in xml.Descendants(bt+"String"))
        {
            var limit = str.Parent!.Name.LocalName=="ShortStrings" ? 125 : 250;
            Assert.IsTrue(((string?)str.Attribute("DefaultValue"))!.Length <= limit);
            var localized = str.Elements(bt+"Override").Single();
            Assert.AreEqual("sk-SK",(string?)localized.Attribute("Locale"));
            Assert.IsTrue(((string?)localized.Attribute("Value"))!.Length <= limit);
        }
        using var ledger=JsonDocument.Parse(File.ReadAllText(Path.Combine(root.FullName,"docs/architecture/batch-04-07-ribbon-parity.json")));
        var occurrences=ledger.RootElement.GetProperty("occurrences").EnumerateArray().ToArray();
        Assert.AreEqual(89,occurrences.Count(row=>row.GetProperty("windowsId").GetString()!.Length>0));
        CollectionAssert.AreEquivalent(new[] { AnalysisIds.GaussianIdentity, AnalysisIds.NegativeBinomial2, AnalysisIds.BinomialGlm, AnalysisIds.GammaGlm },
            occurrences.Where(row => row.GetProperty("windowsId").GetString() == "")
                .Select(row => row.GetProperty("analysisId").GetString()).ToArray());
        Assert.AreEqual(0,ledger.RootElement.GetProperty("omissions").GetArrayLength());
    }

    [TestMethod]
    public async Task CommandsRetireMethodConsentRejectSubmittedWritesAndKeepUncertaintyAcrossMethodSwitch()
    {
        using var fixture=AnalysisPilotTests.Fixture("anova-base");var workbook=new AnalysisPilotTests.Workbook(AnalysisPilotTests.Range(fixture.RootElement));
        var host=new AnalysisPilotTests.Host{Occupancy=OutputOccupancy.Occupied};var bridge=new Bridge();
        await using var services=AnalysisComponentTests.Services().AddSingleton<IOfficeCommandBridge>(bridge).AddSingleton<IOfficeWorkspaceBrowser>(new Browser())
            .AddSingleton<BESHStat.OfficeAddin.Infrastructure.IOfficeHostReadiness>(new Ready()).AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host).BuildServiceProvider();
        await using var ui=new AnalysisComponentTests.EventRenderer(services);await ui.Mount<App>();
        async Task<string> Dispatch(string id){var code="";await ui.Dispatcher.InvokeAsync(async()=>code=await bridge.Dispatch!(id));return code;}
        await Dispatch("method.OneWayANOVA");await ui.Event("id","input-reference","oninput",new ChangeEventArgs{Value="'Input'!A1:C4"});
        await ui.ClickText("Run analysis");await ui.ClickText("Write results");Assert.IsTrue(ui.Has("text","Yes, overwrite inspected output"));
        await ui.Event("id","export-tab","onclick",new MouseEventArgs());Assert.AreEqual("true",ui.Attribute("id","export-tab","aria-selected"));Assert.IsTrue(ui.Has("text","Yes, overwrite inspected output"));
        await Dispatch("options");Assert.IsTrue(ui.Has("text","Yes, overwrite inspected output"));Assert.AreEqual("'Input'!A1:C4",ui.Attribute("id","input-reference","value"));
        await Dispatch("method.KruskalWallisTest");Assert.IsFalse(ui.Has("text","Yes, overwrite inspected output"));Assert.AreEqual(0,workbook.Writes);
        host.Occupancy=OutputOccupancy.Empty;await ui.Event("id","input-reference","oninput",new ChangeEventArgs{Value="'Input'!A1:C4"});await ui.ClickText("Run analysis");
        workbook.PendingWrite=new();var writing=ui.ClickText("Write results");await ui.Dispatcher.InvokeAsync(()=>Task.CompletedTask);
        Assert.AreEqual("command.busy",await Dispatch("method.OneWayANOVA"));Assert.AreEqual(AnalysisIds.KruskalWallis,ui.Attribute("id","analysis-method","value"));
        workbook.PendingWrite.SetResult(new WriteResult(OutputWriteState.PartiallyWritten,WriteCodes.MutationUncertain,"Unverified",workbook.Intent!,true));await writing;
        Assert.AreEqual("command.navigated",await Dispatch("method.OneWayANOVA"));
        Assert.AreEqual(true,ui.Attribute("text","Run analysis","disabled"));Assert.IsTrue(host.RequiresRecovery);Assert.AreEqual(1,workbook.Writes);
        var log=services.GetRequiredService<OfficeDiagnosticLog>().Export();Assert.IsFalse(log.Contains("Input"));Assert.IsFalse(log.Contains("A1:C4"));
        StringAssert.Contains(log,"diagnostic.command.rejected");Assert.IsFalse(log.Contains("diagnostic.output.completed"));
    }
}
