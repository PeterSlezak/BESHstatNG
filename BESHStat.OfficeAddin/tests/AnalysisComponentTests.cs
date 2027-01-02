// RenderTree APIs are intentionally confined to this dependency-free test renderer.
#pragma warning disable BL0006
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Components.OptionEditors;
using BESHStat.OfficeAddin.Infrastructure;
using BESHStat.OfficeAddin.Services;
using BESHStat.OfficeAddin.Tests.Fixtures;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.RenderTree;
using Microsoft.AspNetCore.Components.Web;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class AnalysisComponentTests
{
    [DataTestMethod]
    [DataRow("en-US", "Validate inputs", "Input validation", "Run analysis", "Multivariate results")]
    [DataRow("sk-SK", "Overiť vstupy", "Overenie vstupov", "Spustiť analýzu", "Výsledky viacrozmernej analýzy")]
    public async Task FactorReviewAndRunRenderSeparateLocalizedHeadings(
        string locale, string validate, string inputHeading, string run, string resultsHeading)
    {
        var source = SpecificationBuilderTests.Source(["Same", "Same"], [1, 7], [2, 4], [4, 8], [6, 9], [9, 12]);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Reference = source.ToReference() };
        var storage = new OfficePreferenceTests.Storage { Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false };
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser(locale))
            .AddSingleton<IOfficePreferenceStorage>(storage)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.InitializationSettled();
        await renderer.Choose(AnalysisIds.FactorAnalysis);
        Assert.AreEqual(validate, renderer.Attribute("id", "validate-multivariate-input", "text"));
        Assert.IsTrue(renderer.Has("id", "method-help"));
        Assert.IsTrue(renderer.Has("text", run));
        await renderer.Event("id", "validate-multivariate-input", "onclick", new MouseEventArgs());
        Assert.AreEqual(inputHeading, renderer.Attribute("id", "multivariate-input-heading", "text"));
        Assert.IsFalse(renderer.Has("text", resultsHeading));
        Assert.IsFalse(renderer.Has("text", services.GetRequiredService<OfficeStrings>()["WriteResults"]));
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
        // For two correlated variables the SMC diagonal is r², so only r² + |r|
        // is positive. Default fixed-two principal axis can review but cannot fit.
        await renderer.ClickText(run);
        var strings = services.GetRequiredService<OfficeStrings>();
        var refusal = strings["FactorIssuePositiveRank"];
        StringAssert.StartsWith(refusal, locale == "sk-SK" ? "Redukovaná matica" : "The reduced matrix");
        Assert.IsTrue(renderer.Has("text", refusal));
        Assert.IsFalse(renderer.Has("text", strings["WriteResults"]));
        Assert.AreEqual(2, workbook.Reads);
        await renderer.Change("factor-extraction", "PrincipalComponents");
        Assert.IsFalse(renderer.Has("id", "multivariate-input-heading"));
        await renderer.ClickText(run);
        Assert.IsTrue(renderer.Has("text", resultsHeading));
        Assert.IsFalse(renderer.Has("id", "multivariate-input-heading"));
        Assert.AreEqual(3, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreNotEqual(true, renderer.Attribute("text", services.GetRequiredService<OfficeStrings>()["WriteResults"], "disabled"));
        await renderer.Choose(AnalysisIds.DiscriminantAnalysis);
        Assert.IsFalse(renderer.Has("id", "multivariate-input-heading"));
        Assert.IsTrue(renderer.Has("id", "validate-multivariate-input"));
        Assert.IsTrue(renderer.Has("text", run));
        await renderer.Choose(AnalysisIds.Pca);
        Assert.IsFalse(renderer.Has("id", "validate-multivariate-input"));
        Assert.IsTrue(renderer.Has("text", run));
    }

    [TestMethod]
    [DataRow("en-US", "Validate inputs", "Input validation", "Run analysis", "Multivariate results",
        "Canonical statistics use the fitted pooled covariance with its effective ridge. Interpret them as regularized diagnostics.")]
    [DataRow("sk-SK", "Overiť vstupy", "Overenie vstupov", "Spustiť analýzu", "Výsledky viacrozmernej analýzy",
        "Kanonické štatistiky vychádzajú zo združenej kovariančnej matice s použitou regularizáciou. Interpretujte ich ako regularizované diagnostické ukazovatele.")]
    public async Task DiscriminantReviewAndRunHaveSeparateBilingualActions(
        string locale, string validate, string inputHeading, string run, string resultsHeading, string ridgeNote)
    {
        var source = DiscriminantOfficeRunTests.Cases(quadratic: false, origin: 1e9);
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Reference = source.ToReference() };
        var storage = new OfficePreferenceTests.Storage { Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false };
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser(locale))
            .AddSingleton<IOfficePreferenceStorage>(storage)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.InitializationSettled();
        await renderer.Choose(AnalysisIds.DiscriminantAnalysis);
        Assert.AreEqual(validate, renderer.Attribute("id", "validate-multivariate-input", "text"));
        Assert.IsTrue(renderer.Has("id", "method-help"));
        Assert.AreNotEqual(true, renderer.Attribute("text", run, "disabled"));
        await renderer.Change("discriminant-label", "3");
        await renderer.Event("id", "validate-multivariate-input", "onclick", new MouseEventArgs());
        Assert.AreEqual(inputHeading, renderer.Attribute("id", "multivariate-input-heading", "text"));
        Assert.IsFalse(renderer.Has("text", resultsHeading));
        Assert.IsFalse(renderer.Has("text", ridgeNote));
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual(1, workbook.Reads);
        await renderer.ClickText(run);
        Assert.IsTrue(renderer.Has("text", resultsHeading));
        Assert.IsTrue(renderer.Has("text", ridgeNote));
        Assert.IsFalse(renderer.Has("id", "multivariate-input-heading"));
        Assert.AreNotEqual(true, renderer.Attribute("text", services.GetRequiredService<OfficeStrings>()["WriteResults"], "disabled"));
        Assert.AreEqual(2, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task ScalarPanelValidatesAndWritesInABlankWorkbookWithoutShowingARangePicker()
    {
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost();
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.Choose(AnalysisIds.SampleSizePairedTTest);
        Assert.IsFalse(renderer.Has("id", "input-reference"));
        Assert.IsFalse(renderer.Has("text", "Select range"));
        foreach (var id in new[] { "sizing-diff", "sizing-sd", "sizing-alpha", "sizing-beta" })
            Assert.IsTrue(renderer.Labelled(id), id);
        Assert.AreNotEqual(true, renderer.Attribute("text", "Calculate sample size", "disabled"));
        await renderer.Event("id", "sizing-diff", "oninput", new ChangeEventArgs { Value = "" });
        await renderer.ClickText("Calculate sample size");
        StringAssert.Contains((string)renderer.Attribute("id", "sizing-validation-issues", "text")!, "Enter a value for this parameter.");
        Assert.AreEqual(0, host.ContextReads);
        await renderer.ClickText("Reset planning parameters");
        await renderer.ClickText("Calculate sample size");
        Assert.IsTrue(renderer.Has("text", "Sample-size planning table"));
        Assert.AreNotEqual(true, renderer.Attribute("text", "Write results", "disabled"));
        Assert.AreEqual(0, host.Placements);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
        await renderer.Change("output-destination", "1");
        await renderer.ClickText("Write results");
        Assert.IsTrue(renderer.Has("id", "write-empty-heading"));
        Assert.AreEqual(0, workbook.Writes);
        await renderer.ClickText("Write inspected results");
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads);
    }

    [TestMethod]
    public async Task SpecificationFixtureIsAccessibleAndLocalEditingDoesNotReadOrWrite()
    {
        var workbook = new AnalysisPilotTests.Workbook(WorksheetDiscoveryTests.AtRowOne(SpecificationBuilderTests.Model()));
        var host = new AnalysisPilotTests.Host();
        host.ConfigureWorksheet(workbook.Range);
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<ModelSpecificationEditor>(BuilderParameters(0));
        await renderer.InitializationSettled();
        foreach (var id in new[] { "spec-worksheet", "spec-family", "spec-header", "spec-missing", "spec-case" }) Assert.IsTrue(renderer.Labelled(id), id);
        Assert.IsFalse(renderer.Has("id", "spec-source"));
        Assert.AreEqual("sheet-1",renderer.Attribute("id","spec-worksheet","value"));
        Assert.IsTrue(renderer.Options("model-response").Any(o=>o.Label=="Response | VarB"));
        await renderer.Change("model-response", "document-1/sheet-1/2");
        await renderer.Change("model-predictors-1", true); await renderer.Change("model-predictors-2", true);
        await renderer.Change("model-factors-2", true);
        Assert.AreNotEqual(true, renderer.Attribute("id", "formula-manual", "checked"));
        await renderer.Change("term-first", "document-1/sheet-1/3"); await renderer.ClickText("Add term");
        await renderer.Change("term-first", "document-1/sheet-1/4"); await renderer.ClickText("Add term");
        Assert.AreEqual(1, workbook.Reads); Assert.AreEqual(0, workbook.Writes); Assert.AreEqual(1, host.Pins);
        await renderer.ClickText("Validate specification / Preview design");
        Assert.AreEqual(2, workbook.Reads); Assert.AreEqual(0, workbook.Writes); Assert.AreEqual(0, host.Inspections);
        Assert.IsTrue(renderer.Has("id", "normalized-rhs"));
        StringAssert.Contains((string)renderer.Attribute("id", "normalized-rhs", "text")!, "factor('Treatment')");
        foreach (var id in new[] { "model-response", "model-intercept", "formula-manual", "factor-reference-2" }) Assert.IsTrue(renderer.Labelled(id), id);
        await renderer.Change("model-response", "document-1/sheet-1/3");
        Assert.AreEqual("true", renderer.Attribute("id", "model-response", "aria-invalid"));
        await renderer.ClickText("Validate specification / Preview design");
        StringAssert.Contains((string)renderer.Attribute("id", "spec-status", "text")!, "spec.invalid");
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    [DataRow("en-US", "Polar plot", "Radius range")]
    [DataRow("sk-SK", "Polárny graf", "Rozsah polomeru")]
    public async Task PolarMenuAndOptionsAreReachableInBothPaneLanguages(string locale, string caption, string radius)
    {
        var storage = new OfficePreferenceTests.Storage { Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false };
        await using var services = Services().AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser(locale))
            .AddSingleton<IOfficePreferenceStorage>(storage).AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel))
            .BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.InitializationSettled();
        await renderer.Change("analysis-group", "Graphics");
        var menu = renderer.Options("analysis-method").Single(o => o.Value == AnalysisIds.PolarPlot);
        Assert.IsFalse(menu.Disabled);
        await renderer.Change("analysis-method", AnalysisIds.PolarPlot);
        Assert.IsTrue(renderer.Has("text", caption));
        Assert.IsTrue(renderer.Has("text", radius));
        foreach (var id in new[] { "polar-radius", "polar-angle", "polar-group", "polar-unit", "polar-zero", "polar-rotation",
            "polar-radial-tick", "polar-angular-tick", "polar-title" }) Assert.IsTrue(renderer.Labelled(id), id);
        Assert.IsTrue(renderer.Has("id", "method-help"));
        Assert.AreEqual("Degrees", renderer.Attribute("id", "polar-unit", "value"));
        Assert.AreEqual("Clockwise", renderer.Attribute("id", "polar-rotation", "value"));
        Assert.AreEqual("East", renderer.Attribute("id", "polar-zero", "value"));
        Assert.AreEqual(true, renderer.Attribute("id", "polar-connect", "checked"));
        await renderer.Change("polar-unit", "Percentage");
        Assert.IsTrue(renderer.Has("id", "polar-percentage-hint"));
        await renderer.Change("polar-angular-tick", "101");
        Assert.AreEqual("true", renderer.Attribute("id", "polar-angular-tick", "aria-invalid"));
        await renderer.Event("id", "polar-reset", "onclick", new MouseEventArgs());
        Assert.AreEqual("Degrees", renderer.Attribute("id", "polar-unit", "value"));
        Assert.IsFalse(renderer.Has("id", "polar-percentage-hint"));
    }

    [TestMethod]
    public async Task ProductionNavigationExposesEveryPublicEditorWithoutTheSpecificationFixture()
    {
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.InitializationSettled();
        var catalog = services.GetRequiredService<IAnalysisNavigationCatalog>();
        Assert.AreEqual(75, catalog.All.Count);
        foreach (var descriptor in catalog.All)
        {
            await renderer.Choose(descriptor.Id);
            Assert.AreEqual(descriptor.OptionsSchemaId, renderer.Attribute("id", "option-schema", "text"));
            Assert.IsFalse(renderer.Has("id", "spec-toggle"));
            Assert.IsFalse(renderer.Has("id", "spec-worksheet"));
        }
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task RepeatedRoleControlsAreWiredAndRetryRediscoversWithoutStaleRoles()
    {
        var workbook = new AnalysisPilotTests.Workbook(WorksheetDiscoveryTests.AtRowOne(SpecificationBuilderTests.Repeated())); var host = new AnalysisPilotTests.Host();
        host.ConfigureWorksheet(workbook.Range);
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<ModelSpecificationEditor>(BuilderParameters(0));
        await renderer.InitializationSettled();
        Assert.IsFalse(renderer.Has("id","spec-source"));
        await renderer.Change("spec-family", "Repeated");
        await renderer.Change("repeat-subject", "document-1/sheet-1/2"); await renderer.Change("repeat-visit", "document-1/sheet-1/3");
        await renderer.Change("repeat-response", "document-1/sheet-1/4"); await renderer.Change("repeat-group", "document-1/sheet-1/5");
        await renderer.Change("repeat-order", true);
        Assert.AreNotEqual(true, renderer.Attribute("id", "repeat-dates", "checked"));
        Assert.AreEqual(true, renderer.Attribute("id", "repeat-order", "checked"));
        foreach (var id in new[] { "repeat-subject", "repeat-visit", "repeat-response", "repeat-group", "repeat-order", "repeat-dates" }) Assert.IsTrue(renderer.Labelled(id), id);
        Assert.AreEqual(1, workbook.Reads);
        await renderer.ClickText("Validate specification / Preview design");
        StringAssert.Contains((string)renderer.Attribute("id", "spec-status", "text")!, "spec.ready");
        await renderer.SetParameters(BuilderParameters(1));
        Assert.AreEqual("-1", renderer.Attribute("id", "repeat-response", "value"));
        Assert.IsFalse(renderer.Has("id", "normalized-rhs"));
        await renderer.Change("repeat-subject","document-1/sheet-1/2");await renderer.Change("repeat-visit","document-1/sheet-1/3");await renderer.Change("repeat-response","document-1/sheet-1/4");await renderer.Change("repeat-group","document-1/sheet-1/5");
        await renderer.ClickText("Validate specification / Preview design");
        Assert.AreEqual(4, workbook.Reads); Assert.AreEqual(0, workbook.Writes);
        await renderer.Change("spec-family", "Mixed");
        Assert.IsTrue(renderer.Labelled("mixed-fixed-4")); Assert.IsTrue(renderer.Labelled("mixed-random-0"));
    }

    private static ParameterView BuilderParameters(int generation) => ParameterView.FromDictionary(
        new Dictionary<string, object?> { [nameof(ModelSpecificationEditor.HostAvailable)] = true,
            [nameof(ModelSpecificationEditor.ReadinessGeneration)] = generation });

    [TestMethod]
    public async Task RealHtmlRenderContainsDescriptorNavigationAndDisabledHonestRun()
    {
        await using var services = Services().BuildServiceProvider();
        await using var renderer = new HtmlRenderer(services, services.GetRequiredService<ILoggerFactory>());
        var html = await renderer.Dispatcher.InvokeAsync(async () =>
            (await renderer.RenderComponentAsync<AnalysisShell>()).ToHtmlString());
        foreach (var category in GeneratedMethodMetadata.All.Select(m => m.Category).Distinct(StringComparer.Ordinal))
        {
            StringAssert.Contains(html, System.Net.WebUtility.HtmlEncode(category));
        }
        StringAssert.Contains(html, "<select id=\"analysis-group\"");
        StringAssert.Contains(html, "<select id=\"analysis-method\"");
        StringAssert.Contains(html, "for=\"analysis-group\"");
        StringAssert.Contains(html, "for=\"analysis-method\"");
        Assert.IsFalse(html.Contains("data-analysis-id"));
        Assert.IsFalse(html.Contains("Run analysis")); // No selected method/input, so no runnable pilot.
        Assert.IsFalse(html.Contains("analysis-alpha"));
    }

    [DataTestMethod]
    [DataRow(HostState.Standalone)] [DataRow(HostState.Failed)] [DataRow(HostState.Excel)]
    public async Task ActualAppEventsSwitchEditorsRetryPreservesAndReopenResetsWithoutWorkbookCalls(HostState status)
    {
        var workbook = new CountingWorkbook();
        var host = new Ready(status);
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook)
            .AddSingleton<IOfficeHostReadiness>(host).BuildServiceProvider();
        await using (var renderer = new EventRenderer(services))
        {
            await renderer.Mount<App>();
            Assert.AreEqual(1, host.Calls);
            await renderer.Choose(AnalysisIds.OneWayAnova);
            Assert.AreEqual(AnalysisIds.OneWayAnova, renderer.Attribute("id", "analysis-method", "value"));
            Assert.AreEqual("0.05", renderer.Attribute("id", "analysis-alpha", "value"));
            foreach (var id in new[] { "anova-welch", "anova-fisher", "anova-bonferroni", "anova-tukey", "anova-games" })
            {
                Assert.IsTrue(renderer.Has("for", id));
                await renderer.Event("id", id, "onchange", new ChangeEventArgs { Value = true });
                Assert.AreEqual(true, renderer.Attribute("id", id, "checked"));
                await renderer.Event("id", id, "onchange", new ChangeEventArgs { Value = false });
                Assert.AreNotEqual(true, renderer.Attribute("id", id, "checked"));
            }
            await renderer.Event("id", "analysis-alpha", "oninput", new ChangeEventArgs { Value = "0" });
            Assert.AreEqual("true", renderer.Attribute("id", "analysis-alpha", "aria-invalid"));
            Assert.AreEqual("0", renderer.Attribute("id", "analysis-alpha", "value"));
            Assert.IsTrue(renderer.Has("id", "alpha-error"));
            await renderer.Event("id", "analysis-alpha", "oninput", new ChangeEventArgs { Value = ".125" });
            Assert.AreEqual("false", renderer.Attribute("id", "analysis-alpha", "aria-invalid"));
            await renderer.ClickText("Retry initialization");
            Assert.AreEqual(2, host.Calls);
            Assert.AreEqual(".125", renderer.Attribute("id", "analysis-alpha", "value"));
            Assert.AreEqual("Parametric", renderer.Attribute("id", "analysis-group", "value"));
            Assert.AreEqual(AnalysisIds.OneWayAnova, renderer.Attribute("id", "analysis-method", "value"));
            await renderer.Event("id", "analysis-alpha", "oninput", new ChangeEventArgs { Value = "NaN" });
            await renderer.ClickText("Retry initialization");
            Assert.AreEqual("NaN", renderer.Attribute("id", "analysis-alpha", "value"));
            Assert.IsTrue(renderer.Has("id", "alpha-error"));
            Assert.AreEqual(0, workbook.Calls);
            await renderer.Choose(AnalysisIds.KruskalWallis);
            Assert.IsFalse(renderer.Has("id", "anova-welch"));
            Assert.AreEqual("Dunn", renderer.Attribute("id", "kw-posthoc-method", "value"));
            Assert.AreEqual("Bonferroni", renderer.Attribute("id", "kw-adjustment", "value"));
            Assert.IsTrue(renderer.Labelled("kw-posthoc-method"));
            Assert.IsTrue(renderer.Labelled("kw-adjustment"));
            Assert.AreEqual("0.05", renderer.Attribute("id", "analysis-alpha", "value"));
            await renderer.Change("kw-posthoc-method", "ConoverIman");
            Assert.AreEqual("Holm", renderer.Attribute("id", "kw-adjustment", "value"));
            await renderer.Change("kw-adjustment", "Bonferroni");
            await renderer.Change("kw-posthoc-method", "Dscf");
            Assert.AreEqual(true, renderer.Attribute("id", "kw-adjustment", "disabled"));
            Assert.AreEqual("Single-step (built in)", renderer.Options("kw-adjustment").Single().Label);
            await renderer.Change("kw-posthoc-method", "None");
            Assert.AreEqual(true, renderer.Attribute("id", "kw-adjustment", "disabled"));
            await renderer.Change("kw-posthoc-method", "ConoverIman");
            Assert.AreEqual("Bonferroni", renderer.Attribute("id", "kw-adjustment", "value"));
            await renderer.Choose(AnalysisIds.OneWayAnova);
            Assert.IsFalse(renderer.Has("id", "kw-posthoc-method"));
            Assert.AreEqual("0.05", renderer.Attribute("id", "analysis-alpha", "value"));
            Assert.AreEqual(0, workbook.Calls);
        }
        Assert.AreEqual(1, workbook.Disposals);
        Assert.AreEqual(1, host.Disposals);
        await using var reopened = new EventRenderer(services);
        await reopened.Mount<AnalysisShell>();
        Assert.IsFalse(reopened.Has("id", "analysis-alpha"));
        Assert.AreEqual("", reopened.Attribute("id", "analysis-group", "value"));
        await reopened.Choose(AnalysisIds.KruskalWallis);
        Assert.AreEqual("Dunn", reopened.Attribute("id", "kw-posthoc-method", "value"));
        Assert.AreEqual("Bonferroni", reopened.Attribute("id", "kw-adjustment", "value"));
        Assert.AreEqual(0, workbook.Calls);
    }

    [TestMethod]
    public async Task AlphaAndPostHocHtmlHaveExplicitLabelsValidationAndFieldset()
    {
        await using var services = Services().BuildServiceProvider();
        using var draft = new KruskalWallisOptionDraft(new());
        draft.SetAlpha("NaN");
        await using var renderer = new HtmlRenderer(services, services.GetRequiredService<ILoggerFactory>());
        var html = await renderer.Dispatcher.InvokeAsync(async () =>
            (await renderer.RenderComponentAsync<KruskalWallisOptions>(ParameterView.FromDictionary(
                new Dictionary<string, object?> { ["Draft"] = draft }))).ToHtmlString());
        foreach (var expected in new[] { "<fieldset>", "<legend>Statistical options</legend>", "for=\"analysis-alpha\"",
            "aria-invalid=\"true\"", "aria-describedby=\"alpha-hint alpha-error\"", "id=\"alpha-error\"",
            "value=\"NaN\"", "for=\"kw-posthoc-method\"", "for=\"kw-adjustment\"", "Post hoc method", "P-value adjustment" })
            StringAssert.Contains(html, expected);
    }

    [TestMethod]
    public async Task DisposingAppDuringPendingInitializationDoesNotMutateOrReadAfterCompletion()
    {
        var host = new Ready(HostState.Excel) { Pending = new(TaskCreationOptions.RunContinuationsAsynchronously) };
        var workbook = new CountingWorkbook();
        await using var services = Services().AddSingleton<IOfficeHostReadiness>(host)
            .AddSingleton<IWorkbookAdapter>(workbook).BuildServiceProvider();
        var renderer = new EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.Choose(AnalysisIds.OneWayAnova);
        await renderer.DisposeAsync();
        var displays = renderer.Displays;
        host.Pending.SetResult(new(HostState.Excel, "office.excel-ready"));
        await renderer.InitializationSettled();
        Assert.AreEqual(displays, renderer.Displays);
        Assert.AreEqual(0, workbook.Calls);
        Assert.AreEqual(1, workbook.Disposals);
    }

    [TestMethod]
    public async Task PcoaEditorBlocksMalformedRolesAndRecoversWeightedFit()
    {
        foreach (var locale in new[] { "en-US", "sk-SK" })
        {
            var source = SpecificationBuilderTests.Source(["Position", "Weight"], [0, 1], [1, 2], [3, 1]);
            var workbook = new AnalysisPilotTests.Workbook(source);
            var host = new AnalysisPilotTests.Host { Reference = source.ToReference() };
            var storage = new OfficePreferenceTests.Storage { Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false };
            await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
                .AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser(locale))
                .AddSingleton<IOfficePreferenceStorage>(storage)
                .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
            await using var renderer = new EventRenderer(services);
            await renderer.Mount<App>();
            await renderer.InitializationSettled();
            await renderer.Choose(AnalysisIds.Pcoa);
            var strings = services.GetRequiredService<OfficeStrings>();
            var run = locale == "sk-SK" ? "Spustiť analýzu" : "Run analysis";
            await renderer.Change("pcoa-mode", "Raw");
            await renderer.Change("pcoa-layout", "Columns");
            await renderer.Change("pcoa-features", "1");
            await renderer.Change("pcoa-weights", "2");
            await renderer.Change("pcoa-weights", "2.5");
            Assert.AreEqual(true, renderer.Attribute("text", run, "disabled"));
            Assert.AreEqual("2.5", renderer.Attribute("id", "pcoa-weights", "value"));
            Assert.AreEqual(0, workbook.Reads);
            Assert.AreEqual(0, workbook.Writes);
            await renderer.Change("pcoa-features", "");
            Assert.AreEqual(true, renderer.Attribute("text", run, "disabled"));
            foreach (var invalid in new[] { "-1", "2147483648", "a" })
            {
                await renderer.Change("pcoa-weights", invalid);
                Assert.AreEqual(true, renderer.Attribute("text", run, "disabled"));
            }
            await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!A1:B4" });
            await renderer.Change("pcoa-weights", "3");
            Assert.AreEqual(true, renderer.Attribute("text", run, "disabled"));
            Assert.IsTrue(renderer.Has("id", "pcoa-weights-error"));
            await renderer.Change("pcoa-weights", "2");
            Assert.AreNotEqual(true, renderer.Attribute("text", run, "disabled"));
            await renderer.Change("pcoa-group", "2");
            Assert.AreEqual(true, renderer.Attribute("text", run, "disabled"));
            await renderer.Change("pcoa-group", "");
            await renderer.Change("pcoa-id", "1.5");
            Assert.AreEqual(true, renderer.Attribute("text", run, "disabled"));
            await renderer.Change("pcoa-id", "0");
            await renderer.Change("pcoa-features", "1");
            await renderer.ClickText(run);
            Assert.AreEqual(1, workbook.Reads);
            Assert.AreEqual(0, workbook.Writes);
            Assert.IsTrue(renderer.Has("text", strings["WriteResults"]));
        }
    }

    internal static IServiceCollection Services() => new ServiceCollection().AddLogging().AddOfficeFoundation()
        .AddSingleton<IAnalysisNavigationCatalog, AnalysisNavigationCatalog>().AddSingleton<AnalysisEditorRegistry>()
        .AddSingleton<AnalysisNavigationMenu>()
        .AddSingleton<IFoundationProbe, FoundationProbe>().AddSingleton(new WorkbookDiagnostics(false))
        .AddSingleton<IWorkbookAdapter>(new CountingWorkbook()).AddSingleton<IPilotHost>(new PilotHostStub());

    [TestMethod]
    public async Task TabsPreserveOneLiveDraftResultAndConsentWithoutWorkbookCalls()
    {
        using var fixture = AnalysisPilotTests.Fixture("anova-base");
        var workbook = new AnalysisPilotTests.Workbook(AnalysisPilotTests.Range(fixture.RootElement));
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var readiness = new Ready(HostState.Excel);
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(readiness).BuildServiceProvider();
        await using var renderer = new EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.OneWayAnova);
        Assert.AreEqual("true", renderer.Attribute("id", "analysis-tab", "aria-selected"));
        Assert.AreEqual("analysis-panel", renderer.Attribute("id", "analysis-tab", "aria-controls"));
        Assert.AreEqual("analysis-tab", renderer.Attribute("id", "analysis-panel", "aria-labelledby"));
        Assert.IsFalse(renderer.Has("text", "Read selected range (read-only)")); // Opt-in only.
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!A1:C4" });
        await renderer.ClickText("Run analysis"); await renderer.ClickText("Inspect output destination");
        var reads = workbook.Reads; var checks = host.Checks;
        await renderer.Event("id", "diagnostics-tab", "onclick", new MouseEventArgs());
        Assert.AreEqual("true", renderer.Attribute("id", "diagnostics-tab", "aria-selected"));
        Assert.AreEqual(true, renderer.Attribute("id", "analysis-panel", "hidden"));
        await renderer.Event("id", "diagnostics-tab", "onkeydown", new KeyboardEventArgs { Key = "Home" });
        Assert.AreEqual("true", renderer.Attribute("id", "analysis-tab", "aria-selected"));
        Assert.IsTrue(renderer.Has("text", "Yes, overwrite inspected output"));
        Assert.AreEqual("'Input'!A1:C4", renderer.Attribute("id", "input-reference", "value"));
        Assert.AreEqual(reads, workbook.Reads); Assert.AreEqual(checks, host.Checks); Assert.AreEqual(1, readiness.Calls); Assert.AreEqual(0, workbook.Writes);
        await renderer.ClickText("Yes, overwrite inspected output"); Assert.AreEqual(1, workbook.Writes);
    }

    [TestMethod]
    public async Task ProductionEditorsRenderNativeDefaultsAndOneAccessibleObservationWarning()
    {
        var workbook = new AnalysisPilotTests.Workbook(OfficeNumericInputTests.DirtyRange());
        var host = new AnalysisPilotTests.Host();
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.InitializationSettled();
        var grouped = new[] { "descriptive", "box", "fligner", "levene", "squared-ranks", "bartlett" };
        var controls = new Dictionary<string, string[]>
        {
            [AnalysisIds.OneWayAnova] = ["anova-welch", "anova-fisher", "anova-bonferroni", "anova-tukey", "anova-games", .. grouped.Select(k => "anova-" + k)],
            [AnalysisIds.KruskalWallis] = [.. grouped.Select(k => "kw-" + k)],
            [AnalysisIds.DescriptiveStatistics] = ["descriptive-box", "descriptive-shapirowilk", .. DescriptiveOptionDraft.Choices.Select(DescriptiveOptionDraft.ControlId)],
            [AnalysisIds.UnpairedTTest] = ["unpaired-descriptive", "unpaired-box"],
            [AnalysisIds.MannWhitney] = ["mann-whitney-shift", "mann-whitney-descriptive", "mann-whitney-box"],
        };
        bool IsChecked(string id) => Equals(renderer.Attribute("id", id, "checked"), true);
        var uncheckedOnReset = new[] { "anova-dunnett", "anova-hsu", "anova-cochran" };
        foreach (var (method, ids) in controls)
        {
            await renderer.Choose(method);
            Assert.IsTrue(renderer.Has("id", "method-help"));
            Assert.IsFalse(renderer.Has("text", AnalysisCatalog.GetById(method).Description));
            Assert.IsTrue(ids.All(IsChecked), method);
            await renderer.Change(ids[0], false);
            Assert.IsFalse(IsChecked(ids[0]), method);
            if (method == AnalysisIds.OneWayAnova)
            {
                Assert.IsTrue(uncheckedOnReset.All(id => !IsChecked(id)));
                foreach (var id in uncheckedOnReset) await renderer.Change(id, true);
                Assert.IsTrue(renderer.Has("id", "anova-control") && renderer.Has("id", "anova-hsu-direction"));
                Assert.IsTrue(renderer.Has("id", "anova-cochran-hint"));
            }
            if (method == AnalysisIds.UnpairedTTest)
            {
                Assert.AreEqual("0", renderer.Attribute("id", "unpaired-hypothesis", "value"));
                Assert.AreEqual("0", renderer.Attribute("id", "unpaired-variance", "value"));
            }
            await renderer.ClickText("Reset form");
            Assert.IsTrue(ids.All(IsChecked), method);
            if (method == AnalysisIds.KruskalWallis)
            {
                Assert.AreEqual("Dunn", renderer.Attribute("id", "kw-posthoc-method", "value"));
                Assert.AreEqual("Bonferroni", renderer.Attribute("id", "kw-adjustment", "value"));
            }
            if (method == AnalysisIds.OneWayAnova) Assert.IsTrue(uncheckedOnReset.All(id => !IsChecked(id)));
        }

        await renderer.Choose(AnalysisIds.OneWayAnova);
        Assert.IsFalse(renderer.Has("id", "anova-cochran-hint"));
        var preferences = services.GetRequiredService<OfficePreferenceSession>();
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, unexpectedCells: UnexpectedNumericCellPolicy.Warn));
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Hárok 1'!A8:C13" });
        await renderer.ClickText("Validate input (optional)");
        Assert.AreEqual("Input is valid.", renderer.Attribute("id", "operation-message", "text"));
        Assert.AreEqual("status", renderer.Attribute("id", "unexpected-cell-warning", "role"));
        Assert.AreEqual("2 non-numeric observation cells were ignored.", renderer.Attribute("id", "unexpected-cell-warning", "text"));
        Assert.AreEqual(1, renderer.Count("id", "unexpected-cell-warning"));
        await renderer.ClickText("Run analysis");
        Assert.IsTrue(renderer.Has("id", "output-start"));
        Assert.AreEqual(1, renderer.Count("id", "unexpected-cell-warning"));
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, unexpectedCells: UnexpectedNumericCellPolicy.Error));
        Assert.IsFalse(renderer.Has("id", "output-start"));
        await renderer.ClickText("Run analysis");
        Assert.AreEqual("alert", renderer.Attribute("id", "operation-message", "role"));
        Assert.IsFalse(renderer.Has("id", "unexpected-cell-warning"));
        Assert.IsFalse(renderer.Has("id", "output-start"));
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task RenderedValidationIsOptionalAndClearsOnEditAndResetKeepsMethod()
    {
        using var fixture = AnalysisPilotTests.Fixture("anova-base");
        var workbook = new AnalysisPilotTests.Workbook(AnalysisPilotTests.Range(fixture.RootElement));
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(new AnalysisPilotTests.Host())
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.OneWayAnova);
        await renderer.ClickText("Validate input (optional)");
        Assert.IsTrue(renderer.Has("aria-label", "Input validation issues")); Assert.AreEqual(0, workbook.Reads);
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!A1:C4" });
        Assert.IsFalse(renderer.Has("aria-label", "Input validation issues"));
        await renderer.ClickText("Validate input (optional)"); Assert.IsTrue(renderer.Has("aria-label", "Redacted input preview"));
        Assert.IsFalse(renderer.Has("id", "output-start")); Assert.AreEqual(0, workbook.Writes);
        await renderer.Event("id", "analysis-alpha", "oninput", new ChangeEventArgs { Value = "0.1" });
        Assert.IsFalse(renderer.Has("aria-label", "Redacted input preview"));
        await renderer.ClickText("Run analysis"); Assert.IsFalse(renderer.Has("aria-label", "Redacted input preview"));
        Assert.IsTrue(renderer.Has("id", "output-start"));
        await renderer.ClickText("Reset form");
        Assert.AreEqual(AnalysisIds.OneWayAnova, renderer.Attribute("id", "analysis-method", "value"));
        Assert.AreEqual("0.05", renderer.Attribute("id", "analysis-alpha", "value"));
        Assert.AreEqual("", renderer.Attribute("id", "input-reference", "value")); Assert.IsFalse(renderer.Has("id", "output-start"));
        Assert.AreEqual(2, workbook.Reads); Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow(false)] [DataRow(true)]
    public async Task RenderedPilotAcquiresRunsInspectsAndRequiresExplicitConsent(bool approve)
    {
        using var fixture = AnalysisPilotTests.Fixture("anova-base");
        var workbook = new AnalysisPilotTests.Workbook(AnalysisPilotTests.Range(fixture.RootElement));
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.OneWayAnova);
        Assert.AreNotEqual(true, renderer.Attribute("text", "Run analysis", "disabled"));
        Assert.IsTrue(renderer.Labelled("analysis-alpha")); Assert.AreEqual(0, workbook.Reads);
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!A1:C4" }); Assert.AreEqual(0, workbook.Reads);
        Assert.AreNotEqual(true, renderer.Attribute("text", "Run analysis", "disabled"));
        await renderer.ClickText("Run analysis"); Assert.AreEqual(0, workbook.Writes); Assert.AreEqual(1, workbook.Reads);
        Assert.IsFalse(renderer.Has("aria-label", "Redacted input preview"));
        Assert.IsTrue(renderer.Labelled("output-start"));
        Assert.AreEqual("'Input'!J1:J1", renderer.Attribute("id", "output-start", "value"));
        await renderer.Change("output-destination", "1");
        Assert.AreEqual("BESHStat results", renderer.Attribute("id", "output-name", "value"));
        await renderer.Change("output-destination", "0");
        await renderer.Event("id", "output-start", "oninput", new ChangeEventArgs { Value = "'Input'!M7" });
        await renderer.ClickText("Write results"); Assert.AreEqual(0, workbook.Writes);
        await renderer.ClickText(approve ? "Yes, overwrite inspected output" : "No, keep existing output");
        Assert.AreEqual(1, workbook.Writes); Assert.AreEqual(approve, workbook.Consent!.Approved);
        Assert.AreEqual(7, workbook.Intent!.StartRow); Assert.AreEqual(13, workbook.Intent.StartColumn);
        Assert.IsTrue(renderer.Labelled("analysis-group"));
        await renderer.Choose(AnalysisIds.KruskalWallis);
        Assert.IsFalse(renderer.Has("id", "output-start"));
        Assert.AreNotEqual(true, renderer.Attribute("text", "Run analysis", "disabled"));
    }

    [TestMethod]
    public async Task RenderedRangePickerCapturesOnlyWhileArmedAndSharesInterpretationControls()
    {
        using var fixture = AnalysisPilotTests.Fixture("anova-base");
        var workbook = new AnalysisPilotTests.Workbook(AnalysisPilotTests.Range(fixture.RootElement));
        var host = new AnalysisPilotTests.Host();
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.OneWayAnova);
        Assert.IsTrue(renderer.Labelled("input-reference")); Assert.IsTrue(renderer.Labelled("group-arrangement")); Assert.IsTrue(renderer.Labelled("group-headers"));
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Manual Δ'!B2:D5" });
        Assert.AreEqual(0, workbook.Reads);
        await renderer.ClickText("Select range"); Assert.IsTrue(renderer.Has("text", "Finish selection"));
        await renderer.Dispatcher.InvokeAsync(() => host.EmitCapture(new() { Owner = host.Owner, Code = "workbook.ok", Handle = "event", Reference = SpreadsheetRangeReference.FromAddress("B2:D5", "O'Brien Δ") }));
        Assert.AreEqual("'O''Brien Δ'!B2:D5", renderer.Attribute("id", "input-reference", "value"));
        await renderer.ClickText("Cancel selection"); Assert.AreEqual("", renderer.Attribute("id", "input-reference", "value"));
        await renderer.Change("group-arrangement", "2"); Assert.IsTrue(renderer.Labelled("category-reference")); Assert.IsTrue(renderer.Labelled("values-reference"));
        Assert.IsFalse(renderer.Has("id", "input-reference")); Assert.IsFalse(renderer.Has("id", "group-category")); Assert.IsFalse(renderer.Has("id", "group-value"));
        await renderer.Change("group-headers", "1");
        Assert.AreEqual(0, workbook.Reads); Assert.AreEqual(0, workbook.Writes);
        await renderer.ClickText("Run analysis"); Assert.IsTrue(renderer.Has("text", "input.invalid-reference"));
    }

    [TestMethod]
    public async Task RenderedOutputPickerFinishUsesQualifiedIdentityAndInvalidatesOldConsent()
    {
        using var fixture = AnalysisPilotTests.Fixture("anova-base");
        var workbook = new AnalysisPilotTests.Workbook(AnalysisPilotTests.Range(fixture.RootElement));
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.OneWayAnova);
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!A1:C4" }); await renderer.ClickText("Run analysis"); await renderer.ClickText("Inspect output destination");
        Assert.IsTrue(renderer.Has("text", "Yes, overwrite inspected output"));
        await renderer.ClickText("Pick output cell"); Assert.IsFalse(renderer.Has("text", "Yes, overwrite inspected output"));
        host.Reference = SpreadsheetRangeReference.FromAddress("D12", "Result's Δ"); host.Reference.WorksheetId = "output-id";
        await renderer.ClickText("Finish selection"); Assert.AreEqual("'Result''s Δ'!D12:D12", renderer.Attribute("id", "output-start", "value"));
        Assert.AreEqual(1, workbook.Reads); Assert.AreEqual(0, workbook.Writes);
        await renderer.ClickText("Inspect output destination"); await renderer.ClickText("No, keep existing output");
        Assert.AreEqual("output-id", workbook.Intent!.WorksheetIdentity); Assert.AreEqual("Result's Δ", workbook.Intent.WorksheetName);
        Assert.AreEqual(12, workbook.Intent.StartRow); Assert.AreEqual(4, workbook.Intent.StartColumn); Assert.IsFalse(workbook.Consent!.Approved);
    }

    [TestMethod]
    public async Task RenderedUncertainWriteKeepsOutcomeAndRecoveryInstructionsAfterInputEditingAndRetry()
    {
        using var fixture = AnalysisPilotTests.Fixture("anova-base");
        var workbook = new AnalysisPilotTests.Workbook(AnalysisPilotTests.Range(fixture.RootElement)) { Uncertain = true };
        var host = new AnalysisPilotTests.Host { CaptureCode = "output.mutation-uncertain" };
        await using var services = Services().AddSingleton<IWorkbookAdapter>(workbook).AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel)).BuildServiceProvider();
        await using var renderer = new EventRenderer(services); await renderer.Mount<App>(); await renderer.Choose(AnalysisIds.OneWayAnova);
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!A1:C4" }); await renderer.ClickText("Run analysis"); await renderer.ClickText("Inspect output destination");
        await renderer.ClickText("Write results");
        Assert.IsTrue(renderer.Has("text", AnalysisPilotState.RecoveryGuidance));
        await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!B1:C4" });
        await renderer.ClickText("Select range");
        Assert.IsTrue(renderer.Has("text", AnalysisPilotState.RecoveryGuidance));
        await renderer.ClickText("Retry initialization"); await renderer.Event("id", "input-reference", "oninput", new ChangeEventArgs { Value = "'Input'!A1:C4" });
        Assert.IsTrue(renderer.Has("text", AnalysisPilotState.RecoveryGuidance));
        Assert.AreEqual(1, workbook.Writes); Assert.AreEqual(1, workbook.Reads);
    }

    [TestMethod]
    [DataRow("en-US")]
    [DataRow("sk-SK")]
    public async Task SevenGraphicsEditorsHaveLocalizedInputsAndHelp(string locale)
    {
        var storage = new OfficePreferenceTests.Storage { Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false };
        await using var services = Services().AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser(locale))
            .AddSingleton<IOfficePreferenceStorage>(storage).AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel))
            .BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.InitializationSettled();
        await renderer.Change("analysis-group", "Graphics");
        var methods = new (string Id, string Slug, string Route, int Kind)[]
        {
            (AnalysisIds.ScatterPlotMatrix, "scatter-plot-matrix", "ScatterPlotMatrix", 76), (AnalysisIds.XYZ3DScatterplot, "xyz-3d-scatterplot", "XYZ3DScatterplot", 77),
            (AnalysisIds.DumbbellPlot, "dumbbell-plot", "DumbbellPlot", 78), (AnalysisIds.LadderPlot, "ladder-plot", "LadderPlot", 79),
            (AnalysisIds.BulletChart, "bullet-chart", "BulletChart", 80), (AnalysisIds.ConvexHull, "convex-hull-plot", "ConvexHull", 81), (AnalysisIds.KiteChart, "kite-chart", "KiteChart", 82)
        };
        var catalog = new AnalysisNavigationCatalog();
        foreach (var (id, slug, route, kind) in methods)
        {
            var choice = renderer.Options("analysis-method").Single(option => option.Value == id);
            Assert.IsFalse(choice.Disabled, id);
            Assert.IsTrue(catalog.TryGet(id, out var descriptor));
            Assert.AreEqual(kind, (int)descriptor!.LegacyKind!.Value);
            await renderer.Change("analysis-method", id);
            var profile = GraphicsWorkflow.Profile(id);
            if (locale == "sk-SK") Assert.AreEqual(profile.Slovak, choice.Label);
            foreach (var role in profile.Ranges)
                Assert.IsTrue(renderer.Labelled($"graphics-{slug}-{role.Key}"), $"{id}/{role.Key}");
            foreach (var setting in profile.Settings)
                Assert.IsTrue(renderer.Labelled($"graphics-option-{slug}-{setting.Key}"), $"{id}/{setting.Key}");
            Assert.IsTrue(renderer.Has("id", "graphics-validate"));
            StringAssert.EndsWith(descriptor.HelpUrl, $"/{slug}/");
            var helpHref = (string)renderer.Attribute("id", "method-help", "href")!;
            var expectedRoute = HelpLaunchTarget.ResolverPublished ? $"&route={route}" : descriptor.HelpUrl;
            StringAssert.EndsWith(helpHref, expectedRoute);
        }
        await renderer.Change("analysis-method", "unavailable:KiteChart");
        Assert.IsFalse(renderer.Has("id", "graphics-validate"));
        await renderer.Change("analysis-group", "Parametric");
        await renderer.Change("analysis-method", AnalysisIds.KiteChart);
        Assert.IsFalse(renderer.Has("id", "graphics-validate"));
    }

    [TestMethod]
    [DataRow("en-US", "Jitter Plot")]
    [DataRow("sk-SK", "Bodový graf s posunom")]
    public async Task JitterDropdownOpensLocalizedEditorAndResets(string locale, string caption)
    {
        var storage = new OfficePreferenceTests.Storage { Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false };
        await using var services = Services().AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser(locale))
            .AddSingleton<IOfficePreferenceStorage>(storage).AddSingleton<IOfficeHostReadiness>(new Ready(HostState.Excel))
            .BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.InitializationSettled();
        await renderer.Change("analysis-group", "Graphics");
        var options = renderer.Options("analysis-method").ToList();
        var violin = options.FindIndex(option => option.Value == AnalysisIds.ViolinPlot);
        Assert.IsTrue(violin > 0);
        Assert.AreEqual(AnalysisIds.JitterPlot, options[violin + 1].Value);
        Assert.AreEqual(caption, options[violin + 1].Label);
        Assert.IsFalse(options[violin + 1].Disabled);
        await renderer.Change("analysis-method", AnalysisIds.JitterPlot);
        Assert.IsTrue(renderer.Labelled("graphics-jitter-plot-measurements"));
        Assert.IsTrue(renderer.Labelled("jitter-grouping"));
        Assert.IsTrue(renderer.Labelled("jitter-heading"));
        Assert.IsFalse(renderer.Has("id", "graphics-jitter-plot-ids"));
        await renderer.Change("jitter-grouping", "id");
        Assert.IsTrue(renderer.Labelled("graphics-jitter-plot-ids"));
        await renderer.Change("graphics-option-jitter-plot-layout", "CenteredStacks");
        await renderer.Change("graphics-option-jitter-plot-orientation", "horizontal");
        await renderer.Change("graphics-option-jitter-plot-spread", locale == "sk-SK" ? "0,30" : "0.30");
        await renderer.Event("id", "graphics-reset", "onclick", new MouseEventArgs());
        Assert.IsFalse(renderer.Has("id", "graphics-jitter-plot-ids"));
        Assert.AreEqual("Jitter", renderer.Attribute("id", "graphics-option-jitter-plot-layout", "value"));
        Assert.AreEqual("vertical", renderer.Attribute("id", "graphics-option-jitter-plot-orientation", "value"));
        Assert.AreEqual("0.25", renderer.Attribute("id", "graphics-option-jitter-plot-spread", "value"));
        StringAssert.Contains((string)renderer.Attribute("id", "method-help", "href")!,
            HelpLaunchTarget.ResolverPublished ? "route=JitterPlot" : "/jitter-plot/");
    }

    [TestMethod]
    public async Task ActualDropdownEventsRepresentAllMethodsAndRejectUnsupportedGroupsAndForgedChoices()
    {
        await using var services = Services().BuildServiceProvider();
        await using var renderer = new EventRenderer(services);
        await renderer.Mount<AnalysisShell>();
        Assert.AreEqual(13, renderer.Options("analysis-group").Count); // 12 generated groups + placeholder.
        Assert.AreEqual(true, renderer.Attribute("id", "analysis-method", "disabled"));
        var renderedGroups = new Dictionary<string, string[]>(StringComparer.Ordinal);
        int methods = 0;
        foreach (var category in GeneratedMethodMetadata.All.Select(m => m.Category).Distinct(StringComparer.Ordinal))
        {
            await renderer.Change("analysis-group", category);
            var options = renderer.Options("analysis-method").Skip(1).ToArray();
            var metadata = GeneratedMethodMetadata.All.Where(m => m.Category == category ||
                    category == "Multivariate Analysis" && m.AnalysisId == AnalysisIds.CorrespondenceAnalysis)
                .OrderBy(m => m.DisplayName, StringComparer.Ordinal).ThenBy(m => m.Key, StringComparer.Ordinal).ToList();
            if (category == "Multivariate Analysis")
            {
                var manova = metadata.Single(m => m.AnalysisId == AnalysisIds.Manova);
                metadata.Remove(manova);
                metadata.Insert(metadata.FindIndex(m => m.AnalysisId == AnalysisIds.Hotelling) + 1, manova);
            }
            if (category == "Graphics")
            {
                var jitter = metadata.Single(m => m.AnalysisId == AnalysisIds.JitterPlot);
                metadata.Remove(jitter);
                metadata.Insert(metadata.FindIndex(m => m.AnalysisId == AnalysisIds.ViolinPlot) + 1, jitter);
            }
            Assert.AreEqual(metadata.Count, options.Length);
            methods += options.Length;
            renderedGroups.Add(category, options.Select(o => o.Value).ToArray());
            for (int i = 0; i < options.Length; i++)
            {
                var supported = metadata[i].AnalysisId is AnalysisIds.Ancova or AnalysisIds.Manova or AnalysisIds.OneWayAnova or AnalysisIds.KruskalWallis or AnalysisIds.DescriptiveStatistics or AnalysisIds.UnpairedTTest or AnalysisIds.MannWhitney or AnalysisIds.NormalityTests or AnalysisIds.UnivariateOutliers or AnalysisIds.HomogeneityOfVariance or AnalysisIds.Symmetry or AnalysisIds.PairedTTest or AnalysisIds.SpearmanRankCorrelation or AnalysisIds.WilcoxonSignedRank or AnalysisIds.RepeatedMeasuresAnova or AnalysisIds.Friedman
                    or AnalysisIds.KendallRankCorrelation or AnalysisIds.TheilSenSimpleRegression or AnalysisIds.CochranQ or AnalysisIds.SkillingsMack or AnalysisIds.LinearModel or AnalysisIds.Gee or AnalysisIds.MultinomialLogit or AnalysisIds.OrdinalLogit or AnalysisIds.PoissonLog or AnalysisIds.GaussianIdentity or AnalysisIds.NegativeBinomial2 or AnalysisIds.BinomialGlm or AnalysisIds.GammaGlm or AnalysisIds.ZeroInflatedPoisson
                    or AnalysisIds.KaplanMeier or AnalysisIds.SurvivalLogRank or AnalysisIds.CoxPh or AnalysisIds.AalenJohansen or AnalysisIds.FineGray or AnalysisIds.Mmrm or AnalysisIds.Lmm
                    or AnalysisIds.TwoByTwoTable or AnalysisIds.Proportions or AnalysisIds.RxCTable or AnalysisIds.MantelHaenszel
                    or AnalysisIds.PassingBablok or AnalysisIds.Icc or AnalysisIds.Deming or AnalysisIds.BlandAltman or AnalysisIds.Kappa or AnalysisIds.LinConcordance or AnalysisIds.SampleSizePairedTTest
                    or AnalysisIds.SampleSizeUnpairedTTest or AnalysisIds.SampleSizeSingleProportion
                    or AnalysisIds.SampleSizeIndependentProportions or AnalysisIds.SampleSizeLogRank or AnalysisIds.SampleSizeCox or AnalysisIds.SampleSizeIcc or AnalysisIds.SampleSizeBlandAltman
                    or AnalysisIds.Histogram or AnalysisIds.CategoricalHistogram or AnalysisIds.BoxAndWhiskers or AnalysisIds.ViolinPlot or AnalysisIds.JitterPlot or AnalysisIds.CumulativeDistributionPlot or AnalysisIds.PolarPlot or AnalysisIds.SankeyPlot or AnalysisIds.RocCurve or AnalysisIds.NormalPlot
                    or AnalysisIds.ScatterPlotMatrix or AnalysisIds.XYZ3DScatterplot or AnalysisIds.DumbbellPlot or AnalysisIds.LadderPlot or AnalysisIds.BulletChart or AnalysisIds.ConvexHull or AnalysisIds.KiteChart
                    or AnalysisIds.Pca or AnalysisIds.Hotelling or AnalysisIds.CorrespondenceAnalysis or AnalysisIds.MultipleCorrespondenceAnalysis
                    or AnalysisIds.KMeans or AnalysisIds.HierarchicalClustering or AnalysisIds.FactorAnalysis or AnalysisIds.DiscriminantAnalysis
                    or AnalysisIds.ControlCharts or AnalysisIds.MultivariateControlCharts or AnalysisIds.PropensityScoreMatching;
                var name = metadata[i].AnalysisId switch
                {
                    AnalysisIds.PairedTTest => "Paired t-test",
                    AnalysisIds.TheilSenSimpleRegression => "Theil–Sen Simple Regression",
                    AnalysisIds.CochranQ => "Cochran’s Q Test",
                    AnalysisIds.PoissonLog => "Poisson Regression (log link)",
                    AnalysisIds.GaussianIdentity => "Gaussian GLM (identity link)",
                    AnalysisIds.NegativeBinomial2 => "Negative Binomial Regression (NB2, log link)",
                    AnalysisIds.BinomialGlm => "Binomial GLM (binary event)",
                    AnalysisIds.GammaGlm => "Gamma GLM",
                    AnalysisIds.ZeroInflatedPoisson => "Zero-Inflated Poisson Regression",
                    AnalysisIds.KaplanMeier => "Kaplan–Meier",
                    AnalysisIds.SurvivalLogRank => "Log-rank test",
                    AnalysisIds.CoxPh => "Cox proportional hazards",
                    AnalysisIds.Mmrm => "Mixed model for repeated measures (MMRM)",
                    AnalysisIds.Lmm => "Linear mixed model (LMM)",
                    AnalysisIds.SkillingsMack => "Skillings–Mack Test",
                    AnalysisIds.TwoByTwoTable => "2×2 Table",
                    AnalysisIds.MantelHaenszel => "Mantel–Haenszel Test",
                    AnalysisIds.SampleSizePairedTTest => "Paired t-test sample size",
                    AnalysisIds.SampleSizeUnpairedTTest => "Unpaired t-test sample size",
                    AnalysisIds.SampleSizeSingleProportion => "Single proportion sample size",
                    AnalysisIds.SampleSizeIndependentProportions => "Independent proportions sample size",
                    AnalysisIds.SampleSizeLogRank => "Log-rank sample size",
                    AnalysisIds.SampleSizeCox => "Cox regression sample size",
                    AnalysisIds.SampleSizeIcc => "ICC hypothesis-test sample size",
                    AnalysisIds.SampleSizeBlandAltman => "Bland–Altman precision sample size",
                    AnalysisIds.FineGray => "Fine–Gray regression",
                    AnalysisIds.Hotelling => "Hotelling’s T-Squared Test",
                    _ => metadata[i].DisplayName
                };
                Assert.AreEqual(name + (supported ? "" : " — Not yet available"), options[i].Label);
                Assert.AreEqual(!supported, options[i].Disabled);
                if (supported) Assert.AreEqual(metadata[i].AnalysisId, options[i].Value);
            }
        }
        Assert.AreEqual(86, methods);
        Assert.AreEqual(12, renderedGroups.Count);
        var occurrences = renderedGroups.Values.SelectMany(values => values).ToArray();
        Assert.AreEqual(85, occurrences.Distinct(StringComparer.Ordinal).Count());
        Assert.AreEqual(2, occurrences.Count(id => id == AnalysisIds.CorrespondenceAnalysis));
        var multivariateOrder = renderedGroups["Multivariate Analysis"];
        var hotelling = Array.IndexOf(multivariateOrder, AnalysisIds.Hotelling);
        Assert.IsTrue(hotelling >= 0);
        Assert.AreEqual(hotelling + 1, Array.IndexOf(multivariateOrder, AnalysisIds.Manova));
        Assert.IsTrue(Array.IndexOf(multivariateOrder, AnalysisIds.Manova) < Array.IndexOf(multivariateOrder, AnalysisIds.KMeans));
        await renderer.Change("analysis-group", "Graphics");
        CollectionAssert.AreEquivalent(new[] { AnalysisIds.Histogram, AnalysisIds.CategoricalHistogram, AnalysisIds.BoxAndWhiskers, AnalysisIds.ViolinPlot, AnalysisIds.JitterPlot, AnalysisIds.CumulativeDistributionPlot, AnalysisIds.PolarPlot, AnalysisIds.SankeyPlot, AnalysisIds.RocCurve, AnalysisIds.NormalPlot, AnalysisIds.ScatterPlotMatrix, AnalysisIds.XYZ3DScatterplot, AnalysisIds.DumbbellPlot, AnalysisIds.LadderPlot, AnalysisIds.BulletChart, AnalysisIds.ConvexHull, AnalysisIds.KiteChart },
            renderer.Options("analysis-method").Skip(1).Where(o => !o.Disabled).Select(o => o.Value).ToArray());
        await renderer.Change("analysis-group", "Multivariate Analysis");
        Assert.IsFalse(renderer.Has("id", "analysis-alpha"));
        CollectionAssert.AreEquivalent(new[] { AnalysisIds.Pca, AnalysisIds.Hotelling, AnalysisIds.Manova,
            AnalysisIds.CorrespondenceAnalysis, AnalysisIds.MultipleCorrespondenceAnalysis, AnalysisIds.KMeans, AnalysisIds.HierarchicalClustering,
            AnalysisIds.FactorAnalysis, AnalysisIds.DiscriminantAnalysis },
            renderer.Options("analysis-method").Skip(1).Where(o => !o.Disabled).Select(o => o.Value).ToArray());
        Assert.IsFalse(renderer.Options("analysis-method").Single(o => o.Value == AnalysisIds.FactorAnalysis).Disabled);
        await renderer.Choose(AnalysisIds.OneWayAnova);
        await renderer.Event("id", "analysis-alpha", "oninput", new ChangeEventArgs { Value = "0" });
        await renderer.Event("id", "anova-welch", "onchange", new ChangeEventArgs { Value = true });
        await renderer.Change("analysis-group", "Parametric");
        await renderer.Change("analysis-method", AnalysisIds.OneWayAnova);
        Assert.AreEqual("0", renderer.Attribute("id", "analysis-alpha", "value"));
        Assert.AreEqual(true, renderer.Attribute("id", "anova-welch", "checked"));
        await renderer.Change("analysis-group", "Nonparametric");
        Assert.IsFalse(renderer.Has("id", "alpha-error"));
        Assert.AreEqual("", renderer.Attribute("id", "analysis-method", "value"));
        await renderer.Change("analysis-method", AnalysisIds.OneWayAnova); // Stale event from old group.
        Assert.IsFalse(renderer.Has("id", "analysis-alpha"));
        StringAssert.Contains((string)renderer.Attribute("id", "analysis-navigation-status", "text")!, "Options are unavailable");
        await renderer.Change("analysis-method", "unavailable:CochranSQTest");
        Assert.IsFalse(renderer.Has("id", "analysis-alpha"));
        Assert.IsFalse(renderer.Options("analysis-method").Single(option => option.Value == AnalysisIds.CochranQ).Disabled);
        await renderer.Change("analysis-method", AnalysisIds.CochranQ);
        Assert.AreEqual(AnalysisIds.CochranQ, renderer.Attribute("id", "analysis-method", "value"));
        Assert.IsFalse(renderer.Has("id", "analysis-alpha"));
        await renderer.Change("analysis-method", AnalysisIds.SkillingsMack);
        Assert.AreEqual(AnalysisIds.SkillingsMack, renderer.Attribute("id", "analysis-method", "value"));
        Assert.IsFalse(renderer.Has("id", "analysis-alpha"));
        await renderer.Change("analysis-method", AnalysisIds.KendallRankCorrelation);
        Assert.AreEqual(AnalysisIds.KendallRankCorrelation, renderer.Attribute("id", "analysis-method", "value"));
        Assert.IsTrue(renderer.Has("id", "analysis-alpha"));
        Assert.AreEqual(true, renderer.Attribute("id", "kendall-descriptives", "checked"));
        await renderer.Change("analysis-method", AnalysisIds.TheilSenSimpleRegression);
        Assert.AreEqual(AnalysisIds.TheilSenSimpleRegression, renderer.Attribute("id", "analysis-method", "value"));
        Assert.AreEqual(true, renderer.Attribute("id", "theil-sen-descriptives", "checked"));
        await renderer.Change("analysis-group", 123); // Malformed event payload safely clears.
        Assert.AreEqual("", renderer.Attribute("id", "analysis-group", "value"));
        Assert.IsFalse(renderer.Has("id", "analysis-alpha"));
        Assert.AreEqual(true, renderer.Attribute("id", "analysis-method", "disabled"));
        GraphicsPaneTests.Save("dropdown-contract.json", new { groups = renderedGroups.Count, occurrences = methods,
            uniqueChoices = occurrences.Distinct(StringComparer.Ordinal).Count(),
            correspondences = occurrences.Count(id => id == AnalysisIds.CorrespondenceAnalysis), renderedGroups });
    }

    private sealed class Ready(HostState state) : IOfficeHostReadiness
    {
        public int Calls, Disposals;
        public TaskCompletionSource<HostStatus>? Pending;
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken = default, bool retry = false)
        {
            Calls++;
            return Pending?.Task ?? Task.FromResult(new HostStatus(state,
                state == HostState.Excel ? "office.excel-ready" : state == HostState.Failed ? "office.timeout" : "office.unavailable"));
        }
        public ValueTask DisposeAsync() { Disposals++; return ValueTask.CompletedTask; }
    }

    private sealed class PilotHostStub : IPilotHost
    {
        public event Action? Invalidated { add { } remove { } }
        public Task<PilotReply?> PinSourceAsync(SpreadsheetRangeData snapshot, CancellationToken token) => Task.FromResult<PilotReply?>(new() { Code = "office.unavailable" });
        public Task<PilotReply?> CheckSourceAsync(string id, CancellationToken token) => Task.FromResult<PilotReply?>(new() { Code = "office.unavailable" });
        public Task<PilotReply?> PrepareOutputAsync(OfficeOutputPlan plan, WriteIntent intent, string id, CancellationToken token) => Task.FromResult<PilotReply?>(new() { Code = "office.unavailable" });
        public Task InvalidateAsync() => Task.CompletedTask;
        public Task InvalidateOutputAsync() => Task.CompletedTask;
    }

    private sealed class CountingWorkbook : IWorkbookAdapter
    {
        public int Calls, Disposals;
        private Task<T> Unexpected<T>() { Calls++; throw new AssertFailedException("Unexpected workbook call while editing options."); }
        public Task<WorkbookResult<HostCapabilitySnapshot>> GetCapabilitiesAsync(CancellationToken cancellationToken = default) => Unexpected<WorkbookResult<HostCapabilitySnapshot>>();
        public Task<WorkbookResult<SelectedRangeMetadata>> InspectSelectionAsync(CancellationToken cancellationToken = default) => Unexpected<WorkbookResult<SelectedRangeMetadata>>();
        public Task<WorkbookResult<SpreadsheetRangeData>> ReadSelectionAsync(InputSizeLimits? limits = null, CancellationToken cancellationToken = default) => Unexpected<WorkbookResult<SpreadsheetRangeData>>();
        public Task<WorkbookResult<SpreadsheetRangeData>> ReadRangeAsync(SpreadsheetRangeReference reference, InputSizeLimits? limits = null, CancellationToken cancellationToken = default) => Unexpected<WorkbookResult<SpreadsheetRangeData>>();
        public Task<WriteResult> WriteAsync(OfficeOutputPlan plan, WriteIntent intent, WriteConsent? consent = null, CancellationToken cancellationToken = default) => Unexpected<WriteResult>();
        public ValueTask DisposeAsync() { Disposals++; return ValueTask.CompletedTask; }
    }

    internal sealed class EventRenderer(IServiceProvider services) : Renderer(services, services.GetRequiredService<ILoggerFactory>())
    {
        private int root;
        private readonly List<Task> displays = [];
        public int Displays { get; private set; }
        public override Dispatcher Dispatcher { get; } = Dispatcher.CreateDefault();
        protected override void HandleException(Exception exception) => throw new AssertFailedException("Component render failed.", exception);
        protected override Task UpdateDisplayAsync(in RenderBatch renderBatch) { Displays++; return Task.CompletedTask; }
        public Task Mount<T>(ParameterView? parameters = null) where T : IComponent => Dispatcher.InvokeAsync(() =>
        {
            root = AssignRootComponentId(InstantiateComponent(typeof(T)));
            displays.Add(RenderRootComponentAsync(root, parameters ?? ParameterView.Empty));
        });
        public Task SetParameters(ParameterView parameters) => Dispatcher.InvokeAsync(() => RenderRootComponentAsync(root, parameters));
        public Task InitializationSettled() => Dispatcher.InvokeAsync(async () => { await Task.WhenAll(displays); });
        private IEnumerable<RenderTreeFrame[]> Trees(int id)
        {
            var frames = GetCurrentRenderTreeFrames(id);
            var items = frames.Array.Take(frames.Count).ToArray();
            yield return items;
            foreach (var frame in items.Where(f => f.FrameType == RenderTreeFrameType.Component))
                foreach (var child in Trees(frame.ComponentId)) yield return child;
        }
        private IEnumerable<Dictionary<string, object>> Elements()
        {
            foreach (var tree in Trees(root))
                for (int i = 0; i < tree.Length; i++)
                    if (tree[i].FrameType == RenderTreeFrameType.Element)
                    {
                        var attrs = new Dictionary<string, object>();
                        for (int j = i + 1; j < tree.Length && tree[j].FrameType == RenderTreeFrameType.Attribute; j++)
                        {
                            attrs[tree[j].AttributeName] = tree[j].AttributeValue;
                            if (tree[j].AttributeEventHandlerId != 0) attrs[tree[j].AttributeName + ":event"] = tree[j].AttributeEventHandlerId;
                        }
                        attrs["text"] = string.Concat(tree.Skip(i + 1).Take(tree[i].ElementSubtreeLength - 1)
                            .Where(f => f.FrameType == RenderTreeFrameType.Text).Select(f => f.TextContent));
                        yield return attrs;
                    }
        }
        public bool Has(string attr, string value) => Elements().Any(e => e.TryGetValue(attr, out var actual) && Equals(actual, value));
        public int Count(string attr, string value) => Elements().Count(e => e.TryGetValue(attr, out var actual) && Equals(actual, value));
        public bool Labelled(string id) => Has("for", id) || StaticMarkup.Contains($"for=\"{id}\"");
        public object? Attribute(string attr, string value, string target) =>
            Elements().Single(e => e.TryGetValue(attr, out var actual) && Equals(actual, value)).GetValueOrDefault(target);
        public Task Event(string attr, string value, string name, EventArgs args) => Dispatcher.InvokeAsync(() =>
        {
            var element = Elements().Single(e => e.TryGetValue(attr, out var actual) && Equals(actual, value) && e.ContainsKey(name + ":event"));
            return DispatchEventAsync((ulong)element[name + ":event"], null, args);
        });
        public Task ClickText(string text) => Event("text", text, "onclick", new MouseEventArgs());
        public string StaticMarkup => string.Concat(Trees(root).SelectMany(t => t)
            .Where(f => f.FrameType == RenderTreeFrameType.Markup).Select(f => f.MarkupContent));
        public IReadOnlyList<(string Value, string Label, bool Disabled)> Options(string id)
        {
            foreach (var tree in Trees(root))
                for (int i = 0; i < tree.Length; i++)
                    if (tree[i].FrameType == RenderTreeFrameType.Element && tree[i].ElementName == "select"
                        && tree.Skip(i + 1).TakeWhile(f => f.FrameType == RenderTreeFrameType.Attribute)
                            .Any(f => f.AttributeName == "id" && Equals(f.AttributeValue, id)))
                    {
                        var options = new List<(string, string, bool)>();
                        for (int j = i + 1; j < i + tree[i].ElementSubtreeLength; j++)
                            if (tree[j].FrameType == RenderTreeFrameType.Element && tree[j].ElementName == "option")
                            {
                                var attrs = tree.Skip(j + 1).TakeWhile(f => f.FrameType == RenderTreeFrameType.Attribute).ToArray();
                                var label = string.Concat(tree.Skip(j + 1).Take(tree[j].ElementSubtreeLength - 1)
                                    .Where(f => f.FrameType == RenderTreeFrameType.Text).Select(f => f.TextContent));
                                // Razor may represent the static empty value attribute as Boolean true.
                                options.Add((attrs.Single(f => f.AttributeName == "value").AttributeValue as string ?? "", label,
                                    attrs.Any(f => f.AttributeName == "disabled" && Equals(f.AttributeValue, true))));
                            }
                        return options;
                    }
            throw new AssertFailedException("Select element not found: " + id);
        }
        public Task Change(string id, object? value) => Event("id", id, "onchange", new ChangeEventArgs { Value = value });
        public async Task Choose(string id)
        {
            IAnalysisDescriptor descriptor = null!;
            if (!AnalysisCatalog.TryGetInputReviewById(id, ref descriptor)) descriptor = AnalysisCatalog.GetById(id);
            await Change("analysis-group", descriptor.Category);
            await Change("analysis-method", id);
        }
    }
}
