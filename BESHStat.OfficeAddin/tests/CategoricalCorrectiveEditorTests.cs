using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Infrastructure;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CategoricalCorrectiveEditorTests
{
    [TestMethod]
    public async Task RenderedProportionsEditorExposesMarginTestsAndRequiresRevalidationAfterEditing()
    {
        var workbook = new AnalysisPilotTests.Workbook(SpecificationBuilderTests.Source([1, 2], [3, 4]));
        var host = new AnalysisPilotTests.Host();
        await using var services = AnalysisComponentTests.Services()
            .AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser("en-US"))
            .AddSingleton<IWorkbookAdapter>(workbook)
            .AddSingleton<IPilotHost>(host)
            .AddSingleton<IOfficeHostReadiness>(new Ready())
            .BuildServiceProvider();
        await using var renderer = new AnalysisComponentTests.EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.Choose(AnalysisIds.Proportions);
        Assert.IsFalse(renderer.Has("id", "proportions-hypothesis"));
        await renderer.Change("proportions-mode", "1");
        var options = renderer.Options("proportions-hypothesis");
        CollectionAssert.AreEqual(new[] { "0", "1", "2" }, options.Select(option => option.Value).ToArray());
        Assert.IsTrue(options.All(option => !option.Disabled));
        Assert.IsFalse(renderer.Has("id", "proportions-margin"));
        await renderer.Change("proportions-hypothesis", "1");
        Assert.IsTrue(renderer.Labelled("proportions-margin"));
        Assert.AreEqual("0.1", renderer.Attribute("id", "proportions-margin", "value"));
        await renderer.Change("proportions-hypothesis", "2");
        await renderer.Event("id", "proportions-margin", "oninput", new ChangeEventArgs { Value = ".3" });
        await renderer.Event("id", "proportions-r1", "oninput", new ChangeEventArgs { Value = "0" });
        await renderer.Event("id", "proportions-r2", "oninput", new ChangeEventArgs { Value = "1" });
        await renderer.ClickText("Run analysis");
        await renderer.ClickText("Write results");
        Assert.IsTrue(renderer.Has("text", "Write inspected results"));
        Assert.AreEqual(0, workbook.Writes);
        await renderer.Event("id", "proportions-margin", "oninput", new ChangeEventArgs { Value = ".2" });
        StringAssert.Contains((string)renderer.Attribute("id", "operation-message", "text")!, "Run again");
        Assert.IsFalse(renderer.Has("text", "Write inspected results"));
        Assert.AreEqual(0, workbook.Writes);
        await renderer.ClickText("Run analysis");
        Assert.IsTrue(renderer.Has("text", "Write results"));
    }

    private sealed class Ready : IOfficeHostReadiness
    {
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken = default, bool retry = false) =>
            Task.FromResult(new HostStatus(HostState.Excel, "office.excel-ready"));
        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }
}
