using System.Buffers;
using System.Globalization;
using System.Text;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.CausalInference;
using BESHStatNG.Core.StatisticalProcessControl;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class Phase09OfficeRouteTests
{
    [TestMethod]
    public async Task ProcessAndMatchingUseExistingCommandsAndLocalizedSearch()
    {
        var catalog = new AnalysisNavigationCatalog();
        var editors = new AnalysisEditorRegistry();
        var menu = new AnalysisNavigationMenu(catalog, editors);
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var english = new OfficeStrings(new OfficePreferenceTests.Browser("en-US"), preferences);
        using var slovak = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), preferences);
        await english.InitializeAsync();
        await slovak.InitializeAsync();
        Assert.AreEqual("sk", slovak.Culture.Name);
        Assert.AreEqual("Regulačné diagramy", slovak.AnalysisTitle(AnalysisIds.ControlCharts, "Control Charts"));
        var methods = new[] { AnalysisIds.ControlCharts, AnalysisIds.MultivariateControlCharts, AnalysisIds.PropensityScoreMatching };
        foreach (var id in methods)
        {
            Assert.IsTrue(catalog.TryGet(id, out var descriptor));
            Assert.IsNotNull(editors.Create(descriptor!)?.Draft);
            var choice = menu.Groups.SelectMany(group => group.Methods).Single(item => item.AnalysisId == id);
            Assert.IsTrue(choice.CanEdit);
            var command = GeneratedRibbonCommands.All.Single(item => item.CatalogKey == choice.Key);
            Assert.IsTrue(command.WindowsId.Length > 0);
            Assert.IsTrue(menu.Search(english.AnalysisTitle(id, descriptor!.DisplayName), english).Any(item => item.AnalysisId == id));
        }
        CollectionAssert.AreEquivalent(methods.Take(2).ToArray(), menu.Search("regulacne diagramy", slovak).Select(item => item.AnalysisId).ToArray());
        Assert.AreEqual(AnalysisIds.PropensityScoreMatching, menu.Search("parovanie propensity", slovak).Single().AnalysisId);
    }

    [TestMethod]
    public void PagedSpcRouteRetainsPanelsAndRefusesWrongMethodFamily()
    {
        var source = ShewhartRange();
        using var draft = new SpcOptionDraft(new SpcWorksheetOptions { Chart = SpcChartType.XBarR });
        draft.SetNumber("sigma", "3,25", CultureInfo.GetCultureInfo("sk-SK"), value => draft.Settings.SigmaMultiplier = value!.Value);
        var options = draft.Capture(true, "sk");
        var request = SpcWorkerContract.Prepare(AnalysisIds.ControlCharts, source, options);
        var decoded = SpcWorkerContract.DecodeFragments(Wire(request));
        Assert.AreEqual("Rates '26", decoded.Source.WorksheetName);
        Assert.AreEqual(12, decoded.Source.StartRow);
        Assert.AreEqual("sk", decoded.Options.Culture);
        Assert.AreEqual(3.25, decoded.Options.SigmaMultiplier);
        var output = SpcWorkerContract.Compute(decoded);
        var plots = output.Artifacts.OfType<OutputPlotArtifact>().ToArray();
        Assert.AreEqual(2, plots.Length);
        Assert.IsTrue(plots.All(PortableWorksheetCharts.Supports));
        Assert.IsTrue(output.Artifacts.OfType<OutputTableArtifact>().Any(table => table.Id == "spc-chart-data"));
        var wrong = SpcWorkerContract.Compute(decoded with { Method = AnalysisIds.MultivariateControlCharts });
        var failure = wrong.Artifacts.OfType<OutputDiagnosticArtifact>().Single();
        Assert.AreEqual("spc-chart-family", failure.Code);
        StringAssert.Contains(failure.Message, "diagramu");
        Assert.IsFalse(wrong.Artifacts.OfType<OutputTableArtifact>().Any());
    }

    [TestMethod]
    public void ProcessChartPublicationRespectsHelperAllowanceAndImageConsent()
    {
        var source = ShewhartRange();
        var options = new SpcWorksheetOptions { Chart = SpcChartType.XBarR };
        var document = SpcWorkerContract.Compute(new(1, AnalysisIds.ControlCharts, source, options, false));
        var full = Charts(document, 10_000, allowImage: false);
        Assert.AreEqual(2, full.Plots.Count);
        Assert.IsTrue(full.Plots.All(plot => plot.Renderer == PortableWorksheetCharts.NativeId));
        var needed = full.Plots.Sum(plot => plot.Scatter!.HelperPositions!.Value);
        Assert.IsTrue(needed > 0);
        var held = Charts(document, needed - 1, allowImage: false);
        Assert.AreEqual(1, held.Plots.Count);
        Assert.IsTrue(held.Outcomes.Any(outcome => outcome.MessageKey == "PortableChartBudget"));

        options.ShowPointLabels = true;
        var labeled = SpcWorkerContract.Compute(new(1, AnalysisIds.ControlCharts, source, options, false));
        Assert.AreEqual(0, Charts(labeled, 10_000, allowImage: false).Plots.Count);
        var images = Charts(labeled, 10_000, allowImage: true);
        Assert.AreEqual(2, images.Plots.Count);
        Assert.IsTrue(images.Plots.All(plot => plot.Renderer == PortableWorksheetCharts.ImageId));
    }

    [TestMethod]
    public void PagedMatchingOptionsRoundTripAndValidationHonorsCancellation()
    {
        var source = MatchingRange();
        using var draft = new PsmOptionDraft(0.05)
        {
            ScoreMethod = PsmScoreMethod.Supplied, Score = "2", Outcome = "3", Seed = "871", Id = "4",
            CaliperScale = PsmCaliperScale.RawPropensityScore
        };
        draft.SetCaliper("0,25", CultureInfo.GetCultureInfo("sk-SK"));
        var request = PsmWorkerContract.Prepare(source, draft.Capture(true, "sk"));
        var decoded = PsmWorkerContract.DecodeFragments(Wire(request));
        Assert.AreEqual(1, decoded.Options.ScoreColumn);
        Assert.AreEqual(3, decoded.Options.IdColumn);
        Assert.AreEqual(871, decoded.Options.Seed);
        Assert.AreEqual("sk", decoded.Options.Culture);
        Assert.AreEqual(.25, decoded.Options.Caliper);
        var output = PsmWorkerContract.Compute(decoded);
        var faults = output.Artifacts.OfType<OutputDiagnosticArtifact>().Where(item => item.Severity == OutputDiagnosticSeverity.Fault).ToArray();
        Assert.AreEqual(0, faults.Length, string.Join(" | ", faults.Select(fault => $"{fault.Code} {fault.Message}")));
        Assert.IsTrue(output.Artifacts.OfType<OutputTableArtifact>().Any());
        Assert.IsNotNull(PortableWorksheetCharts.Preview(output.Artifacts.OfType<OutputPlotArtifact>().Single(plot => plot.Id == "psm-love"), null));
        var tableOnlyLove = Charts(output, 10_000, allowImage: false);
        Assert.IsFalse(tableOnlyLove.Plots.Any(plot => plot.ArtifactId == "psm-love"));
        Assert.AreEqual(PortableWorksheetCharts.NativeId, tableOnlyLove.Plots.Single(plot => plot.ArtifactId == "psm-score-distribution").Renderer);
        var imageLove = Charts(output, 10_000, allowImage: true).Plots.Single(plot => plot.ArtifactId == "psm-love");
        Assert.AreEqual(PortableWorksheetCharts.ImageId, imageLove.Renderer);
        using var cancel = new CancellationTokenSource();
        cancel.Cancel();
        Assert.ThrowsException<OperationCanceledException>(() => PsmWorkerContract.Compute(decoded with { ValidateOnly = true }, cancel.Token));
    }

    [TestMethod]
    public async Task OptionalMatchingValidationRejectsDuplicateRoleWithoutOutput()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.PropensityScoreMatching);
        using var draft = new PsmOptionDraft(0.05) { ScoreMethod = PsmScoreMethod.Supplied, Score = "1" };
        await using var workbook = new AnalysisPilotTests.Workbook(MatchingRange());
        var host = new AnalysisPilotTests.Host();
        await using var pilot = new AnalysisPilotState(descriptor, draft, workbook, host);
        await pilot.ValidateAsync();
        Assert.AreEqual("input.validation-failed", pilot.Code);
        Assert.IsFalse(pilot.CanRequestWrite);
        Assert.IsTrue(pilot.Preview?.Issues.Any(issue => issue.Code.StartsWith("psm.", StringComparison.Ordinal)));
        await pilot.WriteResultsAsync();
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public void OmittedMultivariateOptionsResolveToProcessChartDefaults()
    {
        var source = Range(["X", "Y"], [[0, 0], [1, 0], [0, 1], [1, 2], [2, 1], [2, 2], [1, 1], [2, 3]]);
        var report = SharedAnalysisApplicationService.RunDocument(AnalysisIds.MultivariateControlCharts, source, null);
        Assert.AreEqual(0, report.Faults.Count, string.Join(" | ", report.Faults.Select(fault => fault.Message)));
        Assert.IsTrue(OutputDocument.FromPreparedAnalysis(report).Artifacts.OfType<OutputPlotArtifact>().Any());
    }

    [TestMethod]
    [DataRow(AnalysisIds.ControlCharts)]
    [DataRow(AnalysisIds.MultivariateControlCharts)]
    [DataRow(AnalysisIds.PropensityScoreMatching)]
    public async Task TruncatedSelectionNeverBindsOrPublishes(string id)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var source = ShewhartRange();
        await using var workbook = new AnalysisPilotTests.Workbook(source) { Admission = new(7, 3, 12) };
        var host = new AnalysisPilotTests.Host();
        await using var pilot = new AnalysisPilotState(descriptor, draft, workbook, host);
        await pilot.RunAsync();
        Assert.AreEqual("input.process-matching-complete-range", pilot.Code);
        Assert.IsFalse(pilot.Current);
        Assert.IsFalse(pilot.RequiresInputConsent);
        Assert.AreEqual(0, host.Pins);
        await pilot.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    [DataRow(AnalysisIds.ControlCharts)]
    [DataRow(AnalysisIds.PropensityScoreMatching)]
    public async Task ReportSurvivesDeniedOutputAndDestinationChangeAndChecksSourceAtConfirmation(string id)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        var matching = id == AnalysisIds.PropensityScoreMatching;
        using AnalysisOptionDraft draft = matching
            ? new PsmOptionDraft(0.05) { ScoreMethod = PsmScoreMethod.Supplied, Score = "2", Outcome = "3", Id = "4" }
            : new SpcOptionDraft(new SpcWorksheetOptions { Chart = SpcChartType.XBarR });
        await using var workbook = new AnalysisPilotTests.Workbook(matching ? MatchingRange() : ShewhartRange());
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var pilot = new AnalysisPilotState(descriptor, draft, workbook, host);
        await pilot.RunAsync();
        Assert.AreEqual("analysis.completed", pilot.Code);
        Assert.IsTrue(pilot.CanRequestWrite);
        var report = pilot.Tables;
        await pilot.InspectAsync();
        Assert.IsTrue(pilot.CanWrite);
        await pilot.WriteAsync(false);
        Assert.AreEqual("output.cancelled", pilot.Code);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreSame(report, pilot.Tables);
        pilot.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A2", "Phase 09 results");
        await pilot.InspectAsync();
        Assert.IsTrue(pilot.CanWrite);
        Assert.AreEqual(1, workbook.Reads);
        Assert.AreEqual(1, host.Pins);
        host.CheckCode = "input.preview-stale";
        await pilot.WriteAsync(true);
        Assert.AreEqual("output.consent-stale", pilot.Code);
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsFalse(pilot.Current);

        host.CheckCode = "workbook.ok";
        await pilot.RunAsync();
        Assert.AreEqual("analysis.completed", pilot.Code);
        Assert.AreEqual(2, workbook.Reads);
        await pilot.InspectAsync();
        await pilot.WriteAsync(true);
        Assert.AreEqual("output.completed", pilot.Code);
        Assert.AreEqual(1, workbook.Writes);
        Assert.IsTrue(workbook.Plan?.Tables.Count > 0);
    }

    private static ReadOnlySequence<byte> Wire(WorksheetWorkerRequest request) =>
        new(Encoding.UTF8.GetBytes(request.EncodeStandalone()));

    private static PortableWorksheetCharts.Plan Charts(OutputDocument document, long allowance, bool allowImage)
    {
        var (target, plan, prefix) = MixedChartPublicationTests.Output(document);
        return PortableWorksheetCharts.Prepare(prefix, target, plan, "phase09", new("workbook.ok", "OfficeOnline", true, true, true),
            allowance, allowImage, null, ChartPlacement.Below, default);
    }

    private static SpreadsheetRangeData ShewhartRange() => Range(["M1", "M2", "M3"], [[1, 2, 3], [2, 3, 4], [3, 4, 5]]);

    private static SpreadsheetRangeData MatchingRange() => Range(["Treatment", "Score", "Outcome", "Subject", "Baseline"],
        [[1, .2, 8, 12, 4], [0, .18, 5, 13, 3], [1, .8, 13, 15, 7], [0, .77, 9, 16, 8], [0, .46, 2, 18, 6]]);

    private static SpreadsheetRangeData Range(string[] headings, double[][] values)
    {
        var range = new SpreadsheetRangeData
        {
            WorkbookId = "phase09-workbook", WorksheetId = "phase09-sheet", WorkbookName = "Example.xlsx",
            WorksheetName = "Rates '26", StartColumn = 1, StartRow = 12, ColumnCount = headings.Length,
            RowCount = 1 + values.Length, Address = $"A12:{(char)('A' + headings.Length - 1)}{12 + values.Length}"
        };
        range.Rows.Add(headings.Select(SpreadsheetCellValue.TextCell).ToList());
        range.Rows.AddRange(values.Select(row => row.Select(value => SpreadsheetCellValue.NumberCell(value)).ToList()));
        return range;
    }

}
