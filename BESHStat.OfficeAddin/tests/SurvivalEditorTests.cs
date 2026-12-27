using System.Xml.Linq;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SurvivalEditorTests
{
    [DataTestMethod]
    [DataRow("en-GB", "Status range (1 = event, 0 = censored)", "Survival")]
    [DataRow("sk-SK", "Rozsah stavov (1 = udalosť, 0 = cenzorované)", "Analýza prežitia")]
    public async Task DiscoveryAndRoleControlsUseTheSelectedLocale(string locale, string coding, string category)
    {
        await using var services = AnalysisComponentTests.Services()
            .AddSingleton<IOfficeWorkspaceBrowser>(new OfficePreferenceTests.Browser(locale))
            .AddSingleton<IOfficePreferenceStorage>(new OfficePreferenceTests.Storage
            {
                Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
            }).BuildServiceProvider();
        await services.GetRequiredService<OfficeStrings>().InitializeAsync();
        await using var renderer = new AnalysisComponentTests.EventRenderer(services);
        await renderer.Mount<AnalysisShell>(ParameterView.FromDictionary(new Dictionary<string, object?>
        {
            [nameof(AnalysisShell.HostAvailable)] = true
        }));
        await renderer.Choose(AnalysisIds.KaplanMeier);
        Assert.AreEqual(category, renderer.Options("analysis-group").Single(option => option.Value == "Survival Analysis").Label);
        foreach (var id in new[] { "survival-time-reference", "survival-status-reference", "survival-group-reference", "analysis-alpha",
            "survival-weight", "survival-time-units" })
            Assert.IsTrue(renderer.Labelled(id), id);
        foreach (var id in new[] { "survival-detailed-table", "survival-median-ci", "survival-fixed-time" })
            Assert.IsTrue(renderer.Has("id", id), id);
        Assert.AreEqual(coding, renderer.Attribute("for", "survival-status-reference", "text"));
        Assert.IsFalse(renderer.Has("id", "survival-stratum-reference"));
        Assert.AreEqual(5, renderer.Options("survival-weight").Count);
        await renderer.Change("analysis-method", AnalysisIds.SurvivalLogRank);
        Assert.IsTrue(renderer.Labelled("survival-stratum-reference"));
        Assert.IsFalse(renderer.Has("id", "spec-toggle"));
    }

    [TestMethod]
    public async Task PinnedPhysicalRolesAndOneCurveSurviveDestinationChangeAndRefusal()
    {
        var sources = new[] {
            Column(8, 2, "Time", 1, 2, 2, 4, 1, 2, 3, 4),
            Column(8, 4, "Status", 1, 1, 0, 0, 0, 1, 1, 1),
            Column(8, 6, "Group", "A", "A", "A", "A", "B", "B", "B", "B")
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.KaplanMeier);
        using var draft = (SurvivalOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        var host = SourceHost(sources);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        state.SurvivalTimeReference.Edit("Input!B8:B16");
        state.SurvivalStatusReference.Edit("Input!D8:D16");
        state.SurvivalGroupReference.Edit("Input!F8:F16");

        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(1, host.AgreementReads);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(8, state.Preview!.Survival!.Admitted);
        var completed = state.PreparedDocument;
        var plot = state.Plots.Single();
        var curve = plot.Data.KaplanMeier.Geometry.Single(series => series.Group == "A" && series.Role == KaplanMeierSeriesRole.Survival);
        Assert.AreEqual(4d, curve.Times[^1]);
        Assert.AreEqual(.5, curve.Probabilities[^1]);
        var preview = state.PreviewPlot(plot)!;
        Assert.IsNull(preview.Scatter);
        var svg = XDocument.Parse(preview.Svg);
        XNamespace ns = "http://www.w3.org/2000/svg";
        Assert.IsTrue(svg.Descendants(ns + "path").Any(path => path.Attribute("d")!.Value.StartsWith("M ", StringComparison.Ordinal)));
        Assert.IsFalse(svg.Descendants().Attributes("stroke-dasharray").Any(attribute => attribute.Value.Length == 0));
        Assert.AreEqual(0, workbook.Writes);

        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!J1", "Results");
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsTrue(state.CanWrite);
        await state.WriteAsync(false);
        Assert.AreEqual(0, workbook.Writes);
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!M5", "Results");
        state.SetChartPlacement(ChartPlacement.Right);
        await state.RunAsync();
        Assert.AreSame(completed, state.PreparedDocument);
        Assert.AreEqual(1, host.AgreementReads);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual(ChartPlacement.Right, host.Plots.Single().Placement);
        Assert.AreEqual(preview.Svg, host.Plots.Single().Svg);
        await state.WriteAsync(true);
        Assert.AreEqual(1, workbook.Writes);

        draft.Weight = SurvivalWeight.TaroneWare;
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanWrite);
    }

    [TestMethod]
    public async Task PortableWriterRetainsTypedCurveAndGroupLegend()
    {
        var sources = new[] {
            Column(8, 2, "Time", 0, 0, 0, 4, 5, 6, 0, 1, 4, 5, 6),
            Column(8, 4, "Status", 0, 1, 1, 0, 0, 1, 0, 1, 1, 0, 1),
            Column(8, 6, "Group", "\u017d", "\u017d", "\u017d", "\u017d", "\u017d", "\u017d", "A", "A", "A", "A", "A")
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.KaplanMeier);
        using var draft = (SurvivalOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.PlotConfidenceIntervals = true;
        draft.ShowLegend = true;
        draft.DisplayTitle = false;
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        var host = new PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true))
        {
            AgreementRead = SourceHost(sources).AgreementRead
        };
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        state.SurvivalTimeReference.Edit("Input!B8:B19");
        state.SurvivalStatusReference.Edit("Input!D8:D19");
        state.SurvivalGroupReference.Edit("Input!F8:F19");
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var document = ChartDocumentProjection.Capture("office-kaplan-meier", state.Plots);
        Assert.AreEqual(143, document.Charts[0].Series.Sum(series => series.Points.Count));
        PortableChartTests.Capture("office-kaplan-meier", document);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        var chart = host.Plots.Single();
        Assert.AreEqual("office.xy", chart.Renderer);
        Assert.AreEqual(false, chart.Scatter!.DisplayTitle);
        Assert.AreEqual(true, chart.Scatter.ShowLegend);
        Assert.AreEqual(5, chart.Scatter.Series.Where(series => series.Plus).Sum(series => series.X.Length));
        await state.WriteAsync();
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(1, host.AgreementReads);
    }

    [TestMethod]
    public async Task StatusIsRejectedAtTheOriginalColumnEvenWhenOmissionsAreEnabled()
    {
        var sources = new[] { Column(15, 2, "Time", 0, 4), Column(15, 5, "Status", .5, 0) };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.KaplanMeier);
        using var draft = (SurvivalOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.SkipIncomplete = true;
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        var host = SourceHost(sources);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        state.SurvivalTimeReference.Edit("Input!B15:B17");
        state.SurvivalStatusReference.Edit("Input!E15:E17");
        await state.RunAsync();
        Assert.AreEqual("input.validation-failed", state.Code);
        var issue = state.Preview!.Issues.Single(item => item.Code == "survival.status");
        Assert.AreEqual(16, issue.WorksheetRow);
        Assert.AreEqual(5, issue.WorksheetColumn);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
        Assert.AreEqual(0, workbook.Writes);
    }

    private static SpreadsheetRangeData Column(int row, int column, params object[] values)
    {
        var letter = SpreadsheetRangeAddress.ColumnLetters(column);
        return new()
        {
            WorksheetName = "Input", WorksheetId = "sheet-1", StartRow = row, StartColumn = column,
            RowCount = values.Length, ColumnCount = 1, Address = $"{letter}{row}:{letter}{row + values.Length - 1}",
            Rows = values.Select(value => new List<SpreadsheetCellValue>
            {
                value is string text ? new() { Kind = SpreadsheetCellKind.Text, TextValue = text }
                    : new() { Kind = SpreadsheetCellKind.Number, NumberValue = Convert.ToDouble(value) }
            }).ToList()
        };
    }

    private static AnalysisPilotTests.Host SourceHost(SpreadsheetRangeData[] sources) => new()
    {
        Occupancy = OutputOccupancy.Occupied,
        AgreementRead = (references, paired, _) =>
        {
            Assert.IsTrue(paired);
            CollectionAssert.AreEqual(sources.Select(source => source.Address).ToArray(),
                references.Select(reference => reference.Reference.Address).ToArray());
            return Task.FromResult<PairedSourceReply?>(new()
            {
                Code = "workbook.ok", SessionIdentity = "session", SourceToken = "source", WorkbookIdentity = "input-workbook",
                Parts = sources.Select(source => new PairedSourcePart
                {
                    Metadata = new() { WorksheetId = source.WorksheetId, WorksheetName = source.WorksheetName, Address = source.Address,
                        StartRow = source.StartRow, StartColumn = source.StartColumn, RowCount = source.RowCount, ColumnCount = 1 },
                    Rows = source.Rows.Select(row => row.Select(cell => new CellReply
                    {
                        Kind = cell.Kind, TextValue = cell.TextValue, NumberValue = cell.NumberValue,
                        NumberFormat = cell.NumberFormat, NativeErrorCode = cell.NativeErrorCode
                    }).ToList()).ToList()
                }).ToList()
            });
        }
    };
}
