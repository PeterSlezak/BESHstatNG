using System.Globalization;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class DumbbellPaneHeadingTests
{
    private const double NumericTolerance = 1e-12;

    [TestMethod]
    public async Task SingleHeaderlessObservationSurvivesPrimaryHeadings()
    {
        await using var pane = new Pane(mainHeadings: true, eventHeadings: false);
        await pane.State.ValidateAsync();
        Save("gc3-owner-validation.json", pane.Capture());
        Assert.AreEqual("workbook.ok", pane.State.Code, "One headerless observation is a complete input group.");
        Assert.IsTrue(pane.State.Preview?.Valid == true, pane.State.Code);
        await pane.State.RunAsync();
        AssertObservation(pane, 3.5);
        var plot = pane.State.Plots.Single();
        Assert.IsTrue(GraphicsSvg.IsNative(plot));
        var chart = PortableWorksheetCharts.Compose(plot.Data.PreparedXY, legendEntries: true);
        Assert.IsNotNull(chart);
        CollectionAssert.AreEqual(new[] { 2d, 5d }, chart.Series.Single(series => series.SeriesId == "connector-2").X);
        CollectionAssert.AreEqual(new[] { 5d, 2d }, chart.Series.Single(series => series.SeriesId == "connector-3").X);
        CollectionAssert.AreEqual(new[] { 2d }, chart.Series.Single(series => series.SeriesId == "observations").Y);
        Save("gc3-owner-result.json", new { capture = pane.Capture(), observation = new { category = "A", row = 8, value = chart.Series.Single(series => series.SeriesId == "observations").X.Single() }, chart });
        SaveText("gc3-owner-document.json", PortableOutputCodec.WriteDocument(pane.State.PreparedDocument!));
    }

    [TestMethod]
    [DataRow(false, false)]
    [DataRow(false, true)]
    [DataRow(true, true)]
    public async Task OtherHeadingCombinationsPreserveRows(bool mainHeadings, bool eventHeadings)
    {
        var dateSerials = !mainHeadings && eventHeadings;
        await using var pane = new Pane(mainHeadings, eventHeadings, dateSerials: dateSerials);
        await pane.State.ValidateAsync();
        Assert.AreEqual("workbook.ok", pane.State.Code);
        await pane.State.RunAsync();
        AssertObservation(pane, 3.5);
        Assert.AreEqual(6 + (mainHeadings ? 3 : 0) + 2 + (eventHeadings ? 2 : 0), pane.Raw.PayloadCells);
        Assert.AreEqual(mainHeadings ? 1 : 2, pane.Host.Sources![0].Snapshot.StartRow);
        Assert.AreEqual(eventHeadings ? 7 : 8, pane.Host.Sources[3].Snapshot.StartRow);
        Assert.AreEqual("First", Table(pane, "dumbbell-pairs")[0, 5]);
        Assert.AreEqual(eventHeadings ? "Observation value" : "Observations", Table(pane, "dumbbell-events")[0, 4]);
        if (dateSerials)
        {
            var options = Table(pane, "dumbbell-options");
            Assert.AreEqual("Serial days", options[Enumerable.Range(1, options.GetLength(0) - 1).Single(row => Equals(options[row, 0], "Units")), 1]);
            Assert.AreEqual("Excel1900", options[Enumerable.Range(1, options.GetLength(0) - 1).Single(row => Equals(options[row, 0], "Date system")), 1]);
            Assert.IsFalse(GraphicsSvg.IsNative(pane.State.Plots.Single()));
        }
        Save($"gc3-headings-{mainHeadings}-{eventHeadings}.json", pane.Capture());
    }

    [TestMethod]
    public async Task HeaderOnlyAndAbsentEventsRemainDistinct()
    {
        await using (var headerOnly = new Pane(mainHeadings: false, eventHeadings: true, eventRows: 0))
        {
            await headerOnly.State.ValidateAsync();
            AssertNoAcquisition(headerOnly);
            Save("gc3-header-only.json", headerOnly.Capture());
        }
        await using (var absent = new Pane(mainHeadings: true, eventHeadings: true, selectEvents: false))
        {
            await absent.State.RunAsync();
            Assert.AreEqual("analysis.completed", absent.State.Code);
            Assert.AreEqual(3, Table(absent, "dumbbell-pairs").GetLength(0));
            Assert.IsFalse(absent.State.PreparedDocument!.Artifacts.Any(item => item.Id == "dumbbell-events"));
            Assert.AreEqual(9, absent.Raw.PayloadCells);
            Save("gc3-absent-events.json", absent.Capture());
        }
    }

    [TestMethod]
    [DataRow(false, 0, false)]
    [DataRow(false, 2, true)]
    [DataRow(true, 2, false)]
    [DataRow(true, 4, true)]
    public async Task TruncatedObservationRangeRequiresDataBeyondItsHeadings(bool eventHeadings, int remaining, bool admitsEvent)
    {
        await using var pane = new Pane(mainHeadings: true, eventHeadings, eventRows: 2, allowance: 9 + remaining);
        await pane.State.ValidateAsync();
        var initial = pane.Capture();
        Save($"gc3-truncation-{eventHeadings}-{remaining}-before.json", initial);
        if (!admitsEvent)
        {
            AssertNoAcquisition(pane);
            return;
        }

        Assert.AreEqual("input.truncation-confirmation-required", pane.State.Code);
        Assert.IsTrue(pane.State.RequiresInputConsent);
        Assert.IsFalse(pane.State.CanRun);
        Assert.IsNull(pane.State.PreparedDocument);
        Assert.AreEqual(9 + remaining, pane.Raw.PayloadCells);
        Assert.AreEqual(eventHeadings ? 2 : 1, pane.Host.Sources![3].Snapshot.RowCount);
        Assert.AreEqual(eventHeadings ? 7 : 8, pane.Host.Sources[3].Snapshot.StartRow);
        StringAssert.Contains(pane.State.InputTruncationNotice!, eventHeadings ? "2 of 3" : "1 of 2");

        await pane.State.ConfirmReducedInputAsync(true);
        Assert.IsFalse(pane.State.RequiresInputConsent);
        Assert.IsTrue(pane.State.Preview?.Valid == true, pane.State.Code);
        await pane.State.RunAsync();
        AssertObservation(pane, 3.5);
        Assert.AreEqual(9 + remaining, pane.Raw.PayloadCells);
        Save($"gc3-truncation-{eventHeadings}-{remaining}-after.json", pane.Capture());
    }

    [TestMethod]
    public async Task ReusedCellsArePinnedOnceAndBlankRowsStayExcluded()
    {
        await using (var overlap = new Pane(mainHeadings: true, eventHeadings: false, allowance: 9, reuseMainCells: true))
        {
            await overlap.State.RunAsync();
            AssertObservation(overlap, 2, expectedEventRow: 2, eventCategoryCell: "Input!A2", eventValueCell: "Input!B2");
            Assert.AreEqual(9, overlap.Raw.PayloadCells);
            Assert.AreEqual(3, overlap.Host.Sources!.Count);
            Save("gc3-overlap.json", overlap.Capture());
        }
        await using (var blank = new Pane(mainHeadings: true, eventHeadings: false, blankEvents: true))
        {
            await blank.State.RunAsync();
            Assert.AreEqual("analysis.completed", blank.State.Code);
            var events = Table(blank, "dumbbell-events");
            Assert.AreEqual(2, events.GetLength(0));
            Assert.AreEqual(8, Convert.ToInt32(events[1, 0]));
            Assert.IsNull(events[1, 4]);
            Assert.AreEqual("Incomplete observation", events[1, 9]);
            var chart = blank.State.Plots.Single().Data.PreparedXY;
            Assert.IsFalse(chart.Series.Any(series => series.Id == "observations"));
            Save("gc3-blank.json", blank.Capture());
        }
    }

    private static void AssertNoAcquisition(Pane pane)
    {
        Assert.AreEqual("graphics.no-data", pane.State.Code);
        Assert.IsFalse(pane.State.RequiresInputConsent);
        Assert.IsNull(pane.State.PreparedDocument);
        Assert.IsNull(pane.Host.Sources);
        Assert.AreEqual(0, pane.Raw.PayloadCells);
        Assert.AreEqual(0, pane.Raw.Writes);
    }

    private static void AssertObservation(Pane pane, double expected, int expectedEventRow = 8,
        string eventCategoryCell = "Input!E8", string eventValueCell = "Input!F8")
    {
        Assert.AreEqual("analysis.completed", pane.State.Code);
        Assert.AreEqual(0, pane.Raw.Writes);
        var pairs = Table(pane, "dumbbell-pairs");
        Assert.AreEqual(3, pairs.GetLength(0));
        Assert.AreEqual(2, Convert.ToInt32(pairs[1, 0]));
        Assert.AreEqual(3, Convert.ToInt32(pairs[2, 0]));
        Assert.AreEqual(3d, Convert.ToDouble(pairs[1, 8]), NumericTolerance);
        Assert.AreEqual(-3d, Convert.ToDouble(pairs[2, 8]), NumericTolerance);
        var events = Table(pane, "dumbbell-events");
        Assert.AreEqual(2, events.GetLength(0));
        Assert.AreEqual(expectedEventRow, Convert.ToInt32(events[1, 0]));
        Assert.AreEqual(eventCategoryCell, events[1, 1]);
        Assert.AreEqual("A", events[1, 2]);
        Assert.AreEqual(eventValueCell, events[1, 3]);
        Assert.AreEqual(expected, Convert.ToDouble(events[1, 4]), NumericTolerance);
        Assert.AreEqual(2, Convert.ToInt32(events[1, 5]));
        Assert.AreEqual("Admitted", events[1, 9]);
    }

    private static object?[,] Table(Pane pane, string id) =>
        pane.State.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().Single(item => item.Id == id).Model.Values;

    private static void Save(string name, object value) => SaveText(name, JsonSerializer.Serialize(value, new JsonSerializerOptions
    {
        WriteIndented = true
    }));

    private static void SaveText(string name, string content)
    {
        if (Environment.GetEnvironmentVariable("BESH_GC_EVIDENCE") is not { Length: > 0 } directory) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, name), content);
    }

    private sealed class Pane : IAsyncDisposable
    {
        private readonly WorkbookAdapter workbook;
        private readonly GraphicsDraft draft;
        internal readonly WorkbookAdapterTests.Transport Raw;
        internal readonly TrackingHost Host = new();
        internal readonly AnalysisPilotState State;

        internal Pane(bool mainHeadings, bool eventHeadings, int eventRows = 1, int? allowance = null,
            bool selectEvents = true, bool reuseMainCells = false, bool blankEvents = false, bool dateSerials = false)
        {
            var cells = new Dictionary<(int Row, int Column), object>
            {
                [(1, 1)] = "Category", [(1, 2)] = "First", [(1, 3)] = "Second",
                [(2, 1)] = "A", [(2, 2)] = 2d, [(2, 3)] = 5d,
                [(3, 1)] = "B", [(3, 2)] = 5d, [(3, 3)] = 2d,
                [(7, 5)] = "Observation category", [(7, 6)] = "Observation value",
                [(9, 5)] = "B", [(9, 6)] = 4d
            };
            if (!blankEvents)
            {
                cells.Add((8, 5), "A");
                cells.Add((8, 6), 3.5d);
            }
            Raw = new()
            {
                ReadReference = reference => (new RangeMetadata
                {
                    WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName, Address = reference.Address,
                    StartRow = reference.StartRow, StartColumn = reference.StartColumn,
                    RowCount = reference.RowCount, ColumnCount = reference.ColumnCount
                }, Enumerable.Range(reference.StartRow, reference.RowCount).Select(row =>
                    Enumerable.Range(reference.StartColumn, reference.ColumnCount)
                        .Select(column => Reply(cells.GetValueOrDefault((row, column)))).ToList()).ToList())
            };
            workbook = new(new WorkbookAdapterTests.Ready(), Raw);
            Assert.IsTrue(new AnalysisNavigationCatalog().TryGet(AnalysisIds.DumbbellPlot, out var descriptor));
            draft = (GraphicsDraft)new AnalysisEditorRegistry().Create(descriptor!)!.Draft;
            draft.Headings = mainHeadings;
            void Edit(string key, string value) => draft.Edit(draft.Profile.Settings.Single(setting => setting.Key == key), value);
            Edit("eventHeadings", eventHeadings ? "true" : "false");
            if (dateSerials) Edit("basis", "1900");
            Edit("categoryLabels", "false");
            Edit("horizontalGrid", "false");
            Edit("min", "0");
            Edit("max", "6");
            Edit("step", "2");
            var preferences = PreferenceSnapshot.Normalize(new PreferenceData
            {
                WorksheetInputCells = allowance?.ToString(CultureInfo.InvariantCulture)
            }).Snapshot;
            State = new(descriptor!, draft, workbook, Host, preferences: preferences);
            var first = mainHeadings ? 1 : 2;
            var eventStart = eventHeadings ? 7 : 8;
            var eventLast = 7 + eventRows;
            State.GraphicsReferences[0].Edit($"'Input'!A{first}:A3");
            State.GraphicsReferences[1].Edit($"'Input'!B{first}:B3");
            State.GraphicsReferences[2].Edit($"'Input'!C{first}:C3");
            if (selectEvents)
            {
                State.GraphicsReferences[3].Edit(reuseMainCells ? "'Input'!A2" : Range("E", eventStart, eventLast));
                State.GraphicsReferences[4].Edit(reuseMainCells ? "'Input'!B2" : Range("F", eventStart, eventLast));
            }
        }

        private static string Range(string column, int first, int last) =>
            first == last ? $"'Input'!{column}{first}" : $"'Input'!{column}{first}:{column}{last}";

        private static CellReply Reply(object? value) => new()
        {
            Kind = value is double ? SpreadsheetCellKind.Number :
                value is string ? SpreadsheetCellKind.Text : SpreadsheetCellKind.Blank,
            NumberValue = value is double number ? number : 0,
            TextValue = value as string ?? "",
            NumberFormat = "General",
            NativeErrorCode = ""
        };

        internal object Capture() => new
        {
            State.Code,
            State.RequiresInputConsent,
            State.InputTruncationNotice,
            Raw.PayloadCells,
            Raw.Writes,
            HasDocument = State.PreparedDocument is not null,
            Ranges = Host.Sources?.Select(part => new
            {
                part.Snapshot.Address, part.Snapshot.StartRow, part.Snapshot.StartColumn, part.Snapshot.RowCount, part.Snapshot.ColumnCount
            }).ToArray()
        };

        public async ValueTask DisposeAsync()
        {
            await State.DisposeAsync();
            await workbook.DisposeAsync();
            draft.Dispose();
        }
    }

    private sealed class TrackingHost() : PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", true, true, true)),
        IWorksheetPrefixSourceHost, IGraphicsSourceHost
    {
        public Task<PilotReply?> PinWorksheetPrefixesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token) =>
            throw new AssertFailedException("Graphics requires the graphics lease.");

        public Task<PilotReply?> PinGraphicsSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token)
        {
            Sources = sources;
            return Task.FromResult<PilotReply?>(new() { Code = "workbook.ok", SourceToken = "pinned-dumbbell", SessionIdentity = "session-dumbbell",
                WorkbookIdentity = "workbook-dumbbell", WorkbookDisplayName = "Dumbbell.xlsx" });
        }
    }
}
