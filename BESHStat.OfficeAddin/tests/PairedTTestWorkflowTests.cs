using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class PairedTTestWorkflowTests
{
    private static IAnalysisDescriptor Descriptor => AnalysisCatalog.GetById(AnalysisIds.PairedTTest);
    internal static SpreadsheetRangeData[] WorkedPair() =>
    [
        Column(1, 20, "Before", 10d, 20d, null, 40d, 50d, 60d),
        Column(11, 20, "After", 7d, null, 32d, 42d, 45d, 58d)
    ];

    [DataTestMethod]
    [DataRow("missing", 4, 2, 2.943920288775949, 1.4719601443879744, 1.3587324409735149, .2673671682073266)]
    [DataRow("offset", 4, 1.5, 1.9148542155126762, .9574271077563381, 1.5666989036012806, .21516994256955002)]
    [DataRow("whole", 2, 5.5, 4.949747468305833, 3.5, 1.5714285714285716, .36079102545387204)]
    [DataRow("outlier", 5, 12, 21.27204738618265, 9.513148795220225, 1.2614119949463278, .27571046905793534)]
    public async Task PairedRangesPrepareExactReportGeometryAndConsentedTables(string fixture, int n,
        double mean, double sd, double se, double t, double p)
    {
        var sources = fixture switch
        {
            "offset" => new[] { Column(1, 20, 999d, 888d, 9d, 13d, 15d, 20d), Column(11, 22, 8d, 14d, 12d, 17d, 777d, 666d) },
            "whole" => new[] { Column(1, 1, "Before", 10d, null, 20d, 30d), Column(11, 1, "After", 8d, 6d, null, 21d) },
            "outlier" => new[] { Column(1, 20, 11d, 12d, 13d, 14d, 60d), Column(11, 20, 10d, 10d, 10d, 10d, 10d) },
            _ => WorkedPair()
        };
        var expectedRows = fixture switch
        {
            "offset" => new[] { 22, 23, 24, 25 },
            "whole" => new[] { 2, 5 },
            "outlier" => new[] { 20, 21, 22, 23, 24 },
            _ => new[] { 21, 24, 25, 26 }
        };
        using var draft = (PairedTTestOptionDraft)new AnalysisEditorRegistry().Create(Descriptor)!.Draft;
        Assert.IsTrue(draft.IncludeDescriptive);
        Assert.IsFalse(draft.IncludeDifferenceBoxPlot);
        draft.IncludeDifferenceBoxPlot = true;
        var host = HostFor(sources);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        if (fixture is "offset" or "outlier") state.SetInterpretation(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.None);
        if (fixture == "whole")
        {
            state.FirstPairedReference.Edit("Input!A:A");
            state.SecondPairedReference.Edit("Input!K:K");
        }
        else SetReferences(state, sources);
        await state.ValidateAsync();
        Assert.IsTrue(state.Preview!.Valid, state.Code);
        Assert.AreEqual(n, state.Preview.Paired!.Admitted);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, workbook.Reads, "Paired measurements never use separate generic reads.");
        Assert.AreEqual(1, host.PairedReads);
        if (fixture == "offset")
            CollectionAssert.AreEqual(new[] { 2, 2 }, state.InputNotices.Where(i => i.Code == "input.paired-overhang").Select(i => i.Count).ToArray());
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var plot = state.Plots.Single().Data!.PairedDifferences!;
        CollectionAssert.AreEqual(expectedRows, plot.SourceRows!);
        var differences = expectedRows.Select(row =>
            sources[0].Rows[row - sources[0].StartRow][0].NumberValue - sources[1].Rows[row - sources[1].StartRow][0].NumberValue).ToArray();
        CollectionAssert.AreEqual(differences, plot.Differences);
        Assert.IsTrue(plot.Axis.Min <= 0 && plot.Axis.Max >= 0);
        var summary = plot.Series.Groups[0].Aggregate;
        if (fixture == "missing")
            CollectionAssert.AreEqual(new[] { 0d, 2.5, 4 }, new[] { summary.LQuartile, summary.Median, summary.UQuartile });
        if (fixture == "outlier")
            CollectionAssert.AreEqual(new[] { 50d }, summary.LargeOutliers);

        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!M2", "Paired results");
        host.Occupancy = OutputOccupancy.Occupied;
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteAsync(true);
        var table = workbook.Plan!.Tables[0];
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.IsTrue(workbook.Consent!.Approved);
        Assert.AreEqual("Paired T-test", table.Cells[0].Value.TextValue);
        var expected = new[] { n, mean, sd, se, n - 1, t, p };
        for (int i = 0; i < expected.Length; i++)
            AssertWithinTolerance(expected[i], table.Cells.Single(c => c.Row == i + 1 && c.Column == 1).Value.NumberValue!.Value);
        var roleCell = table.Cells.Single(c => c.IsPValue);
        Assert.AreEqual(7, roleCell.Row);
        Assert.AreEqual(1, roleCell.Column);
        Assert.AreEqual(9, roleCell.Row + table.Bounds.StartRow);
        Assert.AreEqual(14, roleCell.Column + table.Bounds.StartColumn);
        Assert.AreEqual(workbook.Plan.PvalueNumberFormat, roleCell.NumberFormat);
        Assert.AreEqual(0, workbook.Reads);
        Capture(fixture, state, workbook.Plan, sources);
    }

    [TestMethod]
    public async Task PrimaryOnlyCanBeWrittenAtJ2WithoutTouchingTheSourceRanges()
    {
        var sources = WorkedPair();
        using var draft = new PairedTTestOptionDraft(new()) { IncludeDescriptive = false };
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, HostFor(sources));
        SetReferences(state, sources);
        await state.RunAsync();
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "Input!J2", "Paired results");
        await state.WriteResultsAsync();
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        var table = workbook.Plan!.Tables.Single();
        Assert.AreEqual(2, table.Bounds.StartRow);
        Assert.AreEqual(9, table.Bounds.EndRow);
        Assert.AreEqual(10, table.Bounds.StartColumn);
        Assert.AreEqual(11, table.Bounds.EndColumn);
        Capture("primary-j2", state, workbook.Plan, sources);
    }

    [DataTestMethod]
    [DataRow(false, false)] [DataRow(false, true)] [DataRow(true, false)] [DataRow(true, true)]
    public async Task SwappedRolesReflectTheDifferencePlotAndOptionsStayIndependent(bool descriptive, bool box)
    {
        var sources = WorkedPair();
        using var draft = new PairedTTestOptionDraft(new());
        draft.IncludeDescriptive = descriptive;
        draft.IncludeDifferenceBoxPlot = box;
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, HostFor(sources));
        SetReferences(state, sources.Reverse().ToArray());
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(descriptive ? 2 : 1, state.Tables.Count);
        Assert.AreEqual(box ? 1 : 0, state.Plots.Count);
        if (box)
        {
            var plot = state.Plots[0].Data!.PairedDifferences!;
            CollectionAssert.AreEqual(new[] { -3d, 2, -5, -2 }, plot.Differences);
            CollectionAssert.AreEqual(new[] { 21, 24, 25, 26 }, plot.SourceRows!);
            StringAssert.Contains(plot.Label, "After - Before");
        }
        state.SetDestination(SpreadsheetOutputDestination.NewWorksheet, "A1", "Paired results");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        await state.WriteAsync();
        var plan = workbook.Plan!;
        var primary = plan.Tables[0];
        Assert.AreEqual("Paired results", state.CreatedWorksheetName);
        Assert.AreEqual(1, primary.Bounds.StartRow);
        Assert.AreEqual(1, primary.Bounds.StartColumn);
        AssertWithinTolerance(-2, primary.Cells.Single(c => c.Row == 2 && c.Column == 1).Value.NumberValue!.Value);
        AssertWithinTolerance(-1.3587324409735149, primary.Cells.Single(c => c.Row == 6 && c.Column == 1).Value.NumberValue!.Value);
        AssertWithinTolerance(.2673671682073266, primary.Cells.Single(c => c.IsPValue).Value.NumberValue!.Value);
        if (descriptive && box) Capture("swapped-new", state, plan, sources.Reverse().ToArray());
        draft.Reset();
        Assert.IsTrue(draft.IncludeDescriptive);
        Assert.IsFalse(draft.IncludeDifferenceBoxPlot);
    }

    [DataTestMethod]
    [DataRow(UnexpectedNumericCellPolicy.Ignore)] [DataRow(UnexpectedNumericCellPolicy.Warn)] [DataRow(UnexpectedNumericCellPolicy.Error)]
    public async Task UnexpectedValuesInEitherRoleDoNotShiftAnotherPair(UnexpectedNumericCellPolicy policy)
    {
        var sources = WorkedPair();
        sources[0].Rows[3][0] = SpreadsheetCellValue.TextCell("2026-12-14");
        sources[1].Rows[2][0] = SpreadsheetCellValue.ErrorCell("#N/A");
        sources[0].Rows[1][0].NumberFormat = "yyyy-mm-dd";
        using var preferences = new OfficePreferenceSession(new InMemoryPreferenceStore());
        Assert.IsTrue(await preferences.SaveAsync(preferences.Effective, sessionOnly: true, unexpectedCells: policy));
        using var draft = new PairedTTestOptionDraft(new());
        draft.IncludeDifferenceBoxPlot = true;
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, HostFor(sources), preferenceSession: preferences);
        SetReferences(state, sources);
        await state.ValidateAsync();
        if (policy == UnexpectedNumericCellPolicy.Error)
        {
            Assert.IsFalse(state.Preview!.Valid);
            Assert.IsTrue(state.Preview.Issues.Any(i => i.WorksheetRow == 23 && i.WorksheetColumn == 1));
            await state.RunAsync();
            Assert.IsNull(state.PreparedDocument);
        }
        else
        {
            Assert.IsTrue(state.Preview!.Valid, state.Code);
            Assert.AreEqual(4, state.Preview.Paired!.Admitted);
            Assert.AreEqual(policy == UnexpectedNumericCellPolicy.Warn ? 2 : 0, state.UnexpectedCellWarningCount);
            if (policy == UnexpectedNumericCellPolicy.Warn)
            {
                Assert.IsTrue(state.Preview.Issues.Any(i => i.WorksheetRow == 23 && i.WorksheetColumn == 1 && i.SelectedRow == 4));
                Assert.IsTrue(state.Preview.Issues.Any(i => i.WorksheetRow == 22 && i.WorksheetColumn == 11 && i.SelectedRow == 3));
            }
            await state.RunAsync();
            CollectionAssert.AreEqual(new[] { 21, 24, 25, 26 }, state.Plots.Single().Data!.PairedDifferences!.SourceRows!);
        }
        Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow(0)] [DataRow(1)]
    public async Task AReferenceEditDuringAnInFlightPairedReadCannotPublishEitherMeasurement(int role)
    {
        var sources = WorkedPair();
        using var draft = new PairedTTestOptionDraft(new());
        var host = HostFor(sources);
        var captured = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource<PairedSourceReply?>(TaskCreationOptions.RunContinuationsAsynchronously);
        host.PairedRead = (_, _) => { captured.TrySetResult(); return release.Task; };
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, host);
        SetReferences(state, sources);
        var run = state.RunAsync();
        await captured.Task.WaitAsync(TimeSpan.FromSeconds(5));
        var reference = role == 0 ? state.FirstPairedReference : state.SecondPairedReference;
        reference.Edit(role == 0 ? "Input!A21:A26" : "Input!K21:K26");
        release.SetResult(Reply(sources));
        await run;
        Assert.IsFalse(state.Current);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanInspect);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task UnavailableInferenceLeavesCountTableWritableWithoutAnInventedProbability()
    {
        var sources = new[] { Column(1, 20, "Before", 10d), Column(11, 20, "After", 7d) };
        using var draft = new PairedTTestOptionDraft(new()) { IncludeDescriptive = false };
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(Descriptor, draft, workbook, HostFor(sources));
        SetReferences(state, sources);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.WarningCodes.Count > 0);
        await state.WriteResultsAsync();
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        var table = workbook.Plan!.Tables.Single();
        Assert.AreEqual(1d, table.Cells.Single(c => c.Row == 1 && c.Column == 1).Value.NumberValue!.Value);
        Assert.AreEqual("blank", table.Cells.Single(c => c.IsPValue).Value.Kind);
    }

    private static void AssertWithinTolerance(double expected, double actual) => Assert.AreEqual(expected, actual, 2e-12);

    internal static void SetReferences(AnalysisPilotState state, SpreadsheetRangeData[] sources)
    {
        state.FirstPairedReference.Edit("Input!" + sources[0].Address);
        state.SecondPairedReference.Edit("Input!" + sources[1].Address);
    }

    internal static AnalysisPilotTests.Host HostFor(SpreadsheetRangeData[] sources)
    {
        var host = new AnalysisPilotTests.Host();
        host.ResolveReply = reference =>
        {
            reference.WorksheetId = "sheet-1";
            var effective = reference;
            if (RangeReferenceState.WholeColumns(reference))
            {
                var source = sources.Single(s => s.StartColumn == reference.StartColumn);
                effective = SpreadsheetRangeReference.FromAddress(source.Address, "Input");
                effective.WorksheetId = "sheet-1";
            }
            return new() { Code = "workbook.ok", Handle = reference.Address, Reference = effective,
                OriginalReference = ReferenceEquals(reference, effective) ? null : reference };
        };
        host.PairedRead = (resolved, _) => Task.FromResult<PairedSourceReply?>(Reply(resolved.Select(
            item => sources.Single(source => source.Address == item.Reference.Address)).ToArray()));
        return host;
    }

    private static PairedSourceReply Reply(SpreadsheetRangeData[] sources) => new()
    {
        Code = "workbook.ok", SourceToken = "paired-source", SessionIdentity = "paired-session", WorkbookIdentity = "paired-book",
        Parts = sources.Select(source => new PairedSourcePart {
            Metadata = new() { WorksheetId = "sheet-1", WorksheetName = "Input", Address = source.Address, StartRow = source.StartRow,
                StartColumn = source.StartColumn, RowCount = source.RowCount, ColumnCount = 1 },
            Rows = source.Rows.Select(row => row.Select(cell => new CellReply {
                Kind = cell.Kind, TextValue = cell.TextValue, NumberValue = cell.NumberValue, BooleanValue = cell.BooleanValue,
                NumberFormat = cell.NumberFormat, NativeErrorCode = cell.NativeErrorCode
            }).ToList()).ToList()
        }).ToList()
    };

    internal static SpreadsheetRangeData Column(int column, int start, params object?[] values)
    {
        var letters = SpreadsheetRangeAddress.ColumnLetters(column);
        return new SpreadsheetRangeData { WorksheetId = "sheet-1", WorksheetName = "Input",
            Address = $"{letters}{start}:{letters}{start + values.Length - 1}", StartRow = start, StartColumn = column,
            RowCount = values.Length, ColumnCount = 1, Rows = values.Select(value => new List<SpreadsheetCellValue> {
                value switch { double number => SpreadsheetCellValue.NumberCell(number), string text => SpreadsheetCellValue.TextCell(text),
                    _ => SpreadsheetCellValue.BlankCell() }
            }).ToList() };
    }

    private static void Capture(string name, AnalysisPilotState state, OfficeOutputPlan plan, SpreadsheetRangeData[] sources)
    {
        var directory = Environment.GetEnvironmentVariable("BESHSTAT_PAIRED_OFFICE_CAPTURES");
        if (string.IsNullOrEmpty(directory)) return;
        Directory.CreateDirectory(directory);
        var document = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        Assert.AreEqual(document, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(document)));
        File.WriteAllText(Path.Combine(directory, name + "-document.json"), document);
        var json = new JsonSerializerOptions(JsonSerializerDefaults.Web);
        File.WriteAllText(Path.Combine(directory, name + "-plan.json"), JsonSerializer.Serialize(plan, json));
        File.WriteAllText(Path.Combine(directory, name + "-inputs.json"), JsonSerializer.Serialize(sources, json));
    }
}
