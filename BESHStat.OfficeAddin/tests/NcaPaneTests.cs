using System.Buffers;
using System.Text;
using BESHStatNG.Excel.Common.Nca;
using BESHStat.OfficeAddin.Components.OptionEditors;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.Nca;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class NcaPaneTests
{
    [TestMethod]
    public void NcaRegistersVerifiedPaneAndLocalizesTitle()
    {
        var catalog = new AnalysisNavigationCatalog();
        var editors = new AnalysisEditorRegistry();
        var menu = new AnalysisNavigationMenu(catalog, editors);
        using var state = new AnalysisNavigationState(catalog, editors, menu);
        Assert.IsTrue(state.SelectGroup("PK/PD"));
        Assert.IsTrue(state.Select(NcaPaneMethod.Id));
        Assert.AreEqual(typeof(NcaEditor), state.Editor!.ComponentType);
        Assert.AreEqual("Noncompartmental analysis (NCA)", OfficeStrings.ChartText("NcaTitle", false));
        Assert.AreEqual("Nekompartmentová analýza (NCA)", OfficeStrings.ChartText("NcaTitle", true));
        Assert.IsTrue(WorksheetWorkerRequest.Supports(NcaPaneMethod.Id));
    }

    [TestMethod]
    public void NcaWorkerRoundTripPreservesKeyTypesSourceRowsNativeErrorsAndNumbers()
    {
        var source = new SpreadsheetRangeData
        {
            WorksheetName = "PK trial's", Address = "C12:E22", StartRow = 12, StartColumn = 3,
            WorksheetId = "test-sheet", RowCount = 11, ColumnCount = 3
        };
        source.Rows.Add(new[] { "t", "C", "Subject" }.Select(SpreadsheetCellValue.TextCell).ToList());
        for (int time = 0; time < 5; time++)
        {
            source.Rows.Add([SpreadsheetCellValue.NumberCell(time), SpreadsheetCellValue.NumberCell(16d / (1 << time)),
                SpreadsheetCellValue.NumberCell(1)]);
            source.Rows.Add([SpreadsheetCellValue.NumberCell(time == 2 ? 1 : time),
                time == 3 ? SpreadsheetCellValue.ErrorCell("#N/A", "native-code") : SpreadsheetCellValue.NumberCell(1),
                SpreadsheetCellValue.TextCell("1")]);
        }
        using var draft = BolusDraft();
        draft.Keyed = true;
        draft.SetColumn(NcaColumn.Subject, "3");
        var wire = NcaWorkerContract.Prepare(NcaWorkerContract.Capture(source, draft.Capture(), true, false));
        var request = NcaWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(wire.EncodeStandalone())));
        var mapped = NcaWorkerContract.MapCapture(request, CancellationToken.None);
        Assert.AreEqual(13, mapped.Rows[0].Row);
        Assert.AreEqual("'PK trial''s'!C13:E13", mapped.Rows[0].Address);
        Assert.AreEqual("native-code", ((SpreadsheetCellValue)mapped.Rows[7].Concentration).NativeErrorCode);
        var report = NcaWorkerContract.Compute(request);
        var (validation, canRun) = NcaWorkerContract.ReadValidation(PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(report)));
        Assert.IsTrue(canRun);
        var validationSummary = Table(validation, "nca-summary");
        Assert.AreEqual("eligible", validationSummary.ValueAt(2, 7));
        Assert.AreEqual("duplicate-time", validationSummary.ValueAt(3, 7));
        Assert.IsFalse(validation.Artifacts.Any(artifact => artifact.Id == "nca-terminal"));

        var english = NcaWorkerContract.Compute(request with { ValidateOnly = false });
        var slovak = NcaWorkerContract.Compute(request with { ValidateOnly = false, Slovak = true });
        var typed = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(slovak));
        var summary = Table(typed, "nca-summary");
        Assert.AreEqual("Súhrn profilov", summary.Caption);
        Assert.AreEqual(1d, summary.ValueAt(2, 1));
        Assert.AreEqual("1", summary.ValueAt(3, 1));
        Assert.AreEqual("computed", summary.ValueAt(2, 7));
        Assert.AreEqual(16d, summary.ValueAt(2, 12));
        Assert.AreEqual(0d, summary.ValueAt(2, 14));
        Assert.AreEqual((double)Table(english, "nca-summary").ValueAt(2, 20),
            (double)summary.ValueAt(2, 20));
        Assert.IsNull(summary.ValueAt(3, 12));
        Assert.AreEqual("duplicate-time", summary.ValueAt(3, 13));
        var samples = Table(typed, "nca-samples");
        Assert.IsTrue(Enumerable.Range(2, samples.RowCount - 2).Any(row =>
            Equals(20, samples.ValueAt(row, 1)) && Equals("native-code", samples.ValueAt(row, 9))));
        var terminal = Table(typed, "nca-terminal");
        Assert.AreEqual(Math.Log(2), (double)terminal.ValueAt(2, 9), 1e-12);
    }

    [TestMethod]
    public async Task NcaValidationRequiresCompleteRangeAndNeverAcceptsTruncatedProfiles()
    {
        var (raw, host) = Fixture();
        var preferences = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetInputCells = "11" }).Snapshot;
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        using var draft = BolusDraft();
        await using var state = new AnalysisPilotState(NcaPaneMethod.Descriptor, draft, workbook, host, preferences: preferences);
        state.InputReference.Edit("'Input'!A1:B6");
        await state.ValidateAsync();
        Assert.AreEqual("nca.incomplete", state.Code);
        Assert.AreEqual(0, raw.PayloadCells);
        Assert.AreEqual(0, host.Pins);
        Assert.IsFalse(state.RequiresInputConsent);
        Assert.IsFalse(state.CanRun);
        await state.ConfirmReducedInputAsync(true);
        await state.RunAsync();
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, raw.Writes);
    }

    [TestMethod]
    public async Task NcaValidateRunRetainAndRefuseStaleOutputWithoutWorksheetMutation()
    {
        var (raw, host) = Fixture();
        var preferences = PreferenceSnapshot.Normalize(new PreferenceData { WorksheetOutputCells = "80" }).Snapshot;
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        using var draft = BolusDraft();
        await using var state = new AnalysisPilotState(NcaPaneMethod.Descriptor, draft, workbook, host, preferences: preferences);
        state.InputReference.Edit("'Input'!A1:B6");
        Assert.IsFalse(state.CanRun);
        await state.RunAsync();
        Assert.AreEqual("nca.validation-required", state.Code);
        Assert.AreEqual(0, raw.PayloadCells);
        await state.ValidateAsync();
        Assert.AreEqual("nca.validated", state.Code);
        Assert.IsNotNull(state.NcaValidation);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanRequestWrite);
        Assert.AreEqual(0, raw.Writes);
        draft.SetNumber(NcaNumber.Dose, "180");
        Assert.IsFalse(state.CanRun);
        Assert.IsNull(state.NcaValidation);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var document = state.PreparedDocument;
        Assert.IsNotNull(document);
        Assert.IsNotNull(Table(document, "nca-intervals"));
        Assert.AreEqual(24, raw.PayloadCells);

        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "'Input'!J1", "");
        host.Occupancy = OutputOccupancy.Occupied;
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.IsNotNull(state.OutputTruncationNotice);
        await state.WriteAsync(false);
        Assert.AreEqual("output.cancelled", state.Code);
        Assert.AreSame(document, state.PreparedDocument);
        Assert.AreEqual(0, raw.Writes);

        host.Occupancy = OutputOccupancy.Empty;
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        host.CheckCode = "user.document-changed";
        await state.WriteAsync();
        Assert.AreEqual("output.consent-stale", state.Code);
        Assert.AreEqual(0, raw.Writes);
        Assert.AreEqual(24, raw.PayloadCells);

        host.CheckCode = "workbook.ok";
        await state.ValidateAsync();
        await state.RunAsync();
        document = state.PreparedDocument;
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        var plan = host.InspectedPlan!;
        raw.WriteReply = new()
        {
            State = OutputWriteState.Completed, Code = "output.completed", MutationMayHaveOccurred = true,
            ConfirmedWrittenIds = plan.Tables.Select(table => table.ArtifactId).ToList(),
            ConfirmationRequired = false
        };
        await state.WriteAsync();
        Assert.AreEqual("output.completed", state.Code);
        Assert.AreEqual(1, raw.Writes);
        Assert.AreSame(document, state.PreparedDocument);
        Assert.IsNotNull(state.OutputTruncationNotice);
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "'Input'!J30", "");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.AreEqual(36, raw.PayloadCells);
    }

    [TestMethod]
    public async Task KeyedMappedMissingCellsRefuseWorkerAndRetirePreparedOutput()
    {
        foreach (var (role, english, slovak) in new[]
        {
            (NcaColumn.Period, "Period", "Perióda"),
            (NcaColumn.Treatment, "Treatment", "Liečba"),
            (NcaColumn.Analyte, "Analyte", "Analyt")
        })
        {
            foreach (var (configured, expectedRow) in new (SpreadsheetCellValue[] Values, int Row)[]
            {
                (Enumerable.Repeat(SpreadsheetCellValue.BlankCell(), 4).ToArray(), 13),
                ([SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.BlankCell(), SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(1)], 14),
                ([SpreadsheetCellValue.TextCell("  "), SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(1)], 13),
                ([SpreadsheetCellValue.ErrorCell("#N/A", "native-key"), SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(1)], 13)
            })
            {
                var shape = SpreadsheetRangeReference.FromAddress("C12:F16", "PK trial's");
                shape.WorksheetId = "sheet-1";
                var data = new List<List<SpreadsheetCellValue>> { Cells("Subject", english, "Time", "Concentration") };
                double[] concentrations = [0, 4, 2, 1];
                for (int i = 0; i < concentrations.Length; i++)
                    data.Add([SpreadsheetCellValue.TextCell("A"), configured[i],
                        SpreadsheetCellValue.NumberCell(i), SpreadsheetCellValue.NumberCell(concentrations[i])]);

                var (raw, host) = Fixture(shape, data);
                await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
                using var draft = new NcaDraft { Keyed = true, Headings = true };
                draft.SetColumn(NcaColumn.Subject, "1");
                draft.SetColumn(NcaColumn.Time, "3");
                draft.SetColumn(NcaColumn.Concentration, "4");
                draft.SetNumber(NcaNumber.Dose, "40");
                await using var state = new AnalysisPilotState(NcaPaneMethod.Descriptor, draft, workbook, host);
                state.InputReference.Edit(shape.QualifiedAddress);
                await state.ValidateAsync();
                Assert.IsTrue(state.CanRun, $"An unassigned dimension does not divide the A profile. {state.Code}");
                await state.RunAsync();
                Assert.IsTrue(state.CanRequestWrite);
                draft.SetColumn(role, "2");
                Assert.IsNull(state.PreparedDocument);
                Assert.IsFalse(state.CanRequestWrite);
                await state.ValidateAsync();
                var validation = state.NcaValidation!;
                var fault = validation.Artifacts.OfType<OutputDiagnosticArtifact>().SingleOrDefault();
                Console.WriteLine($"{role} expected D{expectedRow}, CanRun={state.CanRun}, status={state.Code}, fault={fault?.Message}");
                Assert.IsFalse(state.CanRun);
                Assert.IsFalse(state.CanRequestWrite);
                Assert.AreEqual(2, Table(validation, "nca-summary").RowCount);
                Assert.IsNotNull(fault);
                Assert.AreEqual("ambiguous-profile-key", fault.Code);
                Assert.AreEqual($"'PK trial''s'!D{expectedRow}", fault.FieldPath);
                StringAssert.Contains(fault.Message, english);
                StringAssert.Contains(fault.Message, fault.FieldPath);
                await state.RunAsync();
                Assert.IsNull(state.PreparedDocument);
                Assert.AreEqual(0, raw.Writes);

                var snapshot = new SpreadsheetRangeData
                {
                    WorksheetName = shape.WorksheetName, WorksheetId = shape.WorksheetId, Address = shape.Address,
                    StartRow = shape.StartRow, StartColumn = shape.StartColumn, RowCount = shape.RowCount, ColumnCount = shape.ColumnCount,
                    Rows = data
                };
                var wire = NcaWorkerContract.Prepare(NcaWorkerContract.Capture(snapshot, draft.Capture(), true, true));
                var request = NcaWorkerContract.DecodeFragments(new ReadOnlySequence<byte>(Encoding.UTF8.GetBytes(wire.EncodeStandalone())));
                var roundTrip = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(NcaWorkerContract.Compute(request)));
                var (slovakValidation, canRun) = NcaWorkerContract.ReadValidation(roundTrip);
                Assert.IsFalse(canRun);
                var diagnostic = slovakValidation.Artifacts.OfType<OutputDiagnosticArtifact>().Single();
                Assert.AreEqual(fault.FieldPath, diagnostic.FieldPath);
                StringAssert.Contains(diagnostic.Message, slovak);
                StringAssert.Contains(diagnostic.Message, fault.FieldPath);
            }
        }
    }

    [TestMethod]
    public async Task NcaHeadingsDefaultAndResetKeepMeasuredBolusOrigin()
    {
        foreach (bool headings in new[] { false, true })
        {
            var shape = SpreadsheetRangeReference.FromAddress(headings ? "A1:B6" : "A1:B5", "Input");
            shape.WorksheetId = "sheet-1";
            var data = new List<List<SpreadsheetCellValue>>();
            if (headings) data.Add(Cells("Time", "Concentration"));
            for (int i = 0; i < 5; i++)
                data.Add([SpreadsheetCellValue.NumberCell(i), SpreadsheetCellValue.NumberCell(16d / (1 << i))]);
            var (raw, host) = Fixture(shape, data);
            await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
            using var draft = new NcaDraft();
            Console.WriteLine($"New Office NCA draft headings={draft.Headings}");
            Assert.IsFalse(draft.Headings);
            if (headings) draft.Headings = true;
            draft.Route = NcaRoute.Bolus;
            draft.Integration = NcaIntegration.LogLinear;
            draft.SetNumber(NcaNumber.Dose, "160");
            await using var state = new AnalysisPilotState(NcaPaneMethod.Descriptor, draft, workbook, host);
            state.InputReference.Edit(shape.QualifiedAddress);
            await state.ValidateAsync();
            Assert.IsTrue(state.CanRun, state.Code);
            Assert.AreEqual(headings, Table(state.NcaValidation!, "nca-source").ValueAt(2, 1));
            await state.RunAsync();
            var report = state.PreparedDocument!;
            var samples = Table(report, "nca-samples");
            CollectionAssert.AreEqual(Enumerable.Range(headings ? 2 : 1, 5).Cast<object>().ToArray(),
                Enumerable.Range(2, samples.RowCount - 2).Select(row => samples.ValueAt(row, 1)).ToArray());
            Assert.AreEqual(16d, Table(report, "nca-summary").ValueAt(2, 12));
            Assert.AreEqual(0d, Table(report, "nca-summary").ValueAt(2, 14));
            Assert.AreEqual(16d, samples.ValueAt(2, 6));
            Assert.AreEqual("measured-time-zero", Table(report, "nca-terminal").ValueAt(2, 1));
            Assert.AreEqual(Math.Log(2), (double)Table(report, "nca-terminal").ValueAt(2, 9), 1e-12);
            Assert.AreEqual(10d, (double)MetricRow(report, "vz-observed").Value!, 1e-12);
            Assert.AreEqual(10d, (double)MetricRow(report, "vss-observed").Value!, 1e-12);
            Assert.IsTrue(state.CanRequestWrite);
            draft.Headings = !headings;
            Assert.IsFalse(state.CanRun);
            Assert.IsFalse(state.CanRequestWrite);
            Assert.IsNull(state.PreparedDocument);
            draft.Headings = true;
            state.Reset();
            Assert.IsFalse(draft.Headings);
            Assert.AreEqual(0, raw.Writes);
        }
    }

    [DataTestMethod]
    [DataRow("en-US")]
    [DataRow("sk-SK")]
    public async Task NcaUnresolvedTerminalKeepsObservedEndpointsThroughPreviewAndWrite(string locale)
    {
        var shape = SpreadsheetRangeReference.FromAddress("A1:B6", "Input");
        shape.WorksheetId = "sheet-1";
        double[] concentrations = [0, 8, 1, 3, 1];
        double[] clock = [48, 48.1, 48.2, 48.3, 48.4];
        var data = new List<List<SpreadsheetCellValue>> { Cells("Time", "Concentration") };
        data.AddRange(concentrations.Select((c, i) => new List<SpreadsheetCellValue>
            { SpreadsheetCellValue.NumberCell(clock[i]), SpreadsheetCellValue.NumberCell(c) }));
        var (raw, host) = Fixture(shape, data);
        await using var workbook = new WorkbookAdapter(new WorkbookAdapterTests.Ready(), raw);
        using var preferences = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage
        {
            Saved = OfficePreferenceTests.Snapshot().ToData(), SavedForceEnglish = false
        }));
        using var strings = new OfficeStrings(new OfficePreferenceTests.Browser(locale), preferences);
        await strings.InitializeAsync();
        Assert.AreEqual(locale[..2], strings.Culture.TwoLetterISOLanguageName);
        using var draft = new NcaDraft { Headings = true, Integration = NcaIntegration.Linear };
        draft.SetNumber(NcaNumber.Dose, "40");
        draft.SetNumber(NcaNumber.DoseTime, "48");
        await using var state = new AnalysisPilotState(NcaPaneMethod.Descriptor, draft, workbook, host, strings: strings);
        state.InputReference.Edit(shape.QualifiedAddress);
        await state.ValidateAsync();
        await state.RunAsync();
        var report = state.PreparedDocument!;
        var roundTrip = PortableOutputCodec.ReadDocument(PortableOutputCodec.WriteDocument(report));
        foreach (var (id, value) in new[] { ("cmax", 8d), ("tmax", .1), ("clast", 1d), ("tlast", .4), ("auct", 1.25), ("aumct", .21) })
            Assert.AreEqual(value, (double)MetricRow(roundTrip, id).Value!, 2e-12, id);
        var terminal = MetricRow(roundTrip, "lambda-z");
        Console.WriteLine($"Shifted worksheet terminal status={terminal.Status}, lambda={terminal.Value}, observed-tail AUC={MetricRow(roundTrip, "auc-inf-observed").Value}");
        Assert.IsNull(terminal.Value);
        Assert.AreEqual("unresolved-terminal-decline", terminal.Status);
        foreach (string id in new[] { "half-life", "clast-fitted", "auc-inf-observed", "auc-inf-fitted",
                     "aumc-inf-observed", "aumc-inf-fitted", "mrt-inf-observed", "mrt-inf-fitted" })
            Assert.IsNull(MetricRow(roundTrip, id).Value, id);
        var warning = roundTrip.Artifacts.OfType<OutputDiagnosticArtifact>().Single(item => item.Code == terminal.Status);
        Assert.AreEqual(OutputDiagnosticSeverity.Warning, warning.Severity);
        StringAssert.Contains(warning.Message, locale == "sk-SK" ? "Terminálny pokles" : "The terminal decline");
        var samples = Table(roundTrip, "nca-samples");
        Assert.AreEqual(0d, samples.ValueAt(2, 6));
        for (int i = 0; i < clock.Length; i++)
        {
            Assert.AreEqual(i + 2, samples.ValueAt(i + 2, 1));
            Assert.AreEqual(clock[i], samples.ValueAt(i + 2, 3));
        }
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, "'Input'!J1", "");
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        var plan = host.InspectedPlan!;
        var worksheetMetrics = plan.Tables.Single(table => table.ArtifactId == "nca-metrics");
        var lambdaId = worksheetMetrics.Cells.Single(cell => cell.Column == 1 && cell.Value.TextValue == "lambda-z");
        Assert.AreEqual("blank", worksheetMetrics.Cells.Single(cell => cell.Row == lambdaId.Row && cell.Column == 3).Value.Kind);
        Assert.AreEqual("unresolved-terminal-decline", worksheetMetrics.Cells.Single(cell => cell.Row == lambdaId.Row && cell.Column == 5).Value.TextValue);
        var zero = plan.Tables.Single(table => table.ArtifactId == "nca-samples").Cells.Single(cell => cell.Row == 2 && cell.Column == 6);
        Assert.AreEqual("number", zero.Value.Kind);
        Assert.AreEqual(0d, zero.Value.NumberValue);
        raw.WriteReply = new()
        {
            State = OutputWriteState.Completed, Code = "output.completed", MutationMayHaveOccurred = true,
            ConfirmedWrittenIds = plan.Tables.Select(table => table.ArtifactId).ToList(),
            ConfirmationRequired = false
        };
        await state.WriteAsync();
        Assert.AreEqual(1, raw.Writes);
    }

    private static List<SpreadsheetCellValue> Cells(params string[] labels) => labels.Select(SpreadsheetCellValue.TextCell).ToList();

    private static (object? Value, string Status) MetricRow(OutputDocument report, string id)
    {
        var metrics = Table(report, "nca-metrics");
        int row = Enumerable.Range(2, metrics.RowCount - 2).Single(i => Equals(metrics.ValueAt(i, 1), id));
        return (metrics.ValueAt(row, 3), (string)metrics.ValueAt(row, 5));
    }

    private static NcaDraft BolusDraft()
    {
        var draft = new NcaDraft { Headings = true, Route = NcaRoute.Bolus, Integration = NcaIntegration.LogLinear };
        draft.SetNumber(NcaNumber.Dose, "160");
        return draft;
    }

    private static OutputTableArtifact Table(OutputDocument document, string id) =>
        document.Artifacts.OfType<OutputTableArtifact>().Single(table => table.Id == id);

    private static (WorkbookAdapterTests.Transport Transport, NcaHost Host) Fixture()
    {
        var source = new List<List<SpreadsheetCellValue>>
        {
            new() { SpreadsheetCellValue.TextCell("t"), SpreadsheetCellValue.TextCell("C") }
        };
        for (int time = 0; time < 5; time++)
            source.Add([SpreadsheetCellValue.NumberCell(time), SpreadsheetCellValue.NumberCell(16d / (1 << time))]);
        var shape = SpreadsheetRangeReference.FromAddress("A1:B6", "Input");
        shape.WorksheetId = "sheet-1";
        return Fixture(shape, source);
    }

    private static (WorkbookAdapterTests.Transport Transport, NcaHost Host) Fixture(
        SpreadsheetRangeReference shape, List<List<SpreadsheetCellValue>> source)
    {
        var raw = new WorkbookAdapterTests.Transport
        {
            ReadReference = reference => (new()
            {
                WorksheetId = reference.WorksheetId, WorksheetName = reference.WorksheetName, Address = reference.Address,
                StartRow = reference.StartRow, StartColumn = reference.StartColumn,
                RowCount = reference.RowCount, ColumnCount = reference.ColumnCount
            }, source.Skip(reference.StartRow - shape.StartRow).Take(reference.RowCount)
                .Select(row => row.Skip(reference.StartColumn - shape.StartColumn).Take(reference.ColumnCount)
                    .Select(cell => new CellReply
                    {
                        Kind = cell.Kind, TextValue = cell.TextValue, NumberValue = cell.NumberValue,
                        NumberFormat = cell.NumberFormat, NativeErrorCode = ""
                    }).ToList()).ToList())
        };
        return (raw, new NcaHost { Reference = shape });
    }

    private sealed class NcaHost : AnalysisPilotTests.Host, IPilotHost
    {
        internal OfficeOutputPlan? InspectedPlan { get; private set; }

        Task<PilotReply?> IPilotHost.PrepareOutputAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken,
            CancellationToken token)
        {
            InspectedPlan = plan;
            return base.PrepareOutputAsync(plan, intent, sourceToken, token);
        }
    }
}
