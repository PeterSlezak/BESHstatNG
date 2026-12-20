using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class CategoricalWorkflowTests
{
    [TestMethod]
    public void TwoByTwoEnteredAndWorksheetCountsKeepTheSameRiskOrientation()
    {
        using var draft = new TwoByTwoOptionDraft(new()) { A = "12", B = "3", C = "5", D = "20" };
        var source = SpecificationBuilderTests.Source([12, 3], [5, 20]);
        var entered = draft.Admit(null, SpreadsheetHeaderMode.None, default);
        draft.WorksheetCounts = true;
        var worksheet = draft.Admit(source, SpreadsheetHeaderMode.None, default);
        Assert.IsTrue(entered.Valid);
        Assert.IsTrue(worksheet.Valid);
        var options = (TwoByTwoAnalysisOptions)draft.Snapshot();
        foreach (var admission in new[] { entered, worksheet })
        {
            var input = (PreparedContingencyInput)admission.Input!;
            var counts = input.Table.Counts;
            CollectionAssert.AreEqual(new long[] { 12, 3 }, counts[0]);
            CollectionAssert.AreEqual(new long[] { 5, 20 }, counts[1]);
            var intervals = TwoByTwoApplicationService.Run(input, options, default).Intervals;
            Assert.IsTrue(intervals.Any(i => i.Available && Math.Abs(i.Estimate - (12.0 / 17) / (3.0 / 23)) < 1E-12));
        }
    }

    [DataTestMethod]
    [DataRow("0", "3", "5", "20", true)]
    [DataRow("0", "0", "0", "0", false)]
    [DataRow("", "3", "5", "20", false)]
    [DataRow("-1", "3", "5", "20", false)]
    [DataRow("1.5", "3", "5", "20", false)]
    public void TwoByTwoEnteredAdmissionPreservesCountRules(string a, string b, string c, string d, bool valid)
    {
        using var draft = new TwoByTwoOptionDraft(new()) { A = a, B = b, C = c, D = d };
        Assert.AreEqual(valid, draft.Admit(null, SpreadsheetHeaderMode.None, default).Valid);
    }

    private static SpreadsheetRangeData Source(string method) => method == AnalysisIds.MantelHaenszel
        ? SpecificationBuilderTests.Source([8, 2], [4, 6], [3, 5], [2, 10])
        : SpecificationBuilderTests.Source([4, 2, 1], [3, 4, 3], [2, 3, 7]);

    private static void Configure(CategoricalOptionDraft draft)
    {
        draft.SetAlpha(".07");
        switch (draft)
        {
            case TwoByTwoOptionDraft table:
                table.A = "5"; table.B = "13"; table.C = "3"; table.D = "14";
                table.Fisher = true;
                break;
            case ProportionsOptionDraft rates:
                rates.Mode = ProportionsMode.Independent;
                rates.Total = rates.Third = "20"; rates.Responders = "12"; rates.Fourth = "8";
                break;
            case RxCOptionDraft rectangular:
                rectangular.Exact = true;
                rectangular.Trend = false;
                break;
        }
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.TwoByTwoTable)]
    [DataRow(AnalysisIds.Proportions)]
    [DataRow(AnalysisIds.RxCTable)]
    [DataRow(AnalysisIds.MantelHaenszel)]
    public async Task ValidatedCategoricalInputsDispatchThroughRealRegistryAndWriteOnlyAfterInspect(string id)
    {
        var source = Source(id);
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = (CategoricalOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        Configure(draft);
        var host = new AnalysisPilotTests.Host();
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        if (!draft.EnteredInput) state.InputReference.Edit(SpreadsheetRangeReference.FromAddress(source.Address, source.WorksheetName).QualifiedAddress);
        Assert.IsTrue(state.CanRun);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsTrue(state.CanRun, state.Code);
        Assert.AreEqual(draft.EnteredInput ? 1 : 0, host.EnteredPins);
        Assert.AreEqual(draft.EnteredInput ? 0 : 1, workbook.Reads);
        var admitted = state.PreparedCategoricalInput;
        Assert.IsNotNull(admitted);
        Assert.AreSame(admitted, state.PreparedCategoricalInput);
        Assert.AreEqual(draft.EnteredInput ? 0 : 1, workbook.Reads);
        var document = state.PreparedDocument!;
        var wire = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        Assert.IsTrue(state.ValueTables.Count > 0);
        if (id == AnalysisIds.RxCTable)
        {
            CollectionAssert.AreEqual(new[] { "ordinal.tau-b", "ordinal.tau-c", "ordinal.gamma", "ordinal.somers" },
                state.Plots.Select(plot => plot.ReferenceKey).ToArray());
            Assert.IsTrue(state.Plots.All(plot => state.PreviewPlot(plot) is { } preview && preview.Svg.StartsWith("<svg", StringComparison.Ordinal)));
        }
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteResultsAsync();
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(host.Plots.Count, workbook.Intent!.Guards.Count);
        var cells = workbook.Plan!.Tables.SelectMany(table => table.Cells).ToArray();
        if (id == AnalysisIds.Proportions)
        {
            Assert.IsFalse(state.WarningCodes.Contains("proportions.fisher-unavailable"));
            AssertPositiveProbability(workbook.Plan, .3430672247521887);
            Assert.IsTrue(cells.Any(cell => cell.Value.NumberValue is double value && Math.Abs(value - .2) < 1E-14),
                "The independently verified difference (12/20 - 8/20) remains available.");
        }
        else Assert.IsTrue(cells.Any(cell => cell.IsPValue && cell.Value.NumberValue is >= 0 and <= 1));
        if (id == AnalysisIds.TwoByTwoTable) AssertPositiveProbability(workbook.Plan, .690565274547477);
        if (id == AnalysisIds.RxCTable) AssertPositiveProbability(workbook.Plan, .29725915982049644);
        Capture(id, draft.EnteredInput ? null : source, wire, workbook.Plan, workbook.Intent, host.Plots);
        VerifyJavaScriptReciprocalFixture(id, wire);
        await state.WriteResultsAsync();
        Assert.AreEqual(1, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.TwoByTwoTable)]
    [DataRow(AnalysisIds.Proportions)]
    [DataRow(AnalysisIds.RxCTable)]
    [DataRow(AnalysisIds.MantelHaenszel)]
    public async Task InvalidCategoricalInputCannotRunOrWrite(string id)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = (CategoricalOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var wrong = SpecificationBuilderTests.Source([1, 2], [3, 4], [2.5, 6]);
        var host = new AnalysisPilotTests.Host();
        var workbook = new AnalysisPilotTests.Workbook(wrong);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        if (!draft.EnteredInput) state.InputReference.Edit(SpreadsheetRangeReference.FromAddress(wrong.Address, wrong.WorksheetName).QualifiedAddress);
        if (draft is TwoByTwoOptionDraft table) table.A = "-1";
        if (draft is ProportionsOptionDraft rates) rates.Total = "0";
        await state.RunAsync();
        Assert.AreEqual("input.validation-failed", state.Code);
        Assert.IsTrue(state.Preview!.Issues.Any(issue => issue.Severity == SpreadsheetValidationSeverity.Error));
        Assert.IsNull(state.PreparedDocument);
        Assert.IsFalse(state.CanWrite);
        Assert.AreEqual(0, host.Pins + host.EnteredPins);
        Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.TwoByTwoTable)]
    [DataRow(AnalysisIds.Proportions)]
    [DataRow(AnalysisIds.RxCTable)]
    [DataRow(AnalysisIds.MantelHaenszel)]
    public async Task StaleCategoricalConsentCannotMutateOutput(string id)
    {
        var source = Source(id);
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = (CategoricalOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        Configure(draft);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        if (!draft.EnteredInput) state.InputReference.Edit(SpreadsheetRangeReference.FromAddress(source.Address, source.WorksheetName).QualifiedAddress);
        await state.ValidateAsync();
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection!.ConfirmationRequired);
        host.CheckCode = "user.document-changed";
        await state.WriteAsync(true);
        Assert.AreEqual("output.consent-stale", state.Code);
        Assert.IsTrue(state.CategoricalInputRequiresRevalidation);
        StringAssert.Contains(state.Guidance, "Run again");
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsNull(state.Inspection);
    }

    [TestMethod]
    public void RxCPairPreparationRetainsTheSelectedRoleOrderAndPhysicalRows()
    {
        var source = SpecificationBuilderTests.Source(["Row role", "Unused", "Column role"],
            [1, null, "Later"], ["1", null, "Earlier"], [null, null, "Other"], [true, null, "Later"]);
        var parsed = CategoricalCompilation.CompilePairs(source, SpreadsheetHeaderMode.Required, "3", "1",
            skipIncomplete: true, ignoreTextCase: false, CancellationToken.None);
        Assert.IsTrue(parsed.Valid);
        var input = (PreparedContingencyInput)parsed.Input!;
        CollectionAssert.AreEqual(new[] { "Later", "Earlier" }, input.RowLevels.Select(row => row.Value.DisplayText).ToArray());
        CollectionAssert.AreEqual(new[] { SpreadsheetCellKind.Number, SpreadsheetCellKind.Text, SpreadsheetCellKind.Bool },
            input.ColumnLevels.Select(column => column.Value.Kind).ToArray());
        CollectionAssert.AreEqual(new[] { 4, 5, 7 }, input.Pairs.Select(pair => pair.First.WorksheetRow).ToArray());
        Assert.IsTrue(input.Pairs.All(pair => pair.First.WorksheetColumn == 4 && pair.Second.WorksheetColumn == 2));
        Assert.AreEqual(1, input.ExcludedPairs.Count);
    }

    [TestMethod]
    public void EquivalentRxCPairsAndLabeledCountsPreserveAxesAndNumericalOutput()
    {
        var pairedRows = SpecificationBuilderTests.Source(["Row role", "Unused", "Column role"],
            ["B", null, "Yes"], ["A", null, "No"], ["B", null, "No"], ["B", null, "Yes"],
            ["A", null, "Yes"], ["A", null, "No"]);
        var countRows = SpecificationBuilderTests.Source([null, "Yes", "No"], ["B", 2, 1], ["A", 1, 2]);
        var pairs = CategoricalCompilation.CompilePairs(pairedRows, SpreadsheetHeaderMode.Required, "1", "3",
            skipIncomplete: false, ignoreTextCase: false, CancellationToken.None);
        var counts = CategoricalCompilation.CompileCounts(countRows, SpreadsheetHeaderMode.Required,
            rowLabels: true, twoByTwo: false, CancellationToken.None);
        Assert.IsTrue(pairs.Valid);
        Assert.IsTrue(counts.Valid);
        var pairsInput = (PreparedContingencyInput)pairs.Input!;
        var countsInput = (PreparedContingencyInput)counts.Input!;
        CollectionAssert.AreEqual(new[] { "B", "A" }, pairsInput.RowLevels.Select(level => level.Value.DisplayText).ToArray());
        CollectionAssert.AreEqual(new[] { "Yes", "No" }, pairsInput.ColumnLevels.Select(level => level.Value.DisplayText).ToArray());
        CollectionAssert.AreEqual(new[] { 2L, 1L, 1L, 2L }, pairsInput.Cells.Select(cell => cell.Count).ToArray());
        CollectionAssert.AreEqual(pairsInput.Cells.Select(cell => cell.Count).ToArray(), countsInput.Cells.Select(cell => cell.Count).ToArray());
        Assert.AreEqual(6, pairsInput.Pairs.Count);
        Assert.AreEqual(0, countsInput.Pairs.Count);

        var options = new RxCAnalysisOptions(alpha: .07, nominal: true, exact: false, ordinal: true, trend: true);
        static string AnalyzedArtifacts(PreparedContingencyInput input, RxCAnalysisOptions options)
        {
            var result = SharedAnalysisApplicationService.RunDocument(AnalysisIds.RxCTable, input, options, CancellationToken.None);
            Assert.AreEqual(0, result.Faults.Count);
            var output = OutputDocument.FromPreparedAnalysis(result);
            return PortableOutputCodec.WriteDocument(new OutputDocument(output.Artifacts.Where(
                artifact => artifact is OutputTableArtifact or OutputPlotArtifact)));
        }
        Assert.AreEqual(AnalyzedArtifacts(pairsInput, options), AnalyzedArtifacts(countsInput, options));
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.TwoByTwoTable)]
    [DataRow(AnalysisIds.Proportions)]
    [DataRow(AnalysisIds.RxCTable)]
    [DataRow(AnalysisIds.MantelHaenszel)]
    public async Task EditingCategoricalInputsOrOptionsRetiresPreviouslyInspectedConsent(string id)
    {
        var source = Source(id);
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = (CategoricalOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        Configure(draft);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        if (!draft.EnteredInput) state.InputReference.Edit(SpreadsheetRangeReference.FromAddress(source.Address, source.WorksheetName).QualifiedAddress);
        await state.ValidateAsync();
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        switch (draft)
        {
            case TwoByTwoOptionDraft table: table.A = "6"; break;
            case ProportionsOptionDraft rates: rates.Mode = ProportionsMode.Paired; break;
            case RxCOptionDraft rectangular: rectangular.CategoryPairs = true; break;
            case MantelHaenszelOptionDraft: state.SetInterpretation(state.Orientation, SpreadsheetHeaderMode.Required); break;
        }
        Assert.IsFalse(state.Current);
        Assert.IsFalse(state.CanWrite);
        Assert.IsNull(state.Inspection);
        Assert.IsNull(state.PreparedCategoricalInput);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow(ProportionsMode.SingleSample, .35)]
    [DataRow(ProportionsMode.Paired, 17d / 30d)]
    public async Task SingleAndPairedProportionModesRemainWritableWithTheirOwnProbabilityRoles(ProportionsMode mode, double rate)
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Proportions);
        using var draft = (ProportionsOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.Mode = mode;
        draft.Total = mode == ProportionsMode.SingleSample ? "20" : "30";
        draft.Responders = mode == ProportionsMode.SingleSample ? "7" : "8";
        draft.Third = "3"; draft.Fourth = "9";
        var workbook = new AnalysisPilotTests.Workbook(Source(AnalysisIds.Proportions));
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, new AnalysisPilotTests.Host());
        await state.ValidateAsync();
        Assert.AreEqual(rate, ((PreparedProportionsInput)state.PreparedCategoricalInput!).Rates[0].Value, 1E-14);
        await state.RunAsync();
        await state.InspectAsync();
        await state.WriteResultsAsync();
        Assert.AreEqual(1, workbook.Writes);
        var probabilities = workbook.Plan!.Tables.SelectMany(table => table.Cells)
            .Where(cell => cell.IsPValue && cell.Value.NumberValue.HasValue).Select(cell => cell.Value.NumberValue!.Value).ToArray();
        Assert.IsTrue(probabilities.Length > 0);
        Assert.IsTrue(probabilities.All(value => value is >= 0 and <= 1));
        if (mode == ProportionsMode.SingleSample) Assert.AreEqual(.26317596435546875, probabilities[0], 1E-14);
    }

    [TestMethod]
    public async Task SourceStalenessLocalizationIsScopedToCategoricalWorkflows()
    {
        using var session = new OfficePreferenceSession(new OfficePreferenceStore(new OfficePreferenceTests.Storage()));
        await session.InitializeAsync();
        using var text = new OfficeStrings(new OfficePreferenceTests.Browser("sk-SK"), session);
        await session.SaveAsync(session.Effective, sessionOnly: true, forceEnglish: false);
        await text.InitializeAsync();
        Assert.AreEqual("Vstupy sa zmenili. Spustite analýzu znova, aby sa skontrolovali aktuálne odkazy a možnosti.", text.ActionMessage("input.preview-stale", true));
        StringAssert.Contains(text.ActionMessage("input.preview-stale"), "Spustite analýzu znova");
        await session.SaveAsync(session.Effective, sessionOnly: true, forceEnglish: true);
        Assert.AreEqual("The inputs have changed. Run again to check the current references and options.", text.ActionMessage("output.consent-stale", true));
        StringAssert.Contains(text.ActionMessage("input.preview-stale"), "Run again");
        StringAssert.Contains(text.ActionMessage("output.consent-stale"), "Check the destination");
    }

    [TestMethod]
    public void ProportionsDraftUsesNativeMarginDefaultsAndKeepsInactiveOptionsDormant()
    {
        using var draft = new ProportionsOptionDraft(new(.07));
        Assert.AreEqual(ProportionsMode.SingleSample, draft.Mode);
        Assert.AreEqual(IndependentProportionsHypothesis.Superiority, draft.Hypothesis);
        Assert.AreEqual("0.1", draft.MarginText);
        draft.Mode = ProportionsMode.Independent;
        draft.Total = draft.Third = "10000";
        draft.Responders = "5050";
        draft.Fourth = "5000";
        draft.Hypothesis = IndependentProportionsHypothesis.Equivalence;
        var culture = System.Globalization.CultureInfo.GetCultureInfo("sk-SK");
        draft.SetLocalMargin("0,12", culture);
        Assert.AreEqual("0,12", draft.LocalMargin(culture));
        var admitted = draft.Admit(null, SpreadsheetHeaderMode.None, CancellationToken.None);
        var request = ((PreparedProportionsInput)admitted.Input!).Request;
        Assert.AreEqual(IndependentProportionsHypothesis.Equivalence, request.Hypothesis);
        Assert.AreEqual(.12, request.Margin);
        Assert.AreEqual(.07, request.Alpha);
        Assert.AreEqual(5050, request.Responders1);
        Assert.AreEqual(5000, request.Responders2);
        draft.SetLocalMargin("0", culture);
        Assert.IsFalse(draft.Admit(null, SpreadsheetHeaderMode.None, CancellationToken.None).Valid);
        draft.SetAlpha(".5");
        Assert.IsFalse(draft.IsValid);
        draft.Mode = ProportionsMode.SingleSample;
        Assert.IsTrue(draft.IsValid, "Inactive NI and equivalence settings do not constrain single-proportion alpha.");
        admitted = draft.Admit(null, SpreadsheetHeaderMode.None, CancellationToken.None);
        request = ((PreparedProportionsInput)admitted.Input!).Request;
        Assert.AreEqual(IndependentProportionsHypothesis.Superiority, request.Hypothesis);
        Assert.AreEqual(0d, request.Margin);
        draft.Reset();
        Assert.AreEqual(IndependentProportionsHypothesis.Superiority, draft.Hypothesis);
        Assert.AreEqual("0.1", draft.MarginText);
        Assert.IsTrue(draft.AlphaInherited);
        Assert.AreEqual(.07, ((ProportionsAnalysisOptions)draft.Snapshot()).Alpha);
    }

    [TestMethod]
    public async Task CancellingCategoricalInspectionRetiresConsentBeforeAnyWrite()
    {
        var source = Source(AnalysisIds.RxCTable);
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.RxCTable);
        using var draft = (CategoricalOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var workbook = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        state.InputReference.Edit(source.ToReference().QualifiedAddress);
        await state.ValidateAsync();
        await state.RunAsync();
        host.PendingInspection = new(TaskCreationOptions.RunContinuationsAsynchronously);
        var pending = state.InspectAsync();
        Assert.IsTrue(state.Busy);
        state.Cancel();
        await pending;
        Assert.IsFalse(state.CanWrite);
        Assert.IsNull(state.Inspection);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.TwoByTwoTable, "fisher-tie", 1.0)]
    [DataRow(AnalysisIds.TwoByTwoTable, "tiny-tail", 7.399507995628054e-300)]
    [DataRow(AnalysisIds.Proportions, "ni", 1.04424379188123e-45)]
    [DataRow(AnalysisIds.Proportions, "tost", 1.87607529052382e-41)]
    [DataRow(AnalysisIds.Proportions, "tost-disagreement", .017507490509831254)]
    [DataRow(AnalysisIds.RxCTable, "exact-observed", .2)]
    [DataRow(AnalysisIds.RxCTable, "departure", .026545671406813593)]
    [DataRow(AnalysisIds.RxCTable, "ordinal-large", double.NaN)]
    [DataRow(AnalysisIds.MantelHaenszel, "exclusion", .058100517658818934)]
    [DataRow(AnalysisIds.MantelHaenszel, "tiny-tail", 1.28594298019465e-25)]
    public async Task CorrectedNumericalResultsSurviveTypedConsentAndWrite(string id, string scenario, double expectedProbability)
    {
        var source = scenario switch
        {
            "exact-observed" => SpecificationBuilderTests.Source([0, 0, 1], [2, 2, 0]),
            "departure" => SpecificationBuilderTests.Source([1, 2], [0, 0], [2, 0], [0, 3]),
            "ordinal-large" => SpecificationBuilderTests.Source([50000, 50001], [50001, 50000]),
            "exclusion" => SpecificationBuilderTests.Source([0, 0], [0, 0], [12, 8], [5, 15], [1, 0], [0, 0]),
            "tiny-tail" when id == AnalysisIds.MantelHaenszel => SpecificationBuilderTests.Source([80, 20], [20, 80], [90, 30], [25, 60]),
            _ => Source(id)
        };
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = (CategoricalOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.SetAlpha(scenario == "tost-disagreement" ? ".05" : ".07");
        switch (draft)
        {
            case TwoByTwoOptionDraft table:
                table.A = table.D = "0";
                table.B = "500";
                table.C = "500";
                if (scenario == "fisher-tie") { table.B = "5"; table.C = "2"; table.D = "9"; }
                table.OddsRatio = table.RiskRatio = table.Liddell = false;
                break;
            case ProportionsOptionDraft rates:
                rates.Mode = ProportionsMode.Independent;
                rates.Hypothesis = scenario == "ni" ? IndependentProportionsHypothesis.Noninferiority : IndependentProportionsHypothesis.Equivalence;
                rates.Total = rates.Third = "10000";
                rates.Responders = scenario == "ni" ? "5000" : "5050";
                rates.Fourth = "5000";
                if (scenario == "tost-disagreement")
                {
                    rates.Total = rates.Third = "10";
                    rates.Responders = "0";
                    rates.Fourth = "1";
                    rates.MarginText = ".3";
                }
                break;
            case RxCOptionDraft rectangular:
                rectangular.Exact = scenario == "exact-observed";
                rectangular.Trend = scenario == "departure";
                rectangular.Ordinal = scenario != "departure";
                break;
        }
        var host = new AnalysisPilotTests.Host();
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        if (!draft.EnteredInput) state.InputReference.Edit(source.ToReference().QualifiedAddress);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var wire = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteResultsAsync();
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(1, workbook.Writes);
        var plan = workbook.Plan!;
        var cells = plan.Tables.SelectMany(table => table.Cells).ToArray();
        if (scenario == "ordinal-large")
        {
            // Concordant minus discordant is 50000² − 50001². The two tie-adjusted margins are balanced.
            Assert.AreEqual(-1d / 100001d, ResultCell(plan, "Measures of Ordinal Association", "Kendall's tau-b").Value.NumberValue!.Value, 1E-14);
            Assert.IsFalse(state.WarningCodes.Contains("rxc.ordinal-overflow"));
            Assert.AreEqual(4, host.Plots.Count);
        }
        else AssertPositiveProbability(plan, expectedProbability);
        if (scenario == "tiny-tail" && id == AnalysisIds.TwoByTwoTable)
            AssertPositiveProbability(plan, 1.79583278480074e-219);
        if (scenario == "fisher-tie")
            Assert.AreEqual(1d, ResultCell(plan, "Fisher's Exact Test", "two-sided P-value").Value.NumberValue);
        if (scenario == "tost")
        {
            AssertPositiveProbability(plan, 3.49853696641749e-50);
            Assert.AreEqual(ResultCell(plan, "Two independent proportions - Equivalence", "Lower TOST one-sided P-value").Value.NumberValue,
                ResultCell(plan, "Two independent proportions - Equivalence", "TOST P-value").Value.NumberValue);
        }
        if (scenario == "tost-disagreement")
        {
            const string title = "Two independent proportions - Equivalence";
            Assert.AreEqual("The two one-sided Wald tests support equivalence.", ResultCell(plan, title, "Conclusion").Value.TextValue);
            Assert.AreEqual("No", ResultCell(plan, title, "Newcombe confidence interval within the margins").Value.TextValue);
        }
        if (scenario == "exact-observed")
        {
            Assert.AreEqual(.2, ResultCell(plan, "Fisher-Freeman-Halton Exact Test", "two-sided P-value").Value.NumberValue!.Value, 2E-10);
            Assert.AreEqual(-1d, ResultCell(plan, "Measures of Ordinal Association", "Somers' D (columns as dependent var.)").Value.NumberValue);
            Assert.IsFalse(host.Plots.Any(plot => plot.ArtifactId == "plot-ordinal.somers"));
        }
        if (scenario == "departure")
        {
            AssertPositiveProbability(plan, .6275224985975159);
            Assert.IsTrue(cells.Any(cell => cell.Value.TextValue?.Contains("P-value for Departure from Linear Trend", StringComparison.OrdinalIgnoreCase) == true));
        }
        if (scenario == "exclusion")
        {
            Assert.AreEqual(4.5, ResultCell(plan, "Mantel-Haenszel test", "Pooled odds ratio").Value.NumberValue!.Value, 1E-14);
            Assert.AreEqual(4, cells.Count(cell => cell.Value.TextValue is { } value &&
                value.Contains("empty", StringComparison.OrdinalIgnoreCase) && value.Contains("margin", StringComparison.OrdinalIgnoreCase)));
        }
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        var captureId = id + "-" + scenario;
        Capture(captureId, draft.EnteredInput ? null : source, wire, plan, workbook.Intent!, host.Plots);
        VerifyJavaScriptReciprocalFixture(captureId, wire);
    }

    private static void AssertPositiveProbability(OfficeOutputPlan plan, double expected)
    {
        Assert.IsTrue(plan.Tables.SelectMany(table => table.Cells).Any(cell =>
            cell.IsPValue && cell.Value.NumberValue is double actual && actual > 0 &&
            Math.Abs(actual - expected) <= expected * 2E-9 && cell.NumberFormat == plan.PvalueNumberFormat),
            $"Expected a numeric probability with its display format for {expected:R}.");
    }

    private static OfficeOutputCell ResultCell(OfficeOutputPlan plan, string title, string label)
    {
        var table = plan.Tables.Single(item => item.Cells.Any(cell => cell.Row == 0 && cell.Value.TextValue == title));
        var caption = table.Cells.Single(cell => cell.Column == 0 && cell.Value.TextValue == label);
        return table.Cells.Single(cell => cell.Row == caption.Row && cell.Column == 1);
    }

    private static void VerifyJavaScriptReciprocalFixture(string id, string actual)
    {
        if (Environment.GetEnvironmentVariable("BESHSTAT_CATEGORICAL_JS_CAPTURES") is not { Length: > 0 } directory) return;
        var accepted = File.ReadAllText(Path.Combine(directory, id + "-js-accepted.json"));
        var rejected = File.ReadAllText(Path.Combine(directory, id + "-js-rejected.json"));
        Assert.AreEqual(actual, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(accepted)));
        Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(rejected));
    }

    private static void Capture(string id, SpreadsheetRangeData? source, string document, OfficeOutputPlan plan,
        WriteIntent intent, IReadOnlyList<WorksheetPlot> plots)
    {
        if (Environment.GetEnvironmentVariable("BESHSTAT_CATEGORICAL_MANAGED_CAPTURES") is not { Length: > 0 } directory) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, id + "-workflow.json"),
            JsonSerializer.Serialize(new { source, document, plan, intent, plots }, new JsonSerializerOptions
            { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
    }
}
