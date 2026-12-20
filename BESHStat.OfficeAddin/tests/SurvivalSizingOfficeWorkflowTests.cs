using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using BESHStat.OfficeAddin.Components;
using BESHStat.OfficeAddin.Infrastructure;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.AspNetCore.Components;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class SurvivalSizingOfficeWorkflowTests
{
    [DataTestMethod]
    [DataRow(AnalysisIds.SampleSizeLogRank, SampleSizePlanningMethod.LogRankSampleSize, 380, 1086)]
    [DataRow(AnalysisIds.SampleSizeCox, SampleSizePlanningMethod.CoxEventCountBinaryCovariate, 380, 950)]
    [DataRow(AnalysisIds.SampleSizeCox, SampleSizePlanningMethod.CoxEventCountContinuousCovariate, 158, 395)]
    public async Task DefaultSurvivalVariantsUseScalarInputsAndWriteTheirCompletedTables(string id,
        SampleSizePlanningMethod method, int events, int subjects)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = CreateDraft(descriptor);
        if (id == AnalysisIds.SampleSizeCox)
            Assert.AreEqual(SampleSizePlanningMethod.CoxEventCountBinaryCovariate, draft.Method);
        draft.SelectMethod(method);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);

        await state.ValidateAsync();
        var request = state.ValidatedSampleSizeRequest;
        Assert.IsNotNull(request, state.Code);
        Assert.AreEqual(.05, request.Alpha);
        Assert.AreEqual(.20, request.Beta);
        Assert.AreEqual(.80, request.TargetPower);
        Assert.IsTrue(request.Values.All(field => field.WasDefaulted));
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreSame(request, state.ValidatedSampleSizeRequest);
        Assert.AreEqual(0, host.Placements);
        Assert.AreEqual(0, host.Inspections);
        Assert.AreEqual(0, state.Plots.Count);
        Assert.AreEqual(events, Result(state, "RequiredEvents"));
        if (method == SampleSizePlanningMethod.LogRankSampleSize)
        {
            Assert.AreEqual(543, Result(state, "NumberOfControls"));
            Assert.AreEqual(543, Result(state, "NumberOfExperimental"));
            Assert.AreEqual(subjects, Result(state, "TotalNumberOfSubjects"));
        }
        else
        {
            Assert.AreEqual(subjects, Result(state, "EstimatedNumberOfSubjects"));
            Assert.AreEqual(.4, Result(state, "OverallEventProportion"));
            Assert.AreEqual(method == SampleSizePlanningMethod.CoxEventCountBinaryCovariate ? .25 : 1,
                Result(state, "EffectiveVariance"));
        }

        var wire = await WriteOnce(state, workbook);
        Assert.AreEqual((double)events, WrittenResult(method, workbook, "RequiredEvents").NumberValue);
        Assert.AreEqual((double)subjects, WrittenResult(method, workbook,
            method == SampleSizePlanningMethod.LogRankSampleSize ? "TotalNumberOfSubjects" : "EstimatedNumberOfSubjects").NumberValue);
        Capture(method == SampleSizePlanningMethod.LogRankSampleSize ? "logrank-default" :
            method == SampleSizePlanningMethod.CoxEventCountBinaryCovariate ? "cox-binary" : "cox-continuous",
            method, wire, workbook);
    }

    [TestMethod]
    public async Task UnequalLogrankWritesActualIntegerArmSumAndPortableReaderRejectsAForgedTotal()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeLogRank);
        using var draft = CreateDraft(descriptor);
        var culture = CultureInfo.GetCultureInfo("sk-SK");
        draft.SetField("hazardRatio", "0,7", culture);
        draft.SetField("experimentalEventProportion", "0,25", culture);
        draft.SetField("kappa", "2,25", culture);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, new SampleSizeOfficeWorkflowTests.ScalarHost());

        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(290, Result(state, "RequiredEvents"));
        Assert.AreEqual(570, Result(state, "NumberOfControls"));
        Assert.AreEqual(253, Result(state, "NumberOfExperimental"));
        Assert.AreEqual(823, Result(state, "TotalNumberOfSubjects"));
        Assert.AreEqual(2.25 / 3.25, (double)Result(state, "ControlAllocationProportion")!, 1e-14);
        Assert.AreEqual(1 / 3.25, (double)Result(state, "ExperimentalAllocationProportion")!, 1e-14);
        Assert.AreEqual(.35384615384615387, (double)Result(state, "AverageEventProportion")!, 1e-14);
        RejectOutputReplacement(state, "TotalNumberOfSubjects", 820);

        var wire = await WriteOnce(state, workbook);
        Assert.AreEqual(823d, WrittenResult(draft.Method, workbook, "TotalNumberOfSubjects").NumberValue);
        Capture("logrank-unequal", draft.Method, wire, workbook);
    }

    [TestMethod]
    public async Task LogrankRejectsAnIndependentlyIdentifiedRoundedAllocationShortfall()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeLogRank);
        using var draft = CreateDraft(descriptor);
        var invariant = CultureInfo.InvariantCulture;
        draft.SetField("hazardRatio", "300", invariant);
        draft.SetField("controlEventProportion", ".025", invariant);
        draft.SetField("experimentalEventProportion", ".99", invariant);
        draft.SetField("kappa", "1.01", invariant);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        var request = state.ValidatedSampleSizeRequest;
        Assert.IsNotNull(request, state.Code);
        var corrected = SampleSizeWorkflow.Prepare(request);
        Assert.IsTrue(corrected.Success);
        Assert.AreEqual(1, corrected.Data.Fields.Single(field => field.Role == "RequiredEvents").Value);
        Assert.AreEqual(3, corrected.Data.Fields.Single(field => field.Role == "NumberOfControls").Value);
        Assert.AreEqual(2, corrected.Data.Fields.Single(field => field.Role == "NumberOfExperimental").Value);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var wire = await WriteOnce(state, workbook);
        Assert.AreEqual(5d, WrittenResult(draft.Method, workbook, "TotalNumberOfSubjects").NumberValue);
        Capture("logrank-corrected-integer-arms", draft.Method, wire, workbook);
    }

    [TestMethod]
    public async Task CoxEventsOnlyKeepsAbsentEnrollmentBlankThroughManagedWireAndWriter()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeCox);
        using var draft = CreateDraft(descriptor);
        draft.SelectMethod(SampleSizePlanningMethod.CoxEventCountContinuousCovariate);
        var culture = CultureInfo.GetCultureInfo("sk-SK");
        draft.SetField("hazardRatioPerUnit", "1,2", culture);
        draft.SetField("covariateSd", "2", culture);
        draft.SetField("rSquaredWithOtherCovariates", "0,35", culture);
        draft.SetField("overallEventProportion", "", culture);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, new SampleSizeOfficeWorkflowTests.ScalarHost());

        await state.ValidateAsync();
        var optional = state.ValidatedSampleSizeRequest?.Values.Single(field => field.Role == "overallEventProportion");
        Assert.IsNotNull(optional, state.Code);
        Assert.IsFalse(optional.IsProvided);
        Assert.IsNull(optional.Value);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(91, Result(state, "RequiredEvents"));
        Assert.IsNull(Result(state, "EstimatedNumberOfSubjects"));
        Assert.IsNull(Result(state, "OverallEventProportion"));
        Assert.AreEqual(.1823215567939546, (double)Result(state, "LogHazardRatio")!, 1e-14);
        Assert.AreEqual(4d, Result(state, "EffectiveVariance"));
        Assert.AreEqual(.35, Result(state, "RSquaredWithOtherCovariates"));
        RejectOutputReplacement(state, "EstimatedNumberOfSubjects", 91);

        var wire = await WriteOnce(state, workbook);
        Assert.AreEqual("blank", WrittenResult(draft.Method, workbook, "EstimatedNumberOfSubjects").Kind);
        Assert.AreEqual("blank", WrittenResult(draft.Method, workbook, "OverallEventProportion").Kind);
        Assert.AreEqual(91d, WrittenResult(draft.Method, workbook, "RequiredEvents").NumberValue);
        Capture("cox-events-only", draft.Method, wire, workbook);
    }

    [TestMethod]
    public async Task CoxEnrollmentOverflowCannotReuseEarlierOutputAndEventOnlyRunRecovers()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeCox);
        using var draft = CreateDraft(descriptor);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite);

        draft.SetField("overallEventProportion", "0.000000000001", CultureInfo.InvariantCulture);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        await state.RunAsync();
        Assert.IsTrue(state.FaultCodes.Contains("planning.overflow") ||
            state.ScalarIssues.Any(issue => issue.Code == "planning.overflow"), state.Code);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual(1, host.Inspections);

        draft.SetField("overallEventProportion", "", CultureInfo.InvariantCulture);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(380, Result(state, "RequiredEvents"));
        Assert.IsNull(Result(state, "EstimatedNumberOfSubjects"));
        Assert.IsFalse(state.CanWrite);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public async Task ChangingCoxVariantAndResetRetireInspectedConsent()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeCox);
        using var draft = CreateDraft(descriptor);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection?.ConfirmationRequired);

        draft.SelectMethod(SampleSizePlanningMethod.CoxEventCountContinuousCovariate);
        Assert.IsNull(state.PreparedDocument);
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        Assert.ThrowsException<ArgumentException>(() => draft.SetField("kappa", "2", CultureInfo.InvariantCulture));
        draft.SetField("rSquaredWithOtherCovariates", "", CultureInfo.InvariantCulture);
        await state.ValidateAsync();
        var omittedR2 = state.ValidatedSampleSizeRequest?.Values.Single(field => field.Role == "rSquaredWithOtherCovariates");
        Assert.IsNotNull(omittedR2, state.Code);
        Assert.IsFalse(omittedR2.IsProvided);
        Assert.AreEqual(0d, omittedR2.Value);
        await state.RunAsync();
        Assert.AreEqual(158, Result(state, "RequiredEvents"));
        Assert.AreEqual(0d, Result(state, "RSquaredWithOtherCovariates"));
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection?.ConfirmationRequired);
        draft.Reset();
        Assert.AreEqual(SampleSizePlanningMethod.CoxEventCountBinaryCovariate, draft.Method);
        Assert.IsNull(state.Inspection);
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        await state.ValidateAsync();
        Assert.IsTrue(state.ValidatedSampleSizeRequest?.Values.All(field => field.IsProvided && field.WasDefaulted));
    }

    [TestMethod]
    public async Task RenderedSurvivalNavigationUsesAccessibleScalarFieldsAndTheCoxModeSelector()
    {
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost();
        await using var services = AnalysisComponentTests.Services().AddSingleton<IWorkbookAdapter>(workbook)
            .AddSingleton<IPilotHost>(host).AddSingleton<IOfficeHostReadiness>(new Ready()).BuildServiceProvider();
        await using var renderer = new AnalysisComponentTests.EventRenderer(services);
        await renderer.Mount<App>();
        await renderer.Choose(AnalysisIds.SampleSizeLogRank);
        Assert.IsFalse(renderer.Has("id", "input-reference"));
        Assert.IsFalse(renderer.Has("id", "sizing-method"));
        foreach (var role in new[] { "hazardRatio", "controlEventProportion", "experimentalEventProportion", "kappa", "alpha", "beta" })
            Assert.IsTrue(renderer.Labelled("sizing-" + role), role);

        await renderer.Choose(AnalysisIds.SampleSizeCox);
        Assert.IsTrue(renderer.Labelled("sizing-method"));
        Assert.IsTrue(renderer.Labelled("sizing-hazardRatio"));
        Assert.IsTrue(renderer.Labelled("sizing-kappa"));
        Assert.IsFalse(renderer.Has("id", "sizing-covariateSd"));
        await renderer.Change("sizing-method", nameof(SampleSizePlanningMethod.CoxEventCountContinuousCovariate));
        Assert.IsFalse(renderer.Has("id", "sizing-kappa"));
        Assert.IsTrue(renderer.Labelled("sizing-hazardRatioPerUnit"));
        Assert.IsTrue(renderer.Labelled("sizing-covariateSd"));
        Assert.IsTrue(renderer.Labelled("sizing-overallEventProportion"));
        Assert.IsTrue(renderer.Labelled("sizing-rSquaredWithOtherCovariates"));
        await renderer.Event("id", "sizing-overallEventProportion", "oninput", new ChangeEventArgs { Value = "" });
        await renderer.ClickText("Validate parameters");
        await renderer.ClickText("Calculate sample size");
        Assert.IsTrue(renderer.Has("text", "Sample-size planning table"));
        Assert.IsFalse(renderer.Has("text", "Write inspected results"));
        Assert.AreEqual(0, host.Placements);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(0, workbook.Writes);
        await renderer.ClickText("Reset planning parameters");
        Assert.IsTrue(renderer.Labelled("sizing-hazardRatio"));
        Assert.IsFalse(renderer.Has("id", "sizing-covariateSd"));
    }

    [DataTestMethod]
    [DataRow(AnalysisIds.SampleSizeLogRank, SampleSizePlanningMethod.LogRankSampleSize, ".99")]
    [DataRow(AnalysisIds.SampleSizeCox, SampleSizePlanningMethod.CoxEventCountBinaryCovariate, ".975")]
    [DataRow(AnalysisIds.SampleSizeCox, SampleSizePlanningMethod.CoxEventCountContinuousCovariate, ".99")]
    public async Task SurvivalRejectsTargetsAtOrBelowTheTwoSidedApproximationBoundary(string id,
        SampleSizePlanningMethod method, string beta)
    {
        var descriptor = AnalysisCatalog.GetById(id);
        using var draft = CreateDraft(descriptor);
        draft.SelectMethod(method);
        draft.SetLocalizedBeta(beta, CultureInfo.InvariantCulture);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        var host = new SampleSizeOfficeWorkflowTests.ScalarHost();
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        await state.ValidateAsync();
        Assert.IsNull(state.ValidatedSampleSizeRequest, state.Code);
        await state.RunAsync();
        Assert.IsNull(state.PreparedDocument);
        Assert.IsTrue(state.ScalarIssues.Any(issue =>
            issue.Code == "planning.survival-power" && issue.FieldPath == "planning.beta"), state.Code);
        await state.RunAsync();
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, host.Placements);
        Assert.AreEqual(0, workbook.Writes);
    }

    [TestMethod]
    public void TypedSurvivalHandlersRefuseCrossFamilyRequestsAndInactiveRoles()
    {
        using var cox = CreateDraft(AnalysisCatalog.GetById(AnalysisIds.SampleSizeCox));
        using var logrank = CreateDraft(AnalysisCatalog.GetById(AnalysisIds.SampleSizeLogRank));
        var compiled = cox.Compile().Request!;
        var detached = new SampleSizeAnalysisInput(compiled.Method, compiled.Values, effectiveDefaultAlpha: .05);
        Assert.ThrowsException<SpreadsheetInputValidationException>(() =>
            AnalysisHandlerRegistry.Run(AnalysisIds.SampleSizeLogRank, compiled, new SampleSizeAnalysisOptions()));
        Assert.ThrowsException<SpreadsheetInputValidationException>(() =>
            AnalysisHandlerRegistry.Run(AnalysisIds.SampleSizeLogRank, detached, new SampleSizeAnalysisOptions()));
        Assert.ThrowsException<SpreadsheetInputValidationException>(() =>
            AnalysisHandlerRegistry.Run(AnalysisIds.SampleSizeCox, logrank.Compile().Request!, new SampleSizeAnalysisOptions()));
        Assert.ThrowsException<ArgumentOutOfRangeException>(() => cox.SelectMethod(SampleSizePlanningMethod.LogRankSampleSize));

        cox.SetField("hazardRatio", "1", CultureInfo.InvariantCulture);
        Assert.IsTrue(cox.Compile().Validation.Issues.Any(issue => issue.FieldPath == "planning.inputs.hazardRatio"));
        logrank.SetField("controlEventProportion", "0", CultureInfo.InvariantCulture);
        Assert.IsTrue(logrank.Compile().Validation.Issues.Any(issue => issue.FieldPath == "planning.inputs.controlEventProportion"));
        logrank.SetField("kappa", "0", CultureInfo.InvariantCulture);
        Assert.IsTrue(logrank.Compile().Validation.Issues.Any(issue => issue.FieldPath == "planning.inputs.kappa"));
    }

    [TestMethod]
    public async Task CoxOneEventPlanWritesUnavailableDimensionalVarianceWithoutEnrollment()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.SampleSizeCox);
        using var draft = CreateDraft(descriptor);
        draft.SelectMethod(SampleSizePlanningMethod.CoxEventCountContinuousCovariate);
        draft.SetField("covariateSd", "1e155", CultureInfo.InvariantCulture);
        draft.SetField("overallEventProportion", "", CultureInfo.InvariantCulture);
        var workbook = new AnalysisPilotTests.Workbook(new SpreadsheetRangeData());
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, new SampleSizeOfficeWorkflowTests.ScalarHost());
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(1, Result(state, "RequiredEvents"));
        Assert.IsNull(Result(state, "EstimatedNumberOfSubjects"));
        Assert.AreEqual("Unavailable at this numeric scale", Result(state, "EffectiveVariance"));
        var wire = await WriteOnce(state, workbook);
        Capture("cox-continuous-scaled-variance", draft.Method, wire, workbook);
    }

    private static SampleSizeOptionDraft CreateDraft(IAnalysisDescriptor descriptor) =>
        (SampleSizeOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;

    private static int ResultRow(SampleSizePlanningMethod method, string role) =>
        SampleSizeScalarSchemas.Describe(method).ResultFields.Select((field, index) => (field.Role, Index: index + 2))
            .Single(field => field.Role == role).Index;

    private static object? Result(AnalysisPilotState state, string role) =>
        ((OutputTableArtifact)state.PreparedDocument!.Artifacts[1]).Model.Values[
            ResultRow(state.ValidatedSampleSizeRequest!.Method, role), 1];

    private static OfficeOutputValue WrittenResult(SampleSizePlanningMethod method, AnalysisPilotTests.Workbook workbook, string role)
    {
        var table = workbook.Plan!.Tables[1];
        var top = table.Cells.Min(cell => cell.Row);
        var left = table.Cells.Min(cell => cell.Column);
        return table.Cells.Single(cell => cell.Row == top + ResultRow(method, role) && cell.Column == left + 1).Value;
    }

    private static void RejectOutputReplacement(AnalysisPilotState state, string role, int replacement)
    {
        var tables = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().ToArray();
        var results = tables[1].Model;
        var row = ResultRow(state.ValidatedSampleSizeRequest!.Method, role);
        results.Values[row, 1] = replacement;
        var forged = new OutputDocument([tables[0], new OutputTableArtifact(tables[1].Id, results, tables[1].Caption)]);
        Assert.ThrowsException<ArgumentException>(() => PortableOutputCodec.WriteDocument(forged));

        var wire = JsonNode.Parse(PortableOutputCodec.WriteDocument(state.PreparedDocument))!;
        var table = wire["artifacts"]![1]!["table"]!;
        var offset = row * table["columns"]!.GetValue<int>() + 1;
        table["values"]![offset] = new JsonObject
        {
            ["kind"] = "int32",
            ["data"] = replacement.ToString(CultureInfo.InvariantCulture)
        };
        Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(wire.ToJsonString()));
    }

    private static async Task<string> WriteOnce(AnalysisPilotState state, AnalysisPilotTests.Workbook workbook)
    {
        var document = state.PreparedDocument!;
        var wire = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        await state.WriteAsync(true);
        Assert.AreEqual(0, workbook.Writes);
        await state.InspectAsync();
        Assert.AreEqual(OutputOccupancy.Empty, state.Inspection?.State, state.Code);
        Assert.AreSame(document, state.PreparedDocument);
        Assert.AreEqual(0, workbook.Writes);
        await state.WriteResultsAsync();
        Assert.AreEqual(WriteCodes.Completed, state.Code);
        Assert.AreEqual(1, workbook.Writes);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(2, workbook.Plan!.Tables.Count);
        Assert.IsFalse(workbook.Plan.Tables.SelectMany(table => table.Cells).Any(cell => cell.IsPValue));
        await state.WriteResultsAsync();
        Assert.AreEqual(1, workbook.Writes);
        return wire;
    }

    private static void Capture(string name, SampleSizePlanningMethod method, string wire, AnalysisPilotTests.Workbook workbook)
    {
        if (Environment.GetEnvironmentVariable("BESHSTAT_SURVIVAL_SIZING_CAPTURES") is not { Length: > 0 } directory) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, name + ".json"),
            JsonSerializer.Serialize(new { method = method.ToString(), document = wire, plan = workbook.Plan, intent = workbook.Intent },
                new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
    }

    private sealed class Ready : IOfficeHostReadiness
    {
        public Task<HostStatus> InitializeAsync(CancellationToken cancellationToken = default, bool retry = false) =>
            Task.FromResult(new HostStatus(HostState.Excel, "office.excel-ready"));

        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }
}
