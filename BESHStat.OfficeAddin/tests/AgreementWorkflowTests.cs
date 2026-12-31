using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.Agreement;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class AgreementWorkflowTests
{
    [TestMethod]
    public async Task KappaRetainsTypedAlignedRatingsAndWritesOnlyAfterInspection()
    {
        var pairs = new[] { (20, "=High", "=High"), (5, "=High", "Low"), (5, "Low", "=High"), (20, "Low", "Low") };
        var first = pairs.SelectMany(group => Enumerable.Repeat<object?[]>([group.Item2], group.Item1)).ToList();
        var second = pairs.SelectMany(group => Enumerable.Repeat<object?[]>([group.Item3], group.Item1)).ToList();
        first.Insert(4, [null]);
        second.Insert(4, ["Low"]);
        first.InsertRange(0, [[999], ["First rater"]]);
        second.Insert(0, ["Second rater"]);
        var sources = new[] { Range(6, 1, first.ToArray()), Range(7, 4, second.ToArray()) };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Kappa);
        using var draft = (KappaOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        CollectionAssert.AreEqual(Enumerable.Range(8, 51).Where(row => row != 12).ToArray(),
            ((PreparedAgreementPairs)state.PreparedAgreementInput!).Pairs.Select(pair => pair.Reference.Origin.WorksheetRow).ToArray());
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsNull(state.AgreementWriteBlockReason);
        Assert.AreEqual(0, state.Plots.Count);
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(.6, FindResult(workbook.Plan!, "Kappa").Value.NumberValue!.Value, 1e-12);
        Assert.AreEqual(1, host.AgreementReads);
        Capture("cohens-kappa", sources, wire, workbook, host.Plots, newWorkflow: true);

        draft.Interval = AgreementCiMethod.BootstrapBCa;
        draft.ReplicatesText = "200";
        Assert.IsFalse(state.Current || state.CanWrite);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsNull(state.AgreementWriteBlockReason);
        var bca = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(.6, FindResult(workbook.Plan!, "Kappa").Value.NumberValue!.Value, 1e-12);
        Assert.IsNotNull(FindResult(workbook.Plan!, "Kappa", 2).Value.NumberValue);
        Assert.AreEqual(2, workbook.Writes);
        Capture("cohens-kappa-corrected-bca", sources, bca, workbook, host.Plots, newWorkflow: true);
    }

    [TestMethod]
    public async Task LinWritesOneImmutableFitAndRejectsClippedEndpoints()
    {
        var sources = new[] {
            Range(6, 1, [999], ["Reference"], [3], [5], [null], [8], [9], [null], [13], [16]),
            Range(7, 4, ["Test"], [4], [4], [5], [9], [12], [7], [10], [19], [999])
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.LinConcordance);
        using var draft = (LinOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        CollectionAssert.AreEqual(new[] { 8, 9, 11, 12, 14, 15 },
            ((PreparedAgreementPairs)state.PreparedAgreementInput!).Pairs.Select(pair => pair.Reference.Origin.WorksheetRow).ToArray());
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsNull(state.AgreementWriteBlockReason);
        var plot = state.Plots.Single();
        Assert.AreEqual("lin-concordance", plot.ReferenceKey);
        Assert.IsTrue(state.PreviewPlot(plot)?.Svg.Contains("Identity reference", StringComparison.Ordinal) == true);
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(.893514811849, FindResult(workbook.Plan!, "Lin CCC").Value.NumberValue!.Value, 1e-12);
        Assert.AreEqual(1, host.AgreementReads);
        Capture("lins-ccc", sources, wire, workbook, host.Plots, newWorkflow: true);

        var exact = new[] { Range(6, 1, ["Reference"], [1], [2], [3], [4]),
            Range(6, 4, ["Test"], [1], [2], [3], [4]) };
        var exactWorkbook = new AnalysisPilotTests.Workbook(exact[0]);
        using var exactDraft = new LinOptionDraft(new());
        var exactHost = SourceHost(exact, paired: true);
        await using var exactState = new AnalysisPilotState(descriptor, exactDraft, exactWorkbook, exactHost);
        SetReferences(exactState, exact, paired: true);
        await exactState.ValidateAsync();
        await exactState.RunAsync();
        Assert.AreEqual("analysis.completed", exactState.Code);
        Assert.IsNull(exactState.AgreementWriteBlockReason);
        var exactWire = CheckDocument(exactState);
        await WriteAfterInspect(exactState, exactWorkbook);
        Assert.AreEqual(1d, FindResult(exactWorkbook.Plan!, "Lin CCC").Value.NumberValue!.Value);
        Assert.IsNull(FindResult(exactWorkbook.Plan!, "Lin CCC", 2).Value.NumberValue);
        Assert.AreEqual(1, exactHost.Plots.Count);
        Capture("lins-ccc-corrected-endpoint", exact, exactWire, exactWorkbook, exactHost.Plots, newWorkflow: true);
    }

    [TestMethod]
    public async Task DegenerateAgreementInputsRemainUnwritable()
    {
        var sources = new[] { Range(6, 1, ["Reference"], [1], [1], [1], [1]), Range(6, 4, ["Test"], [1], [1], [1], [1]) };
        foreach (var id in new[] { AnalysisIds.Kappa, AnalysisIds.LinConcordance })
        {
            var descriptor = AnalysisCatalog.GetById(id);
            using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
            var workbook = new AnalysisPilotTests.Workbook(sources[0]);
            await using var state = new AnalysisPilotState(descriptor, draft, workbook, SourceHost(sources, paired: true));
            SetReferences(state, sources, paired: true);
            await state.RunAsync();
            Assert.IsNull(state.PreparedDocument);
            await state.InspectAsync();
            await state.WriteResultsAsync();
            Assert.AreEqual(0, workbook.Writes);
        }
    }

    [TestMethod]
    public async Task LinWritesCorrectedSmallProbabilityAndScaledGeometry()
    {
        var sources = new[] {
            Range(7, 1, ["Reference"], [1e154], [2e154], [3e154], [4e154], [5e154], [6e154]),
            Range(7, 4, ["Test"], [1e154], [2e154], [3e154], [4e154], [5e154], [7.15e154])
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.LinConcordance);
        using var draft = new LinOptionDraft(new()) { NullText = "-0.99" };
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        var host = SourceHost(sources, paired: true);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        var hypothesis = workbook.Plan!.Tables.Single(table => table.ArtifactId == "table-agreement.lin-concordance-3");
        var p = hypothesis.Cells.Single(cell => cell.Row == 2 && cell.Column == 2).Value.NumberValue!.Value;
        Assert.AreEqual(1d, p / 2.5896054425518014e-16, 5e-12);
        Assert.AreEqual(1, host.Plots.Count);
        Capture("lins-ccc-corrected-tail", sources, wire, workbook, host.Plots, newWorkflow: true);
    }

    [TestMethod]
    public async Task KappaWritesThePointWithUndefinedJackknifeUncertainty()
    {
        var sources = new[] { Range(6, 1, ["Rater 1"], [0], [0], [1]), Range(6, 4, ["Rater 2"], [0], [0], [1]) };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Kappa);
        using var draft = new KappaOptionDraft(new()) { Interval = AgreementCiMethod.Jackknife };
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        var host = SourceHost(sources, paired: true);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        await state.RunAsync();
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(1d, FindResult(workbook.Plan!, "Kappa").Value.NumberValue!.Value);
        Assert.IsNull(FindResult(workbook.Plan!, "Kappa", 2).Value.NumberValue);
        Assert.IsNull(FindResult(workbook.Plan!, "Kappa", 4).Value.NumberValue);
        Assert.AreEqual(0, host.Plots.Count);
        Capture("cohens-kappa-corrected-partial", sources, wire, workbook, host.Plots, newWorkflow: true);
    }

    [TestMethod]
    public async Task DemingInspectsAlignedMeasurementsAndWritesTheStoredFit()
    {
        var sources = new[] {
            Range(10, 1, [999], ["Reference"], [1], [2], [4], [7], [9], [13], [16], [20]),
            Range(11, 4, ["Test"], [5], [4], [11], [12], [18], [22], [25], [31], [999])
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Deming);
        using var draft = (DemingOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        CollectionAssert.AreEqual(Enumerable.Range(12, 8).ToArray(),
            ((PreparedAgreementPairs)state.PreparedAgreementInput!).Pairs.Select(pair => pair.Reference.Origin.WorksheetRow).ToArray());
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var plot = state.Plots.Single();
        Assert.AreEqual("deming-fit", plot.ReferenceKey);
        Assert.IsTrue(state.PreviewPlot(plot)?.Svg.Contains("Regression line", StringComparison.Ordinal) == true);
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(1, host.AgreementReads);
        Assert.AreEqual(1, host.Plots.Count);
        Assert.AreEqual(1.4154571081602618, FindResult(workbook.Plan!, "Slope").Value.NumberValue!.Value, 1e-12);
        Capture("deming-regression", sources, wire, workbook, host.Plots, newWorkflow: true);
    }

    [TestMethod]
    public void DemingPointwiseCompanionsCannotEraseAnAdmittedMeasurementRow()
    {
        var sources = new[] {
            Range(10, 1, ["Reference"], [null], [2], [4], [7], [9]),
            Range(10, 4, ["Test"], [3], [4], [11], [12], [18]),
            Range(12, 6, [1], [1], [1], [1]),
            Range(12, 7, [1], [1], [1], [1])
        };
        using var draft = new DemingOptionDraft(new());
        draft.VarianceModel = DemingVarianceModel.KnownPointwiseSD;
        var ready = AgreementCompilation.Compile(sources, draft, SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Error, default);
        CollectionAssert.AreEqual(new[] { 12, 13, 14, 15 }, ((PreparedAgreementPairs)ready.Input!).Pairs
            .Select(pair => pair.ReferenceSd.Origin.WorksheetRow).ToArray());
        sources[0].Rows[1][0] = new() { Kind = SpreadsheetCellKind.Number, NumberValue = 1 };
        var missing = AgreementCompilation.Compile(sources, draft, SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Error, default);
        Assert.IsNull(missing.Input);
        Assert.AreEqual(2, missing.Issues.Count(issue => issue.Code == "agreement.sd" && issue.WorksheetRow == 11));
    }

    [TestMethod]
    public async Task DemingUnsafeClassicalSlopeSurfacesAnActionableRunFault()
    {
        var sources = new[] {
            Range(10, 1, ["Reference"], [1], [2], [3]),
            Range(10, 4, ["Test"], [5], [3], [1])
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Deming);
        using var draft = (DemingOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(-2d, FindResult(workbook.Plan!, "Slope").Value.NumberValue!.Value, 1e-12);
        Assert.AreEqual(7d, FindResult(workbook.Plan!, "Intercept").Value.NumberValue!.Value, 1e-12);
        CollectionAssert.AreEqual(new[] { 5d, 1d }, state.Plots.Single().Data!.ScatterGeometry.Series[1].YValues);
        Capture("deming-negative-corrected", sources, wire, workbook, host.Plots, newWorkflow: true);
    }

    [TestMethod]
    public async Task DemingOriginWritesWithUnestimatedIntercept()
    {
        var sources = new[] {
            Range(10, 1, ["Reference"], [1], [2], [3]),
            Range(10, 4, ["Test"], [3], [3], [6])
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Deming);
        using var draft = (DemingOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.FitIntercept = false;
        draft.LambdaText = "4";
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        await state.RunAsync();
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(1.995643261013669, FindResult(workbook.Plan!, "Slope").Value.NumberValue!.Value, 1e-12);
        Assert.AreEqual(0d, FindResult(workbook.Plan!, "Intercept").Value.NumberValue!.Value);
        Assert.IsNull(FindResult(workbook.Plan!, "Intercept", 2).Value.NumberValue);
        Capture("deming-origin-corrected", sources, wire, workbook, host.Plots, newWorkflow: true);
    }

    [TestMethod]
    public async Task DemingExactLineBcaPreservesTheFitAndRefusesAWrite()
    {
        var sources = new[] {
            Range(10, 1, Enumerable.Repeat<object?[]>(["Reference"], 1).Concat(
                Enumerable.Range(1, 12).Select(value => new object?[] { value })).ToArray()),
            Range(10, 4, Enumerable.Repeat<object?[]>(["Test"], 1).Concat(
                Enumerable.Range(1, 12).Select(value => new object?[] { 3 * value + 1 })).ToArray())
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Deming);
        using var draft = (DemingOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.Interval = DemingIntervalMethod.BootstrapBCa;
        draft.ReplicatesText = "200";
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsNotNull(state.AgreementWriteBlockReason);
        Assert.IsFalse(state.CanInspect);
        Assert.AreEqual(1, state.Plots.Count);
        CheckDocument(state);
        await state.InspectAsync();
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
    }

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public async Task BlandAltmanWritesSimpleLimitsAndHoldsUnverifiedRepeatedUncertainty(bool repeated)
    {
        var sources = repeated ? new[] {
            Range(10, 1, ["Reference"], [10], [20], [30], [40], [50], [60]),
            Range(10, 4, ["Test"], [9], [21], [39], [51], [69], [81]),
            Range(10, 7, ["Subject"], ["A"], ["A"], ["B"], ["B"], ["C"], ["C"])
        } : new[] {
            Range(10, 1, ["Reference"], [8], [10], [12], [15], [20]),
            Range(10, 4, ["Test"], [11], [9], [16], [17], [25])
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.BlandAltman);
        using var draft = (BlandAltmanOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var plot = state.Plots.Single();
        Assert.AreEqual("bland-altman-limits", plot.ReferenceKey);
        Assert.IsTrue(state.PreviewPlot(plot)?.Svg.Contains("Lower limit of agreement", StringComparison.Ordinal) == true);
        var wire = CheckDocument(state);
        if (repeated)
        {
            Assert.IsNull(state.AgreementWriteBlockReason);
            Assert.IsTrue(plot.Data!.ScatterGeometry.Series.Any(series => series.Name == "Subject means"));
            await WriteAfterInspect(state, workbook);
            Assert.AreEqual(5.773502691896258, FindResult(workbook.Plan!, "Bias (test relative to reference)", 4).Value.NumberValue!.Value, 1e-12);
            Assert.IsNull(FindResult(workbook.Plan!, "Lower limit of agreement", 2).Value.NumberValue);
            Capture("bland-altman-repeated-partial", sources, wire, workbook, host.Plots, newWorkflow: true);
            draft.UseDecisionLimits = true;
            draft.LowerText = "-30";
            draft.UpperText = "40";
            Assert.IsFalse(state.Current || state.CanWrite);
            await state.ValidateAsync();
            await state.RunAsync();
            Assert.IsNotNull(state.AgreementWriteBlockReason);
            Assert.IsFalse(state.CanInspect);
            await state.InspectAsync();
            await state.WriteResultsAsync();
            Assert.AreEqual(1, workbook.Writes);
        }
        else
        {
            await WriteAfterInspect(state, workbook);
            Assert.AreEqual(1, host.AgreementReads);
            Assert.AreEqual(2.6, FindResult(workbook.Plan!, "Bias (test relative to reference)").Value.NumberValue!.Value, 1e-12);
            Assert.AreEqual(-1.912258857822764, FindResult(workbook.Plan!, "Lower limit of agreement").Value.NumberValue!.Value, 1e-12);
            Capture("bland-altman-simple", sources, wire, workbook, host.Plots, newWorkflow: true);
        }
    }

    [TestMethod]
    public async Task BlandAltmanWholeSubjectUncertaintyWritesTheRequestedDecisionTable()
    {
        var sources = new[] {
            Range(10, 1, ["Reference"], [10], [20], [30], [40], [50], [60]),
            Range(10, 4, ["Test"], [9], [21], [39], [51], [69], [81]),
            Range(10, 7, ["Subject"], ["A"], ["A"], ["B"], ["B"], ["C"], ["C"])
        };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.BlandAltman);
        using var draft = (BlandAltmanOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.Interval = AgreementCiMethod.Jackknife;
        draft.UseDecisionLimits = true;
        draft.LowerText = "-30";
        draft.UpperText = "40";
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        await state.RunAsync();
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(6, state.Plots.Single().Data!.ScatterGeometry.Series.Count(series => series.Name.Contains(" CI ")));
        Assert.AreEqual(true, FindResult(workbook.Plan!, "LoA confidence intervals within allowable limits").Value.BooleanValue);
        Capture("bland-altman-repeated-cluster", sources, wire, workbook, host.Plots, newWorkflow: true);
    }

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public async Task PassingBablokUsesOneCheckedFitAndWritesAfterExplicitInspection(bool grouped)
    {
        var sources = PassingBablokRanges(grouped);
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.PassingBablok);
        using var draft = (PassingBablokOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        draft.FollowGlobalAlpha(.20);
        Assert.AreEqual(.05, draft.ValidatedAlpha);
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        Assert.IsTrue(state.CanRun);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var admitted = (PreparedAgreementPairs)state.PreparedAgreementInput!;
        Assert.AreEqual("X", admitted.ReferenceName);
        Assert.AreEqual("Y", admitted.TestName);
        Assert.AreEqual(grouped ? "Group" : null, admitted.KeyName);
        CollectionAssert.AreEqual(Enumerable.Range(22, 8).ToArray(),
            admitted.Pairs.Select(pair => pair.Reference.Origin.WorksheetRow).ToArray());
        Assert.AreEqual(9, admitted.Pairs[0].Test.Origin.WorksheetColumn);
        Assert.AreEqual("verified-Office-workbook", admitted.Pairs[0].Test.Origin.WorkbookId);
        if (grouped) Assert.AreEqual(5, admitted.Pairs[0].Key.Origin.WorksheetColumn);
        Assert.AreSame(admitted, state.PreparedAgreementInput);
        Assert.AreEqual(0, workbook.Reads);
        Assert.AreEqual(1, host.AgreementReads);

        var fit = state.Plots.Single();
        var geometry = fit.Data!.ScatterGeometry;
        Assert.AreEqual("passing-bablok-fit", geometry.Key);
        Assert.AreEqual("X", geometry.XAxisTitle);
        Assert.AreEqual("Y", geometry.YAxisTitle);
        CollectionAssert.AreEqual(Enumerable.Range(1, 8).Select(value => (double)value).ToArray(), geometry.Series[0].XValues.ToArray());
        CollectionAssert.AreEqual(Enumerable.Range(1, 8).Select(value => 2d * value + 3d).ToArray(), geometry.Series[0].YValues.ToArray());
        Assert.IsTrue(geometry.Series[1].XValues.Zip(geometry.Series[1].YValues, (x, y) => y == 2 * x + 3).All(valid => valid));
        CollectionAssert.AreEqual(geometry.Series[2].XValues.ToArray(), geometry.Series[2].YValues.ToArray());
        Assert.IsTrue(state.PreviewPlot(fit)?.Svg.Contains("<circle", StringComparison.Ordinal) == true);
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(1, host.Plots.Count);
        Assert.AreEqual(fit.Id, host.Plots.Single().ArtifactId);
        Assert.AreEqual(2d, FindResult(workbook.Plan!, "Slope").Value.NumberValue!.Value, 1E-12);
        Assert.AreEqual(3d, FindResult(workbook.Plan!, "Intercept").Value.NumberValue!.Value, 1E-12);
        Assert.AreEqual(grouped ? 3 : 2, workbook.Plan!.Tables.Count);
        Capture(grouped ? "passing-bablok-grouped" : "passing-bablok-classical", sources, wire, workbook, host.Plots);
    }

    [DataTestMethod]
    [DataRow(true, false, "office.xy")]
    [DataRow(false, true, "office.png")]
    [DataRow(false, false, null)]
    public async Task PassingBablokSelectsWorksheetRouteBeforeConsent(bool native, bool image, string? renderer)
    {
        var sources = PassingBablokRanges(false);
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.PassingBablok);
        using var draft = new PassingBablokOptionDraft(new());
        var host = new PortableChartTests.ChartHost(new("workbook.ok", "OfficeOnline", native, true, true))
        {
            AgreementRead = SourceHost(sources, paired: true).AgreementRead
        };
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        state.SetAllowChartImage(image);
        Assert.IsFalse(state.HasInspectedChartDecisions);
        Assert.AreEqual("Check destination", state.WorksheetChartDecisions.Single().Outcome);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        Assert.AreEqual(renderer, host.Plots.SingleOrDefault()?.Renderer);
        Assert.AreEqual(1, host.Probes);
        Assert.IsTrue(state.ShowsEmptyConfirmation);
        Assert.IsTrue(state.HasInspectedChartDecisions);
        var decision = state.WorksheetChartDecisions.Single();
        Assert.AreEqual(renderer switch { "office.xy" => "Editable Excel XY chart",
            "office.png" => "Static worksheet picture", _ => "Omitted" }, decision.Outcome);
        if (native) StringAssert.Contains(decision.Fidelity!, "linked helper cells");
        if (image) StringAssert.Contains(decision.Fidelity!, "does not update");
        if (renderer is null) StringAssert.Contains(decision.Reason!, "allow a static picture");
        Console.WriteLine($"{decision.Caption} | {decision.Outcome} | {decision.Reason} | {decision.Fidelity} | route={renderer ?? "omitted"} | before={workbook.Writes}");
        await state.WriteAsync();
        Assert.AreEqual("output.completed", state.Code);
        Assert.AreEqual(1, host.AgreementReads);
        Assert.AreEqual(1, workbook.Writes);
        Console.WriteLine($"write={state.Code} | after={workbook.Writes}");
        var figure = state.PreviewPlot(state.Plots.Single())!;
        if (renderer == "office.png")
            Assert.AreEqual(figure.Svg, host.Plots[0].Svg);
        if (native)
        {
            PortableChartTests.Capture("office-passing-bablok",
                ChartDocumentProjection.Capture("office-passing-bablok", state.Plots));
            var scatter = host.Plots[0].Scatter!;
            CollectionAssert.AreEqual(new[] { ChartSeriesRole.Observation, ChartSeriesRole.Fit, ChartSeriesRole.Reference },
                scatter.Series.Select(series => series.Role!.Value).ToArray());
            CollectionAssert.AreEqual(Enumerable.Range(1, 8).Select(n => (double)n).ToArray(), scatter.Series[0].X);
            CollectionAssert.AreEqual(new[] { 5d, 19d }, scatter.Series[1].Y);
            CollectionAssert.AreEqual(new[] { 1d, 8d }, scatter.Series[2].Y);
            var document = state.PreparedDocument!;
            var target = TargetPlanner.Create(new SpreadsheetOutputTarget
            {
                Destination = SpreadsheetOutputDestination.NewWorksheet, WorksheetName = "Chart", StartRow = 9, StartColumn = 7
            }, HostCapabilityProfiles.WindowsExcelDna());
            var preferences = OfficePreferenceTests.Snapshot();
            var wire = OutputPlanPresentation.Prepare(document, target.ToTarget(), .05, preferences, false, out var prefix);
            var count = scatter.HelperPositions!.Value;
            Assert.AreEqual(70, count);
            var exact = PortableWorksheetCharts.Prepare(prefix, target, wire, "exact", host.Probe, count,
                false, null, ChartPlacement.Below, default);
            Assert.AreEqual("office.xy", exact.Plots.Single().Renderer);
            var shortByOne = PortableWorksheetCharts.Prepare(prefix, target, wire, "short", host.Probe, count - 1,
                false, null, ChartPlacement.Below, default);
            Assert.AreEqual("chart.helper-budget", shortByOne.Diagnostic);
            Assert.AreEqual(0, shortByOne.Plots.Count);
        }
    }

    [DataTestMethod]
    [DataRow(IccEstimatorChoice.OneOne, 14d / 117d)]
    [DataRow(IccEstimatorChoice.OneAverage, 42d / 145d)]
    [DataRow(IccEstimatorChoice.TwoOne, 118d / 633d)]
    [DataRow(IccEstimatorChoice.TwoAverage, 354d / 869d)]
    [DataRow(IccEstimatorChoice.ThreeOne, 118d / 489d)]
    [DataRow(IccEstimatorChoice.ThreeAverage, 354d / 725d)]
    public async Task IccSelectorsBindTheSameOrderedRatersAndTheirOwnModel(IccEstimatorChoice choice, double expected)
    {
        var source = IccSource();
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Icc);
        using var draft = (IccOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        Assert.AreEqual(IccEstimatorChoice.OneOne, draft.Choice);
        Assert.IsTrue(draft.Repeatability);
        draft.Choice = choice;
        draft.FollowGlobalAlpha(.07);
        draft.SetAlpha(".10");
        Assert.AreEqual(.10, draft.ValidatedAlpha);
        Assert.IsFalse(draft.AlphaInherited);
        draft.Repeatability = (int)choice % 2 == 0;
        var host = SourceHost([source], paired: false);
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, [source], paired: false);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        var admitted = (PreparedAgreementIcc)state.PreparedAgreementInput!;
        Assert.AreEqual(draft.OneWay, admitted.OneWay);
        CollectionAssert.AreEqual(new[] { "A", "B", "C" }, admitted.Raters.ToArray());
        CollectionAssert.AreEqual(Enumerable.Range(18, 6).ToArray(),
            admitted.AdmittedSubjects.Select(subject => subject.Measurements[2].Origin.WorksheetRow).ToArray());
        Assert.AreEqual(6, admitted.AdmittedSubjects[0].Measurements[2].Origin.WorksheetColumn);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.AreEqual(0, state.Plots.Count);
        Assert.AreEqual(1, host.AgreementReads);
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        var cells = workbook.Plan!.Tables.Single().Cells;
        Assert.IsTrue(cells.Any(cell => cell.Value.NumberValue is double actual && Math.Abs(actual - expected) < 1E-12));
        Assert.AreEqual(draft.Repeatability,
            cells.Any(cell => cell.Value.TextValue?.Contains("SEM", StringComparison.Ordinal) == true));
        Assert.AreEqual(0, host.Plots.Count);
        Capture("icc-" + choice, [source], wire, workbook, host.Plots);
        draft.Reset();
        Assert.AreEqual(IccEstimatorChoice.OneOne, draft.Choice);
        Assert.AreEqual(.07, draft.ValidatedAlpha);
        Assert.IsTrue(draft.AlphaInherited && draft.Repeatability);
        Assert.IsFalse(state.Current || state.CanWrite);
    }

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public async Task CorrectedPassingBablokWritesLimitsAndUnboundedReasonFromOneFit(bool vertical)
    {
        var sources = vertical
            ? new[] { Range(21, 1, ["X"], [1], [1], [1], [1], [2], [3], [4], [5]),
                      Range(21, 9, ["Y"], [3], [4], [5], [6], [6], [8], [10], [12]) }
            : new[] { Range(21, 1, ["X"], [-19], [-18], [-17], [-16], [-15], [-14], [-13], [-12]),
                      Range(21, 9, ["Y"], [2], [5], [5], [8], [7], [10], [9], [13]) };
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.PassingBablok);
        using var draft = new PassingBablokOptionDraft(new());
        var host = SourceHost(sources, paired: true);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired: true);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(1, host.AgreementReads);
        Assert.AreEqual(1, host.Plots.Count);
        var plan = workbook.Plan!;
        if (vertical)
        {
            Assert.AreEqual(2d, FindResult(plan, "Slope").Value.NumberValue!.Value, 1E-12);
            Assert.AreEqual(1.5d, FindResult(plan, "Slope", 2).Value.NumberValue!.Value, 1E-12);
            Assert.IsNull(FindResult(plan, "Slope", 3).Value.NumberValue);
            Assert.AreEqual("The upper confidence limit is unbounded.", FindResult(plan, "Slope", 5).Value.TextValue);
            Assert.IsNull(FindResult(plan, "Intercept", 2).Value.NumberValue);
            Assert.AreEqual(3.5d, FindResult(plan, "Intercept", 3).Value.NumberValue!.Value, 1E-12);
            Assert.AreEqual("The lower confidence limit is unbounded.", FindResult(plan, "Intercept", 5).Value.TextValue);
        }
        else
        {
            Assert.AreEqual(707d / 24d, FindResult(plan, "Intercept").Value.NumberValue!.Value, 1E-12);
            Assert.AreEqual(22.5d, FindResult(plan, "Intercept", 2).Value.NumberValue!.Value, 1E-12);
            Assert.AreEqual(38.5d, FindResult(plan, "Intercept", 3).Value.NumberValue!.Value, 1E-12);
        }
        Capture(vertical ? "passing-bablok-vertical-unbounded" : "passing-bablok-negative-domain", sources, wire, workbook, host.Plots);
    }

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public async Task CorrectedIccWritesIndependentCoefficientLimitsAndRepeatability(bool exactZero)
    {
        var source = exactZero
            ? Range(17, 4, ["A", "B", "C"], [1, 2, 5], [2, 3, 6], [4, 5, 8], [8, 9, 12])
            : Range(17, 4, ["A", "B"], [0, 0], [1, -1], [0, 2], [0, 0]);
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.Icc);
        using var draft = new IccOptionDraft(new(exactZero ? IccEstimatorChoice.ThreeOne : IccEstimatorChoice.TwoAverage));
        var host = SourceHost([source], paired: false);
        var workbook = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, [source], paired: false);
        await state.ValidateAsync();
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var wire = CheckDocument(state);
        await WriteAfterInspect(state, workbook);
        Assert.AreEqual(0, host.Plots.Count);
        var plan = workbook.Plan!;
        var estimate = exactZero ? "ICC(3,1)" : "ICC(2,2)";
        Assert.AreEqual(exactZero ? 1d : -5d, FindResult(plan, estimate).Value.NumberValue!.Value, 1E-12);
        Assert.IsNull(FindResult(plan, estimate, 2).Value.NumberValue);
        Assert.IsNull(FindResult(plan, estimate, 3).Value.NumberValue);
        StringAssert.Contains(FindResult(plan, estimate, 4).Value.TextValue, "confidence interval is unavailable");
        Assert.AreEqual(exactZero ? 0d : 2.26317146815234d,
            FindResult(plan, "Repeatability coefficient").Value.NumberValue!.Value, 1E-10);
        if (exactZero)
        {
            Assert.AreEqual(0d, FindResult(plan, "Repeatability coefficient", 2).Value.NumberValue!.Value);
            Assert.AreEqual(0d, FindResult(plan, "Repeatability coefficient", 3).Value.NumberValue!.Value);
            Assert.AreEqual(0d, FindResult(plan, "SEM (standard error of measurement)").Value.NumberValue!.Value);
        }
        Capture(exactZero ? "icc-zero-residual" : "icc-pole", [source], wire, workbook, host.Plots);
    }

    [DataTestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public async Task AgreementRejectsSourceChangesAfterInspection(bool paired)
    {
        var sources = paired ? PassingBablokRanges(true) : [IccSource()];
        var descriptor = AnalysisCatalog.GetById(paired ? AnalysisIds.PassingBablok : AnalysisIds.Icc);
        using var draft = new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var host = SourceHost(sources, paired);
        var workbook = new AnalysisPilotTests.Workbook(sources[0]);
        await using var state = new AnalysisPilotState(descriptor, draft, workbook, host);
        SetReferences(state, sources, paired);
        await state.ValidateAsync();
        await state.RunAsync();
        await state.InspectAsync();
        Assert.IsTrue(state.CanWrite, state.Code);
        host.CheckCode = "user.document-changed";
        await state.WriteResultsAsync();
        Assert.AreEqual(0, workbook.Writes);
        Assert.IsFalse(state.CanWrite || state.Current);
    }

    [TestMethod]
    public void MissingGroupAndEmptySubjectRetainTheirOriginalRows()
    {
        var groupedSources = PassingBablokRanges(true);
        groupedSources[2].Rows[24 - groupedSources[2].StartRow][0] = new();
        var pb = AgreementCompilation.Compile(groupedSources,
            new PassingBablokOptionDraft(new()), SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Error, default);
        Assert.IsTrue(pb.Input is PreparedAgreementPairs);
        CollectionAssert.AreEqual(new[] { 24 }, pb.Preview!.ExcludedWorksheetRows.ToArray());
        Assert.IsTrue(pb.Issues.Any(issue => issue.Code == "agreement.group-missing" && issue.WorksheetColumn == 5));

        var source = IccSource();
        source.Rows[2] = [new(), new(), new()];
        source.Rows[4][1] = new();
        using var draft = new IccOptionDraft(new(IccEstimatorChoice.OneOne, .05, true));
        var oneWay = AgreementCompilation.Compile([source], draft, SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Error, default);
        Assert.AreEqual(5, ((PreparedAgreementIcc)oneWay.Input!).AdmittedSubjects.Count);
        CollectionAssert.AreEqual(new[] { 19 }, oneWay.Preview!.ExcludedWorksheetRows.ToArray());
        draft.Choice = IccEstimatorChoice.ThreeOne;
        var twoWay = AgreementCompilation.Compile([source], draft, SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Error, default);
        Assert.AreEqual(4, ((PreparedAgreementIcc)twoWay.Input!).AdmittedSubjects.Count);
        CollectionAssert.AreEqual(new[] { 19, 21 }, twoWay.Preview!.ExcludedWorksheetRows.ToArray());
        foreach (var row in source.Rows.Skip(1)) row[1] = new();
        var noRater = AgreementCompilation.Compile([source], draft, SpreadsheetHeaderMode.Required, UnexpectedNumericCellPolicy.Error, default);
        Assert.IsNull(noRater.Input);
        Assert.IsTrue(noRater.Issues.Any(issue => issue.Code == "icc.unobserved-rater" && issue.WorksheetColumn == 5));
    }

    [TestMethod]
    public void PhysicalJoinRequiresMatchingVerifiedWorkbookIdentitiesWhenNamesAreUnavailable()
    {
        var ranges = PassingBablokRanges(false);
        SpreadsheetTypedParseResult<SpreadsheetTransportFrame> Join() => SpreadsheetSelectionTransport.JoinColumns(
            new() { Ranges = ranges.ToList() }, SpreadsheetAreaAlignment.PhysicalIntersection);
        Assert.IsTrue(Join().Success);
        ranges[1].WorkbookId = "other-workbook";
        Assert.IsFalse(Join().Success);
        ranges[0].WorkbookId = ranges[1].WorkbookId = "";
        Assert.IsFalse(Join().Success);
    }

    private static async Task WriteAfterInspect(AnalysisPilotState state, AnalysisPilotTests.Workbook workbook)
    {
        var previousWrites = workbook.Writes;
        await state.WriteResultsAsync();
        Assert.AreEqual(previousWrites, workbook.Writes);
        Assert.IsTrue(state.ShowsEmptyConfirmation);
        Assert.IsTrue(state.CanWrite, state.Code);
        await state.WriteAsync();
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(previousWrites + 1, workbook.Writes);
        await state.WriteResultsAsync();
        Assert.AreEqual(previousWrites + 1, workbook.Writes);
    }

    private static OfficeOutputCell FindResult(OfficeOutputPlan plan, string label, int offset = 1)
    {
        var table = plan.Tables.Single(item => item.Cells.Any(cell => cell.Value.TextValue == label));
        var caption = table.Cells.Single(cell => cell.Value.TextValue == label);
        return table.Cells.Single(cell => cell.Row == caption.Row && cell.Column == caption.Column + offset);
    }

    private static string CheckDocument(AnalysisPilotState state)
    {
        var wire = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        return wire;
    }

    private static void SetReferences(AnalysisPilotState state, SpreadsheetRangeData[] sources, bool paired)
    {
        var address = sources.Select(source => SpreadsheetRangeReference.FromAddress(source.Address, source.WorksheetName).QualifiedAddress).ToArray();
        if (paired)
        {
            state.FirstPairedReference.Edit(address[0]);
            state.SecondPairedReference.Edit(address[1]);
            if (address.Length >= 3) state.InputReference.Edit(address[2]);
            if (address.Length == 4) state.TestSdReference.Edit(address[3]);
        }
        else state.InputReference.Edit(address[0]);
    }

    private static AnalysisPilotTests.Host SourceHost(SpreadsheetRangeData[] sources, bool paired) => new()
    {
        AgreementRead = (selected, isPaired, _) =>
        {
            Assert.AreEqual(paired, isPaired);
            CollectionAssert.AreEqual(sources.Select(source => source.Address).ToArray(),
                selected.Select(part => part.Reference.Address).ToArray());
            return Task.FromResult<PairedSourceReply?>(new()
            {
                Code = "workbook.ok", SessionIdentity = "session", SourceToken = "source",
                WorkbookIdentity = "verified-Office-workbook",
                Parts = sources.Select(source => new PairedSourcePart
                {
                    Metadata = new() { WorksheetId = source.WorksheetId, WorksheetName = source.WorksheetName,
                        Address = source.Address, StartRow = source.StartRow, StartColumn = source.StartColumn,
                        RowCount = source.RowCount, ColumnCount = source.ColumnCount },
                    Rows = source.Rows.Select(row => row.Select(cell => new CellReply
                    {
                        Kind = cell.Kind, TextValue = cell.TextValue, NumberValue = cell.NumberValue,
                        BooleanValue = cell.BooleanValue, NumberFormat = cell.NumberFormat, NativeErrorCode = cell.NativeErrorCode
                    }).ToList()).ToList()
                }).ToList()
            });
        }
    };

    private static SpreadsheetRangeData[] PassingBablokRanges(bool grouped)
    {
        var x = Range(20, 1, [999], ["X"], [1], [2], [3], [4], [5], [6], [7], [8]);
        var y = Range(21, 9, ["Y"], [5], [7], [9], [11], [13], [15], [17], [19], [999]);
        var groups = Range(19, 5, ["Unused"], ["Unused"], ["Group"], ["L"], ["M"], ["H"], ["L"], ["M"], ["H"], ["L"], ["M"]);
        return grouped ? [x, y, groups] : [x, y];
    }

    private static SpreadsheetRangeData IccSource() =>
        Range(17, 4, ["A", "B", "C"], [2, 5, 4], [7, 10, 5], [4, 3, 7], [5, 9, 10], [2, 7, 9], [6, 6, 8]);

    private static SpreadsheetRangeData Range(int row, int column, params object?[][] rows)
    {
        var width = rows[0].Length;
        var first = SpreadsheetRangeAddress.ColumnLetters(column);
        var last = SpreadsheetRangeAddress.ColumnLetters(column + width - 1);
        return new()
        {
            WorksheetName = "Input", WorksheetId = "sheet-1", WorkbookId = "verified-Office-workbook",
            SelectionRevision = "source", StartRow = row, StartColumn = column, RowCount = rows.Length, ColumnCount = width,
            Address = $"{first}{row}:{last}{row + rows.Length - 1}",
            Rows = rows.Select(line => line.Select(value => value switch {
                string text => new SpreadsheetCellValue { Kind = SpreadsheetCellKind.Text, TextValue = text },
                int integer => new SpreadsheetCellValue { Kind = SpreadsheetCellKind.Number, NumberValue = integer },
                    double number => new SpreadsheetCellValue { Kind = SpreadsheetCellKind.Number, NumberValue = number },
                _ => new SpreadsheetCellValue()
            }).ToList()).ToList()
        };
    }

    private static void Capture(string id, SpreadsheetRangeData[] sources, string document,
        AnalysisPilotTests.Workbook workbook, IReadOnlyList<WorksheetPlot> plots, bool newWorkflow = false)
    {
        var reciprocalVariable = newWorkflow ? "BESHSTAT_METHOD_AGREEMENT_JS_CAPTURES" : "BESHSTAT_AGREEMENT_JS_CAPTURES";
        if (Environment.GetEnvironmentVariable(reciprocalVariable) is { Length: > 0 } reciprocal &&
            File.Exists(Path.Combine(reciprocal, id + "-js-accepted.json")))
        {
            var accepted = File.ReadAllText(Path.Combine(reciprocal, id + "-js-accepted.json"));
            var rejected = File.ReadAllText(Path.Combine(reciprocal, id + "-js-rejected.json"));
            Assert.AreEqual(document, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(accepted)));
            Assert.ThrowsException<FormatException>(() => PortableOutputCodec.ReadDocument(rejected));
        }
        var variable = newWorkflow ? "BESHSTAT_METHOD_AGREEMENT_MANAGED_CAPTURES" : "BESHSTAT_AGREEMENT_MANAGED_CAPTURES";
        if (Environment.GetEnvironmentVariable(variable) is not { Length: > 0 } directory) return;
        Directory.CreateDirectory(directory);
        File.WriteAllText(Path.Combine(directory, id + "-workflow.json"),
            JsonSerializer.Serialize(new { sources, document, plan = workbook.Plan, intent = workbook.Intent, plots },
                new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
    }
}
