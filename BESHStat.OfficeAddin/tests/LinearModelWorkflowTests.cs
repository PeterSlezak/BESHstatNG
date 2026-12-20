using System.Globalization;
using System.Text.Json;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class LinearModelWorkflowTests
{
    private static readonly IAnalysisDescriptor Descriptor = AnalysisCatalog.GetById(AnalysisIds.LinearModel);
    internal static SpreadsheetRangeData Hand() => SpecificationBuilderTests.Source(
        ["Y", "=X", "Unused"], [1, 0, null], [3, "1", null], [17, null, null], [4, 2, null], [8, 3, 5], [9, 4, null]);

    [TestMethod]
    public async Task ProductionFormulaPreservesRowsAndRequiresFreshConsent()
    {
        var source = Hand();
        using var draft = NewDraft();
        var book = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(Descriptor, draft, book, host);
        await Validate(state, draft, source, "'=X'", [1]);
        var validated = state.ValidatedLinearModel!;
        CollectionAssert.AreEqual(new[] {4, 5, 7, 8, 9}, validated.Model.SourceRows.Select(row => row.WorksheetRow).ToArray());
        Assert.AreEqual(6, validated.Omissions.Single().Row.WorksheetRow);
        Assert.AreEqual(2, validated.Model.MatrixRank);
        Assert.AreEqual(0, book.Writes);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        Assert.IsNull(state.AgreementWriteBlockReason);
        var document = state.PreparedDocument!;
        await state.RunAsync();
        Assert.AreSame(document, state.PreparedDocument);
        var wire = PortableOutputCodec.WriteDocument(document);
        Assert.AreEqual(wire, PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(wire)));
        var models = document.Artifacts.OfType<OutputTableArtifact>().Select(a => a.Model).ToArray();
        Close(.8, models[0].Values[Body(models[0]), 1]);
        Close(2.1, models[0].Values[Body(models[0]) + 1, 1]);
        Close(44.1, models[2].Values[Body(models[2]), 1]);
        Close(1.9, models[2].Values[Body(models[2]) + 1, 1]);
        Close(3, models[2].Values[Body(models[2]) + 1, 2]);
        Close(46, models[2].Values[Body(models[2]) + 2, 1]);
        var residuals = models[5].Values;
        var e = new[] {.2, .1, -1, .9, -.2};
        for (var i = 0; i < e.Length; ++i)
        {
            Assert.AreEqual(validated.Model.SourceRows[i].WorksheetRow, residuals[i + 1, 0]);
            Close(e[i], residuals[i + 1, 3]);
            Close(validated.Model.Response[i], (double)residuals[i + 1, 2] + (double)residuals[i + 1, 3]);
        }
        Close(2, Enumerable.Range(1, e.Length).Sum(row => (double)residuals[row, 4]));
        Close(0, Enumerable.Range(1, e.Length).Sum(row => (double)residuals[row, 3]));
        Close(0, Enumerable.Range(1, e.Length).Sum(row => (row - 1) * (double)residuals[row, 3]));
        Close(6, models[6].Values[1, 0]);
        await state.WriteResultsAsync();
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        Assert.IsTrue(state.Inspection!.ConfirmationRequired);
        await state.WriteAsync(false);
        Assert.AreEqual(0, book.Writes);
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, $"'{source.WorksheetName}'!M2", "Results");
        await state.WriteAsync(true);
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(OutputWriteState.Completed, state.WriteOutcome!.State);
        Assert.AreEqual(1, book.Writes);
        await state.WriteAsync(true);
        Assert.AreEqual(1, book.Writes);
        Capture("linear-model-hand-workflow", new { source, document = wire, plan = book.Plan, intent = book.Intent });
        draft.Specification.FormulaText = "'=X'^2";
        Assert.IsFalse(state.Current);
        Assert.IsNull(state.PreparedDocument);
    }

    [DataTestMethod]
    [DataRow(LinearModelSumOfSquares.TypeI, 1, false, 304.91666666666663, 86.14404761904763, 2.355952380952381, 29.55440669620876)]
    [DataRow(LinearModelSumOfSquares.TypeII, 1, false, 205.95359241677997, 75.43505704305896, 1.1523033357617827, 29.55440669620876)]
    [DataRow(LinearModelSumOfSquares.TypeIII, 1, false, 85.06732415052507, 17.202177584900816, 1.1523033357617827, 29.55440669620876)]
    [DataRow(LinearModelSumOfSquares.TypeIII, 3, false, 85.06732415052508, 27.152697294499355, 1.1523033357618004, 29.55440669620875)]
    [DataRow(LinearModelSumOfSquares.TypeI, 1, true, 160.32142857142856, 55.54374903890513, 205.95359241677994, 1.1523033357618147)]
    [DataRow(LinearModelSumOfSquares.TypeII, 1, true, 75.43505704305892, 29.554406696208773, 205.95359241677994, 1.1523033357618147)]
    public async Task UnbalancedFactorialTermTestsMatchFrozenNestedFits(LinearModelSumOfSquares kind, int reference, bool reordered,
        double first, double second, double third, double fourth)
    {
        var source = Factorial();
        using var draft = NewDraft();
        draft.SumOfSquares = kind;
        draft.SetAlpha(reference == 3 ? "0.1" : "0.05");
        draft.Covariance = true;
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Descriptor, draft, book, new AnalysisPilotTests.Host());
        var a = $"factor('A', ref={reference})";
        const string b = "factor('B')";
        var formula = reordered ? $"{b} + 'X' + {a} + {a}:{b}" : $"{a} + {b} + {a}:{b} + 'X'";
        await Validate(state, draft, source, formula, [1, 2, 3]);
        var validated = state.ValidatedLinearModel!;
        Assert.AreEqual(7, validated.Model.MatrixRank);
        Assert.AreEqual(16, validated.Model.ObservationCount);
        Assert.AreEqual(2, validated.TermColumns("A").Length);
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code);
        var doc = state.PreparedDocument!;
        var tables = doc.Artifacts.OfType<OutputTableArtifact>().Select(a => a.Model).ToArray();
        var anova = tables[3];
        var ss = new[] { first, second, third, fourth };
        for (var i = 0; i < ss.Length; i++)
        {
            var row = Body(anova) + i;
            Close(ss[i], anova.Values[row, 2]);
            Assert.IsTrue(anova.Values[row, 5] is double p && p is > 0 and <= 1);
        }
        Close(9, anova.Values[Body(anova) + 4, 1]);
        Close(reference == 3 ? 18.13810930576071 : 9.85081240768095, tables[0].Values[Body(tables[0]), 1]);
        Close(reference == 3 ? 1.3134286947722422 : 1.0802322431735798, tables[0].Values[Body(tables[0]), 2]);
        Close(8.79362066132622e-5, tables[2].Values[Body(tables[2]), 5], 2e-13);
        Capture($"factorial-{kind}-ref{reference}-{reordered}", new {
            design = Matrix(validated.Model.DesignMatrix), validated.Model.Response, validated.Model.PredictorNames,
            groups = validated.TermNames.ToDictionary(term => term, validated.TermColumns),
            document = PortableOutputCodec.WriteDocument(doc)
        });
    }

    [DataTestMethod]
    [DataRow("'X' + 'Copy'", "model.rank-deficient")]
    [DataRow("factor('A', ref=999)", "model.design")]
    [DataRow("factor('Constant')", "model.design")]
    [DataRow("sqrt('X')", "model.formula")]
    [DataRow("'Y' ~ 'X'", "model.formula")]
    public async Task InvalidSpecificationsNeverFitOrWrite(string formula, string issue)
    {
        var source = SpecificationBuilderTests.Source(["Y", "X", "Copy", "A", "Constant"],
            [1, 2, 2, 1, 1], [3, 4, 4, 2, 1], [4, 1, 1, 1, 1], [9, 6, 6, 2, 1]);
        using var draft = NewDraft();
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Descriptor, draft, book, new AnalysisPilotTests.Host());
        await Validate(state, draft, source, formula, [1, 2, 3, 4], expectSuccess: false);
        Assert.IsTrue(state.Preview!.Issues.Any(i => i.Code == issue), string.Join(" | ", state.Preview.Issues.Select(i => i.Code + " " + i.Message)));
        await state.RunAsync();
        await state.WriteResultsAsync();
        Assert.IsNull(state.PreparedDocument);
        Assert.AreEqual(0, book.Writes);
    }

    [TestMethod]
    public async Task SmallOverallAndTermFTailsReachConsentedNumericCells()
    {
        var rows = new[] { new object?[] { "Y", "X" } }.Concat(Enumerable.Range(0, 20)
            .Select(i => new object?[] { 1 + 2 * i + (i % 2 == 0 ? .01 : -.01), i })).ToArray();
        var source = SpecificationBuilderTests.Source(rows);
        using var draft = NewDraft();
        var book = new AnalysisPilotTests.Workbook(source);
        var host = new AnalysisPilotTests.Host { Occupancy = OutputOccupancy.Occupied };
        await using var state = new AnalysisPilotState(Descriptor, draft, book, host);
        await Validate(state, draft, source, "'X'", [1]);
        await state.RunAsync();
        Assert.IsNull(state.AgreementWriteBlockReason);
        var wire = PortableOutputCodec.WriteDocument(state.PreparedDocument!);
        var overall = PortableOutputCodec.ReadDocument(wire).Artifacts.OfType<OutputTableArtifact>().ElementAt(2).Model;
        var term = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>().ElementAt(3).Model;
        var statistic = (double)overall.Values[Body(overall), 4];
        var probability = (double)overall.Values[Body(overall), 5];
        Close(24117736.5, statistic, 1e-5);
        Close(1.33258798660923825e-56, probability, 7e-68);
        Assert.AreEqual(probability, term.Values[Body(term), 5]);
        state.SetDestination(SpreadsheetOutputDestination.CurrentWorksheet, $"'{source.WorksheetName}'!M2", "Results");
        await state.WriteAsync(true);
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        await state.WriteAsync(false);
        Assert.AreEqual(0, book.Writes);
        await state.InspectAsync();
        await state.WriteAsync(true);
        Assert.AreEqual(1, book.Writes);
        await state.WriteAsync(true);
        Assert.AreEqual(1, book.Writes);
        var cell = book.Plan!.Tables[2].Cells.Single(item => item.IsPValue && item.Value.NumberValue == probability);
        Assert.AreEqual("number", cell.Value.Kind);
        Capture("tail-witness", new { source, statistic, probability, document = wire, plan = book.Plan, intent = book.Intent });
    }

    [TestMethod]
    public async Task StructuredEffectsAndWeightsUseOnePhysicalMask()
    {
        var source = SpecificationBuilderTests.Source(["Response", "O'Brien", "Weight", "Unused"],
            [1, 0, 1, null], [3, 1, 1, "bad"], [100, 2, null, null], [4, 2, 1, null], [8, 3, 1, null], [9, 4, 1, null]);
        using var draft = NewDraft();
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(Descriptor, draft, book, new AnalysisPilotTests.Host());
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors([1, 3]);
        draft.Specification.AddTerm(new(SpecificationTermKind.Main, 1));
        draft.Weight = 2;
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        var compiled = state.ValidatedLinearModel!;
        Assert.AreEqual("'O''Brien'", compiled.Model.NormalizedFormula);
        Assert.AreEqual("Weight", compiled.WeightName);
        Assert.AreEqual("Missing: Weight", compiled.Omissions.Single().Reason);
        CollectionAssert.AreEqual(new[] { 4, 5, 7, 8, 9 }, compiled.Model.SourceRows.Select(row => row.WorksheetRow).ToArray());
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code, state.AgreementRunFaultMessage);
        var coefficients = state.ValueTables[0].Model;
        Close(2.1, coefficients.Values[Body(coefficients) + 1, 1]);
        draft.Specification.ManualFormula = true;
        draft.Specification.FormulaText = "'O''Brien'";
        Assert.IsNull(state.PreparedDocument);
        await state.ValidateAsync();
        Assert.IsTrue(state.CanRun, state.Code);
        CollectionAssert.AreEqual(compiled.Model.DesignMatrix.Cast<double>().ToArray(),
            state.ValidatedLinearModel!.Model.DesignMatrix.Cast<double>().ToArray());
        source.Rows[2][2] = SpreadsheetCellValue.NumberCell(0);
        await state.ValidateAsync();
        Assert.IsFalse(state.Preview!.Valid);
        Assert.IsTrue(state.Preview!.Issues.Any(issue => issue.Code == "model.weight-positive" && issue.WorksheetRow == 5));
    }

    internal static LinearModelOptionDraft NewDraft() => (LinearModelOptionDraft)new AnalysisEditorRegistry().Create(Descriptor)!.Draft;
    internal static async Task Validate(AnalysisPilotState state, LinearModelOptionDraft draft, SpreadsheetRangeData source,
        string formula, int[] predictors, bool intercept = true, bool expectSuccess = true)
    {
        state.InputReference.Edit($"'{source.WorksheetName}'!{source.Address}");
        await state.ValidateAsync();
        draft.Specification.Response = 0;
        draft.Specification.SetPredictors(predictors);
        draft.Specification.IncludeIntercept = intercept;
        draft.Specification.ManualFormula = true;
        draft.Specification.FormulaText = formula;
        await state.ValidateAsync();
        Assert.AreEqual(expectSuccess, state.Preview?.Valid == true && state.Current, $"{state.Code} {string.Join(" | ", state.Preview?.Issues.Select(i => i.Message) ?? [])}");
    }

    private static SpreadsheetRangeData Factorial() => SpecificationBuilderTests.Source(
        ["Y", "A", "B", "X"], [9, 1, 1, -2], [12, 1, 1, 1], [10, 1, 1, 3], [12, 1, 2, -1],
        [16, 1, 2, 2], [13, 2, 1, 0], [12, 2, 1, 2], [15, 2, 2, -2], [18, 2, 2, 1],
        [20, 2, 2, 4], [19, 3, 1, -1], [18, 3, 1, 2], [20, 3, 2, -1], [23, 3, 2, 1], [28, 3, 2, 3], [25, 3, 2, 4]);

    internal static int Body(global::BESHStatNG.Core.ResultTableOutputModel table) => table.TitleRows + table.HeaderTopRows;
    internal static void Close(double expected, object actual, double tolerance = 2e-10)
    {
        Assert.IsNotNull(actual, $"Expected {expected}, received a blank.");
        Assert.AreEqual(expected, Convert.ToDouble(actual, CultureInfo.InvariantCulture), tolerance);
    }

    internal static double[][] Matrix(double[,] values) => Enumerable.Range(0, values.GetLength(0)).Select(row =>
        Enumerable.Range(0, values.GetLength(1)).Select(col => values[row, col]).ToArray()).ToArray();

    internal static void Capture(string name, object value)
    {
        var captures = Environment.GetEnvironmentVariable("BESHSTAT_LINEAR_MODEL_CAPTURES");
        if (string.IsNullOrEmpty(captures)) return;
        Directory.CreateDirectory(captures);
        File.WriteAllText(Path.Combine(captures, name + ".json"), JsonSerializer.Serialize(value, new JsonSerializerOptions(JsonSerializerDefaults.Web)));
    }
}
