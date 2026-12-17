using System.Text.Json;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class PoissonLogReferenceTests
{
    [DataTestMethod]
    [DataRow("combined", true, true, true)]
    [DataRow("offset", true, false, true)]
    [DataRow("weights", false, true, true)]
    [DataRow("shifted", true, true, true)]
    [DataRow("noIntercept", true, false, false)]
    [DataRow("hand", false, false, true)]
    [DataRow("factor", false, false, true)]
    public void CompiledCommonFitMatchesFrozenIndependentInputs(string name, bool offset, bool weights, bool intercept)
    {
        using var baseline = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "poisson-log-reference.json")));
        var reference = baseline.RootElement.GetProperty("models").GetProperty(name);
        var expectedX = reference.GetProperty("design").EnumerateArray().Select(Read).ToArray();
        var y = Read(reference.GetProperty("y"));
        var off = Read(reference.GetProperty("offset"));
        var w = Read(reference.GetProperty("weights"));
        bool factorial = name == "factor";
        object?[][] rows = factorial ? [["Y", "A", "B"], .. y.Select((v, i) => new object?[] {v, expectedX[i][1] + 1, expectedX[i][2] + 1})]
            : [["Y", "X", "Offset", "Weight"], .. y.Select((v, i) => new object?[] {v, expectedX[i][intercept ? 1 : 0], off[i], w[i]})];
        var source = SpecificationBuilderTests.Source(rows);
        var model = new SpreadsheetModelParseOptions
        {
            PredictorColumnIndices = factorial ? [1, 2] : [1],
            IncludeIntercept = intercept,
            FormulaText = factorial ? "factor('A', ref=1) + factor('B', ref=1) + factor('A', ref=1):factor('B', ref=1)" : "'X'"
        };
        var prepared = PoissonLogApplicationService.Prepare(source, model, weights ? 3 : -1, offset ? 2 : -1);
        Assert.IsTrue(prepared.Success, string.Join(" | ", prepared.Validation.Issues.Select(i => i.Message)));
        var input = prepared.Data!;
        var actualX = LinearModelWorkflowTests.Matrix(input.Model.DesignMatrix);
        for (int i = 0; i < y.Length; i++) CollectionAssert.AreEqual(expectedX[i], actualX[i], $"design row {i}");
        CollectionAssert.AreEqual(y, input.Model.Response);
        if (weights) CollectionAssert.AreEqual(w, input.Weights);
        if (offset) CollectionAssert.AreEqual(off, input.Offsets);
        var result = PoissonLogApplicationService.Run(input, new PoissonLogAnalysisOptions(residuals: true, covariance: true));
        Assert.AreEqual(RegressionConvergence.Converged, result.Status, result.WriteBlockReason);
        Assert.IsNull(result.WriteBlockReason);
        Assert.AreEqual(reference.GetProperty("df").GetInt32(), result.ResidualDegreesOfFreedom);
        Match(Read(reference.GetProperty("beta")), result.Coefficients);
        Match(Read(reference.GetProperty("eta")), result.LinearPredictor);
        Match(Read(reference.GetProperty("means")), result.Fitted);

        var table = result.Tables.Single(t => t.Id.EndsWith("-coefficients")).Model;
        var body = LinearModelWorkflowTests.Body(table);
        var cis = reference.GetProperty("ci").EnumerateArray().Select(Read).ToArray();
        var se = Read(reference.GetProperty("se"));
        var p = Read(reference.GetProperty("p"));
        for (int i = 0; i < se.Length; i++)
        {
            Close(se[i], table.Values[body + i, 2]);
            Close(p[i], table.Values[body + i, 4]);
            Close(cis[i][0], table.Values[body + i, 5]);
            Close(cis[i][1], table.Values[body + i, 6]);
        }
        var covariance = result.Tables.Single(t => t.Id.EndsWith("-covariance")).Model;
        var cov = reference.GetProperty("covariance").EnumerateArray().Select(Read).ToArray();
        for (int i = 0; i < cov.Length; i++)
            for (int j = 0; j < cov.Length; j++) Close(cov[i][j], covariance.Values[LinearModelWorkflowTests.Body(covariance) + i, j + 1]);

        var fit = result.Tables.Single(t => t.Id.EndsWith("-fit")).Model;
        var start = LinearModelWorkflowTests.Body(fit);
        foreach (var (index, key) in new[] {(4, "ll"), (8, "pearson"), (2, "nullDeviance"), (3, "deviance")})
            Close(reference.GetProperty(key).GetDouble(), fit.Values[start + index, 1]);
        if (weights)
        {
            for (int i = 6; i <= 8; i++) Assert.IsNull(fit.Values[start + i, 3]);
            Assert.IsNull(fit.Values[start + 6, 1]);
            for (int i = 10; i <= 12; i++) Assert.IsNull(fit.Values[start + i, 1]);
            foreach (int i in new[] {2, 3, 4, 7, 8, 9})
                StringAssert.Contains((string)fit.Values[start + i, 0], "descriptive unweighted");
            Assert.IsFalse(result.FitMeasures.Keys.Any(key => key.StartsWith("AI") || key.StartsWith("BI") || key.StartsWith("LR")));
            Assert.IsTrue(result.Warnings.Any(warning => warning.Code == "poisson-log.prior-weight-report"));
        }
        else
        {
            Close(reference.GetProperty("aic").GetDouble(), fit.Values[start + 10, 1]);
            Close(reference.GetProperty("lr").GetDouble(), fit.Values[start + 6, 1]);
        }
        var rowTable = result.Tables.Single(t => t.Id.EndsWith("-rows")).Model.Values;
        var hats = Read(reference.GetProperty("hats"));
        var raw = Read(reference.GetProperty("raw"));
        var devianceResiduals = Read(reference.GetProperty("devianceResidual"));
        var pearsonResiduals = Read(reference.GetProperty("pearsonResidual"));
        var firstResidual = 4 + (weights ? 1 : 0) + (offset ? 1 : 0);
        for (int i = 0; i < y.Length; i++)
        {
            Close(raw[i], rowTable[i + 1, firstResidual]);
            Close(pearsonResiduals[i], rowTable[i + 1, firstResidual + 2]);
            Close(devianceResiduals[i], rowTable[i + 1, firstResidual + 1]);
            Close(hats[i], rowTable[i + 1, firstResidual + 3]);
            Close(pearsonResiduals[i] / Math.Sqrt(1 - hats[i]), rowTable[i + 1, firstResidual + 5]);
            Close(pearsonResiduals[i] * pearsonResiduals[i] * hats[i] /
                (cov.Length * (1 - hats[i]) * (1 - hats[i])), rowTable[i + 1, firstResidual + 6]);
        }
        LinearModelWorkflowTests.Capture("poisson-reference-" + name, new
        {
            design = actualX, response = y, weights = input.Weights, offset = input.Offsets,
            rows = input.Model.SourceRows.Select(row => row.WorksheetRow),
            result.Coefficients, result.Fitted, result.LinearPredictor, result.FitMeasures
        });
    }

    [TestMethod]
    public void ExecutionRejectsForgedFamilyAndHonorsCancellation()
    {
        var input = Prepare([0, 1, 2, 1, 2, 3], [0, 0, 0, 1, 1, 1]).Data!;
        Assert.ThrowsException<ArgumentException>(() => PoissonLogApplicationService.Run(input, new PoissonLogAnalysisOptions(family: RegressionFamily.Gaussian)));
        Assert.ThrowsException<ArgumentException>(() => PoissonLogApplicationService.Run(input, new PoissonLogAnalysisOptions(link: RegressionLink.Identity)));
        Assert.ThrowsException<OperationCanceledException>(() => PoissonLogApplicationService.Run(input, new PoissonLogAnalysisOptions(), new CancellationToken(true)));
        var attempted = PoissonLogApplicationService.Run(input, new PoissonLogAnalysisOptions(maximumIterations: 1, epsilon: 1e-15));
        Assert.AreEqual(RegressionConvergence.NotConverged, attempted.Status);
        Assert.IsNotNull(attempted.WriteBlockReason);
    }

    [DataTestMethod]
    [DataRow("poisson-log.all-zero", new int[] {0, 0, 0, 0, 0, 0}, new int[] {0, 1, 2, 3, 4, 5})]
    [DataRow("poisson-log.boundary", new int[] {1, 2, 1, 0, 0, 0}, new int[] {0, 0, 0, 1, 1, 1})]
    [DataRow("poisson-log.residual-df", new int[] {1, 2}, new int[] {0, 1})]
    public void InvalidBoundaryDesignsAreRejected(string code, int[] y, int[] x)
    {
        var parsed = Prepare(y, x);
        Assert.IsFalse(parsed.Success);
        Assert.IsTrue(parsed.Validation.Issues.Any(issue => issue.Code == code), string.Join(" | ", parsed.Validation.Issues.Select(i => i.Code)));
    }

    [TestMethod]
    public void FactorRecodingAndRowPermutationPreserveMeans()
    {
        object?[][] rows = [[1, 1, 1], [2, 1, 1], [2, 1, 2], [3, 1, 2], [1, 1, 2],
            [4, 2, 1], [2, 2, 1], [6, 2, 2], [3, 2, 2]];
        GeneralizedLinearModelResult Fit(IEnumerable<object?[]> data, int reference)
        {
            string a = $"factor('A', ref={reference})";
            const string b = "factor('B', ref=1)";
            var input = PoissonLogApplicationService.Prepare(SpecificationBuilderTests.Source([["Y", "A", "B"], .. data]),
                new SpreadsheetModelParseOptions { FormulaText = $"{a} + {b} + {a}:{b}" });
            Assert.IsTrue(input.Success, string.Join(" | ", input.Validation.Issues.Select(i => i.Message)));
            return PoissonLogApplicationService.Run(input.Data!, new PoissonLogAnalysisOptions());
        }

        var original = Fit(rows, 1);
        var recoded = Fit(rows.Reverse(), 2);
        Assert.AreEqual(RegressionConvergence.Converged, original.Status);
        Assert.AreEqual(RegressionConvergence.Converged, recoded.Status);
        Match(original.Fitted.Reverse().ToArray(), recoded.Fitted);
        var beta = original.Coefficients;
        Match([beta[0] + beta[1], -beta[1], beta[2] + beta[3], -beta[3]], recoded.Coefficients);
    }

    [TestMethod]
    public void JointMaskUsesBothRolesAndDistinguishesAuthoredAndSuppliedPowers()
    {
        var source = SpecificationBuilderTests.Source(["Y", "X", "Offset", "Weight", "Unused", "X^2"],
            [1, 0, 0, 1, null, 0], [3, 1, Math.Log(2), 2, null, 1],
            [2, 2, null, 4, null, 4], [6, 3, 0, null, null, 9],
            [3, 2, 0, 0, null, 4], [4, 3, 0, 1, null, 10],
            [6, 4, 0, 1, null, 16], [11, 5, 0, 1, null, 25]);
        var authored = PoissonLogApplicationService.Prepare(source, new SpreadsheetModelParseOptions
        {
            Missing = SpreadsheetIncompleteObservationPolicy.Skip, PredictorColumnIndices = [1], FormulaText = "'X' + 'X'^2"
        }, weightColumn: 3, offsetColumn: 2);
        Assert.IsTrue(authored.Success, string.Join(" | ", authored.Validation.Issues.Select(i => i.Message)));
        var input = authored.Data!;
        CollectionAssert.AreEqual(new[] {4, 5, 8, 9, 10, 11}, input.Model.SourceRows.Select(row => row.WorksheetRow).ToArray());
        CollectionAssert.AreEqual(new[] {6, 7}, input.Omissions.Select(omission => omission.Row.WorksheetRow).ToArray());
        CollectionAssert.AreEqual(new[] {1.0, 2, 0, 1, 1, 1}, input.Weights);
        CollectionAssert.AreEqual(new[] {0.0, Math.Log(2), 0, 0, 0, 0}, input.Offsets);
        var supplied = PoissonLogApplicationService.Prepare(source, new SpreadsheetModelParseOptions
        {
            Missing = SpreadsheetIncompleteObservationPolicy.Skip, PredictorColumnIndices = [1, 5], FormulaText = "'X' + 'X^2'"
        }, weightColumn: 3, offsetColumn: 2);
        Assert.IsTrue(supplied.Success);
        Assert.AreEqual(9.0, input.Model.DesignMatrix[3, 2]);
        Assert.AreEqual(10.0, supplied.Data!.Model.DesignMatrix[3, 2]);
        var result = PoissonLogApplicationService.Run(input, new PoissonLogAnalysisOptions(residuals: true));
        Assert.AreEqual(RegressionConvergence.Converged, result.Status, result.WriteBlockReason);
        Assert.AreEqual(3, result.ResidualDegreesOfFreedom);
        var output = result.Tables.Single(t => t.Id.EndsWith("-rows")).Model.Values;
        Assert.AreEqual(0.0, output[3, 9]);
    }

    private static SpreadsheetTypedParseResult<PreparedPoissonLogInput> Prepare(int[] y, int[] x) =>
        PoissonLogApplicationService.Prepare(SpecificationBuilderTests.Source(
            [["Y", "X"], .. y.Zip(x, (yi, xi) => new object?[] {yi, xi})]), new SpreadsheetModelParseOptions());

    private static double[] Read(JsonElement element) => element.EnumerateArray().Select(e => e.GetDouble()).ToArray();
    private static void Match(double[] expected, IReadOnlyList<double> actual)
    {
        Assert.AreEqual(expected.Length, actual.Count);
        for (int i = 0; i < actual.Count; i++) Close(expected[i], actual[i]);
    }

    private static void Close(double expected, object actual) =>
        LinearModelWorkflowTests.Close(expected, actual, 2e-8 + 3e-6 * Math.Abs(expected));
}
