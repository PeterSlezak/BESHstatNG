using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using LinearModel = global::BESHStatNG.Core.regression.LinearModel;
using Distributions = global::BESHStatNG.Core.distributions.Distributions;
using static BESHStat.OfficeAddin.Tests.LinearModelWorkflowTests;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class LinearModelNumericalTests
{
    internal static string FilipFormula => "'X' + " + string.Join(" + ", Enumerable.Range(2, 9).Select(i => $"'X'^{i}"));

    [TestMethod]
    public async Task FilipAuthoredAndSuppliedDesignsMaintainOptionInvariance()
    {
        var fixture = Path.Combine(AppContext.BaseDirectory, "NIST_LLS", "nist_lls_filip");
        var data = File.ReadLines(fixture + "_data.csv").Skip(1).Where(line => line.Length > 0)
            .Select(line => line.Split(',').Select(Number).ToArray()).ToArray();
        var headers = File.ReadLines(fixture + "_data.csv").First().Split(',');
        var x = data.Select(row => row[Array.IndexOf(headers, "x")]).ToArray();
        var y = data.Select(row => row[Array.IndexOf(headers, "y")]).ToArray();
        var certified = File.ReadLines(fixture + "_reference.csv").Skip(1).Select(line => line.Split(','))
            .Where(fields => fields[0] == "coefficient").ToArray();
        var degrees = Enumerable.Range(1, 10).ToArray();
        foreach (var route in new[] { "formula", "effects", "supplied" })
        {
            var supplied = route == "supplied";
            var inputFixture = LoadFilip(supplied ? "supplied" : "authored");
            if (!supplied)
                CollectionAssert.AreEqual(inputFixture.Observed.SelectMany(row => row).ToArray(),
                    y.Zip(x, (response, predictor) => new[] { response, predictor }).SelectMany(row => row).ToArray());
            var columns = supplied ? degrees.Select(i => $"X{i}").ToArray() : ["X"];
            var rows = new[] { new object?[] { "Y" }.Concat(columns).ToArray() }.Concat(
                inputFixture.Observed.Select(row => new object?[] { row[0] }.Concat(
                    row.Skip(supplied ? 2 : 1).Select(value => (object?)value)).ToArray())).ToArray();
            var source = SpecificationBuilderTests.Source(rows);
            using var draft = NewDraft();
            draft.SumOfSquares = LinearModelSumOfSquares.TypeI;
            var book = new AnalysisPilotTests.Workbook(source);
            await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.LinearModel),
                draft, book, new AnalysisPilotTests.Host());
            var formula = supplied ? string.Join(" + ", columns.Select(c => $"'{c}'")) : FilipFormula;
            await Validate(state, draft, source, formula, supplied ? degrees : [1]);
            if (route == "effects")
            {
                draft.Specification.AddTerm(new(SpecificationTermKind.Main, 1));
                foreach (var degree in degrees.Skip(1))
                    draft.Specification.AddTerm(new(SpecificationTermKind.Polynomial, 1, Degree: degree));
                draft.Specification.ManualFormula = false;
            }

            double[]? coefficients = null;
            foreach (var residuals in new[] { false, true })
            foreach (var covariance in new[] { false, true })
            {
                draft.Residuals = residuals;
                draft.Covariance = covariance;
                await state.ValidateAsync();
                Assert.IsTrue(state.CanRun, $"{route}: {state.Code}");
                var input = state.ValidatedLinearModel!;
                Assert.AreEqual(11, input.Model.MatrixRank);
                Assert.AreEqual(82, input.Model.ObservationCount);
                await state.RunAsync();
                Assert.AreEqual("analysis.completed", state.Code, state.AgreementRunFaultMessage);
                Assert.IsNull(state.AgreementWriteBlockReason);
                var document = state.PreparedDocument!;
                var tables = document.Artifacts.OfType<OutputTableArtifact>().Select(a => a.Model).ToArray();
                var results = tables[0];
                var values = Enumerable.Range(0, 11).SelectMany(row => Enumerable.Range(1, 6)
                    .Select(col => (double)results.Values[Body(results) + row, col])).ToArray();
                coefficients ??= values;
                CollectionAssert.AreEqual(coefficients, values, $"Option switch changed {route} coefficient inference.");
                if (!supplied)
                {
                    for (var i = 0; i < certified.Length; ++i)
                    {
                        var estimate = Number(certified[i][2]);
                        var se = Number(certified[i][3]);
                        Close(estimate, values[i * 6], Math.Max(1e-10, Math.Abs(estimate) * 3e-8));
                        Close(se, values[i * 6 + 1], Math.Max(1e-10, Math.Abs(se) * 2e-8));
                    }
                }
                var design = Matrix(input.Model.DesignMatrix);
                if (supplied)
                    CollectionAssert.AreEqual(inputFixture.Observed.SelectMany(row => row).Select(Bits).ToArray(),
                        input.Model.Response.Zip(design, (response, row) => new[] { response }.Concat(row))
                            .SelectMany(row => row).Select(Bits).ToArray());
                CheckFilipFit(inputFixture.Reference, document, residuals, covariance);
                Capture($"corrective-filip-{route}-{covariance}-{residuals}", new
                {
                    x, y, input.Model.Response, design, input.Model.PredictorNames,
                    rawBits = x.Select(Bits), responseBits = y.Select(Bits),
                    designBits = design.Select(row => row.Select(Bits)),
                    rows = input.Model.SourceRows.Select(row => row.WorksheetRow),
                    rank = input.Model.MatrixRank, covariance, residuals, formula = input.Model.NormalizedFormula,
                    document = PortableOutputCodec.WriteDocument(document)
                });
            }
        }
    }

    internal static (double[][] Observed, Dictionary<string, string[]> Reference) LoadFilip(string kind)
    {
        var root = Path.Combine(AppContext.BaseDirectory, "NIST_LLS");
        var lines = File.ReadAllLines(Path.Combine(root, $"filip_{kind}_bits.csv"));
        var reference = File.ReadLines(Path.Combine(root, $"filip_{kind}_fit.csv")).Select(line => line.Split(','))
            .ToDictionary(fields => fields[0], fields => fields[1..]);
        var digest = SHA256.HashData(Encoding.ASCII.GetBytes(string.Join("\n", lines) + "\n"));
        Assert.AreEqual(reference["sha256"][0], Convert.ToHexString(digest).ToLowerInvariant(), "Frozen Filip input identity.");
        var observed = lines.Skip(1).Select(line => line.Split(',').Select(token =>
            BitConverter.Int64BitsToDouble(Convert.ToInt64(token, 16))).ToArray()).ToArray();
        return (observed, reference);
    }

    internal static void CheckFilipFit(Dictionary<string, string[]> reference, OutputDocument document, bool residuals, bool covariance)
    {
        var tables = document.Artifacts.OfType<OutputTableArtifact>().ToDictionary(artifact => artifact.Id, artifact => artifact.Model);
        var coef = tables["table-linear-model-coefficients"];
        var anova = tables["table-linear-model-overall-anova"];
        var fit = tables["table-linear-model-fit"];
        Check("beta", Enumerable.Range(0, 11).Select(i => coef.Values[Body(coef) + i, 1]));
        Check("se", Enumerable.Range(0, 11).Select(i => coef.Values[Body(coef) + i, 2]));
        var start = Body(anova);
        Check("model", Enumerable.Range(1, 5).Select(col => anova.Values[start, col]));
        Check("error", Enumerable.Range(1, 3).Select(col => anova.Values[start + 1, col]));
        Check("total", Enumerable.Range(1, 2).Select(col => anova.Values[start + 2, col]));
        Check("fit", [fit.Values[Body(fit) + 4, 1], Math.Sqrt((double)anova.Values[start + 1, 3])]);
        if (covariance)
        {
            var cov = tables["table-linear-model-covariance"];
            for (var i = 0; i < 11; i++)
                Check($"cov{i}", Enumerable.Range(1, 11).Select(col => cov.Values[Body(cov) + i, col]));
        }
        if (residuals)
        {
            var diagnostics = tables["table-linear-model-residuals"];
            for (var i = 0; i < 82; i++)
                Check($"diag{i}", Enumerable.Range(2, 6).Select(col => diagnostics.Values[Body(diagnostics) + i, col]));
        }

        void Check(string field, IEnumerable<object> actual)
        {
            var expected = reference[field].Select(Number).ToArray();
            var values = actual.ToArray();
            Assert.AreEqual(expected.Length, values.Length, field);
            for (var i = 0; i < expected.Length; i++)
                Close(expected[i], values[i], Math.Abs(expected[i]) * 2e-12);
        }
    }

    [TestMethod]
    public void DirectFSurvivalRoundsPositiveSubnormalsAndTrueZeros()
    {
        foreach (var (f, df1, df2, bits, ulps) in new (double, int, int, long, int)[]
        {
            (24117736.500000637, 1, 18, 0x3454E97740CCAD42, 256),
            (3.25, 4, 30, 0x3F999900EFDF366B, 256),
            (1e80, 4, 8, 0x0000000000027882, 1),
            (1e81, 4, 8, 0x0000000000000010, 1),
            (1e200, 2, 4, 0, 0),
            (1e308, 2, 2, 0x000730D67819E8D2, 256),
            (1e308, 4, 2, 0x000730D67819E8D2, 256)
        })
        {
            var actual = Distributions.F_RT(f, df1, df2);
            var expected = BitConverter.Int64BitsToDouble(bits);
            if (bits != 0) Assert.IsTrue(actual > 0, $"Lost the positive tail at {f:R}, {df1}, {df2}.");
            Assert.IsTrue(Math.Abs(BitConverter.DoubleToInt64Bits(actual) - bits) <= ulps,
                $"{f:R}, {df1}, {df2}: expected {expected:R}, received {actual:R}.");
            if (expected >= 1e-300) Assert.IsTrue(Math.Abs(actual / expected - 1) < 6e-14);
        }
        Assert.AreEqual(1.0, Distributions.F_RT(0, 1, 18));
        Assert.AreEqual(0.0, Distributions.F_RT(double.PositiveInfinity, 1, 18));
        Assert.IsTrue(double.IsNaN(Distributions.F_RT(0, 1, 0)));
    }

    [TestMethod]
    public async Task SparsePowersKeepTheNoInterceptTermSpace()
    {
        var source = SpecificationBuilderTests.Source(["Y", "X", "Z"],
            [6, -2, 1], [1, -1, 2], [3, 0, 3], [4, 1, 4], [20, 2, 1], [39, 3, 2], [70, 4, 3]);
        using var draft = NewDraft();
        draft.Covariance = true;
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.LinearModel),
            draft, book, new AnalysisPilotTests.Host());
        await Validate(state, draft, source, "'X'^3 + 'X':'Z'", [1, 2], intercept: false);
        var input = state.ValidatedLinearModel!;
        CollectionAssert.AreEqual(new[] { -8.0, -1, 0, 1, 8, 27, 64 },
            Matrix(input.Model.DesignMatrix).Select(row => row[0]).ToArray());
        CollectionAssert.AreEqual(new[] { -2.0, -2, 0, 4, 2, 6, 12 },
            Matrix(input.Model.DesignMatrix).Select(row => row[1]).ToArray());
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code, state.AgreementRunFaultMessage);
        Assert.IsNull(state.AgreementWriteBlockReason);
        var residuals = state.PreparedDocument!.Artifacts.OfType<OutputTableArtifact>()
            .Single(table => table.Id == "table-linear-model-residuals").Model.Values;
        Close(3.0, residuals[3, 3]);
        Close(2.0, Enumerable.Range(1, 7).Sum(row => (double)residuals[row, 4]), 2e-15);
        Capture("corrective-sparse-no-intercept", new
        {
            design = Matrix(input.Model.DesignMatrix), input.Model.Response,
            document = PortableOutputCodec.WriteDocument(state.PreparedDocument!)
        });
    }

    [TestMethod]
    public void WeightedInfluenceMatchesDeletedFitsAndKeepsUnitLeverage()
    {
        var x = new[] { 0.0, 0, 1, 3, 5 };
        var y = new[] { 1.0, 1.5, 4, 7, 10 };
        var weights = new[] { 1.0, 2, 2.5, 5, 3 };
        foreach (var order in new[] { new[] { 0, 1, 2, 3, 4 }, new[] { 4, 2, 0, 3, 1 } })
        {
            var data = new double[x.Length, 2];
            for (var row = 0; row < x.Length; ++row)
            {
                data[row, 0] = y[order[row]];
                data[row, 1] = x[order[row]];
            }
            var fit = new LinearModel { bComputeResiduals = true };
            fit.Data(data, ["Y", "X"], order, order.Select(index => weights[index]).ToArray());
            fit.Fit();
            var output = fit.AllResiduals_toPrint;
            double trace = 0;
            var mass = weights.Sum();
            var center = Enumerable.Range(0, x.Length).Sum(i => weights[i] * x[i]) / mass;
            var xx = Enumerable.Range(0, x.Length).Sum(i => weights[i] * Math.Pow(x[i] - center, 2));
            for (var row = 0; row < x.Length; ++row)
            {
                var i = order[row];
                var hat = weights[i] * (1 / mass + Math.Pow(x[i] - center, 2) / xx);
                trace += (double)output[row + 1, 2];
                Close(hat, output[row + 1, 2], 2e-15);
                var remaining = order.Where(j => j != i).ToArray();
                var w = remaining.Sum(j => weights[j]);
                var mx = remaining.Sum(j => weights[j] * x[j]) / w;
                var my = remaining.Sum(j => weights[j] * y[j]) / w;
                var slope = remaining.Sum(j => weights[j] * (x[j] - mx) * (y[j] - my)) /
                    remaining.Sum(j => weights[j] * Math.Pow(x[j] - mx, 2));
                Close(y[i] - (my + slope * (x[i] - mx)), output[row + 1, 5], 5e-14);
                var residual = (double)output[row + 1, 1];
                var mse = order.Sum(j => weights[order[j]] * Math.Pow(fit.Residuals[j], 2)) / 3;
                var standardized = Math.Sqrt(weights[i]) * residual / Math.Sqrt(mse * (1 - hat));
                Close(standardized, output[row + 1, 3], 5e-14);
                Close(standardized * standardized * hat / (2 * (1 - hat)), output[row + 1, 4], 5e-13);
            }
            Close(2.0, trace, 2e-15);
        }
        var unit = new LinearModel { bComputeResiduals = true };
        unit.Data(new double[,] { { 1, 0 }, { 2, 0 }, { 4, 0 }, { 8, 1 } }, ["Y", "X"], null, null);
        unit.Fit();
        Assert.AreEqual(1.0, unit.AllResiduals_toPrint[4, 2]);
        for (var col = 3; col <= 5; ++col)
            Assert.IsTrue(double.IsNaN((double)unit.AllResiduals_toPrint[4, col]));

        var near = new LinearModel { bComputeResiduals = true };
        near.Data(new double[,] { { 1, 0 }, { 2, 1e-6 }, { 4, -1e-6 }, { 8, 1 } }, ["Y", "X"], null, null);
        near.Fit();
        Assert.IsTrue((double)near.AllResiduals_toPrint[4, 2] is > 0.999999 and < 1);
        Close(1000005.6666666666, near.AllResiduals_toPrint[4, 5], 5e-9);
    }

    private static double Number(string value) => double.Parse(value, NumberStyles.Float, CultureInfo.InvariantCulture);
    private static string Bits(double value) => BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture);
}
