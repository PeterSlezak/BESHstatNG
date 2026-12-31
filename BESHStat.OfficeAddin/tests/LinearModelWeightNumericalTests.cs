using System.Globalization;
using System.Text.Json;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class LinearModelWeightNumericalTests
{
    private static readonly double[] Response = [5, 8, 7, 10, 14, 10, 18, 14, 24, 16];
    private static readonly double[] Predictor = Enumerable.Range(1, 10).Select(i => (double)i).ToArray();
    private static readonly int[] Rows = [5, 7, 8, 11, 12, 16, 20, 22, 23, 30];

    [TestMethod]
    [DataRow("small", 0.05)]
    [DataRow("distinct_z", 0.1)]
    public void FullFrozenReferenceOnBothWeightScales(string control, double alpha)
    {
        using var oracle = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "linear-model-weight-reference.json")));
        var cases = oracle.RootElement.GetProperty("cases").GetProperty(control);
        var distinct = control == "distinct_z";
        double[] z = [1, 0, 3, 5, 2, 1, 4, 6, 8, 9];
        var data = new double[10, distinct ? 4 : 2];
        var auxiliary = new double[10, distinct ? 2 : 1];
        for (int i = 0; i < 10; i++)
        {
            data[i, 0] = Response[i];
            data[i, 1] = Predictor[i];
            if (distinct)
            {
                data[i, 2] = i % 2;
                data[i, 3] = Predictor[i] * (i % 2);
                auxiliary[i, i % 2] = z[i] + 1;
            }
            else auxiliary[i, 0] = Predictor[i];
        }
        string[] names = distinct ? ["y", "x", "group", "x × group"] : ["y", "x"];
        string[] zNames = distinct ? ["z1", "z2"] : ["z"];
        var errors = new Dictionary<string, double>();
        var rPath = Environment.GetEnvironmentVariable("BESH_WLS_R_REFERENCE");
        var rValues = string.IsNullOrEmpty(rPath) ? null : File.ReadLines(rPath).Skip(1).Select(line => line.Split('\t'))
            .Where(fields => fields[0] == control).ToDictionary(fields => string.Join(".", fields.Take(7)),
                fields => double.Parse(fields[7], CultureInfo.InvariantCulture), StringComparer.Ordinal);
        var rCount = rValues?.Count ?? 0;
        var maxRError = 0.0;
        foreach (var item in cases.EnumerateObject())
        {
            var axis = item.Name.Split('.');
            var method = Enum.Parse<LinearModelWeightMethod>(axis[0]);
            var scale = Enum.Parse<LinearModelWeightScaling>(axis[1]);
            var vcov = Enum.Parse<LinearModelCovariance>(axis[2]);
            var useZ = LinearModel.RequiresWeightPredictors(method);
            var weights = LinearModel.PrepareWeights(data, names, Rows, true, null,
                method == LinearModelWeightMethod.Supplied ? Predictor : null, method, scale, useZ ? auxiliary : null,
                useZ ? zNames : null, !useZ || method == LinearModelWeightMethod.LogVariance);
            Assert.AreEqual(useZ, weights.AuxiliaryIntercept.HasValue);
            if (useZ)
                Assert.AreEqual(method == LinearModelWeightMethod.LogVariance, weights.AuxiliaryIntercept!.Value);
            var model = Fit(weights.AppliedWeights.ToArray(), true, true);
            var refit = Fit(weights.AppliedWeights.ToArray(), false, false);
            var exp = item.Value;
            var maxError = 0.0;
            void Check(string key, double actual, params int[] index)
            {
                var cell = exp.GetProperty(key);
                foreach (var i in index) cell = cell[i];
                var expected = cell.GetDouble();
                if (rValues is not null)
                {
                    var rKey = $"{control}.{item.Name}.{key}.{(index.Length > 0 ? index[0] : -1)}.{(index.Length > 1 ? index[1] : -1)}";
                    Assert.IsTrue(rValues.Remove(rKey, out var rExpected), rKey);
                    var rError = Math.Abs(actual - rExpected);
                    maxRError = Math.Max(maxRError, rError);
                    Assert.IsTrue(double.IsFinite(actual) && rError <= (key == "p" ? 1e-9 * rExpected : 1e-10 + 1e-9 * Math.Abs(rExpected)),
                        $"{rKey}: R {rExpected:R}, compiled output {actual:R}");
                }
                var error = Math.Abs(actual - expected);
                maxError = Math.Max(maxError, error);
                Assert.IsTrue(double.IsFinite(actual) && error <= (key == "p" ? 1e-9 * expected : 1e-10 + 1e-9 * Math.Abs(expected)),
                    $"{control}.{item.Name}.{key}[{string.Join(",", index)}] expected {expected:R}, got {actual:R}");
                if (key == "p") Assert.IsTrue(actual > 0);
            }
            Assert.IsNull(model.RobustInferenceDiagnostic, item.Name);
            Check("df", model.results.dfResid);
            for (int i = 0; i < 10; i++)
            {
                Check("applied", weights.AppliedWeights[i], i);
                Check("raw", weights.RawWeights[i], i);
                Check("fitted", model.Fitted[i], i);
                Check("residual", model.Residuals[i], i);
                Check("weighted_residual", model.WeightedResiduals()[i], i);
                Check("leverage", (double)model.AllResiduals_toPrint[i + 1, 2], i);
                if (weights.InitialFitted is not null)
                {
                    Check("initial_fit", weights.InitialFitted[i], i);
                    Check("initial_residual", weights.InitialResiduals[i], i);
                }
                if (useZ) Check("auxiliary_fitted", weights.AuxiliaryFitted[i], i);
            }
            if (useZ)
                for (int i = 0; i < weights.AuxiliaryCoefficients.Count; i++)
                    Check("auxiliary", weights.AuxiliaryCoefficients[i], i);
            CollectionAssert.AreEqual(model.results.Coeffs_est, refit.results.Coeffs_est);
            CollectionAssert.AreEqual(model.results.Coeffs_SEsT, refit.results.Coeffs_SEsT);
            CollectionAssert.AreEqual(model.WeightedResiduals(), refit.WeightedResiduals());
            CollectionAssert.AreEqual(model.Residuals, refit.Residuals);
            var beta = model.results.Coeffs_est;
            for (int i = 0; i < beta.Length; i++)
            {
                Check("beta", beta[i], i);
                Check("se", model.results.Coeffs_SEsT[i], i);
                Check("t", model.results.Coeffs_Tstat[i], i);
                Check("p", model.results.Coeffs_PvaluesT[i], i);
                Check("ci", model.results.Coeffs_CIlowT[i], i, 0);
                Check("ci", model.results.Coeffs_CIhighT[i], i, 1);
                for (int j = 0; j < beta.Length; j++) Check("covariance", model.Covariance[i, j], i, j);
            }
            var anova = model.AnovaOverall_toPrint.returnSelf();
            var modelRow = Array.FindIndex(Enumerable.Range(0, anova.GetLength(0)).ToArray(), r => "Model".Equals(anova[r, 0]));
            Check("ssr", (double)anova[modelRow, 1]);
            Check("sse", (double)anova[modelRow + 1, 1]);
            Check("sst", (double)anova[modelRow + 2, 1]);
            Check("mse", (double)anova[modelRow + 1, 3]);
            Check("rmse", Math.Sqrt((double)anova[modelRow + 1, 3]));
            Check("f", (double)anova[modelRow, 4]);
            Check("r2", 1 - (double)anova[modelRow + 1, 1] / (double)anova[modelRow + 2, 1]);
            errors.Add(control + "." + item.Name, maxError);

            LinearModel Fit(double[] supplied, bool outputCovariance, bool residuals)
            {
                var fit = new LinearModel { Alpha = alpha, CoefficientCovariance = vcov, bComputeResiduals = residuals, bReturnCov = outputCovariance };
                fit.Data(data, names, Rows, supplied);
                fit.Fit(computeTermAnova: TermSumOfSquaresType.TypeIII);
                return fit;
            }
        }
        if (rValues is not null)
        {
            Assert.AreEqual(0, rValues.Count, "All independent R keys must match compiled fields.");
            Console.WriteLine($"R {control}: {rCount} values, maximum absolute error {maxRError:R}");
        }
        Console.WriteLine(JsonSerializer.Serialize(errors));
    }

    [TestMethod]
    public void OfficeWorkerKeepsAlignedAuxiliaryRolesAndPublishesWeightArtifacts()
    {
        var source = SpecificationBuilderTests.Source(new[] { new object?[] { "y", "x", "x", "z_squared" } }.Concat(
            Predictor.Select((x, i) => new object?[] { Response[i], x, i == 2 ? null : x, x * x })).ToArray());
        var model = new SpreadsheetModelParseOptions
        {
            Header = SpreadsheetHeaderMode.Required,
            ResponseColumnIndex = 0, PredictorColumnIndices = [1], IncludeIntercept = true,
            Missing = SpreadsheetIncompleteObservationPolicy.Skip
        };
        var weights = new LinearModelWeightOptions(LinearModelWeightMethod.LogVariance, predictors: [2, 3]);
        var options = new LinearModelAnalysisOptions(0.1, LinearModelSumOfSquares.TypeIII, false, false,
            weights, LinearModelCovariance.HC2, true).WithDiagnostics(new(false, true));
        var input = LinearModelApplicationService.Prepare(source, model, -1, weights);
        Assert.IsTrue(input.Success, string.Join("\n", input.Validation.Issues.Select(i => i.Message)));
        Assert.AreEqual(9, input.Data.Model.ObservationCount);
        Assert.AreEqual(1, input.Data.Omissions.Count);
        var captured = BasicRegressionWorkerContract.Capture(source, model, options);
        var document = BasicRegressionWorkerContract.Compute(BasicRegressionWorkerContract.Decode(captured));
        var tables = document.Artifacts.OfType<OutputTableArtifact>().ToDictionary(artifact => artifact.Id);
        var rows = tables["table-linear-model-observation-weights"].Model;
        CollectionAssert.AreEqual(input.Data.Model.SourceRows.Select(row => row.WorksheetRow).ToArray(),
            Enumerable.Range(1, 9).Select(i => (int)rows.Values[i, 0]).ToArray());
        Assert.IsTrue(document.Artifacts.OfType<OutputPlotArtifact>().Any(plot => plot.Id == "plot-regression-weighted-residual-fitted"));
        Assert.IsFalse(LinearModelApplicationService.Prepare(source, model, 2, weights).Success);
    }
}
