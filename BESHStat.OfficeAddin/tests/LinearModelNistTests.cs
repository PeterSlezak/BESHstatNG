using System.Globalization;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using static BESHStat.OfficeAddin.Tests.LinearModelWorkflowTests;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class LinearModelNistTests
{
    [DataTestMethod]
    [DataRow("norris", true, 1, false)]
    [DataRow("pontius", true, 2, false)]
    [DataRow("longley", true, 6, true)]
    [DataRow("filip", true, 10, false)]
    [DataRow("noint1", false, 1, false)]
    [DataRow("noint2", false, 1, false)]
    [DataRow("wampler1", true, 5, false)]
    [DataRow("wampler2", true, 5, false)]
    [DataRow("wampler3", true, 5, false)]
    [DataRow("wampler4", true, 5, false)]
    [DataRow("wampler5", true, 5, false)]
    public async Task ProductionRouteMatchesCertifiedLeastSquares(string name, bool intercept, int terms, bool suppliedColumns)
    {
        var fixture = Path.Combine(AppContext.BaseDirectory, "NIST_LLS", $"nist_lls_{name}");
        var observed = File.ReadLines(fixture + "_data.csv").Skip(1).Where(line => line.Length > 0)
            .Select(line => line.Split(',').Select(Number).ToArray()).ToArray();
        var sourceHeaders = File.ReadLines(fixture + "_data.csv").First().Split(',');
        var filip = name == "filip";
        var indices = Enumerable.Range(1, filip ? 1 : terms).ToArray();
        var header = new object?[] { "Y" }.Concat(indices.Select(index => filip ? "X" : $"X{index}")).ToArray();
        var rows = new[] {header}.Concat(observed.Select(row =>
            new object?[] { row[Array.IndexOf(sourceHeaders, "y")] }.Concat(indices.Select(index => (object?)(suppliedColumns
                ? row[Array.IndexOf(sourceHeaders, $"x{index}")]
                : filip ? row[Array.IndexOf(sourceHeaders, "x")] : Math.Pow(row[Array.IndexOf(sourceHeaders, "x")], index)))).ToArray())).ToArray();
        var source = SpecificationBuilderTests.Source(rows);
        using var draft = NewDraft();
        draft.SumOfSquares = LinearModelSumOfSquares.TypeI;
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(AnalysisCatalog.GetById(AnalysisIds.LinearModel), draft, book, new AnalysisPilotTests.Host());
        var formula = filip ? LinearModelNumericalTests.FilipFormula :
            string.Join(" + ", indices.Select(index => $"'X{index}'"));
        await Validate(state, draft, source, formula, indices, intercept);
        var design = state.ValidatedLinearModel!;
        await state.RunAsync();
        Assert.AreEqual("analysis.completed", state.Code, state.AgreementRunFaultMessage);
        var doc = state.PreparedDocument!;
        var reference = File.ReadLines(fixture + "_reference.csv").Skip(1).Select(line => line.Split(',')).ToArray();
        var tables = doc.Artifacts.OfType<OutputTableArtifact>().Select(table => table.Model).ToArray();
        Capture("nist-" + name, new { design = Matrix(design.Model.DesignMatrix), design.Model.Response,
            design.Model.PredictorNames, document = PortableOutputCodec.WriteDocument(doc), writeHold = state.AgreementWriteBlockReason });
        var coefs = reference.Where(row => row[0] == "coefficient").ToArray();
        var exact = name is "wampler1" or "wampler2";
        var coefficientTolerance = name == "filip" ? 3e-8 : name == "wampler5" ? 1.5e-6 : 1e-8;
        for (var i = 0; i < coefs.Length; i++)
        {
            Certified(Number(coefs[i][2]), tables[0].Values[Body(tables[0]) + i, 1], coefficientTolerance);
            if (!exact) Certified(Number(coefs[i][3]), tables[0].Values[Body(tables[0]) + i, 2], name == "filip" ? 2e-8 : 1e-8);
            else Assert.IsNull(tables[0].Values[Body(tables[0]) + i, 2]);
        }
        var fit = tables[1];
        var anova = tables[2];
        var statTolerance = name == "filip" ? 2e-8 : 1e-8;
        var model = reference.Single(row => row[0] == "anova" && row[1] == "Regression");
        var residual = reference.Single(row => row[0] == "anova" && row[1] == "Residual");
        var overallIndex = Body(anova);
        Certified(Number(model[4]), anova.Values[overallIndex, 2], statTolerance);
        Certified(Number(model[5]), anova.Values[overallIndex, 1], statTolerance);
        Certified(Number(model[6]), anova.Values[overallIndex, 3], statTolerance);
        if (!exact) Certified(Number(model[7]), anova.Values[overallIndex, 4], statTolerance);
        Certified(Number(residual[4]), anova.Values[overallIndex + 1, 2], statTolerance);
        Certified(Number(residual[5]), anova.Values[overallIndex + 1, 1], statTolerance);
        Certified(Number(residual[6]), anova.Values[overallIndex + 1, 3], statTolerance);
        Certified(Number(reference.Single(row => row[1] == "residual_standard_deviation")[8]),
            Math.Sqrt((double)anova.Values[overallIndex + 1, 3]), statTolerance);
        Certified(Number(reference.Single(row => row[1] == "r_squared")[8]), fit.Values[Body(fit) + 4, 1], statTolerance);
        if (filip)
        {
            var input = LinearModelNumericalTests.LoadFilip("authored");
            CollectionAssert.AreEqual(input.Observed.SelectMany(row => row).ToArray(),
                rows.Skip(1).SelectMany(row => row.Cast<double>()).ToArray());
            LinearModelNumericalTests.CheckFilipFit(input.Reference, doc, residuals: true, covariance: false);
            draft.Residuals = false;
            await state.ValidateAsync();
            Assert.IsTrue(state.CanRun, state.Code);
            await state.RunAsync();
            Assert.AreEqual("analysis.completed", state.Code, state.AgreementRunFaultMessage);
            Assert.IsNull(state.AgreementWriteBlockReason);
            LinearModelNumericalTests.CheckFilipFit(input.Reference, state.PreparedDocument!, residuals: false, covariance: false);
            Capture("nist-filip-lean-authored", new { document = PortableOutputCodec.WriteDocument(state.PreparedDocument!) });
        }
    }

    private static double Number(string value) => double.Parse(value, NumberStyles.Float, CultureInfo.InvariantCulture);

    private static void Certified(double expected, object actual, double relative) =>
        Close(expected, actual, Math.Max(1e-10, Math.Abs(expected) * relative));
}
