using System.Globalization;
using System.Reflection;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class GlmFamilyContractTests
{
    // Frozen from Family.testLink, Link.LinkList, Windows picker/worksheet defaults and NB2's exact-log guard.
    [DataTestMethod]
    [DataRow("glm.poisson", RegressionFamily.Poisson, RegressionLink.Log, "Identity,Log,Sqrt,Power", GlmScaleMode.Unit)]
    [DataRow("glm.gaussian", RegressionFamily.Gaussian, RegressionLink.Identity, "Identity,Log,Sqrt,Inverse,Power", GlmScaleMode.EstimatedPearson)]
    [DataRow("glm.binomial", RegressionFamily.Binomial, RegressionLink.Logit, "Identity,Log,Logit,Probit", GlmScaleMode.Unit)]
    [DataRow("glm.gamma", RegressionFamily.Gamma, RegressionLink.Inverse, "Identity,Log,Sqrt,Inverse,Power", GlmScaleMode.EstimatedPearson)]
    [DataRow("glm.negative-binomial", RegressionFamily.NegativeBinomial, RegressionLink.Log, "Identity,Log,Power", GlmScaleMode.Unit)]
    [DataRow("glm.nb2", RegressionFamily.NegativeBinomial, RegressionLink.Log, "Identity,Log,Power", GlmScaleMode.Unit)]
    public void CompiledFamilyMatrix(string id, RegressionFamily family, RegressionLink defaultLink,
        string expectedLinks, GlmScaleMode scale)
    {
        var specification = GlmFamilyRegistry.Find(id)!;
        Assert.AreEqual(family, specification.Family);
        Assert.AreEqual(defaultLink, specification.DefaultLink);
        Assert.AreEqual(scale, specification.Scale);
        var links = expectedLinks.Split(',').Select(Enum.Parse<RegressionLink>).ToArray();
        CollectionAssert.AreEqual(links, specification.SupportedLinks.ToArray());
        var worksheetFamily = family == RegressionFamily.NegativeBinomial ? "Negative Binomial" : family.ToString();
        Assert.AreEqual(defaultLink.ToString(), UdfDataImportOptions.GetRegressionLinkName(null, worksheetFamily));
        var kind = id == "glm.nb2" ? RegressionAnalysisKind.NegativeBinomial2 : RegressionAnalysisKind.GeneralizedLinearModel;
        var response = family == RegressionFamily.Binomial ? new[] {0d, 1, 0.25} : new[] {1d, 2, 4};
        var baseline = Bind(id, kind, null, response).Request!;
        Assert.AreEqual(defaultLink, baseline.Options.Link);
        Assert.AreEqual(0.05, baseline.Options.Alpha);
        Assert.AreEqual(1e-6, baseline.Options.Epsilon);
        Assert.AreEqual(id == "glm.poisson" ? 50 : 100, baseline.Options.MaximumIterations);
        Assert.IsFalse(baseline.Options.WasSupplied("maximumIterations"));
        Assert.IsTrue(baseline.OptionsDefaulted);
        Assert.AreEqual(id == "glm.negative-binomial" ? 1d : (double?)null, baseline.Options.Dispersion);
        Assert.IsFalse(baseline.Options.Residuals || baseline.Options.Covariance || baseline.Options.IterationDetails);
        foreach (var link in Enum.GetValues<RegressionLink>().Append((RegressionLink)99))
        {
            var options = new RegressionOptions { Family = family, Link = link, Alpha = .13, MaximumIterations = 37,
                Epsilon = 2e-7, Residuals = true, Covariance = true, IterationDetails = true,
                Power = link == RegressionLink.Power ? -0.5 : null };
            var binding = Bind(id, kind, options, response);
            string? expected = (int)link == 99 ? "regression.link.unknown" : !links.Contains(link)
                ? "regression.link.incompatible" : id == "glm.nb2" && link != RegressionLink.Log
                    ? "regression.workflow.unavailable" : null;
            Assert.AreEqual(expected, binding.Fault?.Code, $"{id}/{link}");
            if (expected is not null) { Assert.IsNull(binding.Request); continue; }
            var mapped = binding.Request!;
            Assert.AreEqual(kind, mapped.Kind);
            Assert.AreEqual(family, mapped.Options.Family);
            Assert.AreEqual(link, mapped.Options.Link);
            Assert.AreEqual(options.Power, mapped.Options.Power);
            Assert.AreEqual(.13, mapped.Options.Alpha);
            Assert.AreEqual(37, mapped.Options.MaximumIterations);
            Assert.AreEqual(2e-7, mapped.Options.Epsilon);
            Assert.IsTrue(mapped.Options.Residuals && mapped.Options.Covariance && mapped.Options.IterationDetails);
            Assert.IsTrue(mapped.Options.WasSupplied("maximumIterations"));
            CollectionAssert.AreEqual(new[] {3, 5, 9}, mapped.Primary.RowIds);
            CollectionAssert.AreEqual(new[] {0.0, -0.2, 1.0}, mapped.Offset.Values);
            CollectionAssert.AreEqual(new[] {0.0, 0.5, 2.0}, mapped.Weights.Values);
            if (family is RegressionFamily.Binomial or RegressionFamily.Gaussian)
                Assert.AreEqual(link.ToString(), LinearBinomialRegressionPolicy.Project(mapped).CreateLink().ToString());
            if (id == "glm.nb2")
                Assert.AreEqual(RegressionDispersionMode.EstimatedNegativeBinomial2, ExtendedRegressionFamilyPolicy.Project(mapped).DispersionMode);
        }
    }

    [TestMethod]
    public void ZipHasIndependentStartsInterceptsAndEmControls()
    {
        var effects = RegressionEffectModel.FromProjection(["X"], new Dictionary<string, BESHStatNG.Core.TermSpec>(), false);
        var zero = new RegressionComponent(new double[,] {{0, 0}, {2, 0}, {4, 1}}, ["Y", "X"], [3, 5, 9], effects, ["X"], [-.3]);
        var options = new RegressionOptions { Alpha = .12, EmIterations = 125, MaximumIterations = 25, Epsilon = 1e-9, Residuals = true };
        var count = Component([0, 2, 4], [0]);
        var offset = new RegressionVector("Offset", [0, -.2, 1], [3, 5, 9]);
        var payload = new RegressionRequest(RegressionAnalysisKind.ZeroInflatedPoisson, "Y", count, options, offset, null, zero);
        var binding = GlmFamilyRegistry.Bind("glm.zip", payload);
        Assert.IsNull(binding.Fault, binding.Fault?.Message);
        Assert.IsNull(binding.Request!.Options.Family);
        Assert.IsNull(binding.Request.Options.Link);
        Assert.AreEqual(0, binding.Specification.SupportedLinks.Count);
        var intent = ExtendedRegressionFamilyPolicy.Project(binding.Request);
        Assert.AreEqual(1, intent.PrimaryIntercept);
        Assert.AreEqual(0, intent.LogisticIntercept);
        Assert.AreEqual(125, intent.Options.EmIterations);
        Assert.AreEqual(25, intent.Options.MaximumIterations);
        Assert.AreEqual(1e-9, intent.Options.Epsilon);
        Assert.AreEqual(.12, intent.Options.Alpha);
        Assert.AreEqual(0d, intent.Primary.InitialValues[0]);
        Assert.AreEqual(-.3, intent.Logistic.InitialValues[0]);
        Assert.AreEqual("regression.payload.invalid", GlmFamilyRegistry.Bind("glm.poisson", payload).Fault.Code);
        options.Link = RegressionLink.Log;
        var forged = new RegressionRequest(payload.Kind, "Y", count, options, offset, null, zero);
        Assert.AreEqual("options.link", GlmFamilyRegistry.Bind("glm.zip", forged).Fault.FieldPath);
        var weights = new RegressionVector("Weight", [1, 1, 1], [3, 5, 9]);
        var weighted = new RegressionRequest(payload.Kind, "Y", count, payload.Options, offset, weights, zero);
        Assert.AreEqual("regression.roles.incompatible", GlmFamilyRegistry.Bind("glm.zip", weighted).Fault.Code);
        var countOnly = new RegressionRequest(payload.Kind, "Y", count, payload.Options, offset);
        Assert.AreEqual("logistic", GlmFamilyRegistry.Bind("glm.zip", countOnly).Fault.FieldPath);
    }

    [TestMethod]
    public void SuppliedValuesRolesAndSourceRowsHaveStableFaults()
    {
        const RegressionAnalysisKind glm = RegressionAnalysisKind.GeneralizedLinearModel;
        RegressionDiagnostic Fault(string id, RegressionOptions? o, params double[] y) =>
            Bind(id, glm, o, y.Length > 0 ? y : [1, 2, 3]).Fault!;
        var unknown = Fault("GLM.POISSON", new() { Link = (RegressionLink)99 });
        Assert.AreEqual("regression.family.unknown", unknown.Code);
        Assert.AreEqual("Select a recognized GLM family.", GlmFamilyRegistry.FaultMessage(unknown, CultureInfo.GetCultureInfo("en-US")));
        Assert.AreEqual("Vyberte podporovanú rodinu modelu GLM.", GlmFamilyRegistry.FaultMessage(unknown, CultureInfo.GetCultureInfo("sk-SK")));
        Assert.AreEqual("regression.family.unknown", Fault("glm.poisson", new() { Family = (RegressionFamily)99 }).Code);
        Assert.AreEqual("regression.link.unknown", Fault("glm.poisson", new() { Link = (RegressionLink)99, Power = 0 }).Code);
        Assert.AreEqual("regression.options.forbidden", Fault("glm.poisson", new() { Power = 0 }).Code);
        Assert.AreEqual("options.classification", Fault("glm.gaussian", new() { Classification = false }).FieldPath);
        Assert.AreEqual("options.calibrationBins", Fault("glm.binomial", new() { Classification = true, CalibrationBins = 10 }, 0, 1, 1).FieldPath);
        Assert.AreEqual("regression.value.required", Fault("glm.gaussian", new() { Link = RegressionLink.Power }).Code);
        Assert.AreEqual("regression.value.domain", Fault("glm.gaussian", new() { Link = RegressionLink.Power, Power = 0 }).Code);
        Assert.AreEqual("regression.numeric.nonfinite", Fault("glm.gaussian", new() { Alpha = double.NaN }).Code);
        Assert.AreEqual("options.maximumIterations", Fault("glm.poisson", new() { MaximumIterations = 0 }).FieldPath);
        Assert.AreEqual("poisson-log.count", Fault("glm.poisson", null, 1, 0.5, 2).Code);
        Assert.AreEqual(5, Fault("glm.gamma", null, 1, 0, 2).SourceRowId);
        var gamma = new Gamma();
        Assert.IsTrue(gamma.validata(0));
        Assert.IsTrue(double.IsPositiveInfinity(gamma.residDev_(0, 1)));
        Assert.AreEqual("regression.workflow.unavailable", Bind("glm.binomial", glm, null, [0, .5, 1], GlmResponseRole.GroupedTrials).Fault.Code);
        Assert.AreEqual("regression.value.domain", Bind("glm.binomial", glm, null, [0, .5, 1], GlmResponseRole.BinaryEvent).Fault.Code);
        var binary = Bind("glm.binomial", glm, new() { Classification = true, Threshold = 0 }, [0, 1, 1], GlmResponseRole.BinaryEvent);
        Assert.IsNull(binary.Fault);
        Assert.AreEqual(0d, binary.Request!.Options.Threshold);
        Assert.IsNull(Bind("glm.binomial", glm, null, [0, .5, 1], GlmResponseRole.Proportion).Fault);
        Assert.AreEqual("regression.value.domain", Bind("glm.nb2", RegressionAnalysisKind.NegativeBinomial2, null, [1, 2, 4097]).Fault.Code);
        Assert.AreEqual("options.maximumIterations", Bind("glm.nb2", RegressionAnalysisKind.NegativeBinomial2, new() { MaximumIterations = 7 }, [1, 2, 4]).Fault.FieldPath);
        var fixedNb = Bind("glm.negative-binomial", glm, new() { Dispersion = .7, Alpha = .01 }, [1, 2, 4]);
        Assert.AreEqual(.7, fixedNb.Request!.Options.Dispersion);
        Assert.AreEqual(.01, fixedNb.Request.Options.Alpha);
    }

    [TestMethod]
    public void RegistrationIsOrdinalAndRejectsDuplicateIdsAndModelKinds()
    {
        Assert.AreEqual(7, GlmFamilyRegistry.Count);
        Assert.IsNull(GlmFamilyRegistry.Find("GLM.GAUSSIAN"));
        var desc = GlmFamilyRegistry.Find("glm.gaussian")!;
        var index = typeof(GlmFamilyRegistry).GetMethod("Index", BindingFlags.NonPublic | BindingFlags.Static)!;
        Assert.IsInstanceOfType<ArgumentException>(Assert.ThrowsException<TargetInvocationException>(() => index.Invoke(null, new object[] {new[] {desc, desc}})).InnerException);
        var ctor = typeof(GlmFamilySpecification).GetConstructors(BindingFlags.NonPublic | BindingFlags.Instance).Single();
        var alias = (GlmFamilySpecification)ctor.Invoke(["glm.gaussian-alias", desc.Kind, desc.Family, desc.DefaultLink, desc.Scale]);
        Assert.IsInstanceOfType<ArgumentException>(Assert.ThrowsException<TargetInvocationException>(() => index.Invoke(null, new object[] {new[] {desc, alias}})).InnerException);
    }

    [TestMethod]
    public void ContractBindingIsCultureIndependentAndSnapshotsAreImmutable()
    {
        var previous = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("tr-TR");
            var o = new RegressionOptions { Link = RegressionLink.Identity, Alpha = .125 };
            var result = Bind("glm.binomial", RegressionAnalysisKind.GeneralizedLinearModel, o, [0, 0.5, 1]);
            Assert.IsNull(result.Fault, result.Fault?.Message);
            var request = result.Request!;
            o.Alpha = .7;
            request.Options.Alpha = .8;
            request.Primary.Data[0, 0] = 9;
            Assert.AreEqual(.125, request.Options.Alpha);
            Assert.AreEqual(0d, request.Primary.Data[0, 0]);
            Assert.IsInstanceOfType<Identity>(LinearBinomialRegressionPolicy.Project(request).CreateLink());
        }
        finally { CultureInfo.CurrentCulture = previous; }
    }

    [DataTestMethod]
    [DataRow(RegressionFamily.Gaussian, RegressionLink.Identity)]
    [DataRow(RegressionFamily.Poisson, RegressionLink.Identity)]
    [DataRow((RegressionFamily)99, RegressionLink.Log)]
    [DataRow(RegressionFamily.Poisson, (RegressionLink)99)]
    public async Task ForgedOptionsNeverReachPoissonFitOrWorksheet(RegressionFamily family, RegressionLink link)
    {
        var source = SpecificationBuilderTests.Source(["Y", "X"], [1, 0], [2, 0], [3, 1], [4, 1]);
        var prepared = PoissonLogApplicationService.Prepare(source, new SpreadsheetModelParseOptions { PredictorColumnIndices = [1] });
        Assert.IsTrue(prepared.Success);
        var options = new PoissonLogAnalysisOptions(family: family, link: link);
        const string message = "This workflow accepts only the Poisson family with a log link.";
        Assert.AreEqual(message, Assert.ThrowsException<ArgumentException>(() => PoissonLogApplicationService.Run(prepared.Data, options)).Message);
        foreach (var input in new SpreadsheetAnalysisInput[] {source, prepared.Data})
        {
            var fault = SharedAnalysisApplicationService.RunDocument(AnalysisIds.PoissonLog, input, options);
            Assert.AreEqual(AnalysisFaultCodes.InvalidRequest, fault.Faults.Single().Code);
            Assert.AreEqual(message, fault.Faults.Single().Message);
            Assert.AreEqual(0, fault.Artifacts.Count);
        }
        Assert.ThrowsException<ArgumentException>(() => new PoissonLogOptionDraft(options));
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.PoissonLog);
        using var draft = (PoissonLogOptionDraft)new AnalysisEditorRegistry().Create(descriptor)!.Draft;
        var book = new AnalysisPilotTests.Workbook(source);
        await using var state = new AnalysisPilotState(descriptor, draft, book, new AnalysisPilotTests.Host());
        await state.WriteResultsAsync();
        Assert.AreEqual(0, book.Writes);
        var badRange = SpecificationBuilderTests.Source(["Y"], [-1]);
        Assert.AreEqual(message, SharedAnalysisApplicationService.RunDocument(AnalysisIds.PoissonLog, badRange, options).Faults.Single().Message);
    }

    [TestMethod]
    public void InternalIdsHaveNoPublicHandlerOrEditorEvenWithForgedSchema()
    {
        var descriptor = AnalysisCatalog.GetById(AnalysisIds.PoissonLog);
        var registry = new AnalysisEditorRegistry();
        Assert.AreEqual(51, AnalysisCatalog.All.Count);
        Assert.AreEqual(102, AnalysisHandlerRegistry.All.Count);
        foreach (var id in new[] {"glm.poisson", "glm.gaussian", "glm.binomial", "glm.gamma", "glm.negative-binomial", "glm.nb2", "glm.zip", "glm.missing"})
        {
            IAnalysisDescriptor? found = null;
            Assert.IsFalse(AnalysisCatalog.TryGetById(id, ref found));
            Assert.IsFalse(AnalysisHandlerRegistry.All.Any(handler => handler.AnalysisId == id));
            var spoof = new AnalysisDescriptor(id, descriptor.DisplayName, descriptor.Category, descriptor.Description,
                descriptor.HelpUrl, descriptor.ContractVersion, descriptor.InputSchemaId, descriptor.OptionsSchemaId,
                descriptor.InputTypes, descriptor.OptionsType, descriptor.CreateDefaultOptions, descriptor.OutputKinds,
                descriptor.Availability, descriptor.EstimatedCost, descriptor.RequiredCapabilities, null);
            Assert.IsNull(registry.Create(spoof));
            var source = SpecificationBuilderTests.Source(["Y"], [1], [2], [3]);
            Assert.AreEqual(AnalysisFaultCodes.UnsupportedAnalysis, SharedAnalysisApplicationService.RunDocument(id, source).Faults.Single().Code);
        }
    }

    private static RegressionComponent Component(double[] y, double[]? starts = null)
    {
        var data = new double[,] {{y[0]}, {y[1]}, {y[2]}};
        var effects = RegressionEffectModel.FromProjection([], null, true);
        return new(data, ["Y"], [3, 5, 9], effects, [], starts);
    }

    private static GlmFamilyBinding Bind(string id, RegressionAnalysisKind kind, RegressionOptions? options, double[] y,
        GlmResponseRole role = GlmResponseRole.FamilyResponse)
    {
        int[] rows = [3, 5, 9];
        var offset = new RegressionVector("Offset", [0, -.2, 1], rows);
        var weights = new RegressionVector("Weight", [0, .5, 2], rows);
        return GlmFamilyRegistry.Bind(id, new(kind, "Y", Component(y), options, offset, weights), role);
    }
}
