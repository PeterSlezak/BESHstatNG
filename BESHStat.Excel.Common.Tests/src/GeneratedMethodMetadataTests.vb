Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

''' <summary>Generated public metadata and executable descriptors.</summary>
<TestClass>
Public Class GeneratedMethodMetadataTests

    <TestMethod>
    Public Sub GeneratedMethods_DescribeAllAuthoredFeaturesAndExpectedRuntimeIds()
        Assert.AreEqual(83, GeneratedMethodMetadata.All.Count)
        Assert.AreEqual(83, GeneratedMethodMetadata.All.Select(Function(m) m.Key).Distinct(StringComparer.Ordinal).Count())
        Assert.AreEqual(72, GeneratedMethodMetadata.All.Where(Function(m) m.AnalysisId IsNot Nothing).Count())
        CollectionAssert.AreEqual(New String() {AnalysisIds.Ancova, AnalysisIds.OneWayAnova, AnalysisIds.KruskalWallis, AnalysisIds.DescriptiveStatistics, AnalysisIds.UnpairedTTest, AnalysisIds.MannWhitney, AnalysisIds.NormalityTests, AnalysisIds.UnivariateOutliers, AnalysisIds.HomogeneityOfVariance, AnalysisIds.Symmetry, AnalysisIds.PairedTTest, AnalysisIds.SpearmanRankCorrelation, AnalysisIds.KendallRankCorrelation, AnalysisIds.TheilSenSimpleRegression, AnalysisIds.WilcoxonSignedRank, AnalysisIds.RepeatedMeasuresAnova, AnalysisIds.Friedman, AnalysisIds.CochranQ, AnalysisIds.SkillingsMack, AnalysisIds.LinearModel, AnalysisIds.Gee, AnalysisIds.PoissonLog, AnalysisIds.GaussianIdentity, AnalysisIds.NegativeBinomial2, AnalysisIds.BinomialGlm, AnalysisIds.GammaGlm, AnalysisIds.ZeroInflatedPoisson, AnalysisIds.KaplanMeier, AnalysisIds.SurvivalLogRank, AnalysisIds.CoxPh, AnalysisIds.AalenJohansen, AnalysisIds.FineGray, AnalysisIds.Mmrm, AnalysisIds.Lmm, AnalysisIds.MultinomialLogit, AnalysisIds.OrdinalLogit, AnalysisIds.TwoByTwoTable, AnalysisIds.Proportions, AnalysisIds.RxCTable, AnalysisIds.MantelHaenszel, AnalysisIds.PassingBablok, AnalysisIds.Icc, AnalysisIds.Deming, AnalysisIds.BlandAltman, AnalysisIds.Kappa, AnalysisIds.LinConcordance, AnalysisIds.Histogram, AnalysisIds.CategoricalHistogram, AnalysisIds.BoxAndWhiskers, AnalysisIds.ViolinPlot, AnalysisIds.CumulativeDistributionPlot, AnalysisIds.RocCurve, AnalysisIds.NormalPlot, AnalysisIds.SampleSizePairedTTest, AnalysisIds.SampleSizeUnpairedTTest, AnalysisIds.SampleSizeSingleProportion, AnalysisIds.SampleSizeIndependentProportions, AnalysisIds.SampleSizeLogRank, AnalysisIds.SampleSizeCox, AnalysisIds.SampleSizeIcc, AnalysisIds.SampleSizeBlandAltman, AnalysisIds.Pca, AnalysisIds.Hotelling, AnalysisIds.CorrespondenceAnalysis, AnalysisIds.MultipleCorrespondenceAnalysis, AnalysisIds.KMeans, AnalysisIds.HierarchicalClustering, AnalysisIds.FactorAnalysis, AnalysisIds.DiscriminantAnalysis, AnalysisIds.ControlCharts, AnalysisIds.MultivariateControlCharts, AnalysisIds.PropensityScoreMatching}.OrderBy(Function(id) id, StringComparer.Ordinal).ToArray(), GeneratedMethodMetadata.All.Where(Function(m) m.AnalysisId IsNot Nothing).Select(Function(m) m.AnalysisId).OrderBy(Function(id) id, StringComparer.Ordinal).ToArray())
        For Each method As AnalysisMethodMetadata In GeneratedMethodMetadata.All
            Assert.IsFalse(String.IsNullOrWhiteSpace(method.DisplayName))
            Assert.IsFalse(String.IsNullOrWhiteSpace(method.Category))
            Assert.IsFalse(String.IsNullOrWhiteSpace(method.Description))
            StringAssert.StartsWith(method.HelpUrl, "https://www.beshstat.eu/beshstatng/help/latest/methods/")
            Assert.IsFalse(method.Description.Contains("**"), method.Key)
            Assert.AreSame(method, GeneratedMethodMetadata.GetByKey(method.Key))
        Next
        Assert.AreEqual(72, AnalysisCatalog.All.Count, "Documentation-only methods must never become executable.")
        Assert.AreEqual("KendallSRankCorrelation", GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.KendallRankCorrelation).Key)
        Assert.AreEqual("TheilSenSimpleRegression", GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.TheilSenSimpleRegression).Key)
        Assert.AreEqual("PairedSingleSampleTTests", GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.PairedTTest).Key)
        Assert.AreEqual(AnalysisIds.SampleSizePairedTTest, GeneratedMethodMetadata.GetByKey("PairedTTest").AnalysisId)
        Assert.AreEqual(AnalysisIds.SampleSizeLogRank, GeneratedMethodMetadata.GetByKey("SSlogrank").AnalysisId)
        Assert.AreEqual(AnalysisIds.SampleSizeCox, GeneratedMethodMetadata.GetByKey("SScox").AnalysisId)
        Assert.AreEqual(AnalysisIds.SampleSizeIcc, GeneratedMethodMetadata.GetByKey("SSicc").AnalysisId)
        Assert.AreEqual(AnalysisIds.SampleSizeBlandAltman, GeneratedMethodMetadata.GetByKey("SSblandaltman").AnalysisId)
    End Sub

    <TestMethod>
    Public Sub CatalogDescriptors_UseGeneratedAuthoredDisplayFields_WithoutChangingExecutionContracts()
        For Each descriptor As IAnalysisDescriptor In AnalysisCatalog.All
            Dim method As AnalysisMethodMetadata = GeneratedMethodMetadata.GetByAnalysisId(descriptor.Id)
            Assert.AreEqual(method.DisplayName, descriptor.DisplayName)
            Assert.AreEqual(method.Category, descriptor.Category)
            Assert.AreEqual(method.Description, descriptor.Description)
            Assert.AreEqual(method.HelpUrl, descriptor.HelpUrl)
            Assert.IsTrue(descriptor.LegacyKind.HasValue)
            Assert.AreSame(descriptor, AnalysisCatalog.GetByLegacyKind(descriptor.LegacyKind.Value))
            Assert.AreNotSame(descriptor.CreateDefaultOptions(), descriptor.CreateDefaultOptions())
        Next
        Assert.AreEqual("One-Way ANOVA", AnalysisCatalog.GetById(AnalysisIds.OneWayAnova).DisplayName)
        Assert.AreEqual("Kruskal-Wallis Test", AnalysisCatalog.GetById(AnalysisIds.KruskalWallis).DisplayName)
    End Sub

    <TestMethod>
    Public Sub Metadata_LookupsAreOrdinal_ReadOnly_AndRejectUnknownIds()
        Dim item As AnalysisMethodMetadata = Nothing
        Assert.IsFalse(GeneratedMethodMetadata.TryGetByAnalysisId(Nothing, item))
        Assert.IsNull(item)
        Assert.IsFalse(GeneratedMethodMetadata.TryGetByAnalysisId("ANOVA.ONEWAY", item))
        Assert.IsFalse(GeneratedMethodMetadata.TryGetByAnalysisId("not.registered", item))
        Assert.IsTrue(GeneratedMethodMetadata.TryGetByAnalysisId(AnalysisIds.OneWayAnova, item))
        Assert.AreEqual("OneWayANOVA", item.Key)
        Assert.ThrowsException(Of KeyNotFoundException)(Sub() GeneratedMethodMetadata.GetByAnalysisId("not.registered"))
        Assert.ThrowsException(Of KeyNotFoundException)(Sub() GeneratedMethodMetadata.GetByKey("unknown"))
        Assert.ThrowsException(Of NotSupportedException)(Sub() DirectCast(GeneratedMethodMetadata.All, IList(Of AnalysisMethodMetadata)).Clear())
    End Sub
End Class
