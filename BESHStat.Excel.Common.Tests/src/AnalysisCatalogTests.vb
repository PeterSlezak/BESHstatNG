Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.IO
Imports System.Text.Json
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

''' <summary>Stable IDs, descriptor metadata, default factories and enum parity.</summary>
<TestClass>
Public Class AnalysisCatalogTests

    <TestMethod>
    Public Sub Catalog_ExposesExactlyTwoStableUniquePublishedIds()
        Assert.AreEqual("anova.oneway", AnalysisIds.OneWayAnova)
        Assert.AreEqual("anova.ancova", AnalysisIds.Ancova)
        Assert.AreEqual("nonparametric.kruskal-wallis", AnalysisIds.KruskalWallis)
        Assert.AreEqual("descriptive.statistics", AnalysisIds.DescriptiveStatistics)
        Assert.AreEqual("parametric.paired-t-test", AnalysisIds.PairedTTest)
        CollectionAssert.AreEqual(New String() {AnalysisIds.OneWayAnova, AnalysisIds.KruskalWallis}, AnalysisCatalog.All.Take(2).Select(Function(d) d.Id).ToArray())
        Assert.AreEqual(75, AnalysisCatalog.All.Count)
        Assert.AreEqual(75, AnalysisCatalog.All.Select(Function(d) d.Id).Distinct(StringComparer.Ordinal).Count())
        Assert.AreEqual(75, AnalysisCatalog.All.Select(Function(d) d.LegacyKind.Value).Distinct().Count())
        AnalysisCatalog.ValidateDescriptors(AnalysisCatalog.All)
        CollectionAssert.AreEqual(
            New String() {AnalysisIds.OneWayAnova, AnalysisIds.KruskalWallis, AnalysisIds.DescriptiveStatistics, AnalysisIds.UnpairedTTest, AnalysisIds.MannWhitney, AnalysisIds.NormalityTests, AnalysisIds.UnivariateOutliers, AnalysisIds.HomogeneityOfVariance, AnalysisIds.Symmetry, AnalysisIds.PairedTTest, AnalysisIds.SpearmanRankCorrelation, AnalysisIds.KendallRankCorrelation, AnalysisIds.TheilSenSimpleRegression, AnalysisIds.WilcoxonSignedRank, AnalysisIds.RepeatedMeasuresAnova, AnalysisIds.CochranQ, AnalysisIds.SkillingsMack, AnalysisIds.LinearModel, AnalysisIds.Gee, AnalysisIds.MultinomialLogit, AnalysisIds.OrdinalLogit, AnalysisIds.PoissonLog, AnalysisIds.GaussianIdentity, AnalysisIds.NegativeBinomial2, AnalysisIds.BinomialGlm, AnalysisIds.GammaGlm, AnalysisIds.ZeroInflatedPoisson, AnalysisIds.KaplanMeier, AnalysisIds.SurvivalLogRank, AnalysisIds.CoxPh, AnalysisIds.Mmrm, AnalysisIds.Lmm, AnalysisIds.Friedman, AnalysisIds.TwoByTwoTable, AnalysisIds.Proportions, AnalysisIds.RxCTable, AnalysisIds.MantelHaenszel, AnalysisIds.PassingBablok, AnalysisIds.Deming, AnalysisIds.BlandAltman, AnalysisIds.Kappa, AnalysisIds.LinConcordance, AnalysisIds.Icc, AnalysisIds.SampleSizePairedTTest, AnalysisIds.SampleSizeUnpairedTTest, AnalysisIds.SampleSizeSingleProportion, AnalysisIds.SampleSizeIndependentProportions, AnalysisIds.SampleSizeLogRank, AnalysisIds.SampleSizeCox, AnalysisIds.SampleSizeIcc, AnalysisIds.SampleSizeBlandAltman, AnalysisIds.Histogram, AnalysisIds.CategoricalHistogram, AnalysisIds.BoxAndWhiskers, AnalysisIds.ViolinPlot, AnalysisIds.CumulativeDistributionPlot, AnalysisIds.PolarPlot, AnalysisIds.SankeyPlot, AnalysisIds.RocCurve, AnalysisIds.NormalPlot, AnalysisIds.Pca, AnalysisIds.FactorAnalysis, AnalysisIds.DiscriminantAnalysis, AnalysisIds.Hotelling, AnalysisIds.CorrespondenceAnalysis, AnalysisIds.MultipleCorrespondenceAnalysis, AnalysisIds.KMeans, AnalysisIds.HierarchicalClustering, AnalysisIds.Ancova, AnalysisIds.Manova, AnalysisIds.ControlCharts, AnalysisIds.MultivariateControlCharts, AnalysisIds.PropensityScoreMatching},
            AnalysisCatalog.All.Where(Function(d) d.Id <> AnalysisIds.AalenJohansen AndAlso d.Id <> AnalysisIds.FineGray).
                Select(Function(d) d.Id).ToArray())
        CollectionAssert.AreEqual({AnalysisIds.AalenJohansen, AnalysisIds.FineGray},
            AnalysisCatalog.All.SkipWhile(Function(d) d.Id <> AnalysisIds.CoxPh).Skip(1).Take(2).Select(Function(d) d.Id).ToArray())
    End Sub

    <TestMethod>
    Public Sub Catalog_RoundTripsLegacyEnums_AndRejectsUnknownKeys()
        Assert.AreEqual("AalenJohansen", CType(52, SpreadsheetAnalysisKind).ToString())
        Assert.AreEqual("FineGray", CType(53, SpreadsheetAnalysisKind).ToString())
        Assert.AreEqual(52, CInt(SpreadsheetAnalysisKind.AalenJohansen))
        Assert.AreEqual(53, CInt(SpreadsheetAnalysisKind.FineGray))
        Assert.AreEqual(1, CInt(SpreadsheetAnalysisKind.OneWayAnova))
        Assert.AreEqual(2, CInt(SpreadsheetAnalysisKind.KruskalWallis))
        Assert.AreEqual(3, CInt(SpreadsheetAnalysisKind.DescriptiveStatistics))
        Assert.AreEqual(10, CInt(SpreadsheetAnalysisKind.PairedTTest))
        Assert.AreEqual(11, CInt(SpreadsheetAnalysisKind.SpearmanRankCorrelation))
        Assert.AreEqual(12, CInt(SpreadsheetAnalysisKind.WilcoxonSignedRank))
        Assert.AreEqual(13, CInt(SpreadsheetAnalysisKind.RepeatedMeasuresAnova))
        Assert.AreEqual(14, CInt(SpreadsheetAnalysisKind.Friedman))
        Assert.AreEqual(15, CInt(SpreadsheetAnalysisKind.TwoByTwoTable))
        Assert.AreEqual(16, CInt(SpreadsheetAnalysisKind.Proportions))
        Assert.AreEqual(17, CInt(SpreadsheetAnalysisKind.RxCTable))
        Assert.AreEqual(18, CInt(SpreadsheetAnalysisKind.MantelHaenszel))
        Assert.AreEqual(19, CInt(SpreadsheetAnalysisKind.PassingBablok))
        Assert.AreEqual(20, CInt(SpreadsheetAnalysisKind.Icc))
        Assert.AreEqual(21, CInt(SpreadsheetAnalysisKind.SampleSizePairedTTest))
        Assert.AreEqual(22, CInt(SpreadsheetAnalysisKind.SampleSizeUnpairedTTest))
        Assert.AreEqual(23, CInt(SpreadsheetAnalysisKind.SampleSizeSingleProportion))
        Assert.AreEqual(24, CInt(SpreadsheetAnalysisKind.SampleSizeIndependentProportions))
        Assert.AreEqual(25, CInt(SpreadsheetAnalysisKind.Deming))
        Assert.AreEqual(26, CInt(SpreadsheetAnalysisKind.BlandAltman))
        Assert.AreEqual(27, CInt(SpreadsheetAnalysisKind.Kappa))
        Assert.AreEqual(28, CInt(SpreadsheetAnalysisKind.LinConcordance))
        Assert.AreEqual(29, CInt(SpreadsheetAnalysisKind.SampleSizeLogRank))
        Assert.AreEqual(30, CInt(SpreadsheetAnalysisKind.SampleSizeCox))
        Assert.AreEqual(31, CInt(SpreadsheetAnalysisKind.SampleSizeIcc))
        Assert.AreEqual(32, CInt(SpreadsheetAnalysisKind.SampleSizeBlandAltman))
        Assert.AreEqual(33, CInt(SpreadsheetAnalysisKind.KendallRankCorrelation))
        Assert.AreEqual(34, CInt(SpreadsheetAnalysisKind.TheilSenSimpleRegression))
        Assert.AreEqual(69, CInt(SpreadsheetAnalysisKind.Ancova))
        Assert.AreEqual(70, CInt(SpreadsheetAnalysisKind.ControlCharts))
        Assert.AreEqual(71, CInt(SpreadsheetAnalysisKind.MultivariateControlCharts))
        Assert.AreEqual(72, CInt(SpreadsheetAnalysisKind.PropensityScoreMatching))

        For Each descriptor As IAnalysisDescriptor In AnalysisCatalog.All
            Assert.IsTrue(descriptor.LegacyKind.HasValue)
            Assert.AreSame(descriptor, AnalysisCatalog.GetById(descriptor.Id))
            Assert.AreSame(descriptor, AnalysisCatalog.GetByLegacyKind(descriptor.LegacyKind.Value))
            Dim kind As SpreadsheetAnalysisKind = CType(0, SpreadsheetAnalysisKind)
            Assert.IsTrue(AnalysisCatalog.TryGetLegacyKind(descriptor.Id, kind))
            Assert.AreEqual(descriptor.LegacyKind.Value, kind)
        Next

        Dim found As IAnalysisDescriptor = Nothing
        Assert.IsFalse(AnalysisCatalog.TryGetById(Nothing, found))
        Assert.IsNull(found)
        Assert.IsFalse(AnalysisCatalog.TryGetById("", found))
        Assert.IsFalse(AnalysisCatalog.TryGetById("ANOVA.ONEWAY", found), "IDs are ordinal/case-sensitive")
        Assert.IsFalse(AnalysisCatalog.TryGetById("anova.unknown", found))
        Assert.IsFalse(AnalysisCatalog.TryGetByLegacyKind(CType(999, SpreadsheetAnalysisKind), found))
        Assert.IsNull(found)
        Dim kindOut As SpreadsheetAnalysisKind = SpreadsheetAnalysisKind.OneWayAnova
        Assert.IsFalse(AnalysisCatalog.TryGetLegacyKind("bad.id", kindOut))
        Assert.AreEqual(0, CInt(kindOut))
        Assert.ThrowsException(Of KeyNotFoundException)(Sub() AnalysisCatalog.GetById("bad.id"))
        Assert.ThrowsException(Of KeyNotFoundException)(Sub() AnalysisCatalog.GetByLegacyKind(CType(999, SpreadsheetAnalysisKind)))
    End Sub

    <TestMethod>
    Public Sub Descriptors_HaveSchemaHelpTypesAndOutputMetadata()
        Dim anova As IAnalysisDescriptor = AnalysisCatalog.GetById(AnalysisIds.OneWayAnova)
        Dim kw As IAnalysisDescriptor = AnalysisCatalog.GetById(AnalysisIds.KruskalWallis)

        Assert.AreEqual("One-Way ANOVA", anova.DisplayName)
        Assert.AreEqual("Kruskal-Wallis Test", kw.DisplayName)
        Assert.AreEqual("Parametric", anova.Category)
        Assert.AreEqual("Nonparametric", kw.Category)
        Assert.AreEqual("anova.oneway.options.v1", anova.OptionsSchemaId)
        Assert.AreEqual("nonparametric.kruskal-wallis.options.v1", kw.OptionsSchemaId)
        Assert.AreEqual("grouped-numeric.wide.v1", anova.InputSchemaId)
        Assert.AreEqual(anova.InputSchemaId, kw.InputSchemaId)
        Assert.AreEqual(GetType(OneWayAnovaAnalysisOptions), anova.OptionsType)
        Assert.AreEqual(GetType(KruskalWallisAnalysisOptions), kw.OptionsType)
        Assert.AreEqual(AnalysisOutputKinds.Tables Or AnalysisOutputKinds.Metrics Or AnalysisOutputKinds.TypedDetail, anova.OutputKinds)
        Assert.AreEqual(anova.OutputKinds, kw.OutputKinds)

        For Each d As IAnalysisDescriptor In AnalysisCatalog.All
            If d.Id = AnalysisIds.Ancova OrElse d.Id = AnalysisIds.ControlCharts OrElse
                d.Id = AnalysisIds.MultivariateControlCharts OrElse d.Id = AnalysisIds.PropensityScoreMatching Then
                CollectionAssert.AreEqual({GetType(SpreadsheetRangeData)}, d.InputTypes.ToArray())
                Assert.AreEqual(1, d.ContractVersion)
                Assert.AreEqual(AnalysisAvailability.ImplementedInCommon, d.Availability)
                Assert.AreEqual(AnalysisExecutionCost.Moderate, d.EstimatedCost)
                Assert.AreEqual(0, d.RequiredCapabilities.Count)
                Dim expectedSchema As String
                Dim expectedOptions As Type
                Select Case d.Id
                    Case AnalysisIds.ControlCharts
                        expectedSchema = "spc.worksheet.v1"
                        expectedOptions = GetType(SpcWorksheetOptions)
                    Case AnalysisIds.MultivariateControlCharts
                        expectedSchema = "spc.multivariate-worksheet.v1"
                        expectedOptions = GetType(SpcWorksheetOptions)
                    Case AnalysisIds.PropensityScoreMatching
                        expectedSchema = "psm.cohort.v1"
                        expectedOptions = GetType(PsmAnalysisOptions)
                    Case Else
                        expectedSchema = "ancova.long.v1"
                        expectedOptions = GetType(AncovaOptions)
                End Select
                Assert.AreEqual(expectedSchema, d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(expectedOptions, d.OptionsType)
                Assert.AreEqual(AnalysisOutputKinds.Tables Or AnalysisOutputKinds.ChartDocument Or AnalysisOutputKinds.TypedDetail, d.OutputKinds)
                Continue For
            End If
            Dim multivariate = d.Id = AnalysisIds.Pca OrElse d.Id = AnalysisIds.FactorAnalysis OrElse
                d.Id = AnalysisIds.DiscriminantAnalysis OrElse d.Id = AnalysisIds.Hotelling
            Dim clustering = d.Id = AnalysisIds.KMeans OrElse d.Id = AnalysisIds.HierarchicalClustering
            Dim correspondence = d.Id = AnalysisIds.CorrespondenceAnalysis OrElse d.Id = AnalysisIds.MultipleCorrespondenceAnalysis
            Dim rank = d.Id = AnalysisIds.KendallRankCorrelation OrElse d.Id = AnalysisIds.TheilSenSimpleRegression
            Dim blocked = d.Id = AnalysisIds.RepeatedMeasuresAnova OrElse d.Id = AnalysisIds.Friedman OrElse
                d.Id = AnalysisIds.CochranQ OrElse d.Id = AnalysisIds.SkillingsMack
            Dim categorical = d.Id.StartsWith("contingency.", StringComparison.Ordinal)
            Dim categoricalLogit = d.Id = AnalysisIds.MultinomialLogit OrElse d.Id = AnalysisIds.OrdinalLogit
            Dim survival = d.Id = AnalysisIds.KaplanMeier OrElse d.Id = AnalysisIds.SurvivalLogRank
            Dim competingRisk = d.Id = AnalysisIds.AalenJohansen OrElse d.Id = AnalysisIds.FineGray
            Assert.AreEqual(1, d.ContractVersion)
            Assert.AreEqual(AnalysisAvailability.ImplementedInCommon, d.Availability)
            Assert.AreEqual(If(rank OrElse blocked OrElse categorical OrElse survival OrElse competingRisk OrElse multivariate OrElse correspondence OrElse clustering OrElse d.Id.StartsWith("graphics.", StringComparison.Ordinal) OrElse d.Id = AnalysisIds.CoxPh OrElse d.Id = AnalysisIds.Mmrm OrElse d.Id = AnalysisIds.Lmm OrElse d.Id = AnalysisIds.LinearModel OrElse d.Id = AnalysisIds.PoissonLog OrElse d.Id = AnalysisIds.GaussianIdentity OrElse d.Id = AnalysisIds.NegativeBinomial2 OrElse d.Id = AnalysisIds.BinomialGlm OrElse d.Id = AnalysisIds.GammaGlm OrElse d.Id = AnalysisIds.ZeroInflatedPoisson OrElse d.Id = AnalysisIds.Gee OrElse categoricalLogit OrElse d.Id.StartsWith("sample-size.", StringComparison.Ordinal) OrElse d.Id.StartsWith("agreement.", StringComparison.Ordinal) OrElse d.Id = AnalysisIds.NormalityTests OrElse d.Id = AnalysisIds.UnivariateOutliers OrElse d.Id = AnalysisIds.HomogeneityOfVariance OrElse d.Id = AnalysisIds.Symmetry OrElse d.Id = AnalysisIds.SpearmanRankCorrelation OrElse d.Id = AnalysisIds.WilcoxonSignedRank,
                               AnalysisExecutionCost.Moderate, AnalysisExecutionCost.Low), d.EstimatedCost)
            Assert.AreEqual(0, d.RequiredCapabilities.Count, "00.06 will add host-specific requirements")
            If multivariate Then
                Dim singleMatrix = d.Id <> AnalysisIds.Hotelling
                CollectionAssert.AreEqual({If(singleMatrix, GetType(SpreadsheetRangeData), GetType(SpreadsheetRangeSetData))}, d.InputTypes.ToArray())
                Assert.AreEqual(If(singleMatrix, "multivariate.matrix.v1", "multivariate.matrix-pair.v1"), d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(If(d.Id = AnalysisIds.FactorAnalysis, GetType(FactorInputAnalysisOptions), If(d.Id = AnalysisIds.DiscriminantAnalysis, GetType(DiscriminantInputAnalysisOptions),
                    If(singleMatrix, GetType(PcaAnalysisOptions), GetType(HotellingAnalysisOptions)))), d.OptionsType)
                Dim expected = AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail
                If singleMatrix AndAlso d.Id <> AnalysisIds.DiscriminantAnalysis Then expected = expected Or AnalysisOutputKinds.ChartDocument
                Assert.AreEqual(expected, d.OutputKinds)
            ElseIf clustering Then
                CollectionAssert.AreEqual({GetType(SpreadsheetRangeSetData)}, d.InputTypes.ToArray())
                Assert.AreEqual("multivariate.clustering.v1", d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(ClusteringAnalysisOptions), d.OptionsType)
                Dim expected = AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail
                If d.Id = AnalysisIds.HierarchicalClustering Then expected = expected Or AnalysisOutputKinds.ChartDocument
                Assert.AreEqual(expected, d.OutputKinds)
            ElseIf correspondence Then
                CollectionAssert.AreEqual({GetType(SpreadsheetRangeData)}, d.InputTypes.ToArray())
                Assert.AreEqual(If(d.Id = AnalysisIds.CorrespondenceAnalysis, "multivariate.contingency.v1",
                                   "multivariate.categories.v1"), d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(CorrespondenceAnalysisOptions), d.OptionsType)
                Assert.AreEqual(AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail Or AnalysisOutputKinds.ChartDocument, d.OutputKinds)
            ElseIf survival Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeSetData), GetType(PreparedSurvivalInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("survival.time-status.v1", d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(SurvivalAnalysisOptions), d.OptionsType)
                Assert.AreEqual(AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail Or AnalysisOutputKinds.ChartDocument, d.OutputKinds)
            ElseIf competingRisk Then
                Dim fineGray = d.Id = AnalysisIds.FineGray
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeSetData),
                    If(fineGray, GetType(PreparedFineGrayInput), GetType(PreparedCompetingRiskInput))}, d.InputTypes.ToArray())
                Assert.AreEqual(If(fineGray, "survival.fine-gray.design.v1", "survival.competing-risk.v1"), d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(CompetingRiskWorksheetOptions), d.OptionsType)
                Assert.AreEqual(AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail, d.OutputKinds)
            ElseIf d.Id = AnalysisIds.CoxPh Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeSetData), GetType(PreparedCoxInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("survival.cox-ph.design.v1", d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(CoxAnalysisOptions), d.OptionsType)
                Assert.AreEqual(AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail, d.OutputKinds)
            ElseIf d.Id = AnalysisIds.Mmrm Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeSetData), GetType(PreparedMmrmInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("regression.mmrm.design.v1", d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(MmrmAnalysisOptions), d.OptionsType)
                Assert.AreEqual(AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail, d.OutputKinds)
            ElseIf d.Id = AnalysisIds.Lmm Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeSetData), GetType(PreparedLmmInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("regression.lmm.design.v1", d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(LmmAnalysisOptions), d.OptionsType)
                Assert.AreEqual(AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail, d.OutputKinds)
            ElseIf rank Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetPairedRangeInput), GetType(SpreadsheetPairedNumericInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("paired-numeric.physical-columns.v1", d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Dim expectedOutputs = AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail
                If d.Id = AnalysisIds.TheilSenSimpleRegression Then expectedOutputs = expectedOutputs Or AnalysisOutputKinds.ChartDocument
                Assert.AreEqual(expectedOutputs, d.OutputKinds)
            ElseIf d.Id = AnalysisIds.PairedTTest OrElse d.Id = AnalysisIds.SpearmanRankCorrelation OrElse d.Id = AnalysisIds.WilcoxonSignedRank Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetPairedRangeInput), GetType(SpreadsheetPairedNumericInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("paired-numeric.physical-columns.v1", d.InputSchemaId)
                Assert.AreEqual(If(d.Id = AnalysisIds.PairedTTest, "parametric.paired-t-test.options.v1",
                                   If(d.Id = AnalysisIds.SpearmanRankCorrelation, "nonparametric.spearman-rank-correlation.options.v1",
                                      "nonparametric.wilcoxon-signed-rank.options.v1")), d.OptionsSchemaId)
            ElseIf d.Id = AnalysisIds.LinearModel Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(PreparedLinearModelInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("regression.linear-model.design.v1", d.InputSchemaId)
                Assert.AreEqual("regression.linear-model.options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(LinearModelAnalysisOptions), d.OptionsType)
            ElseIf d.Id = AnalysisIds.Gee Then
                Assert.AreEqual("regression.gee.design.v1", d.InputSchemaId)
                Assert.AreEqual("regression.gee.options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(GeeAnalysisOptions), d.OptionsType)
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(PreparedGeeInput)}, d.InputTypes.ToArray())
            ElseIf categoricalLogit Then
                Assert.AreEqual(d.Id & ".design.v1", d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(If(d.Id = AnalysisIds.OrdinalLogit, GetType(OrdinalLogitOptions), GetType(MultinomialLogitOptions)), d.OptionsType)
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(PreparedCategoricalLogitInput)}, d.InputTypes.ToArray())
            ElseIf d.Id = AnalysisIds.PoissonLog Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(PreparedPoissonLogInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("regression.poisson-log.design.v1", d.InputSchemaId)
                Assert.AreEqual("regression.poisson-log.options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(PoissonLogAnalysisOptions), d.OptionsType)
            ElseIf d.Id = AnalysisIds.GaussianIdentity Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(PreparedGaussianIdentityInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("regression.gaussian-identity.design.v1", d.InputSchemaId)
                Assert.AreEqual("regression.gaussian-identity.options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(GaussianIdentityAnalysisOptions), d.OptionsType)
            ElseIf d.Id = AnalysisIds.NegativeBinomial2 Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(PreparedNegativeBinomial2Input)}, d.InputTypes.ToArray())
                Assert.AreEqual("regression.negative-binomial-2.design.v1", d.InputSchemaId)
                Assert.AreEqual("regression.negative-binomial-2.options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(NegativeBinomial2AnalysisOptions), d.OptionsType)
            ElseIf d.Id = AnalysisIds.BinomialGlm Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(PreparedBinomialGlmInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("regression.binomial-glm.design.v1", d.InputSchemaId)
                Assert.AreEqual("regression.binomial-glm.options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(BinomialGlmAnalysisOptions), d.OptionsType)
            ElseIf d.Id = AnalysisIds.GammaGlm Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(PreparedGammaGlmInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("regression.gamma-glm.design.v1", d.InputSchemaId)
                Assert.AreEqual("regression.gamma-glm.options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(GammaGlmAnalysisOptions), d.OptionsType)
            ElseIf d.Id = AnalysisIds.ZeroInflatedPoisson Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(PreparedZeroInflatedPoissonInput)}, d.InputTypes.ToArray())
                Assert.AreEqual("regression.zero-inflated-poisson.design.v1", d.InputSchemaId)
                Assert.AreEqual("regression.zero-inflated-poisson.options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(ZeroInflatedPoissonAnalysisOptions), d.OptionsType)
            ElseIf blocked Then
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), GetType(BlockedSubjectPreparation)}, d.InputTypes.ToArray())
                Assert.AreEqual("blocked-subject.wide.v1", d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
            ElseIf d.Id.StartsWith("sample-size.", StringComparison.Ordinal) Then
                CollectionAssert.AreEqual(New Type() {GetType(SampleSizeAnalysisInput), GetType(SampleSizeScalarRequest)}, d.InputTypes.ToArray())
                Assert.AreEqual("sample-size.scalar.v1", d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
                Assert.AreEqual(GetType(SampleSizeAnalysisOptions), d.OptionsType)
            ElseIf d.Id.StartsWith("agreement.", StringComparison.Ordinal) Then
                Dim expected = If(d.Id = AnalysisIds.Icc, GetType(PreparedAgreementIcc), GetType(PreparedAgreementPairs))
                CollectionAssert.AreEqual(New Type() {GetType(SpreadsheetRangeData), expected}, d.InputTypes.ToArray())
                Dim schemas As New Dictionary(Of String, String)(StringComparer.Ordinal) From {
                    {AnalysisIds.PassingBablok, "agreement.ordered-pairs.v1"}, {AnalysisIds.Icc, "agreement.subject-rater.v1"},
                    {AnalysisIds.Deming, "agreement.deming-pairs.v1"}, {AnalysisIds.BlandAltman, "agreement.bland-altman-pairs.v1"},
                    {AnalysisIds.Kappa, "agreement.kappa-ratings.v1"}, {AnalysisIds.LinConcordance, "agreement.lin-concordance-pairs.v1"}}
                Assert.AreEqual(schemas(d.Id), d.InputSchemaId)
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
            ElseIf categorical Then
                Dim expected As Type() = {GetType(SpreadsheetRangeData), GetType(PreparedContingencyInput)}
                If d.Id = AnalysisIds.Proportions Then expected = {GetType(ProportionsRequest), GetType(PreparedProportionsInput)}
                If d.Id = AnalysisIds.MantelHaenszel Then expected = {GetType(SpreadsheetRangeData), GetType(MantelHaenszelInput)}
                CollectionAssert.AreEqual(expected, d.InputTypes.ToArray())
                Assert.AreEqual(d.Id & ".options.v1", d.OptionsSchemaId)
            Else
                Assert.IsTrue(d.InputTypes.Contains(GetType(SpreadsheetRangeData)))
                Assert.IsTrue(d.InputTypes.Contains(GetType(GroupedNumericData)))
            End If
            Assert.AreEqual(If(multivariate OrElse correspondence OrElse clustering, 1, 2), d.InputTypes.Count)
            Assert.IsTrue(d.HelpUrl.StartsWith("https://", StringComparison.Ordinal))
            Assert.IsTrue(d.HelpUrl.EndsWith("/", StringComparison.Ordinal))
            Assert.IsFalse(String.IsNullOrWhiteSpace(d.Description))
        Next
        StringAssert.Contains(anova.HelpUrl, "/methods/one-way-anova/")
        StringAssert.Contains(kw.HelpUrl, "/methods/kruskal-wallis-test/")
    End Sub

    <TestMethod>
    Public Sub DescriptorDefaults_ReturnIndependentObjects_WithLegacyDefaults()
        Dim a As IAnalysisDescriptor = AnalysisCatalog.GetById(AnalysisIds.OneWayAnova)
        Dim first As OneWayAnovaAnalysisOptions = DirectCast(a.CreateDefaultOptions(), OneWayAnovaAnalysisOptions)
        Dim second As OneWayAnovaAnalysisOptions = DirectCast(a.CreateDefaultOptions(), OneWayAnovaAnalysisOptions)
        Assert.AreNotSame(first, second)
        Assert.AreEqual(0.05, first.Alpha, 0.0)
        Assert.IsFalse(first.IncludeWelch)
        Assert.IsFalse(first.IncludeFisherLsd)
        Assert.IsFalse(first.IncludeBonferroni)
        Assert.IsFalse(first.IncludeTukeyKramer)
        Assert.IsFalse(first.IncludeGamesHowell)
        first.IncludeWelch = True
        first.Alpha = 0.01
        Assert.IsFalse(second.IncludeWelch)
        Assert.AreEqual(0.05, second.Alpha, 0.0)

        Dim k As IAnalysisDescriptor = AnalysisCatalog.GetById(AnalysisIds.KruskalWallis)
        Dim firstK As KruskalWallisAnalysisOptions = DirectCast(k.CreateDefaultOptions(), KruskalWallisAnalysisOptions)
        Dim secondK As KruskalWallisAnalysisOptions = DirectCast(k.CreateDefaultOptions(), KruskalWallisAnalysisOptions)
        Assert.AreNotSame(firstK, secondK)
        Assert.AreEqual(0.05, firstK.Alpha, 0.0)
        Assert.IsTrue(firstK.IncludeDunnComparisons)
        firstK.IncludeDunnComparisons = False
        Assert.IsTrue(secondK.IncludeDunnComparisons)
    End Sub

    <TestMethod>
    Public Sub FrozenResultFixtures_UseSameStableIdsAndEnumsAsCatalog()
        For Each name As String In New String() {
            "anova-base", "anova-welch-tukey", "anova-all-posthoc", "kw-base", "kw-dunn"
        }
            Dim path As String = System.IO.Path.Combine(AppContext.BaseDirectory, "TestData", "Stage304", name & ".json")
            Assert.IsTrue(File.Exists(path), name)
            Using doc As JsonDocument = JsonDocument.Parse(File.ReadAllText(path))
                Dim id As String = doc.RootElement.GetProperty("analysisIdProposed").GetString()
                Dim legacy As Integer = doc.RootElement.GetProperty("legacyEnumValue").GetInt32()
                Dim descriptor As IAnalysisDescriptor = AnalysisCatalog.GetById(id)
                Assert.IsTrue(descriptor.LegacyKind.HasValue, name)
                Assert.AreEqual(legacy, CInt(descriptor.LegacyKind.Value), name)
            End Using
        Next
    End Sub

    <TestMethod>
    Public Sub Catalog_CollectionsAreReadOnly()
        Assert.ThrowsException(Of NotSupportedException)(
            Sub() DirectCast(AnalysisCatalog.All, IList(Of IAnalysisDescriptor)).Clear())
        Dim descriptor As IAnalysisDescriptor = AnalysisCatalog.All(0)
        Assert.ThrowsException(Of NotSupportedException)(
            Sub() DirectCast(descriptor.InputTypes, IList(Of Type)).Clear())
        Assert.ThrowsException(Of NotSupportedException)(
            Sub() DirectCast(descriptor.RequiredCapabilities, IList(Of String)).Add("write.newWorkbook"))
    End Sub

    <TestMethod>
    Public Sub Catalog_RejectsDuplicateIdsAndLegacyEnums()
        Dim one As IAnalysisDescriptor = MakeDescriptor("test.one", SpreadsheetAnalysisKind.OneWayAnova)
        Dim duplicateId As IAnalysisDescriptor = MakeDescriptor("test.one", SpreadsheetAnalysisKind.KruskalWallis)
        Dim duplicateKind As IAnalysisDescriptor = MakeDescriptor("test.two", SpreadsheetAnalysisKind.OneWayAnova)
        Assert.ThrowsException(Of ArgumentException)(
            Sub() AnalysisCatalog.ValidateDescriptors(New IAnalysisDescriptor() {one, duplicateId}))
        Assert.ThrowsException(Of ArgumentException)(
            Sub() AnalysisCatalog.ValidateDescriptors(New IAnalysisDescriptor() {one, duplicateKind}))
        Assert.ThrowsException(Of ArgumentException)(
            Sub() AnalysisCatalog.ValidateDescriptors(New IAnalysisDescriptor() {Nothing}))
        Assert.ThrowsException(Of ArgumentNullException)(
            Sub() AnalysisCatalog.ValidateDescriptors(Nothing))
    End Sub

    <TestMethod>
    Public Sub Descriptor_RejectsInvalidIdAndInvalidOptionsFactoryResult()
        Assert.ThrowsException(Of ArgumentException)(
            Sub() MakeDescriptor("Upper.Case", SpreadsheetAnalysisKind.OneWayAnova))
        Assert.ThrowsException(Of ArgumentException)(
            Sub() MakeDescriptor("bad id", SpreadsheetAnalysisKind.OneWayAnova))
        Dim invalid As IAnalysisDescriptor = New AnalysisDescriptor(
            "test.factory", "Test", "Tests", "Test factory", "https://example.org/help/", 1,
            "test.input.v1", "test.options.v1",
            New Type() {GetType(GroupedNumericData)},
            GetType(OneWayAnovaAnalysisOptions),
            Function() CType(New KruskalWallisAnalysisOptions(), SpreadsheetAnalysisOptions),
            AnalysisOutputKinds.Tables, AnalysisAvailability.Planned,
            AnalysisExecutionCost.Low, Array.Empty(Of String)(), Nothing)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() invalid.CreateDefaultOptions())
    End Sub

    Private Shared Function MakeDescriptor(id As String, kind As SpreadsheetAnalysisKind) As IAnalysisDescriptor
        Return New AnalysisDescriptor(
            id, "Test", "Tests", "Testing catalogue", "https://example.org/help/", 1,
            "test.input.v1", "test.options.v1",
            New Type() {GetType(GroupedNumericData)},
            GetType(OneWayAnovaAnalysisOptions),
            Function() CType(New OneWayAnovaAnalysisOptions(), SpreadsheetAnalysisOptions),
            AnalysisOutputKinds.Tables, AnalysisAvailability.Planned,
            AnalysisExecutionCost.Low, Array.Empty(Of String)(), kind)
    End Function
End Class
