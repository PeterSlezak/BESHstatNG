Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.Json.Nodes
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class GroupedAnalysisSourceSuccessorTests
    Private Const AnovaHistoricalPin As String = "c064aa54540f643df972aed60c84c2ab1bcc5a31b8212831445336f3f4919bd5"
    Private Const AnovaCorrectedPin As String = "b1be2b3648efedff2b99d1508277cd12c074120c5859405c74a263dc8ac9a40e"
    Private Const AnovaDnSuccessorPin As String = "8204f0205767d6be4679a24d42fa32f1121b4f70c3419d0dc656009633fcf21b"
    <TestMethod>
    Public Sub AncovaEnumOnlyAppendsToTheIntegratedEntryContract()
        Dim contractPath = Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), GroupedAnalysisSourceLineage.ContractsPath)
        Dim candidate = GroupedAnalysisSourceSuccessor.ResolveAncovaContracts(Predecessor())
        CollectionAssert.AreEqual(File.ReadAllBytes(contractPath), GroupedAnalysisSourceSuccessor.ApplyKruskalPostHocOptions(GroupedAnalysisSourceSuccessor.AppendPhase09Enums(candidate)))
        Dim text = Encoding.UTF8.GetString(candidate)
        Dim insertion = text.IndexOf(GroupedAnalysisSourceSuccessor.AncovaMember, StringComparison.Ordinal)
        Assert.IsTrue(insertion >= 0)
        Assert.AreEqual(insertion, text.LastIndexOf(GroupedAnalysisSourceSuccessor.AncovaMember, StringComparison.Ordinal))
        Dim entry = Encoding.UTF8.GetBytes(text.Remove(insertion, GroupedAnalysisSourceSuccessor.AncovaMember.Length))
        CollectionAssert.AreEqual(candidate, GroupedAnalysisSourceSuccessor.AppendAncovaEnum(entry))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendAncovaEnum(candidate))
    End Sub
    Private Shared Function Predecessor() As Byte()
        Return GroupedAnalysisSourceLineage.ValidateRegistry(GroupedAnalysisSourceLineage.ReadManifest(), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot)(GroupedAnalysisSourceLineage.ContractsPath)
    End Function
    <TestMethod>
    Public Sub ExactDescriptiveEnumSuccessorRetainsEveryPredecessorStageAndOldContractByte()
        Dim old = Predecessor()
        Dim current = GroupedAnalysisSourceSuccessor.ValidateRegistry(GroupedAnalysisSourceSuccessor.ReadManifest(), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot, old)
        Dim normality = GroupedAnalysisSourceSuccessor.AppendNormalityEnum(MannWhitneySourceSuccessor.Resolve(
            GroupedAnalysisSourceLineage.ContractsPath, UnpairedAnalysisSourceSuccessor.Resolve(GroupedAnalysisSourceLineage.ContractsPath, current)))
        Dim outliers = GroupedAnalysisSourceSuccessor.AppendOutlierEnum(normality)
        Dim successor = GroupedAnalysisSourceSuccessor.AppendVarianceSymmetryEnums(outliers)
        Dim paired = GroupedAnalysisSourceSuccessor.AppendPairedTTestEnum(successor)
        Dim spearman = GroupedAnalysisSourceSuccessor.AppendSpearmanEnum(paired)
        Dim blocked = GroupedAnalysisSourceSuccessor.AppendBlockedEnums(GroupedAnalysisSourceSuccessor.AppendWilcoxonEnum(spearman))
        Dim categorical = GroupedAnalysisSourceSuccessor.AppendCategoricalEnums(blocked)
        Dim agreement = GroupedAnalysisSourceSuccessor.AppendAgreementEnums(categorical)
        Dim sizing = GroupedAnalysisSourceSuccessor.AppendSampleSizeEnums(agreement)
        Dim methodComparison = GroupedAnalysisSourceSuccessor.AppendDemingBlandAltmanEnums(sizing)
        Dim concordance = GroupedAnalysisSourceSuccessor.AppendKappaLinEnums(methodComparison)
        Dim advancedSizing = GroupedAnalysisSourceSuccessor.AppendAdvancedSizingEnums(concordance)
        Dim pairedRank = GroupedAnalysisSourceSuccessor.AppendPairedRankEnums(advancedSizing)
        Dim omnibus = GroupedAnalysisSourceSuccessor.AppendBlockedOmnibusEnums(pairedRank)
        Dim linearModel = GroupedAnalysisSourceSuccessor.AppendLinearModelEnum(omnibus)
        Dim poissonLog = GroupedAnalysisSourceSuccessor.AppendPoissonLogEnum(linearModel)
        Dim gee = GroupedAnalysisSourceSuccessor.AppendGeeEnum(poissonLog)
        Dim logit = GroupedAnalysisSourceSuccessor.AppendCategoricalLogitEnums(gee)
        Dim gaussian = GroupedAnalysisSourceSuccessor.AppendGaussianIdentityEnum(logit)
        Dim nb2 = GroupedAnalysisSourceSuccessor.AppendNegativeBinomial2Enum(gaussian)
        Dim binomial = GroupedAnalysisSourceSuccessor.AppendBinomialGlmEnum(nb2)
        Dim gamma = GroupedAnalysisSourceSuccessor.AppendGammaGlmEnum(binomial)
        Dim zip = GroupedAnalysisSourceSuccessor.AppendZipEnum(gamma)
        Dim survival = GroupedAnalysisSourceSuccessor.AppendSurvivalEnums(zip)
        Dim cox = GroupedAnalysisSourceSuccessor.AppendCoxEnum(survival)
        Dim mmrm = GroupedAnalysisSourceSuccessor.AppendMmrmEnum(cox)
        Dim lmm = GroupedAnalysisSourceSuccessor.AppendLmmEnum(mmrm)
        Dim competingRisk = GroupedAnalysisSourceSuccessor.AppendCompetingRiskEnums(lmm)
        Dim distribution = GroupedAnalysisSourceSuccessor.AppendDistributionEnums(competingRisk)
        Dim distributionCurves = GroupedAnalysisSourceSuccessor.AppendDistributionCurveEnums(distribution)
        Dim multivariate = GroupedAnalysisSourceSuccessor.AppendMultivariateEnums(distributionCurves)
        Dim correspondence = GroupedAnalysisSourceSuccessor.AppendCorrespondenceEnums(multivariate)
        Dim clustering = GroupedAnalysisSourceSuccessor.AppendClusteringEnums(correspondence)
        Dim factor = GroupedAnalysisSourceSuccessor.AppendFactorEnum(clustering)
        Dim discriminant = GroupedAnalysisSourceSuccessor.AppendDiscriminantEnum(factor)
        Dim ancova = GroupedAnalysisSourceSuccessor.AppendAncovaEnum(discriminant)
        CollectionAssert.AreEqual(ancova, GroupedAnalysisSourceSuccessor.ResolveAncovaContracts(old))
        Dim phase09 = GroupedAnalysisSourceSuccessor.AppendPhase09Enums(ancova)
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendPhase09Enums(phase09))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.ApplyKruskalPostHocOptions(ancova))
        Dim kruskalOptions = GroupedAnalysisSourceSuccessor.ApplyKruskalPostHocOptions(phase09)
        CollectionAssert.AreEqual(File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(),
            GroupedAnalysisSourceLineage.ContractsPath)), kruskalOptions)
        CollectionAssert.AreEqual(kruskalOptions, GroupedAnalysisSourceSuccessor.Resolve(GroupedAnalysisSourceLineage.ContractsPath, old))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceSuccessor.ApplyKruskalPostHocOptions(phase09.Concat(New Byte() {10}).ToArray()))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceSuccessor.ApplyKruskalPostHocOptions(kruskalOptions))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceSuccessor.AppendFactorEnum(clustering.Concat(New Byte() {10}).ToArray()))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceSuccessor.AppendDiscriminantEnum(factor.Concat(New Byte() {10}).ToArray()))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceSuccessor.AppendAncovaEnum(discriminant.Concat(New Byte() {10}).ToArray()))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendFactorEnum(correspondence))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendFactorEnum(discriminant))
        Const factorAndDiscriminantMembers As String = "        FactorAnalysis = 67" & vbLf & "        DiscriminantAnalysis = 68" & vbLf
        Dim factorAndDiscriminantText = Encoding.UTF8.GetString(discriminant)
        Dim factorAndDiscriminantInsertion = factorAndDiscriminantText.IndexOf(factorAndDiscriminantMembers, StringComparison.Ordinal)
        Assert.IsTrue(factorAndDiscriminantInsertion >= 0)
        Assert.AreEqual(factorAndDiscriminantInsertion, factorAndDiscriminantText.LastIndexOf(factorAndDiscriminantMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(clustering, Encoding.UTF8.GetBytes(
            factorAndDiscriminantText.Remove(factorAndDiscriminantInsertion, factorAndDiscriminantMembers.Length)))
        Const clusteringMembers As String = "        KMeans = 65" & vbLf & "        HierarchicalClustering = 66" & vbLf
        Dim clusteringText = Encoding.UTF8.GetString(clustering)
        Dim clusteringInsertion = clusteringText.IndexOf(clusteringMembers, StringComparison.Ordinal)
        Assert.IsTrue(clusteringInsertion >= 0)
        Assert.AreEqual(clusteringInsertion, clusteringText.LastIndexOf(clusteringMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(correspondence,
            Encoding.UTF8.GetBytes(clusteringText.Remove(clusteringInsertion, clusteringMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendClusteringEnums(multivariate))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendClusteringEnums(clustering))
        Const correspondenceMembers As String = "        CorrespondenceAnalysis = 63" & vbLf &
            "        MultipleCorrespondenceAnalysis = 64" & vbLf
        Dim correspondenceText = Encoding.UTF8.GetString(correspondence)
        Dim correspondenceInsertion = correspondenceText.IndexOf(correspondenceMembers, StringComparison.Ordinal)
        Assert.IsTrue(correspondenceInsertion >= 0)
        Assert.AreEqual(correspondenceInsertion, correspondenceText.LastIndexOf(correspondenceMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(multivariate,
            Encoding.UTF8.GetBytes(correspondenceText.Remove(correspondenceInsertion, correspondenceMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendCorrespondenceEnums(distributionCurves))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendCorrespondenceEnums(correspondence))
        Const multivariateMembers = "        Pca = 61" & vbLf & "        Hotelling = 62" & vbLf
        Dim multivariateText = Encoding.UTF8.GetString(multivariate)
        Dim multivariateInsertion = multivariateText.IndexOf(multivariateMembers, StringComparison.Ordinal)
        Assert.IsTrue(multivariateInsertion >= 0)
        Assert.AreEqual(multivariateInsertion, multivariateText.LastIndexOf(multivariateMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(distributionCurves, Encoding.UTF8.GetBytes(multivariateText.Remove(multivariateInsertion, multivariateMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendMultivariateEnums(distribution))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendMultivariateEnums(multivariate))
        Const curveMembers As String = "        CumulativeDistributionPlot = 58" & vbLf &
            "        RocCurve = 59" & vbLf & "        NormalPlot = 60" & vbLf
        Dim curveText = Encoding.UTF8.GetString(distributionCurves)
        Dim curveInsertion = curveText.IndexOf(curveMembers, StringComparison.Ordinal)
        Assert.IsTrue(curveInsertion >= 0)
        Assert.AreEqual(curveInsertion, curveText.LastIndexOf(curveMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(distribution, Encoding.UTF8.GetBytes(curveText.Remove(curveInsertion, curveMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendDistributionCurveEnums(competingRisk))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendDistributionCurveEnums(distributionCurves))
        Const distributionMembers As String = "        Histogram = 54" & vbLf & "        CategoricalHistogram = 55" & vbLf &
            "        BoxAndWhiskers = 56" & vbLf & "        ViolinPlot = 57" & vbLf
        Dim distributionText = Encoding.UTF8.GetString(distribution)
        Dim distributionInsertion = distributionText.IndexOf(distributionMembers, StringComparison.Ordinal)
        Assert.IsTrue(distributionInsertion >= 0)
        Assert.AreEqual(distributionInsertion, distributionText.LastIndexOf(distributionMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(competingRisk, Encoding.UTF8.GetBytes(distributionText.Remove(distributionInsertion, distributionMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendDistributionEnums(lmm))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendDistributionEnums(distribution))
        Const competingRiskMembers As String = "        AalenJohansen = 52" & vbLf & "        FineGray = 53" & vbLf
        Dim competingRiskText = Encoding.UTF8.GetString(competingRisk)
        Dim competingRiskInsertion = competingRiskText.IndexOf(competingRiskMembers, StringComparison.Ordinal)
        Assert.IsTrue(competingRiskInsertion >= 0)
        Assert.AreEqual(competingRiskInsertion, competingRiskText.LastIndexOf(competingRiskMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(lmm, Encoding.UTF8.GetBytes(competingRiskText.Remove(competingRiskInsertion, competingRiskMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendCompetingRiskEnums(mmrm))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendCompetingRiskEnums(competingRisk))
        Const lmmMember As String = "        Lmm = 51" & vbLf
        Dim lmmText = Encoding.UTF8.GetString(lmm)
        Dim lmmInsertion = lmmText.IndexOf(lmmMember, StringComparison.Ordinal)
        Assert.IsTrue(lmmInsertion >= 0)
        Assert.AreEqual(lmmInsertion, lmmText.LastIndexOf(lmmMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(mmrm, Encoding.UTF8.GetBytes(lmmText.Remove(lmmInsertion, lmmMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendLmmEnum(cox))
        Const mmrmMember As String = "        Mmrm = 50" & vbLf
        Dim mmrmText = Encoding.UTF8.GetString(mmrm)
        Dim mmrmInsertion = mmrmText.IndexOf(mmrmMember, StringComparison.Ordinal)
        Assert.IsTrue(mmrmInsertion >= 0)
        Assert.AreEqual(mmrmInsertion, mmrmText.LastIndexOf(mmrmMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(cox, Encoding.UTF8.GetBytes(mmrmText.Remove(mmrmInsertion, mmrmMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendMmrmEnum(survival))
        Const coxMember As String = "        CoxPh = 49" & vbLf
        Dim coxText = Encoding.UTF8.GetString(cox)
        Dim coxInsertion = coxText.IndexOf(coxMember, StringComparison.Ordinal)
        Assert.IsTrue(coxInsertion >= 0)
        Assert.AreEqual(coxInsertion, coxText.LastIndexOf(coxMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(survival, Encoding.UTF8.GetBytes(coxText.Remove(coxInsertion, coxMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendCoxEnum(zip))
        Const survivalMembers As String = "        KaplanMeier = 47" & vbLf & "        SurvivalLogRank = 48" & vbLf
        Dim survivalText = Encoding.UTF8.GetString(survival)
        Dim survivalInsertion = survivalText.IndexOf(survivalMembers, StringComparison.Ordinal)
        Assert.IsTrue(survivalInsertion >= 0)
        Assert.AreEqual(survivalInsertion, survivalText.LastIndexOf(survivalMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(zip, Encoding.UTF8.GetBytes(survivalText.Remove(survivalInsertion, survivalMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendSurvivalEnums(gamma))
        Const zipMember As String = "        ZeroInflatedPoisson = 46" & vbLf
        Dim zipText = Encoding.UTF8.GetString(zip)
        Dim zipInsertion = zipText.IndexOf(zipMember, StringComparison.Ordinal)
        Assert.IsTrue(zipInsertion >= 0)
        Assert.AreEqual(zipInsertion, zipText.LastIndexOf(zipMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(gamma, Encoding.UTF8.GetBytes(zipText.Remove(zipInsertion, zipMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendZipEnum(binomial))
        Const gammaMember As String = "        GammaGlm = 45" & vbLf
        Dim gammaText = Encoding.UTF8.GetString(gamma)
        Dim gammaInsertion = gammaText.IndexOf(gammaMember, StringComparison.Ordinal)
        Assert.IsTrue(gammaInsertion >= 0)
        Assert.AreEqual(gammaInsertion, gammaText.LastIndexOf(gammaMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(binomial, Encoding.UTF8.GetBytes(gammaText.Remove(gammaInsertion, gammaMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendGammaGlmEnum(nb2))
        Const binomialMember As String = "        BinomialGlm = 44" & vbLf
        Dim binomialText = Encoding.UTF8.GetString(binomial)
        Dim binomialInsertion = binomialText.IndexOf(binomialMember, StringComparison.Ordinal)
        Assert.IsTrue(binomialInsertion >= 0)
        Assert.AreEqual(binomialInsertion, binomialText.LastIndexOf(binomialMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(nb2, Encoding.UTF8.GetBytes(binomialText.Remove(binomialInsertion, binomialMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendBinomialGlmEnum(gaussian))
        Const nb2Member As String = "        NegativeBinomial2 = 43" & vbLf
        Dim nb2Text = Encoding.UTF8.GetString(nb2)
        Dim nb2Insertion = nb2Text.IndexOf(nb2Member, StringComparison.Ordinal)
        Assert.IsTrue(nb2Insertion >= 0)
        Assert.AreEqual(nb2Insertion, nb2Text.LastIndexOf(nb2Member, StringComparison.Ordinal))
        CollectionAssert.AreEqual(gaussian, Encoding.UTF8.GetBytes(nb2Text.Remove(nb2Insertion, nb2Member.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendNegativeBinomial2Enum(logit))
        Const gaussianMember As String = "        GaussianIdentity = 42" & vbLf
        Dim gaussianText = Encoding.UTF8.GetString(gaussian)
        Dim gaussianInsertion = gaussianText.IndexOf(gaussianMember, StringComparison.Ordinal)
        Assert.IsTrue(gaussianInsertion >= 0)
        Assert.AreEqual(gaussianInsertion, gaussianText.LastIndexOf(gaussianMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(logit, Encoding.UTF8.GetBytes(gaussianText.Remove(gaussianInsertion, gaussianMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendGaussianIdentityEnum(gee))
        Const logitMembers As String = "        MultinomialLogit = 40" & vbLf & "        OrdinalLogit = 41" & vbLf
        Dim logitText = Encoding.UTF8.GetString(logit)
        Dim insertion = logitText.IndexOf(logitMembers, StringComparison.Ordinal)
        Assert.IsTrue(insertion >= 0)
        Assert.AreEqual(insertion, logitText.LastIndexOf(logitMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(gee, Encoding.UTF8.GetBytes(logitText.Remove(insertion, logitMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendCategoricalLogitEnums(poissonLog))
        Const geeMember As String = "        Gee = 39" & vbLf
        Dim geeText = Encoding.UTF8.GetString(gee)
        Dim geeInsertion = geeText.IndexOf(geeMember, StringComparison.Ordinal)
        Assert.IsTrue(geeInsertion >= 0)
        Assert.AreEqual(geeInsertion, geeText.LastIndexOf(geeMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(poissonLog, Encoding.UTF8.GetBytes(geeText.Remove(geeInsertion, geeMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendGeeEnum(linearModel))
        Const poissonMember As String = "        PoissonLog = 38" & vbLf
        Dim poissonText = Encoding.UTF8.GetString(poissonLog)
        Dim poissonInsertion = poissonText.IndexOf(poissonMember, StringComparison.Ordinal)
        Assert.IsTrue(poissonInsertion >= 0)
        Assert.AreEqual(poissonInsertion, poissonText.LastIndexOf(poissonMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(linearModel, Encoding.UTF8.GetBytes(poissonText.Remove(poissonInsertion, poissonMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendPoissonLogEnum(omnibus))
        Const linearModelMember As String = "        LinearModel = 37" & vbLf
        Dim linearModelText = Encoding.UTF8.GetString(linearModel)
        Dim linearModelInsertion = linearModelText.IndexOf(linearModelMember, StringComparison.Ordinal)
        Assert.IsTrue(linearModelInsertion >= 0)
        Assert.AreEqual(linearModelInsertion, linearModelText.LastIndexOf(linearModelMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(omnibus, Encoding.UTF8.GetBytes(linearModelText.Remove(linearModelInsertion, linearModelMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendLinearModelEnum(pairedRank))
        Dim omnibusText = Encoding.UTF8.GetString(omnibus)
        Const omnibusMembers As String = "        CochranQ = 35" & vbLf & "        SkillingsMack = 36" & vbLf
        Dim omnibusInsertion = omnibusText.IndexOf(omnibusMembers, StringComparison.Ordinal)
        Assert.IsTrue(omnibusInsertion >= 0)
        CollectionAssert.AreEqual(pairedRank, Encoding.UTF8.GetBytes(omnibusText.Remove(omnibusInsertion, omnibusMembers.Length)))
        Const pairedRankMembers As String = "        KendallRankCorrelation = 33" & vbLf & "        TheilSenSimpleRegression = 34" & vbLf
        Dim pairedRankText = Encoding.UTF8.GetString(pairedRank)
        Dim pairedRankInsertion = pairedRankText.IndexOf(pairedRankMembers, StringComparison.Ordinal)
        Assert.IsTrue(pairedRankInsertion >= 0)
        Assert.AreEqual(pairedRankInsertion, pairedRankText.LastIndexOf(pairedRankMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(advancedSizing, Encoding.UTF8.GetBytes(pairedRankText.Remove(pairedRankInsertion, pairedRankMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendPairedRankEnums(concordance))
        Const advancedMembers As String = "        SampleSizeLogRank = 29" & vbLf & "        SampleSizeCox = 30" & vbLf &
            "        SampleSizeIcc = 31" & vbLf & "        SampleSizeBlandAltman = 32" & vbLf
        Dim advancedText = Encoding.UTF8.GetString(advancedSizing)
        Dim advancedInsertion = advancedText.IndexOf(advancedMembers, StringComparison.Ordinal)
        Assert.IsTrue(advancedInsertion >= 0)
        Assert.AreEqual(advancedInsertion, advancedText.LastIndexOf(advancedMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(concordance, Encoding.UTF8.GetBytes(advancedText.Remove(advancedInsertion, advancedMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendAdvancedSizingEnums(methodComparison))
        Const concordanceMembers As String = "        Kappa = 27" & vbLf & "        LinConcordance = 28" & vbLf
        Dim concordanceText = Encoding.UTF8.GetString(concordance)
        Dim concordanceInsertion = concordanceText.IndexOf(concordanceMembers, StringComparison.Ordinal)
        Assert.IsTrue(concordanceInsertion >= 0)
        Assert.AreEqual(concordanceInsertion, concordanceText.LastIndexOf(concordanceMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(methodComparison, Encoding.UTF8.GetBytes(concordanceText.Remove(concordanceInsertion, concordanceMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendKappaLinEnums(sizing))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendKappaLinEnums(methodComparison.Concat(New Byte() {10}).ToArray()))
        Const methodComparisonMembers As String = "        Deming = 25" & vbLf & "        BlandAltman = 26" & vbLf
        Dim methodComparisonText = Encoding.UTF8.GetString(methodComparison)
        Dim methodComparisonInsertion = methodComparisonText.IndexOf(methodComparisonMembers, StringComparison.Ordinal)
        Assert.IsTrue(methodComparisonInsertion >= 0)
        Assert.AreEqual(methodComparisonInsertion, methodComparisonText.LastIndexOf(methodComparisonMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(sizing, Encoding.UTF8.GetBytes(methodComparisonText.Remove(methodComparisonInsertion, methodComparisonMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendDemingBlandAltmanEnums(agreement))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendDemingBlandAltmanEnums(sizing.Concat(New Byte() {10}).ToArray()))
        Const sizingMembers As String = "        SampleSizePairedTTest = 21" & vbLf & "        SampleSizeUnpairedTTest = 22" & vbLf &
            "        SampleSizeSingleProportion = 23" & vbLf & "        SampleSizeIndependentProportions = 24" & vbLf
        Dim sizingText = Encoding.UTF8.GetString(sizing)
        Dim sizingInsertion = sizingText.IndexOf(sizingMembers, StringComparison.Ordinal)
        Assert.IsTrue(sizingInsertion >= 0)
        Assert.AreEqual(sizingInsertion, sizingText.LastIndexOf(sizingMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(agreement, Encoding.UTF8.GetBytes(sizingText.Remove(sizingInsertion, sizingMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendSampleSizeEnums(categorical))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendSampleSizeEnums(agreement.Concat(New Byte() {10}).ToArray()))
        Const agreementMembers As String = "        PassingBablok = 19" & vbLf & "        Icc = 20" & vbLf
        Dim agreementText = Encoding.UTF8.GetString(agreement)
        Dim agreementInsertion = agreementText.IndexOf(agreementMembers, StringComparison.Ordinal)
        Assert.IsTrue(agreementInsertion >= 0)
        Assert.AreEqual(agreementInsertion, agreementText.LastIndexOf(agreementMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(categorical, Encoding.UTF8.GetBytes(agreementText.Remove(agreementInsertion, agreementMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendAgreementEnums(blocked))
        Const categoricalMembers As String = "        TwoByTwoTable = 15" & vbLf & "        Proportions = 16" & vbLf &
            "        RxCTable = 17" & vbLf & "        MantelHaenszel = 18" & vbLf
        Dim categoricalText = Encoding.UTF8.GetString(categorical)
        Dim categoricalInsertion = categoricalText.IndexOf(categoricalMembers, StringComparison.Ordinal)
        Assert.IsTrue(categoricalInsertion >= 0)
        Assert.AreEqual(categoricalInsertion, categoricalText.LastIndexOf(categoricalMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(blocked, Encoding.UTF8.GetBytes(categoricalText.Remove(categoricalInsertion, categoricalMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendCategoricalEnums(spearman))
        Const spearmanMember As String = "        SpearmanRankCorrelation = 11" & vbLf
        Dim spearmanText = Encoding.UTF8.GetString(spearman)
        Dim spearmanInsertion = spearmanText.IndexOf(spearmanMember, StringComparison.Ordinal)
        Assert.IsTrue(spearmanInsertion >= 0)
        Assert.AreEqual(spearmanInsertion, spearmanText.LastIndexOf(spearmanMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(paired, Encoding.UTF8.GetBytes(spearmanText.Remove(spearmanInsertion, spearmanMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendSpearmanEnum(successor))
        Const pairedMember As String = "        PairedTTest = 10" & vbLf
        Dim pairedText = Encoding.UTF8.GetString(paired)
        Dim pairedInsertion = pairedText.IndexOf(pairedMember, StringComparison.Ordinal)
        Assert.IsTrue(pairedInsertion >= 0)
        Assert.AreEqual(pairedInsertion, pairedText.LastIndexOf(pairedMember, StringComparison.Ordinal))
        CollectionAssert.AreEqual(successor, Encoding.UTF8.GetBytes(pairedText.Remove(pairedInsertion, pairedMember.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendPairedTTestEnum(outliers))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceSuccessor.AppendPairedTTestEnum(successor.Concat(New Byte() {10}).ToArray()))
        Const approvedMembers As String = "        HomogeneityOfVariance = 8" & vbLf & "        Symmetry = 9" & vbLf
        Dim successorText = Encoding.UTF8.GetString(successor)
        Dim varianceInsertion = successorText.IndexOf(approvedMembers, StringComparison.Ordinal)
        Assert.IsTrue(varianceInsertion >= 0)
        Assert.AreEqual(varianceInsertion, successorText.LastIndexOf(approvedMembers, StringComparison.Ordinal))
        CollectionAssert.AreEqual(outliers, Encoding.UTF8.GetBytes(successorText.Remove(varianceInsertion, approvedMembers.Length)))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.AppendVarianceSymmetryEnums(normality))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceSuccessor.AppendVarianceSymmetryEnums(outliers.Concat(New Byte() {10}).ToArray()))
        Assert.AreEqual(Encoding.UTF8.GetString(old).Replace("KruskalWallis = 2", "KruskalWallis = 2" & vbLf & "        DescriptiveStatistics = 3"), Encoding.UTF8.GetString(current))
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(GroupedAnalysisSourceLineage.ContractsPath, "7c6ff02d9810d23e702ef07af8a6facc0d38920d97f58ea75971bbac180a5bae", old), "The authenticated old stage is no longer the current successor.")
        Dim snapshots = HistoricalSnapshots()
        Dim kruskal = GroupedAnalysisSourceLineage.KruskalPath
        Dim kruskalSuccessor = GroupedAnalysisSourceSuccessor.Resolve(kruskal, snapshots(kruskal))
        Assert.AreEqual("ebe3db59650422175e79b16802c2441b1ab6661077eb40b53566f237558d5d10", Digest(kruskalSuccessor))
        CollectionAssert.AreEqual(File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), kruskal)), kruskalSuccessor)
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.Resolve(kruskal, kruskalSuccessor))

        Dim anova = GroupedAnalysisSourceLineage.AnovaPath
        Dim corrected = snapshots(anova)
        Dim copy = DirectCast(corrected.Clone(), Byte())
        Dim transformed = GroupedAnalysisSourceSuccessor.Resolve(anova, corrected)
        Assert.AreNotSame(corrected, transformed)
        Assert.AreEqual(AnovaCorrectedPin, Digest(corrected))
        Assert.AreEqual(AnovaDnSuccessorPin, Digest(transformed))
        CollectionAssert.AreEqual(File.ReadAllBytes(Path.Combine(SpreadsheetTableReferenceFixture.SourceRoot(), anova)), transformed)
        CollectionAssert.AreEqual(copy, corrected)

        Dim text = Encoding.UTF8.GetString(transformed)
        Dim startMembers = text.IndexOf("        Friend Property ClassicalResidual ", StringComparison.Ordinal)
        Dim endMembers = text.IndexOf("        Public ReadOnly Property Table ", StringComparison.Ordinal)
        Assert.IsTrue(startMembers >= 0 AndAlso endMembers > startMembers)
        Const initializer As String = " With {" & vbLf & "                    .ClassicalResidual = model.ClassicalResidual" & vbLf & "                }"
        Dim startInitializer = text.IndexOf(initializer, StringComparison.Ordinal)
        Assert.IsTrue(startInitializer > endMembers)
        Assert.AreEqual(startInitializer, text.LastIndexOf(initializer, StringComparison.Ordinal))
        Dim reversed = text.Remove(startInitializer, initializer.Length).Remove(startMembers, endMembers - startMembers)
        CollectionAssert.AreEqual(corrected, Encoding.UTF8.GetBytes(reversed))
    End Sub

    <TestMethod>
    Public Sub ApprovedAnovaSuccessorRejectsChangedPredecessorWrongPathAndRepeatedApplication()
        Dim anova = GroupedAnalysisSourceLineage.AnovaPath
        Dim corrected = HistoricalSnapshots()(anova)
        Dim changed = DirectCast(corrected.Clone(), Byte())
        changed(0) = CByte(changed(0) Xor 1)
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.Resolve(anova, changed))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceSuccessor.Resolve(GroupedAnalysisSourceLineage.KruskalPath, corrected))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceSuccessor.Resolve(anova.ToUpperInvariant(), corrected))
        Dim transformed = GroupedAnalysisSourceSuccessor.Resolve(anova, corrected)
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.Resolve(anova, transformed))
    End Sub

    <TestMethod>
    Public Sub ApprovedAnovaSuccessorRejectsChangedOutputAndReplacementOfOriginalFixturePin()
        Dim anova = GroupedAnalysisSourceLineage.AnovaPath
        Dim corrected = HistoricalSnapshots()(anova)
        Dim transformed = GroupedAnalysisSourceSuccessor.Resolve(anova, corrected)
        Assert.IsTrue(GroupedAnalysisSourceLineage.MatchesSource(anova, AnovaHistoricalPin, transformed))
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(anova, AnovaHistoricalPin, corrected))
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(anova, AnovaCorrectedPin, transformed))
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(anova, AnovaDnSuccessorPin, transformed))
        Dim changed = DirectCast(transformed.Clone(), Byte())
        changed(0) = CByte(changed(0) Xor 1)
        Assert.IsFalse(GroupedAnalysisSourceLineage.MatchesSource(anova, AnovaHistoricalPin, changed))
        Assert.ThrowsException(Of InvalidDataException)(
            Sub() GroupedAnalysisSourceLineage.MatchesSource(anova, AnovaHistoricalPin,
                transformed.Take(transformed.Length - 1).ToArray()))
    End Sub

    Private Shared Function HistoricalSnapshots() As Collections.Generic.Dictionary(Of String, Byte())
        Return GroupedAnalysisSourceLineage.ValidateRegistry(GroupedAnalysisSourceLineage.ReadManifest(),
            AddressOf GroupedAnalysisSourceLineage.ReadSnapshot)
    End Function

    Private Shared Function Digest(source As Byte()) As String
        Return Convert.ToHexString(Security.Cryptography.SHA256.HashData(source)).ToLowerInvariant()
    End Function
    <DataTestMethod>
    <DataRow("schema")> <DataRow("version")> <DataRow("classification")>
    <DataRow("predecessor-manifest")> <DataRow("path")> <DataRow("predecessor-hash")>
    <DataRow("successor-hash")> <DataRow("successor-stage")> <DataRow("snapshot-path")> <DataRow("extra-source")>
    Public Sub ProspectiveEdgeRejectsUnknownOrCorruptedBindings(defect As String)
        Dim root = JsonNode.Parse(Encoding.UTF8.GetString(GroupedAnalysisSourceSuccessor.ReadManifest())).AsObject(), row = root("entries")(0)
        Select Case defect
            Case "schema" : root("schema") = JsonValue.Create("unreviewed")
            Case "version" : root("version") = JsonValue.Create(2)
            Case "classification" : root("classification") = JsonValue.Create("GOLDEN")
            Case "predecessor-manifest" : root("predecessor_manifest")("sha256") = JsonValue.Create(New String("0"c, 64))
            Case "path" : row("path") = JsonValue.Create(GroupedAnalysisSourceLineage.AnovaPath)
            Case "predecessor-hash" : row("predecessor_sha256") = JsonValue.Create(New String("0"c, 64))
            Case "successor-hash" : row("successor_sha256") = JsonValue.Create(New String("0"c, 64))
            Case "successor-stage" : row("successor_stage") = JsonValue.Create("unknown-successor")
            Case "snapshot-path" : row("successor_snapshot") = JsonValue.Create("../outside.txt")
            Case "extra-source" : root("entries").AsArray().Add(row.DeepClone())
        End Select
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.ValidateRegistry(Encoding.UTF8.GetBytes(root.ToJsonString() & vbLf), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot, Predecessor()))
    End Sub
    <TestMethod>
    Public Sub ProspectiveSnapshotMutationAndWrongPredecessorAreRejectedIndependently()
        Dim read As Func(Of String, Byte()) = Function(relative) GroupedAnalysisSourceLineage.ReadSnapshot(relative).Concat(New Byte() {10}).ToArray()
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.ValidateRegistry(GroupedAnalysisSourceSuccessor.ReadManifest(), read, Predecessor()))
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.ValidateRegistry(GroupedAnalysisSourceSuccessor.ReadManifest(), AddressOf GroupedAnalysisSourceLineage.ReadSnapshot, Predecessor().Concat(New Byte() {10}).ToArray()))
    End Sub
    <DataTestMethod>
    <DataRow("../SpreadsheetAnalysisContracts.vb")>
    <DataRow("BESHStat.Excel.Common/src/Analysis/OtherService.vb")>
    Public Sub ProspectiveResolverRejectsUnlistedPaths(relative As String)
        Assert.ThrowsException(Of InvalidDataException)(Sub() GroupedAnalysisSourceSuccessor.Resolve(relative, Predecessor()))
    End Sub
End Class
