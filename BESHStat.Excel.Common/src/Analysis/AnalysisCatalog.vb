Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic



    ''' <summary>Explicit compile-time feature catalog of metadata and type contracts.</summary>
    ''' <remarks>Executable handlers live in AnalysisHandlerRegistry; documentation-only
    ''' methods never become executable merely by appearing in generated metadata.</remarks>
    Public NotInheritable Class AnalysisCatalog

        Private Shared ReadOnly _all As IReadOnlyList(Of IAnalysisDescriptor) = BuildDescriptors()
        Private Shared ReadOnly _byId As Dictionary(Of String, IAnalysisDescriptor) = BuildIds(_all)
        Private Shared ReadOnly _byLegacy As Dictionary(Of SpreadsheetAnalysisKind, IAnalysisDescriptor) = BuildLegacyIds(_all)
        Private Shared ReadOnly _inputReviews As IReadOnlyList(Of IAnalysisDescriptor) = Array.AsReadOnly(
            Array.Empty(Of IAnalysisDescriptor)())
        Private Shared ReadOnly _reviewById As Dictionary(Of String, IAnalysisDescriptor) = BuildIds(_inputReviews)

        Private Sub New()
        End Sub

        Public Shared ReadOnly Property All As IReadOnlyList(Of IAnalysisDescriptor)
            Get
                Return _all
            End Get
        End Property

        ''' <summary>Shared validation contracts available for input review.</summary>
        Public Shared ReadOnly Property InputReviews As IReadOnlyList(Of IAnalysisDescriptor)
            Get
                Return _inputReviews
            End Get
        End Property

        Public Shared Function TryGetInputReviewById(id As String, ByRef descriptor As IAnalysisDescriptor) As Boolean
            descriptor = Nothing
            Return Not String.IsNullOrEmpty(id) AndAlso _reviewById.TryGetValue(id, descriptor)
        End Function

        Public Shared Function TryGetById(id As String, ByRef descriptor As IAnalysisDescriptor) As Boolean
            descriptor = Nothing
            If String.IsNullOrEmpty(id) Then Return False
            Return _byId.TryGetValue(id, descriptor)
        End Function

        Public Shared Function GetById(id As String) As IAnalysisDescriptor
            Dim descriptor As IAnalysisDescriptor = Nothing
            If Not TryGetById(id, descriptor) Then Throw New KeyNotFoundException("Unknown analysis ID: " & If(id, "(null)"))
            Return descriptor
        End Function

        Public Shared Function TryGetByLegacyKind(kind As SpreadsheetAnalysisKind, ByRef descriptor As IAnalysisDescriptor) As Boolean
            Return _byLegacy.TryGetValue(kind, descriptor)
        End Function

        Public Shared Function GetByLegacyKind(kind As SpreadsheetAnalysisKind) As IAnalysisDescriptor
            Dim descriptor As IAnalysisDescriptor = Nothing
            If Not TryGetByLegacyKind(kind, descriptor) Then
                Throw New KeyNotFoundException("Unknown legacy analysis kind: " & CInt(kind).ToString(Globalization.CultureInfo.InvariantCulture))
            End If
            Return descriptor
        End Function

        Public Shared Function TryGetLegacyKind(id As String, ByRef kind As SpreadsheetAnalysisKind) As Boolean
            kind = CType(0, SpreadsheetAnalysisKind)
            Dim descriptor As IAnalysisDescriptor = Nothing
            If Not TryGetById(id, descriptor) OrElse Not descriptor.LegacyKind.HasValue Then Return False
            kind = descriptor.LegacyKind.Value
            Return True
        End Function

        ''' <summary>Validate uniqueness for future catalog additions and independent tests.</summary>
        Public Shared Sub ValidateDescriptors(descriptors As IEnumerable(Of IAnalysisDescriptor))
            If descriptors Is Nothing Then Throw New ArgumentNullException(NameOf(descriptors))
            Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
            Dim kinds As New HashSet(Of SpreadsheetAnalysisKind)()
            For Each descriptor As IAnalysisDescriptor In descriptors
                If descriptor Is Nothing OrElse String.IsNullOrWhiteSpace(descriptor.Id) Then
                    Throw New ArgumentException("A descriptor has no ID.", NameOf(descriptors))
                End If
                If Not ids.Add(descriptor.Id) Then
                    Throw New ArgumentException("Duplicate analysis ID: " & descriptor.Id, NameOf(descriptors))
                End If
                If descriptor.LegacyKind.HasValue AndAlso Not kinds.Add(descriptor.LegacyKind.Value) Then
                    Throw New ArgumentException("Duplicate legacy enum mapping: " & descriptor.LegacyKind.Value.ToString(), NameOf(descriptors))
                End If
            Next
        End Sub

        Private Shared Function BuildDescriptors() As IReadOnlyList(Of IAnalysisDescriptor)
            Dim anovaMetadata As AnalysisMethodMetadata = GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.OneWayAnova)
            Dim kruskalMetadata As AnalysisMethodMetadata = GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.KruskalWallis)
            Dim entries As IAnalysisDescriptor() = {
                New AnalysisDescriptor(
                    AnalysisIds.OneWayAnova,
                    anovaMetadata.DisplayName,
                    anovaMetadata.Category,
                    anovaMetadata.Description,
                    anovaMetadata.HelpUrl,
                    1,
                    "grouped-numeric.wide.v1",
                    "anova.oneway.options.v1",
                    New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)},
                    GetType(OneWayAnovaAnalysisOptions),
                    Function() CType(New OneWayAnovaAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.Metrics Or AnalysisOutputKinds.TypedDetail,
                    AnalysisAvailability.ImplementedInCommon,
                    AnalysisExecutionCost.Low,
                    Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.OneWayAnova),
                New AnalysisDescriptor(
                    AnalysisIds.KruskalWallis,
                    kruskalMetadata.DisplayName,
                    kruskalMetadata.Category,
                    kruskalMetadata.Description,
                    kruskalMetadata.HelpUrl,
                    1,
                    "grouped-numeric.wide.v1",
                    "nonparametric.kruskal-wallis.options.v1",
                    New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)},
                    GetType(KruskalWallisAnalysisOptions),
                    Function() CType(New KruskalWallisAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.Metrics Or AnalysisOutputKinds.TypedDetail,
                    AnalysisAvailability.ImplementedInCommon,
                    AnalysisExecutionCost.Low,
                    Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.KruskalWallis),
                New AnalysisDescriptor(
                    AnalysisIds.DescriptiveStatistics,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.DescriptiveStatistics).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.DescriptiveStatistics).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.DescriptiveStatistics).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.DescriptiveStatistics).HelpUrl,
                    1,
                    "grouped-numeric.wide.v1",
                    "descriptive.statistics.options.v1",
                    New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)},
                    GetType(DescriptiveStatisticsAnalysisOptions),
                    Function() CType(New DescriptiveStatisticsAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail,
                    AnalysisAvailability.ImplementedInCommon,
                    AnalysisExecutionCost.Low,
                    Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.DescriptiveStatistics),
                New AnalysisDescriptor(
                    AnalysisIds.UnpairedTTest,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.UnpairedTTest).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.UnpairedTTest).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.UnpairedTTest).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.UnpairedTTest).HelpUrl,
                    1, "grouped-numeric.wide.v1", "parametric.unpaired-t-test.options.v1",
                    New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)},
                    GetType(UnpairedTTestAnalysisOptions), Function() CType(New UnpairedTTestAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.Metrics Or AnalysisOutputKinds.TypedDetail,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Low, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.UnpairedTTest),
                New AnalysisDescriptor(
                    AnalysisIds.MannWhitney,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.MannWhitney).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.MannWhitney).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.MannWhitney).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.MannWhitney).HelpUrl,
                    1, "grouped-numeric.wide.v1", "nonparametric.mann-whitney.options.v1",
                    New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)},
                    GetType(MannWhitneyOptions), Function() CType(New MannWhitneyOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.Metrics Or AnalysisOutputKinds.TypedDetail,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Low, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.MannWhitney),
                New AnalysisDescriptor(
                    AnalysisIds.NormalityTests,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.NormalityTests).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.NormalityTests).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.NormalityTests).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.NormalityTests).HelpUrl,
                    1, "grouped-numeric.wide.v1", "assumptions.normality-tests.options.v1",
                    New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)},
                    GetType(NormalityAnalysisOptions), Function() CType(New NormalityAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail Or AnalysisOutputKinds.ChartDocument,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.NormalityTests),
                New AnalysisDescriptor(
                    AnalysisIds.UnivariateOutliers,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.UnivariateOutliers).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.UnivariateOutliers).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.UnivariateOutliers).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.UnivariateOutliers).HelpUrl,
                    1, "grouped-numeric.wide.v1", "assumptions.univariate-outliers.options.v1",
                    New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)},
                    GetType(UnivariateOutliersOptions), Function() CType(New UnivariateOutliersOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail Or AnalysisOutputKinds.ChartDocument,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.UnivariateOutliers),
                New AnalysisDescriptor(
                    AnalysisIds.HomogeneityOfVariance,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.HomogeneityOfVariance).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.HomogeneityOfVariance).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.HomogeneityOfVariance).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.HomogeneityOfVariance).HelpUrl,
                    1, "grouped-numeric.wide.v1", "assumptions.homogeneity-of-variance.options.v1",
                    New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)},
                    GetType(HomogeneityAnalysisOptions), Function() CType(New HomogeneityAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail Or AnalysisOutputKinds.ChartDocument,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.HomogeneityOfVariance),
                New AnalysisDescriptor(
                    AnalysisIds.Symmetry,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.Symmetry).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.Symmetry).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.Symmetry).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.Symmetry).HelpUrl,
                    1, "grouped-numeric.wide.v1", "assumptions.symmetry.options.v1",
                    New Type() {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)},
                    GetType(SymmetryAnalysisOptions), Function() CType(New SymmetryAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail Or AnalysisOutputKinds.ChartDocument,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.Symmetry),
                New AnalysisDescriptor(
                    AnalysisIds.PairedTTest,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.PairedTTest).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.PairedTTest).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.PairedTTest).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.PairedTTest).HelpUrl,
                    1, "paired-numeric.physical-columns.v1", "parametric.paired-t-test.options.v1",
                    New Type() {GetType(SpreadsheetPairedRangeInput), GetType(SpreadsheetPairedNumericInput)},
                    GetType(PairedTTestAnalysisOptions), Function() CType(New PairedTTestAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail Or AnalysisOutputKinds.ChartDocument,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Low, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.PairedTTest),
                New AnalysisDescriptor(
                    AnalysisIds.SpearmanRankCorrelation,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.SpearmanRankCorrelation).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.SpearmanRankCorrelation).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.SpearmanRankCorrelation).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.SpearmanRankCorrelation).HelpUrl,
                    1, "paired-numeric.physical-columns.v1", "nonparametric.spearman-rank-correlation.options.v1",
                    New Type() {GetType(SpreadsheetPairedRangeInput), GetType(SpreadsheetPairedNumericInput)},
                    GetType(SpearmanCorrelationAnalysisOptions), Function() CType(New SpearmanCorrelationAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.SpearmanRankCorrelation),
                New AnalysisDescriptor(
                    AnalysisIds.KendallRankCorrelation,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.KendallRankCorrelation).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.KendallRankCorrelation).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.KendallRankCorrelation).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.KendallRankCorrelation).HelpUrl,
                    1, "paired-numeric.physical-columns.v1", "nonparametric.kendall-rank-correlation.options.v1",
                    New Type() {GetType(SpreadsheetPairedRangeInput), GetType(SpreadsheetPairedNumericInput)},
                    GetType(KendallCorrelationAnalysisOptions), Function() CType(New KendallCorrelationAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.KendallRankCorrelation),
                New AnalysisDescriptor(
                    AnalysisIds.TheilSenSimpleRegression,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.TheilSenSimpleRegression).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.TheilSenSimpleRegression).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.TheilSenSimpleRegression).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.TheilSenSimpleRegression).HelpUrl,
                    1, "paired-numeric.physical-columns.v1", "nonparametric.theil-sen-simple-regression.options.v1",
                    New Type() {GetType(SpreadsheetPairedRangeInput), GetType(SpreadsheetPairedNumericInput)},
                    GetType(TheilSenAnalysisOptions), Function() CType(New TheilSenAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail Or AnalysisOutputKinds.ChartDocument,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.TheilSenSimpleRegression),
                New AnalysisDescriptor(
                    AnalysisIds.WilcoxonSignedRank,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.WilcoxonSignedRank).DisplayName,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.WilcoxonSignedRank).Category,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.WilcoxonSignedRank).Description,
                    GeneratedMethodMetadata.GetByAnalysisId(AnalysisIds.WilcoxonSignedRank).HelpUrl,
                    1, "paired-numeric.physical-columns.v1", "nonparametric.wilcoxon-signed-rank.options.v1",
                    New Type() {GetType(SpreadsheetPairedRangeInput), GetType(SpreadsheetPairedNumericInput)},
                    GetType(WilcoxonSignedRankAnalysisOptions), Function() CType(New WilcoxonSignedRankAnalysisOptions(), SpreadsheetAnalysisOptions),
                    AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail,
                    AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(),
                    SpreadsheetAnalysisKind.WilcoxonSignedRank),
                BlockedDescriptor(AnalysisIds.RepeatedMeasuresAnova, SpreadsheetAnalysisKind.RepeatedMeasuresAnova,
                    GetType(RepeatedMeasuresAnovaAnalysisOptions), Function() New RepeatedMeasuresAnovaAnalysisOptions()),
                BlockedDescriptor(AnalysisIds.CochranQ, SpreadsheetAnalysisKind.CochranQ,
                    GetType(CochranQAnalysisOptions), Function() New CochranQAnalysisOptions(), AnalysisOutputKinds.None),
                BlockedDescriptor(AnalysisIds.SkillingsMack, SpreadsheetAnalysisKind.SkillingsMack,
                    GetType(SkillingsMackAnalysisOptions), Function() New SkillingsMackAnalysisOptions(), AnalysisOutputKinds.None),
                PreparedDescriptor(AnalysisIds.LinearModel, SpreadsheetAnalysisKind.LinearModel, "regression.linear-model.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedLinearModelInput)}, GetType(LinearModelAnalysisOptions),
                    Function() New LinearModelAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.Gee, SpreadsheetAnalysisKind.Gee, "regression.gee.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedGeeInput)}, GetType(GeeAnalysisOptions),
                    Function() New GeeAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.MultinomialLogit, SpreadsheetAnalysisKind.MultinomialLogit, "regression.multinomial-logit.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedCategoricalLogitInput)}, GetType(MultinomialLogitOptions),
                    Function() New MultinomialLogitOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.OrdinalLogit, SpreadsheetAnalysisKind.OrdinalLogit, "regression.ordinal-logit.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedCategoricalLogitInput)}, GetType(OrdinalLogitOptions),
                    Function() New OrdinalLogitOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.PoissonLog, SpreadsheetAnalysisKind.PoissonLog, "regression.poisson-log.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedPoissonLogInput)}, GetType(PoissonLogAnalysisOptions),
                    Function() New PoissonLogAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.GaussianIdentity, SpreadsheetAnalysisKind.GaussianIdentity, "regression.gaussian-identity.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedGaussianIdentityInput)}, GetType(GaussianIdentityAnalysisOptions),
                    Function() New GaussianIdentityAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.NegativeBinomial2, SpreadsheetAnalysisKind.NegativeBinomial2, "regression.negative-binomial-2.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedNegativeBinomial2Input)}, GetType(NegativeBinomial2AnalysisOptions),
                    Function() New NegativeBinomial2AnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.BinomialGlm, SpreadsheetAnalysisKind.BinomialGlm, "regression.binomial-glm.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedBinomialGlmInput)}, GetType(BinomialGlmAnalysisOptions),
                    Function() New BinomialGlmAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.GammaGlm, SpreadsheetAnalysisKind.GammaGlm, "regression.gamma-glm.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedGammaGlmInput)}, GetType(GammaGlmAnalysisOptions),
                    Function() New GammaGlmAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.ZeroInflatedPoisson, SpreadsheetAnalysisKind.ZeroInflatedPoisson, "regression.zero-inflated-poisson.design.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedZeroInflatedPoissonInput)}, GetType(ZeroInflatedPoissonAnalysisOptions),
                    Function() New ZeroInflatedPoissonAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.KaplanMeier, SpreadsheetAnalysisKind.KaplanMeier, "survival.time-status.v1",
                    {GetType(SpreadsheetRangeSetData), GetType(PreparedSurvivalInput)}, GetType(SurvivalAnalysisOptions),
                    Function() SurvivalAnalysisOptions.Defaults(SurvivalAnalysisMode.KaplanMeier), charts:=True),
                PreparedDescriptor(AnalysisIds.SurvivalLogRank, SpreadsheetAnalysisKind.SurvivalLogRank, "survival.time-status.v1",
                    {GetType(SpreadsheetRangeSetData), GetType(PreparedSurvivalInput)}, GetType(SurvivalAnalysisOptions),
                    Function() SurvivalAnalysisOptions.Defaults(SurvivalAnalysisMode.LogRank), charts:=True),
                PreparedDescriptor(AnalysisIds.CoxPh, SpreadsheetAnalysisKind.CoxPh, "survival.cox-ph.design.v1",
                    {GetType(SpreadsheetRangeSetData), GetType(PreparedCoxInput)}, GetType(CoxAnalysisOptions),
                    Function() CoxAnalysisOptions.Defaults(), charts:=False),
                PreparedDescriptor(AnalysisIds.AalenJohansen, SpreadsheetAnalysisKind.AalenJohansen, "survival.competing-risk.v1",
                    {GetType(SpreadsheetRangeSetData), GetType(PreparedCompetingRiskInput)}, GetType(CompetingRiskWorksheetOptions),
                    Function() CompetingRiskWorksheetOptions.Defaults(False), charts:=False),
                PreparedDescriptor(AnalysisIds.FineGray, SpreadsheetAnalysisKind.FineGray, "survival.fine-gray.design.v1",
                    {GetType(SpreadsheetRangeSetData), GetType(PreparedFineGrayInput)}, GetType(CompetingRiskWorksheetOptions),
                    Function() CompetingRiskWorksheetOptions.Defaults(True), charts:=False),
                PreparedDescriptor(AnalysisIds.Mmrm, SpreadsheetAnalysisKind.Mmrm, "regression.mmrm.design.v1",
                    {GetType(SpreadsheetRangeSetData), GetType(PreparedMmrmInput)}, GetType(MmrmAnalysisOptions),
                    Function() MmrmAnalysisOptions.Defaults(), charts:=False),
                PreparedDescriptor(AnalysisIds.Lmm, SpreadsheetAnalysisKind.Lmm, "regression.lmm.design.v1",
                    {GetType(SpreadsheetRangeSetData), GetType(PreparedLmmInput)}, GetType(LmmAnalysisOptions),
                    Function() LmmAnalysisOptions.Defaults(), charts:=False),
                BlockedDescriptor(AnalysisIds.Friedman, SpreadsheetAnalysisKind.Friedman,
                    GetType(FriedmanAnalysisOptions), Function() New FriedmanAnalysisOptions(0.05R, True, True, False, False, False)),
                PreparedDescriptor(AnalysisIds.TwoByTwoTable, SpreadsheetAnalysisKind.TwoByTwoTable, "categorical.counts-or-pairs.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedContingencyInput)}, GetType(TwoByTwoAnalysisOptions),
                    Function() New TwoByTwoAnalysisOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.Proportions, SpreadsheetAnalysisKind.Proportions, "categorical.entered-proportions.v1",
                    {GetType(ProportionsRequest), GetType(PreparedProportionsInput)}, GetType(ProportionsAnalysisOptions),
                    Function() New ProportionsAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.RxCTable, SpreadsheetAnalysisKind.RxCTable, "categorical.counts-or-pairs.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedContingencyInput)}, GetType(RxCAnalysisOptions),
                    Function() New RxCAnalysisOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.MantelHaenszel, SpreadsheetAnalysisKind.MantelHaenszel, "categorical.stacked-strata.v1",
                    {GetType(SpreadsheetRangeData), GetType(MantelHaenszelInput)}, GetType(MantelHaenszelAnalysisOptions),
                    Function() New MantelHaenszelAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.PassingBablok, SpreadsheetAnalysisKind.PassingBablok, "agreement.ordered-pairs.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedAgreementPairs)}, GetType(PassingBablokAnalysisOptions),
                    Function() New PassingBablokAnalysisOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.Deming, SpreadsheetAnalysisKind.Deming, "agreement.deming-pairs.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedAgreementPairs)}, GetType(DemingAnalysisOptions),
                    Function() New DemingAnalysisOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.BlandAltman, SpreadsheetAnalysisKind.BlandAltman, "agreement.bland-altman-pairs.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedAgreementPairs)}, GetType(BlandAltmanAnalysisOptions),
                    Function() New BlandAltmanAnalysisOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.Kappa, SpreadsheetAnalysisKind.Kappa, "agreement.kappa-ratings.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedAgreementPairs)}, GetType(KappaAnalysisOptions),
                    Function() New KappaAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.LinConcordance, SpreadsheetAnalysisKind.LinConcordance, "agreement.lin-concordance-pairs.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedAgreementPairs)}, GetType(LinAnalysisOptions),
                    Function() New LinAnalysisOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.Icc, SpreadsheetAnalysisKind.Icc, "agreement.subject-rater.v1",
                    {GetType(SpreadsheetRangeData), GetType(PreparedAgreementIcc)}, GetType(IccAnalysisOptions),
                    Function() New IccAnalysisOptions(), charts:=False),
                SampleSizeDescriptor(AnalysisIds.SampleSizePairedTTest, SpreadsheetAnalysisKind.SampleSizePairedTTest),
                SampleSizeDescriptor(AnalysisIds.SampleSizeUnpairedTTest, SpreadsheetAnalysisKind.SampleSizeUnpairedTTest),
                SampleSizeDescriptor(AnalysisIds.SampleSizeSingleProportion, SpreadsheetAnalysisKind.SampleSizeSingleProportion),
                SampleSizeDescriptor(AnalysisIds.SampleSizeIndependentProportions, SpreadsheetAnalysisKind.SampleSizeIndependentProportions),
                SampleSizeDescriptor(AnalysisIds.SampleSizeLogRank, SpreadsheetAnalysisKind.SampleSizeLogRank),
                SampleSizeDescriptor(AnalysisIds.SampleSizeCox, SpreadsheetAnalysisKind.SampleSizeCox),
                SampleSizeDescriptor(AnalysisIds.SampleSizeIcc, SpreadsheetAnalysisKind.SampleSizeIcc),
                SampleSizeDescriptor(AnalysisIds.SampleSizeBlandAltman, SpreadsheetAnalysisKind.SampleSizeBlandAltman),
                PreparedDescriptor(AnalysisIds.Histogram, SpreadsheetAnalysisKind.Histogram, "grouped-numeric.wide.v1",
                    {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)}, GetType(DistributionPlotOptions),
                    Function() New DistributionPlotOptions(SpreadsheetAnalysisKind.Histogram), charts:=True),
                PreparedDescriptor(AnalysisIds.CategoricalHistogram, SpreadsheetAnalysisKind.CategoricalHistogram, "grouped-numeric.wide.v1",
                    {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)}, GetType(DistributionPlotOptions),
                    Function() New DistributionPlotOptions(SpreadsheetAnalysisKind.CategoricalHistogram), charts:=True),
                PreparedDescriptor(AnalysisIds.BoxAndWhiskers, SpreadsheetAnalysisKind.BoxAndWhiskers, "grouped-numeric.wide.v1",
                    {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)}, GetType(DistributionPlotOptions),
                    Function() New DistributionPlotOptions(SpreadsheetAnalysisKind.BoxAndWhiskers), charts:=True),
                PreparedDescriptor(AnalysisIds.ViolinPlot, SpreadsheetAnalysisKind.ViolinPlot, "grouped-numeric.wide.v1",
                    {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)}, GetType(DistributionPlotOptions),
                    Function() New DistributionPlotOptions(SpreadsheetAnalysisKind.ViolinPlot), charts:=True),
                DistributionCurveDescriptor(AnalysisIds.CumulativeDistributionPlot, SpreadsheetAnalysisKind.CumulativeDistributionPlot),
                PreparedDescriptor(AnalysisIds.PolarPlot, SpreadsheetAnalysisKind.PolarPlot, "polar.worksheet.v1",
                    {GetType(PolarWorksheetInput)}, GetType(PolarWorksheetOptions), Function() New PolarWorksheetOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.SankeyPlot, SpreadsheetAnalysisKind.SankeyPlot, "sankey.worksheet.v1",
                    {GetType(SankeyWorksheetInput)}, GetType(SankeyWorksheetOptions), Function() New SankeyWorksheetOptions(), charts:=True),
                DistributionCurveDescriptor(AnalysisIds.RocCurve, SpreadsheetAnalysisKind.RocCurve),
                DistributionCurveDescriptor(AnalysisIds.NormalPlot, SpreadsheetAnalysisKind.NormalPlot),
                PreparedDescriptor(AnalysisIds.Pcoa, SpreadsheetAnalysisKind.Pcoa, "multivariate.dissimilarities.v1",
                    {GetType(SpreadsheetRangeData), GetType(PcoaRangeInputs)}, GetType(PcoaAnalysisOptions), Function() New PcoaAnalysisOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.Pca, SpreadsheetAnalysisKind.Pca, "multivariate.matrix.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(PcaAnalysisOptions), Function() New PcaAnalysisOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.FactorAnalysis, SpreadsheetAnalysisKind.FactorAnalysis, "multivariate.matrix.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(FactorInputAnalysisOptions), Function() New FactorInputAnalysisOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.DiscriminantAnalysis, SpreadsheetAnalysisKind.DiscriminantAnalysis, "multivariate.matrix.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(DiscriminantInputAnalysisOptions), Function() New DiscriminantInputAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.Hotelling, SpreadsheetAnalysisKind.Hotelling, "multivariate.matrix-pair.v1",
                    {GetType(SpreadsheetRangeSetData)}, GetType(HotellingAnalysisOptions), Function() New HotellingAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.CorrespondenceAnalysis, SpreadsheetAnalysisKind.CorrespondenceAnalysis, "multivariate.contingency.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(CorrespondenceAnalysisOptions), Function() CorrespondenceAnalysisOptions.Defaults(False), charts:=True),
                PreparedDescriptor(AnalysisIds.MultipleCorrespondenceAnalysis, SpreadsheetAnalysisKind.MultipleCorrespondenceAnalysis, "multivariate.categories.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(CorrespondenceAnalysisOptions),
                    Function() CorrespondenceAnalysisOptions.Defaults(True), charts:=True),
                PreparedDescriptor(AnalysisIds.KMeans, SpreadsheetAnalysisKind.KMeans, "multivariate.clustering.v1",
                    {GetType(SpreadsheetRangeSetData)}, GetType(ClusteringAnalysisOptions), Function() New ClusteringAnalysisOptions(), charts:=False),
                PreparedDescriptor(AnalysisIds.HierarchicalClustering, SpreadsheetAnalysisKind.HierarchicalClustering, "multivariate.clustering.v1",
                    {GetType(SpreadsheetRangeSetData)}, GetType(ClusteringAnalysisOptions),
                    Function() New ClusteringAnalysisOptions With {.Hierarchical = True}, charts:=True),
                PreparedDescriptor(AnalysisIds.Ancova, SpreadsheetAnalysisKind.Ancova, "ancova.long.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(AncovaOptions), Function() New AncovaOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.Manova, SpreadsheetAnalysisKind.Manova, "manova.worksheet.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(ManovaOptions), Function() New ManovaOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.ControlCharts, SpreadsheetAnalysisKind.ControlCharts, "spc.worksheet.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(SpcWorksheetOptions), Function() New SpcWorksheetOptions(), charts:=True),
                PreparedDescriptor(AnalysisIds.MultivariateControlCharts, SpreadsheetAnalysisKind.MultivariateControlCharts, "spc.multivariate-worksheet.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(SpcWorksheetOptions), Function() New SpcWorksheetOptions(True), charts:=True),
                PreparedDescriptor(AnalysisIds.PropensityScoreMatching, SpreadsheetAnalysisKind.PropensityScoreMatching, "psm.cohort.v1",
                    {GetType(SpreadsheetRangeData)}, GetType(PsmAnalysisOptions), Function() New PsmAnalysisOptions(), charts:=True)
            }
            ValidateDescriptors(entries)
            Return Array.AsReadOnly(entries)
        End Function

        Private Shared Function DistributionCurveDescriptor(id As String, kind As SpreadsheetAnalysisKind) As IAnalysisDescriptor
            Return PreparedDescriptor(id, kind, "grouped-numeric.wide.v1",
                {GetType(SpreadsheetRangeData), GetType(GroupedNumericData)}, GetType(DistributionCurveOptions),
                Function() New DistributionCurveOptions(kind), charts:=True)
        End Function

        Private Shared Function SampleSizeDescriptor(id As String, kind As SpreadsheetAnalysisKind) As IAnalysisDescriptor
            Return PreparedDescriptor(id, kind, "sample-size.scalar.v1",
                {GetType(SampleSizeAnalysisInput), GetType(SampleSizeScalarRequest)}, GetType(SampleSizeAnalysisOptions),
                Function() New SampleSizeAnalysisOptions(), charts:=False)
        End Function

        Private Shared Function PreparedDescriptor(id As String, kind As SpreadsheetAnalysisKind, schema As String,
            inputs As Type(), optionsType As Type, createOptions As Func(Of SpreadsheetAnalysisOptions), charts As Boolean) As IAnalysisDescriptor
            Dim method = GeneratedMethodMetadata.GetByAnalysisId(id)
            Dim outputKinds = AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail
            If charts Then outputKinds = outputKinds Or AnalysisOutputKinds.ChartDocument
            Return New AnalysisDescriptor(id, method.DisplayName, method.Category, method.Description, method.HelpUrl,
                1, schema, id & ".options.v1", inputs, optionsType, createOptions, outputKinds,
                AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(), kind)
        End Function

        Private Shared Function BlockedDescriptor(id As String, kind As SpreadsheetAnalysisKind, optionsType As Type,
                                                  createOptions As Func(Of SpreadsheetAnalysisOptions),
                                                  Optional charts As AnalysisOutputKinds = AnalysisOutputKinds.ChartDocument) As IAnalysisDescriptor
            Dim method = GeneratedMethodMetadata.GetByAnalysisId(id)
            Return New AnalysisDescriptor(id, method.DisplayName, method.Category, method.Description, method.HelpUrl,
                1, "blocked-subject.wide.v1", id & ".options.v1",
                New Type() {GetType(SpreadsheetRangeData), GetType(BlockedSubjectPreparation)}, optionsType, createOptions,
                AnalysisOutputKinds.Tables Or AnalysisOutputKinds.TypedDetail Or charts,
                AnalysisAvailability.ImplementedInCommon, AnalysisExecutionCost.Moderate, Array.Empty(Of String)(), kind)
        End Function

        Private Shared Function BuildIds(entries As IEnumerable(Of IAnalysisDescriptor)) As Dictionary(Of String, IAnalysisDescriptor)
            Dim byId As New Dictionary(Of String, IAnalysisDescriptor)(StringComparer.Ordinal)
            For Each descriptor As IAnalysisDescriptor In entries
                byId.Add(descriptor.Id, descriptor)
            Next
            Return byId
        End Function

        Private Shared Function BuildLegacyIds(entries As IEnumerable(Of IAnalysisDescriptor)) As Dictionary(Of SpreadsheetAnalysisKind, IAnalysisDescriptor)
            Dim byKind As New Dictionary(Of SpreadsheetAnalysisKind, IAnalysisDescriptor)()
            For Each descriptor As IAnalysisDescriptor In entries
                If descriptor.LegacyKind.HasValue Then byKind.Add(descriptor.LegacyKind.Value, descriptor)
            Next
            Return byKind
        End Function
    End Class
