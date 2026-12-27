Option Explicit On
Option Strict On



    ''' <summary>Stable, host-independent identifiers for published analyses.</summary>
    ''' <remarks>Never serialize the numeric SpreadsheetAnalysisKind enum as the feature identity.</remarks>
    Public NotInheritable Class AnalysisIds
        Public Const AalenJohansen As String = "survival.aalen-johansen"
        Public Const FineGray As String = "survival.fine-gray"

        Private Sub New()
        End Sub

        Public Const OneWayAnova As String = "anova.oneway"
        Public Const KruskalWallis As String = "nonparametric.kruskal-wallis"
        Public Const DescriptiveStatistics As String = "descriptive.statistics"
        Public Const UnpairedTTest As String = "parametric.unpaired-t-test"
        Public Const Histogram As String = "graphics.histogram"
        Public Const CategoricalHistogram As String = "graphics.categorical-histogram"
        Public Const BoxAndWhiskers As String = "graphics.box-and-whiskers"
        Public Const ViolinPlot As String = "graphics.violin-plot"
        Public Const CumulativeDistributionPlot As String = "graphics.cdf-plot"
        Public Const RocCurve As String = "graphics.roc-curve"
        Public Const NormalPlot As String = "graphics.normal-plot"
        Public Const MannWhitney As String = "nonparametric.mann-whitney"
        Public Const NormalityTests As String = "assumptions.normality-tests"
        Public Const UnivariateOutliers As String = "assumptions.univariate-outliers"
        Public Const HomogeneityOfVariance As String = "assumptions.homogeneity-of-variance"
        Public Const Symmetry As String = "assumptions.symmetry"
        Public Const PairedTTest As String = "parametric.paired-t-test"
        Public Const KendallRankCorrelation As String = "nonparametric.kendall-rank-correlation"
        Public Const TheilSenSimpleRegression As String = "nonparametric.theil-sen-simple-regression"
        Public Const SpearmanRankCorrelation As String = "nonparametric.spearman-rank-correlation"
        Public Const WilcoxonSignedRank As String = "nonparametric.wilcoxon-signed-rank"
        Public Const RepeatedMeasuresAnova As String = "anova.oneway-repeated-measures"
        Public Const CochranQ As String = "nonparametric.cochrans-q"
        Public Const SkillingsMack As String = "nonparametric.skillings-mack"
        Public Const LinearModel As String = "regression.linear-model"
        Public Const Gee As String = "regression.gee"
        Public Const MultinomialLogit As String = "regression.multinomial-logit"
        Public Const OrdinalLogit As String = "regression.ordinal-logit"
        Public Const PoissonLog As String = "regression.poisson-log"
        Public Const GaussianIdentity As String = "regression.gaussian-identity"
        Public Const NegativeBinomial2 As String = "regression.negative-binomial-2"
        Public Const BinomialGlm As String = "regression.binomial-glm"
        Public Const GammaGlm As String = "regression.gamma-glm"
        Public Const ZeroInflatedPoisson As String = "regression.zero-inflated-poisson"
        Public Const KaplanMeier As String = "survival.kaplan-meier"
        Public Const SurvivalLogRank As String = "survival.logrank"
        Public Const CoxPh As String = "survival.cox-ph"
        Public Const Mmrm As String = "regression.mmrm"
        Public Const Lmm As String = "regression.lmm"
        Public Const Friedman As String = "nonparametric.friedman"
        Public Const TwoByTwoTable As String = "contingency.two-by-two"
        Public Const Proportions As String = "contingency.proportions"
        Public Const RxCTable As String = "contingency.rxc"
        Public Const MantelHaenszel As String = "contingency.mantel-haenszel"
        Public Const PassingBablok As String = "agreement.passing-bablok"
        Public Const Icc As String = "agreement.icc"
        Public Const Deming As String = "agreement.deming"
        Public Const BlandAltman As String = "agreement.bland-altman"
        Public Const Kappa As String = "agreement.kappa"
        Public Const LinConcordance As String = "agreement.lin-concordance"
        Public Const SampleSizePairedTTest As String = "sample-size.paired-t-test"
        Public Const SampleSizeUnpairedTTest As String = "sample-size.unpaired-t-test"
        Public Const SampleSizeSingleProportion As String = "sample-size.single-proportion"
        Public Const SampleSizeIndependentProportions As String = "sample-size.independent-proportions"
        Public Const SampleSizeLogRank As String = "sample-size.log-rank"
        Public Const SampleSizeCox As String = "sample-size.cox-regression"
        Public Const SampleSizeIcc As String = "sample-size.icc"
        Public Const SampleSizeBlandAltman As String = "sample-size.bland-altman"

    End Class
