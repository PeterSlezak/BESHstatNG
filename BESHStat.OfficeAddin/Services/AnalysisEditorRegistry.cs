using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Components.OptionEditors;
using Microsoft.AspNetCore.Components;

namespace BESHStat.OfficeAddin.Services;

public interface IAnalysisOptionEditor<TDraft> : IComponent where TDraft : AnalysisOptionDraft { }

public sealed record AnalysisEditor(AnalysisOptionDraft Draft, Type ComponentType);

/// <summary>Compile-time editor registrations, keyed by schema AND exact Common option type.</summary>
public sealed class AnalysisEditorRegistry
{
    private readonly OfficePreferenceSession? preferences;
    private interface IRegistration { AnalysisEditor? Create(SpreadsheetAnalysisOptions options); }
    private sealed class Registration<TOptions, TDraft, TComponent>(Func<TOptions, TDraft> create) : IRegistration
        where TOptions : SpreadsheetAnalysisOptions
        where TDraft : AnalysisOptionDraft
        where TComponent : IAnalysisOptionEditor<TDraft>
    {
        public AnalysisEditor? Create(SpreadsheetAnalysisOptions options) =>
            options.GetType() == typeof(TOptions) ? new(create((TOptions)options), typeof(TComponent)) : null;
    }

    private readonly Dictionary<(string Schema, Type Options), IRegistration> registrations = new();
    public AnalysisEditorRegistry(OfficePreferenceSession? preferences = null)
    {
        this.preferences = preferences;
        Register<OneWayAnovaAnalysisOptions, AnovaOptionDraft, AnovaOptions>("anova.oneway.options.v1", o => new(AnovaOptionDraft.OfficeDefaults(o.Alpha)));
        Register<ManovaOptions, ManovaOptionDraft, ManovaEditor>(AnalysisIds.Manova + ".options.v1", o => new(o));
        Register<AncovaOptions, AncovaOptionDraft, AncovaEditor>(AnalysisIds.Ancova + ".options.v1", o => new(o));
        foreach (var id in new[] { AnalysisIds.ControlCharts, AnalysisIds.MultivariateControlCharts })
            Register<SpcWorksheetOptions, SpcOptionDraft, SpcOptionsEditor>(id + ".options.v1", o => new(o));
        Register<PsmAnalysisOptions, PsmOptionDraft, PsmEditor>(AnalysisIds.PropensityScoreMatching + ".options.v1", _ => new(0.05));
        Register<KruskalWallisAnalysisOptions, KruskalWallisOptionDraft, KruskalWallisOptions>("nonparametric.kruskal-wallis.options.v1",
            o => new(o.PostHoc is null ? KruskalWallisOptionDraft.OfficeDefaults(o.Alpha) : o));
        Register<DescriptiveStatisticsAnalysisOptions, DescriptiveOptionDraft, DescriptiveOptions>("descriptive.statistics.options.v1", o => new(o));
        Register<UnpairedTTestAnalysisOptions, UnpairedTTestOptionDraft, UnpairedTTestOptions>("parametric.unpaired-t-test.options.v1", o => new(o));
        foreach (var id in new[] { AnalysisIds.Histogram, AnalysisIds.CategoricalHistogram, AnalysisIds.BoxAndWhiskers, AnalysisIds.ViolinPlot })
            Register<DistributionPlotOptions, DistributionPlotDraft, DistributionPlotEditor>(id + ".options.v1", o => new(o.Kind));
        foreach (var id in new[] { AnalysisIds.CumulativeDistributionPlot, AnalysisIds.RocCurve, AnalysisIds.NormalPlot })
            Register<DistributionCurveOptions, DistributionCurveDraft, DistributionCurveEditor>(id + ".options.v1", o => new(o));
        Register<PolarWorksheetOptions, PolarDraft, PolarEditor>(AnalysisIds.PolarPlot + ".options.v1", _ => new());
        Register<SankeyWorksheetOptions, SankeyDraft, SankeyEditor>(AnalysisIds.SankeyPlot + ".options.v1", _ => new());
        Register<PcoaAnalysisOptions, PcoaOptionDraft, PcoaEditor>(AnalysisIds.Pcoa + ".options.v1", _ => new());
        Register<PcaAnalysisOptions, PcaOptionDraft, PcaEditor>(AnalysisIds.Pca + ".options.v1", o => new(o));
        Register<FactorInputAnalysisOptions, FactorInputOptionDraft, FactorInputEditor>(AnalysisIds.FactorAnalysis + ".options.v1", o => new(o));
        Register<DiscriminantInputAnalysisOptions, DiscriminantInputOptionDraft, DiscriminantInputEditor>(AnalysisIds.DiscriminantAnalysis + ".options.v1", o => new(o));
        Register<HotellingAnalysisOptions, HotellingOptionDraft, HotellingEditor>(AnalysisIds.Hotelling + ".options.v1", o => new(o));
        foreach (var id in new[] { AnalysisIds.KMeans, AnalysisIds.HierarchicalClustering })
            Register<ClusteringAnalysisOptions, ClusteringOptionDraft, ClusteringEditor>(id + ".options.v1", o => new(o));
        foreach (var id in new[] { AnalysisIds.CorrespondenceAnalysis, AnalysisIds.MultipleCorrespondenceAnalysis })
            Register<CorrespondenceAnalysisOptions, CorrespondenceOptionDraft, CorrespondenceEditor>(id + ".options.v1", o => new(o));
        Register<MannWhitneyOptions, MannWhitneyOptionDraft, MannWhitneyEditor>("nonparametric.mann-whitney.options.v1", o => new(o));
        Register<NormalityAnalysisOptions, NormalityOptionDraft, NormalityOptions>("assumptions.normality-tests.options.v1", o => new(o));
        Register<UnivariateOutliersOptions, UnivariateOutliersOptionDraft, UnivariateOutliersEditor>("assumptions.univariate-outliers.options.v1", o => new(o));
        Register<HomogeneityAnalysisOptions, HomogeneityOptionDraft, HomogeneityEditor>("assumptions.homogeneity-of-variance.options.v1", o => new(o));
        Register<SymmetryAnalysisOptions, SymmetryOptionDraft, SymmetryEditor>("assumptions.symmetry.options.v1", o => new(o));
        Register<PairedTTestAnalysisOptions, PairedTTestOptionDraft, PairedTTestEditor>("parametric.paired-t-test.options.v1", o => new(o));
        Register<SpearmanCorrelationAnalysisOptions, SpearmanOptionDraft, SpearmanEditor>("nonparametric.spearman-rank-correlation.options.v1", o => new(o));
        Register<KendallCorrelationAnalysisOptions, KendallOptionDraft, KendallEditor>("nonparametric.kendall-rank-correlation.options.v1", o => new(o));
        Register<TheilSenAnalysisOptions, TheilSenOptionDraft, TheilSenEditor>("nonparametric.theil-sen-simple-regression.options.v1", o => new(o));
        Register<WilcoxonSignedRankAnalysisOptions, WilcoxonOptionDraft, WilcoxonEditor>("nonparametric.wilcoxon-signed-rank.options.v1", o => new(o));
        Register<RepeatedMeasuresAnovaAnalysisOptions, RepeatedMeasuresAnovaOptionDraft, RepeatedMeasuresAnovaEditor>("anova.oneway-repeated-measures.options.v1", o => new(o));
        Register<CochranQAnalysisOptions, CochranQOptionDraft, CochranQEditor>("nonparametric.cochrans-q.options.v1", _ => new());
        Register<SkillingsMackAnalysisOptions, SkillingsMackOptionDraft, SkillingsMackEditor>("nonparametric.skillings-mack.options.v1", _ => new());
        Register<LinearModelAnalysisOptions, LinearModelOptionDraft, LinearModelEditor>("regression.linear-model.options.v1", o => new(o));
        Register<GeeAnalysisOptions, GeeOptionDraft, GeeEditor>("regression.gee.options.v1", o => new(o));
        Register<MultinomialLogitOptions, MultinomialLogitDraft, MultinomialLogitEditor>("regression.multinomial-logit.options.v1", o => new(o));
        Register<OrdinalLogitOptions, OrdinalLogitDraft, OrdinalLogitEditor>("regression.ordinal-logit.options.v1", o => new(o));
        Register<PoissonLogAnalysisOptions, PoissonLogOptionDraft, PoissonLogEditor>("regression.poisson-log.options.v1", o => new(o));
        Register<GaussianIdentityAnalysisOptions, GaussianIdentityOptionDraft, GaussianIdentityEditor>("regression.gaussian-identity.options.v1", o => new(o));
        Register<BinomialGlmAnalysisOptions, BinomialGlmOptionDraft, BinomialGlmEditor>("regression.binomial-glm.options.v1", o => new(o));
        Register<GammaGlmAnalysisOptions, GammaGlmOptionDraft, GammaGlmEditor>("regression.gamma-glm.options.v1", o => new(o));
        Register<NegativeBinomial2AnalysisOptions, NegativeBinomial2OptionDraft, NegativeBinomial2Editor>("regression.negative-binomial-2.options.v1", o => new(o));
        Register<ZeroInflatedPoissonAnalysisOptions, ZeroInflatedPoissonOptionDraft, ZeroInflatedPoissonEditor>("regression.zero-inflated-poisson.options.v1", o => new(o));
        Register<SurvivalAnalysisOptions, SurvivalOptionDraft, SurvivalEditor>("survival.kaplan-meier.options.v1", o => new(o));
        Register<SurvivalAnalysisOptions, SurvivalOptionDraft, SurvivalEditor>("survival.logrank.options.v1", o => new(o));
        Register<CoxAnalysisOptions, CoxOptionDraft, CoxEditor>("survival.cox-ph.options.v1", o => new(o));
        Register<CompetingRiskWorksheetOptions, CompetingRiskOptionDraft, CompetingRiskEditor>("survival.aalen-johansen.options.v1", o => new(o));
        Register<CompetingRiskWorksheetOptions, CompetingRiskOptionDraft, CompetingRiskEditor>("survival.fine-gray.options.v1", o => new(o));
        Register<MmrmAnalysisOptions, MmrmOptionDraft, MmrmEditor>("regression.mmrm.options.v1", o => new(o));
        Register<LmmAnalysisOptions, LmmOptionDraft, LmmEditor>("regression.lmm.options.v1", o => new(o));
        Register<FriedmanAnalysisOptions, FriedmanOptionDraft, FriedmanEditor>("nonparametric.friedman.options.v1", o => new(o));
        Register<TwoByTwoAnalysisOptions, TwoByTwoOptionDraft, TwoByTwoEditor>("contingency.two-by-two.options.v1", o => new(o));
        Register<ProportionsAnalysisOptions, ProportionsOptionDraft, ProportionsEditor>("contingency.proportions.options.v1", o => new(o));
        Register<RxCAnalysisOptions, RxCOptionDraft, RxCEditor>("contingency.rxc.options.v1", o => new(o));
        Register<MantelHaenszelAnalysisOptions, MantelHaenszelOptionDraft, MantelHaenszelEditor>("contingency.mantel-haenszel.options.v1", o => new(o));
        Register<PassingBablokAnalysisOptions, PassingBablokOptionDraft, PassingBablokEditor>("agreement.passing-bablok.options.v1", o => new(o));
        Register<DemingAnalysisOptions, DemingOptionDraft, DemingEditor>("agreement.deming.options.v1", o => new(o));
        Register<BlandAltmanAnalysisOptions, BlandAltmanOptionDraft, BlandAltmanEditor>("agreement.bland-altman.options.v1", o => new(o));
        Register<KappaAnalysisOptions, KappaOptionDraft, KappaEditor>("agreement.kappa.options.v1", o => new(o));
        Register<LinAnalysisOptions, LinOptionDraft, LinEditor>("agreement.lin-concordance.options.v1", o => new(o));
        Register<IccAnalysisOptions, IccOptionDraft, IccEditor>("agreement.icc.options.v1", o => new(o));
        RegisterSampleSize("sample-size.paired-t-test.options.v1", SampleSizeFamily.PairedT);
        RegisterSampleSize("sample-size.unpaired-t-test.options.v1", SampleSizeFamily.UnpairedT);
        RegisterSampleSize("sample-size.single-proportion.options.v1", SampleSizeFamily.SingleProportion);
        RegisterSampleSize("sample-size.independent-proportions.options.v1", SampleSizeFamily.IndependentProportions);
        RegisterSampleSize("sample-size.log-rank.options.v1", SampleSizeFamily.LogRank);
        RegisterSampleSize("sample-size.cox-regression.options.v1", SampleSizeFamily.Cox);
        RegisterSampleSize("sample-size.icc.options.v1", SampleSizeFamily.Icc);
        RegisterSampleSize("sample-size.bland-altman.options.v1", SampleSizeFamily.BlandAltman);
    }
    private void RegisterSampleSize(string schema, SampleSizeFamily family) =>
        Register<SampleSizeAnalysisOptions, SampleSizeOptionDraft, SampleSizeEditor>(schema, _ => new(family));
    private void Register<TOptions, TDraft, TComponent>(string schema, Func<TOptions, TDraft> create)
        where TOptions : SpreadsheetAnalysisOptions where TDraft : AnalysisOptionDraft
        where TComponent : IAnalysisOptionEditor<TDraft> =>
        registrations.Add((schema, typeof(TOptions)), new Registration<TOptions, TDraft, TComponent>(create));

    // Caller must obtain this descriptor through the verified navigation catalog.
    internal bool Supports(IAnalysisDescriptor descriptor)
    {
        var editor = Create(descriptor);
        editor?.Draft.Dispose();
        return editor is not null;
    }

    internal AnalysisEditor? Create(IAnalysisDescriptor descriptor)
    {
        if (GraphicsWorkflow.Registered(descriptor)) return new(new GraphicsDraft(descriptor.Id), typeof(GraphicsEditor));
        if (NcaPaneMethod.Registered(descriptor)) return new(new NcaDraft(), typeof(NcaEditor));
        if (descriptor.OptionsType == typeof(GeeAnalysisOptions) && descriptor.Id != AnalysisIds.Gee) return null;
        if (descriptor.OptionsType == typeof(MultinomialLogitOptions) && descriptor.Id != AnalysisIds.MultinomialLogit) return null;
        if (descriptor.OptionsType == typeof(OrdinalLogitOptions) && descriptor.Id != AnalysisIds.OrdinalLogit) return null;
        if (descriptor.OptionsType == typeof(PoissonLogAnalysisOptions) && descriptor.Id != AnalysisIds.PoissonLog) return null;
        if (descriptor.OptionsType == typeof(GaussianIdentityAnalysisOptions) && descriptor.Id != AnalysisIds.GaussianIdentity) return null;
        if (descriptor.OptionsType == typeof(BinomialGlmAnalysisOptions) && descriptor.Id != AnalysisIds.BinomialGlm) return null;
        if (descriptor.OptionsType == typeof(GammaGlmAnalysisOptions) && descriptor.Id != AnalysisIds.GammaGlm) return null;
        if (descriptor.OptionsType == typeof(NegativeBinomial2AnalysisOptions) && descriptor.Id != AnalysisIds.NegativeBinomial2) return null;
        if (descriptor.OptionsType == typeof(ZeroInflatedPoissonAnalysisOptions) && descriptor.Id != AnalysisIds.ZeroInflatedPoisson) return null;
        if (descriptor.OptionsType == typeof(CoxAnalysisOptions) && descriptor.Id != AnalysisIds.CoxPh) return null;
        if (descriptor.OptionsType == typeof(MmrmAnalysisOptions) && descriptor.Id != AnalysisIds.Mmrm) return null;
        if (descriptor.OptionsType == typeof(LmmAnalysisOptions) && descriptor.Id != AnalysisIds.Lmm) return null;
        if (!registrations.TryGetValue((descriptor.OptionsSchemaId, descriptor.OptionsType), out var registration)) return null;
        try {
            var editor = registration.Create(descriptor.CreateDefaultOptions());
            if (editor is not null && preferences is not null) editor.Draft.FollowGlobalAlpha(preferences.Effective.DefaultAlpha);
            return editor;
        }
        catch (InvalidOperationException) { return null; }
        catch (ArgumentException) { return null; }
    }
}
