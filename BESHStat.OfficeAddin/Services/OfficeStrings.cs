using System.Globalization;
using System.Resources;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>One host locale adapter. Storage/method identities/numerics remain invariant.</summary>
public sealed class OfficeStrings : IDisposable
{
    private readonly IOfficeWorkspaceBrowser browser;
    private readonly OfficePreferenceSession preferences;
    private bool disposed;
    private static readonly ResourceManager Resources = new("BESHStat.OfficeAddin.Resources.Ui", typeof(OfficeStrings).Assembly);
    private static readonly ResourceManager SlovakResources = new("BESHStat.OfficeAddin.Resources.Ui.sk", typeof(OfficeStrings).Assembly);
    private Task? initialization;
    public CultureInfo Culture { get; private set; } = CultureInfo.GetCultureInfo("en");
    public CultureInfo DetectedCulture { get; private set; } = CultureInfo.GetCultureInfo("en");
    public string LanguageName => this[Culture.Name == "sk" ? "SlovakLanguage" : "EnglishLanguage"];
    public event Action? Changed;
    public OfficeStrings(IOfficeWorkspaceBrowser browser, OfficePreferenceSession preferences)
    {
        this.browser = browser; this.preferences = preferences;
        preferences.Changed += ApplyLanguage;
    }
    public string this[string key] => ChartText(key, Culture.TwoLetterISOLanguageName == "sk");

    internal static string ChartText(string key, bool slovak) =>
        (slovak ? SlovakResources : Resources).GetString(key, CultureInfo.InvariantCulture)
        ?? Resources.GetString(key, CultureInfo.InvariantCulture) ?? key;
    public Task InitializeAsync() => initialization ??= DetectAsync();
    private async Task DetectAsync()
    {
        string? locale;
        try { locale = await browser.DisplayLocaleAsync(); } catch { locale = null; }
        if (disposed) return;
        try { DetectedCulture = string.IsNullOrWhiteSpace(locale) ? CultureInfo.GetCultureInfo("en") : CultureInfo.GetCultureInfo(locale); }
        catch (CultureNotFoundException) { DetectedCulture = CultureInfo.GetCultureInfo("en"); }
        await preferences.InitializeAsync();
        ApplyLanguage();
    }
    private void ApplyLanguage()
    {
        if (disposed) return;
        var next = CultureInfo.GetCultureInfo(!preferences.ForceEnglish && DetectedCulture.TwoLetterISOLanguageName == "sk" ? "sk" : "en");
        if (next.Name == Culture.Name) return;
        Culture = next;
        if (Changed is { } observers) foreach (Action observer in observers.GetInvocationList()) try { observer(); } catch { }
    }
    public void Dispose() { disposed = true; preferences.Changed -= ApplyLanguage; Changed = null; }
    public string RankWarning(AnalysisWarning warning) => warning.Code switch
    {
        "KD-TIE-NULL" => this["KendallNormalTies"],
        "KD-DIRECT-TAIL" => this["KendallNormalSmallTail"],
        "KD-SECONDARY" or "KENDALL_EXACT_UNAVAILABLE" => this["KendallExactUnavailable"],
        "KENDALL_CONSTANT_MEASUREMENT" => this["KendallConstant"],
        "KD-COEFFICIENT-RANGE" => this["KendallRange"],
        "KD-COEFFICIENT-SCALE" => this["KendallScale"],
        "theil-sen.interval-unavailable" => this["TheilSenIntervalUnavailable"],
        "theil-sen.fit-unavailable" => this["TheilSenFitUnavailable"],
        "theil-sen.interval-held" => this["TheilSenIntervalHeld"],
        "theil-sen.plot-unavailable" => this["TheilSenPlotUnavailable"],
        _ => warning.Message
    };

    public string GeeIssue(string code, string fallback)
    {
        if (!code.StartsWith("gee.", StringComparison.Ordinal) || Culture.TwoLetterISOLanguageName != "sk") return fallback;
        return SlovakResources.GetString(code, CultureInfo.InvariantCulture) ?? this["GeeValidationFallback"];
    }

    public string LmmTableCaption(OutputTableArtifact table) =>
        Culture.TwoLetterISOLanguageName == "sk"
            ? SlovakResources.GetString("preview." + table.Id, CultureInfo.InvariantCulture) ?? table.Caption
            : table.Caption;

    public string LmmGLabel(string token)
    {
        var key = "LmmG." + token;
        var label = this[key];
        return label == key ? token : label;
    }

    public string FittedArtifactLabel(FittedArtifactChoice choice)
    {
        var label = choice.Kind switch
        {
            "CoxProfiles" => this["CoxAllProfiles"],
            "CoxProfile" => Format("CoxProfileNumber", choice.Label),
            "LmmObservations" => this["LmmFittedObservations"],
            "LmmRandomEffects" => this["LmmRandomEffects"],
            "AllMmrmFamilies" => this["MmrmAllFamilies"],
            "MeansByVisit" => this["MmrmMeansByVisit"],
            "MeansByGroup" => this["MmrmMeansByGroup"],
            "ChangesByVisit" => this["MmrmChangesByVisit"],
            "ChangesByGroup" => this["MmrmChangesByGroup"],
            "GroupDifferences" => this["MmrmGroupDifferences"],
            "DifferencesInChange" => this["MmrmDifferencesInChange"],
            _ => choice.Label
        };
        return choice.InferenceAvailable ? label : Format("PostFitEstimateOnly", label);
    }

    public string MmrmTableCaption(OutputTableArtifact table) => table.Id switch
    {
        "table-mmrm-advanced-mean-visit" => this["MmrmMeansByVisit"],
        "table-mmrm-advanced-mean-group" => this["MmrmMeansByGroup"],
        "table-mmrm-advanced-change-visit" => this["MmrmChangesByVisit"],
        "table-mmrm-advanced-change-group" => this["MmrmChangesByGroup"],
        "table-mmrm-advanced-group-difference" => this["MmrmGroupDifferences"],
        "table-mmrm-advanced-difference-in-change" => this["MmrmDifferencesInChange"],
        _ => LmmTableCaption(table)
    };

    public string MmrmResultText(string value) =>
        Culture.TwoLetterISOLanguageName == "sk"
            ? SlovakResources.GetString("MmrmResult." + value, CultureInfo.InvariantCulture) ?? value
            : value;

    public string LmmResultText(string value) =>
        Culture.TwoLetterISOLanguageName == "sk"
            ? SlovakResources.GetString("LmmResult." + value, CultureInfo.InvariantCulture) ?? value
            : value;

    public string InputIssueMessage(string code, string fallback)
    {
        if (code is "pcoa.cell" or "pcoa.omitted" or "pcoa.fit") return PcoaReportPresentation.ValidationText(code, fallback, this);
        if (code == "discriminant.class-collision")
        {
            var location = fallback.IndexOf('\n');
            return location < 0 ? this[code] : this[code] + " " + Format("DiscriminantCollisionLocations", fallback[(location + 1)..]);
        }
        if (code == "discriminant.fit-split")
        {
            var detailStart = fallback.IndexOf('\n');
            var detail = detailStart < 0 ? [] : fallback[(detailStart + 1)..].Split(',');
            if (detail.Length != 3 ||
                !int.TryParse(detail[0], NumberStyles.None, CultureInfo.InvariantCulture, out var split) ||
                !int.TryParse(detail[1], NumberStyles.None, CultureInfo.InvariantCulture, out var group))
                return this[code];
            var text = Format("DiscriminantFitSplitDetail", split, group);
            return int.TryParse(detail[2], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var seed)
                ? text + " " + Format("DiscriminantFitSplitSeed", seed) : text;
        }
        if (code.StartsWith("FactorIssue", StringComparison.Ordinal) || code == "discriminant.cell-error")
        {
            var message = this[code];
            if (message == code) return fallback;
            if (code is "FactorIssueCellError" or "FactorIssueHeaderError" or "discriminant.cell-error")
            {
                var native = fallback.LastIndexOf(" (", StringComparison.Ordinal);
                if (native >= 0) return message + fallback[native..];
            }
            return message;
        }
        if (code is "clustering.cosine-profile" or "clustering.correlation-profile" or "clustering.correlation-features")
        {
            var location = fallback.IndexOf('\n');
            return location < 0 ? this[code] : this[code] + " " + Format("ClusterAffectedRows", fallback[(location + 1)..]);
        }
        const string excelErrorPrefix = "The source contains a spreadsheet error (";
        if (code.StartsWith("survival.", StringComparison.Ordinal) &&
            fallback.StartsWith(excelErrorPrefix, StringComparison.Ordinal) && fallback.EndsWith(").", StringComparison.Ordinal))
            return Format("SurvivalWorksheetError", fallback[excelErrorPrefix.Length..^2]);
        if (code.StartsWith("distribution.", StringComparison.Ordinal) || code.StartsWith("multivariate.", StringComparison.Ordinal) ||
            code.StartsWith("pcoa.", StringComparison.Ordinal) ||
            code.StartsWith("pca.", StringComparison.Ordinal) || code.StartsWith("hotelling.", StringComparison.Ordinal) ||
            code.StartsWith("ca.", StringComparison.Ordinal) || code.StartsWith("mca.", StringComparison.Ordinal) ||
            code.StartsWith("correspondence.", StringComparison.Ordinal) || code.StartsWith("clustering.", StringComparison.Ordinal) ||
            code.StartsWith("factor.", StringComparison.Ordinal) || code.StartsWith("discriminant.", StringComparison.Ordinal))
        {
            var message = this[code];
            return message == code ? fallback : message;
        }
        if (!code.StartsWith("blocks.", StringComparison.Ordinal) && !code.StartsWith("survival.", StringComparison.Ordinal) &&
            !code.StartsWith("cox.", StringComparison.Ordinal) && !code.StartsWith("mmrm.", StringComparison.Ordinal) &&
            !code.StartsWith("lmm.", StringComparison.Ordinal) &&
            code != "mixed.subject.ambiguous" && code != "mixed.report.alpha" && code != "mixed.report.option" &&
            code != "transport.rows-excluded") return GeeIssue(code, fallback);
        var translated = this[code];
        return translated == code ? fallback : translated;
    }

    public string Format(string key, params object[] values) => string.Format(Culture, this[key], values);
    public string MultivariateTableCaption(OutputTableArtifact table)
    {
        var key = "preview." + table.Id;
        var label = this[key];
        return label == key ? table.Caption : label;
    }
    internal string FactorTermination(string code)
    {
        var key = "FactorStatus." + code;
        var text = this[key];
        return text == key ? code : text;
    }
    public string AnalysisTitle(string? id, string displayName) => id switch
    {
        AnalysisIds.TwoByTwoTable => this["CategoricalTwoByTwo"],
        AnalysisIds.Proportions => this["CategoricalProportions"],
        AnalysisIds.RxCTable => this["CategoricalRxC"],
        AnalysisIds.MantelHaenszel => this["CategoricalMantelHaenszel"],
        AnalysisIds.UnivariateOutliers => this["UnivariateOutliers"],
        AnalysisIds.HomogeneityOfVariance => this["HomogeneityOfVariance"],
        AnalysisIds.Symmetry => this["Symmetry"],
        AnalysisIds.PairedTTest => this["PairedTTest"],
        AnalysisIds.KendallRankCorrelation => this["KendallRankCorrelation"],
        AnalysisIds.TheilSenSimpleRegression => this["TheilSenSimpleRegression"],
        AnalysisIds.SpearmanRankCorrelation => this["SpearmanRankCorrelation"],
        AnalysisIds.WilcoxonSignedRank => this["WilcoxonSignedRankTest"],
        AnalysisIds.RepeatedMeasuresAnova => this["RepeatedMeasuresAnova"],
        AnalysisIds.CochranQ => this["CochranQTest"],
        AnalysisIds.SkillingsMack => this["SkillingsMackTest"],
        AnalysisIds.LinearModel => this["LinearModelTitle"],
        AnalysisIds.Gee => this["GeeTitle"],
        AnalysisIds.MultinomialLogit => this["MultinomialLogitTitle"],
        AnalysisIds.OrdinalLogit => this["OrdinalLogitTitle"],
        AnalysisIds.PoissonLog => this["PoissonLogTitle"],
        AnalysisIds.GaussianIdentity => this["GaussianIdentityTitle"],
        AnalysisIds.BinomialGlm => this["BinomialGlmTitle"],
        AnalysisIds.GammaGlm => this["GammaGlmTitle"],
        AnalysisIds.NegativeBinomial2 => this["NegativeBinomial2Title"],
        AnalysisIds.ZeroInflatedPoisson => this["ZipTitle"],
        AnalysisIds.KaplanMeier => this["SurvivalKaplanMeier"],
        AnalysisIds.SurvivalLogRank => this["SurvivalLogRank"],
        AnalysisIds.CoxPh => this["CoxTitle"],
        AnalysisIds.CumulativeDistributionPlot => this["DistributionCdfMenu"],
        AnalysisIds.PolarPlot => this["PolarMenu"],
        NcaPaneMethod.Id => this["NcaTitle"],
        _ when GraphicsWorkflow.Supports(id) => Culture.TwoLetterISOLanguageName == "sk"
            ? GraphicsWorkflow.Profile(id!).Slovak : displayName,
        AnalysisIds.SankeyPlot => this["SankeyMenu"],
        AnalysisIds.RocCurve => this["DistributionRocMenu"],
        AnalysisIds.NormalPlot => this["DistributionNormalMenu"],
        AnalysisIds.Pcoa => this["PcoaTitle"],
        AnalysisIds.Pca => this["PcaTitle"],
        AnalysisIds.FactorAnalysis => this["FactorInputTitle"],
        AnalysisIds.DiscriminantAnalysis => this["DiscriminantInputTitle"],
        AnalysisIds.ControlCharts => this["ProcessControlTitle"],
        AnalysisIds.MultivariateControlCharts => this["MultivariateProcessControlTitle"],
        AnalysisIds.PropensityScoreMatching => this["PropensityScoreMatchingTitle"],
        AnalysisIds.Manova => this["ManovaTitle"],
        AnalysisIds.Hotelling => this["HotellingTitle"],
        AnalysisIds.KMeans => this["ClusterKMeansTitle"],
        AnalysisIds.HierarchicalClustering => this["ClusterHierarchicalTitle"],
        AnalysisIds.CorrespondenceAnalysis => this["CaTitle"],
        AnalysisIds.MultipleCorrespondenceAnalysis => this["McaTitle"],
        AnalysisIds.AalenJohansen => this["CompetingRiskAjTitle"],
        AnalysisIds.FineGray => this["CompetingRiskFgTitle"],
        AnalysisIds.Mmrm => this["MmrmTitle"],
        AnalysisIds.Lmm => this["LmmTitle"],
        AnalysisIds.Friedman => this["FriedmanTest"],
        AnalysisIds.SampleSizePairedTTest => this["SizingPairedT"],
        AnalysisIds.SampleSizeUnpairedTTest => this["SizingUnpairedT"],
        AnalysisIds.SampleSizeSingleProportion => this["SizingSingleProportion"],
        AnalysisIds.SampleSizeIndependentProportions => this["SizingIndependentProportions"],
        AnalysisIds.SampleSizeLogRank => this["SizingLogRank"],
        AnalysisIds.SampleSizeCox => this["SizingCox"],
        AnalysisIds.SampleSizeIcc => this["SizingIcc"],
        AnalysisIds.SampleSizeBlandAltman => this["SizingBlandAltman"],
        _ => displayName
    };
    public string AnalysisCategory(string category) => category switch
    {
        "Survival Analysis" => this["SurvivalCategory"],
        "Multivariate Analysis" => this["MultivariateCategory"],
        "Statistical Process Control" => this["ProcessControlCategory"],
        "Causal Inference" => this["CausalInferenceCategory"],
        _ => category
    };
    public string UnexpectedCellPolicyLabel(UnexpectedNumericCellPolicy policy) => this[policy switch {
        UnexpectedNumericCellPolicy.Ignore => "UnexpectedCellsIgnore",
        UnexpectedNumericCellPolicy.Warn => "UnexpectedCellsWarn",
        UnexpectedNumericCellPolicy.Error => "UnexpectedCellsError",
        _ => "UnexpectedCellsInvalid"
    }];
    public string ActionMessage(string code) => ActionMessage(code, false);

    internal string ActionMessage(string code, bool categoricalInputRequiresRevalidation) => this[code switch {
        "analysis.completed" => "ResultReady",
        "workbook.ok" => "InputValidated",
        "options.unpaired-invalid" => "IndependentTInvalid",
        "options.mann-whitney-invalid" => "MannWhitneyInvalid",
        "options.normality-invalid" => "NormalityInvalid",
        "options.univariate-outliers-invalid" => "OutlierInvalid",
        "options.unpaired-direction" => "IndependentTDirectionError",
        "options.descriptive-no-output" => "DescriptiveSelectOutput",
        "options.homogeneity-no-output" => "HomogeneitySelectOutput",
        "options.mcp-alpha-domain" => "SupplementaryAlphaInvalid",
        "options.roc-positive-stale" => "RocReportReselect",
        "options.dunnett-control-stale" or "options.hsu-direction-invalid" => "OptionsInvalid",
        "user.cancelled" or "output.cancelled" => "Cancelled",
        ("input.preview-stale" or "user.document-changed" or "output.consent-stale") when categoricalInputRequiresRevalidation => "CategoricalStaleInput",
        "input.preview-stale" or "user.document-changed" => "StaleInput",
        "output.consent-stale" => "StaleConsent",
        "output.mutation-uncertain" => "Uncertain",
        "input.validation-failed" => "ValidationFailed",
        "input.process-matching-complete-range" => "ProcessMatchingCompleteRange",
        "multivariate.hotelling.shape" or "multivariate.hotelling.alignment" or "multivariate.ca.input-truncated" => code,
        _ when code.StartsWith("clustering.", StringComparison.Ordinal) => code,
        "input.paired-alignment" => "PairedAlignment",
        "input.paired-shape" => "PairedShape",
        "input.blocked-headers" => "BlockedHeaders",
        "input.time-budget" => "Timeout",
        "output.cell-invalid" => "OutputCellInvalid",
        "output.sheet-name-invalid" => "OutputSheetNameInvalid",
        "output.time-budget" => "OutputTimeBudget",
        "output.chart-placement-unavailable" => "ChartPlacementUnavailable",
        "output.writing" => "Writing",
        "output.cancellation-requested" => "CancelRequested",
        "output.inspecting" => "Inspecting",
        "output.confirmation-required" => "Confirming",
        "output.occupancy-occupied" => "Confirming",
        "output.completed" => "WriteCompleted",
        "host.busy" => "Wait",
        "analysis.worker.startup" or "analysis.worker.version" => "AnalysisWorkerStartup",
        "analysis.worker.timeout" => "AnalysisWorkerTimeout",
        "analysis.worker.busy" => "Wait",
        _ when code.StartsWith("analysis.worker.", StringComparison.Ordinal) => "AnalysisWorkerFailure",
        "gee.worker.startup" => "GeeWorkerStartup",
        "gee.worker.version" => "GeeWorkerVersion",
        "gee.worker.timeout" => "GeeWorkerTimeout",
        "gee.worker.input-budget" => "GeeWorkerInputBudget",
        "gee.worker.busy" => "Wait",
        "input.linear-area-alignment" => "LinearModelAlignedAreas",
        "gee.worker.execution" or "gee.worker.protocol" => "GeeWorkerFailed",
        "gaussian-identity.fit-unavailable" or "gaussian-identity.inference-unavailable" => "GaussianIdentityFitUnavailable",
        "gaussian-identity.worker.startup" => "GaussianIdentityWorkerStartup",
        "gaussian-identity.worker.timeout" => "GaussianIdentityWorkerTimeout",
        "gaussian-identity.worker.version" => "GeeWorkerVersion",
        "gaussian-identity.worker.input-budget" => "GaussianIdentityWorkerBudget",
        "gaussian-identity.worker.busy" => "Wait",
        _ when code.StartsWith("gaussian-identity.worker.", StringComparison.Ordinal) => "GaussianIdentityWorkerFailed",
        "binomial-glm.fit-unavailable" or "binomial-glm.inference-unavailable" => "BinomialGlmFitUnavailable",
        "binomial-glm.worker.startup" => "BinomialGlmWorkerStartup",
        "binomial-glm.worker.timeout" => "BinomialGlmWorkerTimeout",
        "binomial-glm.worker.version" => "GeeWorkerVersion",
        "binomial-glm.worker.input-budget" => "BinomialGlmWorkerBudget",
        "binomial-glm.worker.busy" => "Wait",
        _ when code.StartsWith("binomial-glm.worker.", StringComparison.Ordinal) => "BinomialGlmWorkerFailed",
        "gamma-glm.fit-unavailable" => "GammaGlmFitUnavailable",
        "gamma-glm.inference-unavailable" => "GammaGlmInferenceUnavailable",
        "gamma-glm.worker.startup" => "GammaGlmWorkerStartup",
        "gamma-glm.worker.timeout" => "GammaGlmWorkerTimeout",
        "gamma-glm.worker.version" => "GammaGlmWorkerVersion",
        "gamma-glm.worker.input-budget" => "GammaGlmWorkerBudget",
        "gamma-glm.worker.busy" => "Wait",
        _ when code.StartsWith("gamma-glm.worker.", StringComparison.Ordinal) => "GammaGlmWorkerFailed",
        "negative-binomial-2.fit-unavailable" or "negative-binomial-2.inference-unavailable" => "NegativeBinomial2FitUnavailable",
        "negative-binomial-2.poisson-boundary" => "NegativeBinomial2Boundary",
        "negative-binomial-2.worker.startup" => "NegativeBinomial2WorkerStartup",
        "zero-inflated-poisson.worker.startup" => "ZipWorkerStartup",
        "zero-inflated-poisson.worker.timeout" => "ZipWorkerTimeout",
        "zero-inflated-poisson.worker.input-budget" => "ZipWorkerBudget",
        ZeroInflatedPoissonResult.UnsafeWriteCode => "ZipFitHeld",
        CoxAnalysisResult.UnsafeWriteCode => CoxAnalysisResult.UnsafeWriteCode,
        "cox.worker.startup" or "cox.worker.version" => "AnalysisWorkerStartup",
        "cox.worker.timeout" => "CoxWorkerTimeout",
        "cox.worker.busy" => "Wait",
        "cox.worker.input-budget" => "CoxWorkerBudget",
        "cox.prediction.times" => "cox.prediction.times",
        "analysis.post-fit-stale" => "PostFitStale",
        _ when code.StartsWith("cox.worker.", StringComparison.Ordinal) => "AnalysisWorkerFailure",
        MmrmAnalysisResult.UnsafeWriteCode => MmrmAnalysisResult.UnsafeWriteCode,
        "mmrm.worker.startup" or "mmrm.worker.version" => "AnalysisWorkerStartup",
        "mmrm.worker.timeout" => "MmrmWorkerTimeout",
        "mmrm.worker.busy" => "Wait",
        "mmrm.worker.input-budget" => "MmrmWorkerBudget",
        _ when code.StartsWith("mmrm.worker.", StringComparison.Ordinal) => "AnalysisWorkerFailure",
        LmmAnalysisResult.UnsafeWriteCode => LmmAnalysisResult.UnsafeWriteCode,
        "lmm.comparison-descriptive" or "lmm.random-stale-term" => code,
        "lmm.worker.startup" or "lmm.worker.version" => "AnalysisWorkerStartup",
        "lmm.worker.timeout" => "LmmWorkerTimeout",
        "lmm.worker.busy" => "Wait",
        "lmm.worker.input-budget" => "LmmWorkerBudget",
        _ when code.StartsWith("lmm.worker.", StringComparison.Ordinal) => "AnalysisWorkerFailure",
        _ when code.StartsWith("zero-inflated-poisson.worker.", StringComparison.Ordinal) => "ZipWorkerFailed",
        "negative-binomial-2.worker.timeout" => "NegativeBinomial2WorkerTimeout",
        "negative-binomial-2.worker.version" => "GeeWorkerVersion",
        "negative-binomial-2.worker.input-budget" => "NegativeBinomial2WorkerBudget",
        "negative-binomial-2.worker.busy" => "Wait",
        _ when code.StartsWith("negative-binomial-2.worker.", StringComparison.Ordinal) => "NegativeBinomial2WorkerFailed",
        "categorical-logit.nonconverged" or "categorical-logit.fit-unavailable" or "categorical-logit.inference-unavailable" => "CatLogitFitUnavailable",
        "categorical-logit.output-budget" => "CatLogitOutputBudget",
        "categorical-logit.worker.timeout" => "CatLogitWorkerTimeout",
        "categorical-logit.worker.busy" => "Wait",
        _ when code.StartsWith("categorical-logit.worker.", StringComparison.Ordinal) => "CatLogitWorkerFailed",
        _ when code.StartsWith("input.", StringComparison.Ordinal) => "CheckInput",
        _ when code.StartsWith("output.", StringComparison.Ordinal) => "CheckOutput",
        _ => "OperationFailed"
    }];
}
