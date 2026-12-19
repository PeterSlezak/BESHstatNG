using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class BinomialGlmOptionDraft : GlmOptionDraft
{
    private readonly BinomialGlmAnalysisOptions defaults;
    private RegressionLink link;
    private bool classification, thresholdTable, calibration, brier, hosmerLemeshow;
    private string threshold;
    private string calibrationBins;

    public BinomialGlmOptionDraft(BinomialGlmAnalysisOptions options)
        : base(options.Alpha, options.MaximumIterations, options.Epsilon, options.Residuals, options.Covariance,
            options.IterationDetails, options.InitialValues)
    {
        if (options.Family != RegressionFamily.Binomial ||
            GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.BinomialId, options.Link) is not null)
            throw new ArgumentException("Select Logit or Probit for a Binomial GLM.", nameof(options));
        defaults = options;
        link = options.Link;
        classification = options.Classification;
        threshold = FormatThreshold(options);
        thresholdTable = options.ThresholdTable;
        calibration = options.Calibration;
        calibrationBins = FormatBins(options);
        brier = options.Brier;
        hosmerLemeshow = options.HosmerLemeshow;
    }

    public RegressionLink Link { get => link; set => SetChoice(ref link, value); }
    public bool Classification { get => classification; set => SetFlag(ref classification, value); }
    public string Threshold { get => threshold; set => SetChoice(ref threshold, value); }
    public bool ThresholdTable { get => thresholdTable; set => SetFlag(ref thresholdTable, value); }
    public bool Calibration { get => calibration; set => SetFlag(ref calibration, value); }
    public string CalibrationBins { get => calibrationBins; set => SetChoice(ref calibrationBins, value); }
    public bool Brier { get => brier; set => SetFlag(ref brier, value); }
    public bool HosmerLemeshow { get => hosmerLemeshow; set => SetFlag(ref hosmerLemeshow, value); }
    public bool HasValidThreshold => string.IsNullOrWhiteSpace(threshold)
        || double.TryParse(threshold, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && value is >= 0 and <= 1;
    public bool HasValidBins => string.IsNullOrWhiteSpace(calibrationBins)
        || int.TryParse(calibrationBins, NumberStyles.None, CultureInfo.InvariantCulture, out var value) && value is >= 2 and <= 100;
    public override bool IsValid => base.IsValid && GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.BinomialId, Link) is null
        && (!Classification || HasValidThreshold && (!Calibration || HasValidBins));

    protected override RegressionSpreadsheetAnalysisOptions CreateOptions(double alpha, int iterations, double epsilon,
        bool residuals, bool covariance, bool history, IEnumerable<double>? starts) =>
        new BinomialGlmAnalysisOptions(alpha, iterations, epsilon, residuals, covariance, history, starts,
            link: Link, classification: Classification,
            threshold: Classification && !string.IsNullOrWhiteSpace(Threshold) ? double.Parse(Threshold, CultureInfo.InvariantCulture) : null,
            thresholdTable: Classification && ThresholdTable, calibration: Classification && Calibration,
            calibrationBins: Classification && Calibration && !string.IsNullOrWhiteSpace(CalibrationBins)
                ? int.Parse(CalibrationBins, CultureInfo.InvariantCulture) : null,
            brier: Classification && Brier, hosmerLemeshow: Classification && Link == RegressionLink.Logit && HosmerLemeshow);

    public override void Reset()
    {
        Link = defaults.Link;
        Classification = defaults.Classification;
        Threshold = FormatThreshold(defaults);
        ThresholdTable = defaults.ThresholdTable;
        Calibration = defaults.Calibration;
        CalibrationBins = FormatBins(defaults);
        Brier = defaults.Brier;
        HosmerLemeshow = defaults.HosmerLemeshow;
        base.Reset();
    }

    private static string FormatThreshold(BinomialGlmAnalysisOptions options) =>
        (options.Threshold ?? 0.5).ToString("R", CultureInfo.InvariantCulture);

    private static string FormatBins(BinomialGlmAnalysisOptions options) =>
        (options.CalibrationBins ?? 10).ToString(CultureInfo.InvariantCulture);
}
