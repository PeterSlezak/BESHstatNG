using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class GammaGlmOptionDraft : GlmOptionDraft
{
    private readonly RegressionLink defaultLink;
    private RegressionLink link;

    public GammaGlmOptionDraft(GammaGlmAnalysisOptions options)
        : base(options.Alpha, options.MaximumIterations, options.Epsilon, options.Residuals, options.Covariance,
            options.IterationDetails, options.InitialValues)
    {
        if (options.Family != RegressionFamily.Gamma ||
            GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.GammaId, options.Link) is not null)
            throw new ArgumentException("Select Inverse or Log for a Gamma GLM.", nameof(options));
        defaultLink = link = options.Link;
    }

    public RegressionLink Link { get => link; set => SetChoice(ref link, value); }
    public override bool IsValid => base.IsValid && GlmFamilyRegistry.OfficeFault(GlmFamilyRegistry.GammaId, Link) is null;

    protected override RegressionSpreadsheetAnalysisOptions CreateOptions(double alpha, int iterations, double epsilon,
        bool residuals, bool covariance, bool history, IEnumerable<double>? starts) =>
        new GammaGlmAnalysisOptions(alpha, iterations, epsilon, residuals, covariance, history, starts, link: Link);

    public override void Reset()
    {
        Link = defaultLink;
        base.Reset();
    }
}
