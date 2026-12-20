using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class LmmOptionDraft : RegressionModelOptionDraft
{
    private readonly LmmAnalysisOptions defaults;
    private MixedModelWorkflowOptions settings;
    private MixedModelReportOptions report;
    private string iterations, epsilon;
    private bool authoredRandomTerms;

    public LmmOptionDraft(LmmAnalysisOptions options) : base(options.Report.Alpha)
    {
        defaults = options;
        settings = defaults.Options;
        report = defaults.Report;
        (iterations, epsilon) = FormatControls(settings);
        Specification.IncludeIntercept = options.Model.IncludeIntercept;
        Specification.Missing = options.Model.Missing;
        Specification.Visit = -1;
        RandomSpecification.Changed += () =>
        {
            authoredRandomTerms = true;
            NotifySpecificationChanged();
        };
    }

    public SpecificationDraft RandomSpecification { get; } = new();
    public IReadOnlyList<SpecificationColumn> FixedColumns => Columns
        .Where(column => column.Index != Specification.Response && column.Index != Specification.Subject ||
            Specification.Predictors.Contains(column.Index) || Specification.Factors.Contains(column.Index)).ToArray();
    public IReadOnlyList<SpecificationColumn> RandomColumns => Columns
        .Where(column => column.Index != Specification.Response && column.Index != Specification.Subject ||
            RandomSpecification.Predictors.Contains(column.Index) || RandomSpecification.Factors.Contains(column.Index)).ToArray();
    public IReadOnlyList<SpecificationColumn> RandomFactorColumns => RandomColumns
        .Where(column => RandomSpecification.Predictors.Contains(column.Index) || RandomSpecification.Factors.Contains(column.Index)).ToArray();

    private IEnumerable<SpecificationTerm> VisualRandomTerms => RandomSpecification.Terms.Count > 0
        ? RandomSpecification.Terms
        : RandomSpecification.Predictors.Select(column => new SpecificationTerm(SpecificationTermKind.Main, column));
    public IReadOnlyList<string> RandomTerms => authoredRandomTerms
        ? VisualRandomTerms.Select(term => RandomSpecification.TermText(term, Columns)).ToArray()
        : defaults.RandomTerms;
    public string RandomStructure { get => settings.RandomStructure; set => Update(settings.RandomStructure, value, updated => settings.RandomStructure = updated); }
    public string EffectiveRandomStructure
    {
        get
        {
            var count = RandomTerms.Count;
            // Going back to the intercept-only editor restores its simple covariance choice.
            if (count == 0 && RandomIntercept && RandomStructure == "Random Intercept + Slope")
                return "Random Intercept";
            var general = VisualRandomTerms.Any(term => term.Kind != SpecificationTermKind.Main ||
                RandomSpecification.Factors.Contains(term.Column));
            return MixedModelWorkflowPolicy.PromotedRandomStructure(RandomStructure,
                new RegressionEffectModel(includeIntercept: RandomIntercept), general, count);
        }
    }

    internal override string? ValidateInput() =>
        RandomSpecification.Factors.Any(column => !RandomSpecification.Predictors.Contains(column)) ||
        VisualRandomTerms.Any(term => !RandomSpecification.Predictors.Contains(term.Column) ||
            term.Kind == SpecificationTermKind.Interaction && !RandomSpecification.Predictors.Contains(term.OtherColumn))
            ? "lmm.random-stale-term" : null;

    public string FitMethod { get => settings.FitMethod; set => Update(settings.FitMethod, value, updated => settings.FitMethod = updated); }
    public string Inference { get => settings.Inference; set => Update(settings.Inference, value, updated => settings.Inference = updated); }
    public string Optimizer { get => settings.Optimizer; set => Update(settings.Optimizer, value, updated => settings.Optimizer = updated); }
    public string Gradient { get => settings.Gradient; set => Update(settings.Gradient, value, updated => settings.Gradient = updated); }
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Epsilon { get => epsilon; set => SetChoice(ref epsilon, value); }
    public bool RandomIntercept { get => settings.RandomIntercept; set => Update(settings.RandomIntercept, value, updated => settings.RandomIntercept = updated); }
    public bool IterationDetails { get => settings.IterationDetails; set => Update(settings.IterationDetails, value, updated => settings.IterationDetails = updated); }
    public bool Diagnostics { get => report.Diagnostics; set => Update(report.Diagnostics, value, updated => report.Diagnostics = updated); }
    public bool Residuals { get => report.Residuals; set => Update(report.Residuals, value, updated => report.Residuals = updated); }
    public bool RandomCovariance { get => report.RandomCovariance; set => Update(report.RandomCovariance, value, updated => report.RandomCovariance = updated); }
    public bool ResidualCovariance { get => report.ResidualCovariance; set => Update(report.ResidualCovariance, value, updated => report.ResidualCovariance = updated); }
    public bool RandomEffects { get => report.RandomEffects; set => Update(report.RandomEffects, value, updated => report.RandomEffects = updated); }
    public bool ClassInformation { get => report.ClassInformation; set => Update(report.ClassInformation, value, updated => report.ClassInformation = updated); }
    public MixedModelFittingOptions Effective => new(MixedModelWorkflowKind.LMM, EffectiveSettings());

    public bool HasValidIterations => int.TryParse(iterations, NumberStyles.None, CultureInfo.InvariantCulture, out var value) && value > 0;
    public bool HasValidEpsilon => double.TryParse(epsilon, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) &&
        double.IsFinite(value) && value > 0;
    public override bool IsValid => base.IsValid && HasValidIterations && HasValidEpsilon && (RandomIntercept || RandomTerms.Count > 0);
    internal override bool UsePortableErrors => true;

    private void Update<T>(T current, T value, Action<T> assign)
    {
        if (EqualityComparer<T>.Default.Equals(current, value)) return;
        assign(value);
        NotifyChanged();
    }

    internal LmmAnalysisOptions Capture(SpreadsheetModelParseOptions model)
    {
        var options = EffectiveSettings();
        options.FixedIntercept = model.IncludeIntercept;
        options.MaximumIterations = int.Parse(iterations, CultureInfo.InvariantCulture);
        options.Epsilon = double.Parse(epsilon, CultureInfo.InvariantCulture);
        var output = report.Copy();
        output.Alpha = ValidAlpha;
        output.IterationDetails = options.IterationDetails;
        return new(model, Specification.Subject, Specification.Visit < 0 ? null : Specification.Visit, options, output, RandomTerms);
    }

    private MixedModelWorkflowOptions EffectiveSettings()
    {
        var options = settings.Copy();
        options.RandomStructure = EffectiveRandomStructure;
        return options;
    }

    protected override void ClearAdditionalRoles()
    {
        RandomSpecification.ResetRoles();
        authoredRandomTerms = false;
    }

    public override SpreadsheetAnalysisOptions Snapshot() => Capture(Specification.ModelOptions(Columns));

    public override void Reset()
    {
        ResetSpecification();
        Specification.IncludeIntercept = defaults.Model.IncludeIntercept;
        Specification.Missing = defaults.Model.Missing;
        settings = defaults.Options;
        report = defaults.Report;
        (iterations, epsilon) = FormatControls(settings);
        RestoreInheritedAlpha();
        NotifyChanged();
    }

    private static (string Iterations, string Epsilon) FormatControls(MixedModelWorkflowOptions options) =>
        (options.MaximumIterations.ToString(CultureInfo.InvariantCulture),
            options.Epsilon.ToString("R", CultureInfo.InvariantCulture));
}
