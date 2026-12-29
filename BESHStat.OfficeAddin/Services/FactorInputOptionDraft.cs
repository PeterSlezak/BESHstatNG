using System.Globalization;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class FactorInputOptionDraft : AnalysisOptionDraft
{
    private readonly MultivariateFactorOptions defaults;
    private readonly SpreadsheetHeaderMode defaultHeader;
    private readonly string defaultVariables;
    private FactorAnalysisMatrixType matrix;
    private FactorAnalysisExtractionMethod extraction;
    private FactorAnalysisRetentionMethod retention;
    private FactorAnalysisRotationMethod rotation;
    private FactorAnalysisScoreMethod scores;
    private FactorAnalysisCommunalityInitialization communality;
    private FactorAnalysisMissingValuePolicy missing;
    private bool kaiser;
    private string iterations = "";
    private string tolerance = "";
    private string promax = "";
    private string variables = "";
    private readonly Dictionary<FactorAnalysisRetentionMethod, string> retentionValues = new();

    public FactorInputOptionDraft() : this(new()) { }

    public FactorInputOptionDraft(FactorInputAnalysisOptions defaults) : base(0.05)
    {
        this.defaults = defaults.Model.Copy();
        defaultHeader = defaults.Header;
        defaultVariables = defaults.Variables is null ? "" : string.Join(",",
            defaults.Variables.Select(index => (index + 1).ToString(CultureInfo.InvariantCulture)));
        ResetFields();
    }

    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }
    internal override bool UsePortableErrors => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => defaultHeader;
    internal override SpreadsheetHeaderMode ResetInputHeader => defaultHeader;

    public FactorAnalysisMatrixType Matrix { get => matrix; set => SetChoice(ref matrix, value); }
    public FactorAnalysisExtractionMethod Extraction { get => extraction; set => SetChoice(ref extraction, value); }
    public FactorAnalysisRetentionMethod Retention { get => retention; set => SetChoice(ref retention, value); }
    public FactorAnalysisRotationMethod Rotation { get => rotation; set => SetChoice(ref rotation, value); }
    public FactorAnalysisScoreMethod Scores { get => scores; set => SetChoice(ref scores, value); }
    public FactorAnalysisCommunalityInitialization Communality { get => communality; set => SetChoice(ref communality, value); }
    public FactorAnalysisMissingValuePolicy Missing { get => missing; set => SetChoice(ref missing, value); }
    public bool Kaiser { get => kaiser; set => SetFlag(ref kaiser, value); }
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Variables { get => variables; set => SetChoice(ref variables, value); }
    public bool ShowCommunality => FactorInputApplicationService.UsesCommunality(extraction);
    public bool ShowKaiser => FactorInputApplicationService.UsesKaiser(rotation);
    public bool ShowPromax => FactorInputApplicationService.UsesPromax(rotation);

    public void SetRetentionValue(string text, CultureInfo culture)
    {
        if (!retentionValues.TryGetValue(retention, out var previous)) return;
        var normalized = MultivariateOptionNumber.Invariant(text, culture);
        if (previous == normalized) return;
        retentionValues[retention] = normalized;
        NotifyChanged();
    }

    public string LocalRetentionValue(CultureInfo culture) => LocalNumber(retentionValues.GetValueOrDefault(retention, ""), culture);
    public void SetTolerance(string text, CultureInfo culture) => SetChoice(ref tolerance, MultivariateOptionNumber.Invariant(text, culture));
    public string LocalTolerance(CultureInfo culture) => LocalNumber(tolerance, culture);
    public void SetPromaxPower(string text, CultureInfo culture) => SetChoice(ref promax, MultivariateOptionNumber.Invariant(text, culture));
    public string LocalPromaxPower(CultureInfo culture) => LocalNumber(promax, culture);

    public IReadOnlyList<string> OptionIssues
    {
        get
        {
            var issues = FactorInputApplicationService.ValidateModelOptions(ModelSnapshot()).Issues.Select(issue => issue.Code).ToList();
            if (!MultivariateInputColumnPositions.TryParseList(variables, out _)) issues.Add("FactorIssueVariables");
            return issues;
        }
    }

    public override bool IsValid => base.IsValid && OptionIssues.Count == 0;
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        if (!IsValid || !MultivariateInputColumnPositions.TryParseList(variables, out var columns)) throw new InvalidOperationException("The factor analysis options are invalid.");
        return new FactorInputAnalysisOptions { Header = header, Variables = columns, Model = ModelSnapshot() };
    }
    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns, defaultHeader);

    public override void Reset()
    {
        ResetFields();
        NotifyChanged();
    }

    private void ResetFields()
    {
        matrix = defaults.MatrixType;
        extraction = defaults.Extraction;
        retention = defaults.Retention;
        rotation = defaults.Rotation;
        scores = defaults.Scores;
        communality = defaults.Communality;
        missing = defaults.Missing;
        kaiser = defaults.KaiserNormalization;
        iterations = defaults.MaximumIterations.ToString(CultureInfo.InvariantCulture);
        tolerance = Invariant(defaults.Epsilon);
        promax = Invariant(defaults.PromaxPower);
        variables = defaultVariables;
        retentionValues[FactorAnalysisRetentionMethod.Fixed] = "2";
        retentionValues[FactorAnalysisRetentionMethod.Eigenvalue] = "1";
        retentionValues[FactorAnalysisRetentionMethod.Variance] = "70";
        retentionValues[retention] = Invariant(defaults.RetentionValue);
    }

    private MultivariateFactorOptions ModelSnapshot() => FactorInputApplicationService.NormalizeOptions(new MultivariateFactorOptions
    {
        MatrixType = matrix,
        Extraction = extraction,
        Retention = retention,
        RetentionValue = Number(retentionValues.GetValueOrDefault(retention, "")),
        Rotation = rotation,
        Scores = scores,
        Communality = communality,
        Missing = missing,
        KaiserNormalization = kaiser,
        MaximumIterations = int.TryParse(iterations, NumberStyles.Integer, CultureInfo.InvariantCulture, out var count) ? count : 0,
        Epsilon = Number(tolerance),
        PromaxPower = Number(promax)
    });

    private static double Number(string value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : double.NaN;

    private static string Invariant(double value) => MultivariateOptionNumber.Display(value, CultureInfo.InvariantCulture);

    private static string LocalNumber(string entry, CultureInfo culture)
    {
        var value = Number(entry);
        return double.IsFinite(value) ? MultivariateOptionNumber.Display(value, culture) : entry;
    }
}
