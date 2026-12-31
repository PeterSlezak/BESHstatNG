using System.Globalization;
using BESHStatNG.Core.CausalInference;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class PsmOptionDraft(double alpha) : AnalysisOptionDraft(alpha)
{
    internal const int MaximumTerms = 64;
    private const int MaximumReferenceSuggestions = 64;
    private const int MaximumSuggestedReferenceColumns = 32;
    internal sealed record TermDraft(int Id, PsmModelTermKind Kind, string Columns, string Degree);

    private PsmAnalysisOptions options = new();
    private readonly List<TermDraft> terms = [];
    private readonly Dictionary<int, string> categoryReferences = new();
    private readonly Dictionary<int, string[]> referenceSuggestions = new();
    private int nextTermId;
    private string treatment = "1", treatedLabel = "", covariates = "", categorical = "";
    private string outcome = "", score = "", id = "", exact = "";
    private string ratio = "1", seed = "12345", iterations = "100";
    private string tolerance = "0.0000001", ridge = "0.0000001";
    private string caliper = "", lowerTrim = "0", upperTrim = "1", strata = "5", cemBins = "5", overlapBins = "20";
    private string threshold = "0.1", extreme = "10", maxGamma = "3", gammaStep = "0.1", bootstrap = "", bootstrapSeed = "12345";

    protected override bool AlphaRequired => false;
    internal override bool UsePortableErrors => true;
    public override bool IsValid => base.IsValid && ErrorKey is null;
    public string Treatment { get => treatment; set => SetChoice(ref treatment, value); }
    public string TreatedLabel { get => treatedLabel; set => SetChoice(ref treatedLabel, value); }
    public string Covariates { get => covariates; set => SetChoice(ref covariates, value); }
    public string Categorical
    {
        get => categorical;
        set
        {
            if (categorical == value) return;
            categorical = value;
            if (TryColumns(value, out var selected))
                foreach (var column in categoryReferences.Keys.Except(selected).ToArray()) categoryReferences.Remove(column);
            NotifyChanged();
        }
    }
    public string Outcome { get => outcome; set => SetChoice(ref outcome, value); }
    public string Score { get => score; set => SetChoice(ref score, value); }
    public string Id { get => id; set => SetChoice(ref id, value); }
    public string Exact { get => exact; set => SetChoice(ref exact, value); }
    public string Ratio { get => ratio; set => SetChoice(ref ratio, value); }
    public string Seed { get => seed; set => SetChoice(ref seed, value); }
    public string Iterations { get => iterations; set => SetChoice(ref iterations, value); }
    public string Strata { get => strata; set => SetChoice(ref strata, value); }
    public string CemBins { get => cemBins; set => SetChoice(ref cemBins, value); }
    public string OverlapBins { get => overlapBins; set => SetChoice(ref overlapBins, value); }
    public string Bootstrap { get => bootstrap; set => SetChoice(ref bootstrap, value); }
    public string BootstrapSeed { get => bootstrapSeed; set => SetChoice(ref bootstrapSeed, value); }

    public PsmScoreMethod ScoreMethod
    {
        get => options.ScoreMethod;
        set => Set(options.ScoreMethod, value, () =>
        {
            options.ScoreMethod = value;
            if (value == PsmScoreMethod.Supplied) options.RefitAfterTrimming = false;
        });
    }
    public PsmSuppliedProbabilityArm SuppliedProbabilityArm
    {
        get => options.SuppliedProbabilityArm;
        set => Set(options.SuppliedProbabilityArm, value, () => options.SuppliedProbabilityArm = value);
    }
    public PsmBackendRunMethod Method
    {
        get => options.Method;
        set => Set(options.Method, value, () =>
        {
            options.Method = value;
            if (!PsmMethodCapabilities.SupportsEstimand(value, options.Estimand)) options.Estimand = PsmEstimand.ATT;
        });
    }
    public PsmEstimand Estimand { get => options.Estimand; set => Set(options.Estimand, value, () => options.Estimand = value); }
    public PsmDistanceMetric Distance
    {
        get => options.Distance;
        set => Set(options.Distance, value, () =>
        {
            options.Distance = value;
            if (PsmControlIntent.NeedsCaliperDefault(value, options.CaliperScale))
            {
                options.CaliperScale = PsmCaliperScale.StandardizedLogitPropensityScore;
                caliper = PsmSelectionDefaults.MahalanobisCaliper.ToString("R", CultureInfo.InvariantCulture);
            }
        });
    }
    public PsmCaliperScale CaliperScale { get => options.CaliperScale; set => Set(options.CaliperScale, value, () => options.CaliperScale = value); }
    public PsmCommonSupportMode CommonSupport { get => options.CommonSupport; set => Set(options.CommonSupport, value, () => options.CommonSupport = value); }
    public PsmMatchingOrder Order { get => options.Order; set => Set(options.Order, value, () => options.Order = value); }
    public bool Reverse { get => options.ReverseTreatment; set => Set(options.ReverseTreatment, value, () => options.ReverseTreatment = value); }
    public bool Replacement { get => options.Replacement; set => Set(options.Replacement, value, () => options.Replacement = value); }
    public bool Intercept { get => options.Intercept; set => Set(options.Intercept, value, () => options.Intercept = value); }
    public bool Standardize { get => options.Standardize; set => Set(options.Standardize, value, () => options.Standardize = value); }
    public bool IncludeDesignMatrix { get => options.IncludeDesignMatrix; set => Set(options.IncludeDesignMatrix, value, () => options.IncludeDesignMatrix = value); }
    public bool RefitAfterTrimming { get => options.RefitAfterTrimming; set => Set(options.RefitAfterTrimming, value, () => options.RefitAfterTrimming = value); }
    public bool Normalize { get => options.Normalize; set => Set(options.Normalize, value, () => options.Normalize = value); }
    public bool IncludeOverlap { get => options.IncludeOverlap; set => Set(options.IncludeOverlap, value, () => options.IncludeOverlap = value); }
    public bool IncludeBalance { get => options.IncludeBalance; set => Set(options.IncludeBalance, value, () => options.IncludeBalance = value); }
    public bool IncludeWeights { get => options.IncludeWeightDiagnostics; set => Set(options.IncludeWeightDiagnostics, value, () => options.IncludeWeightDiagnostics = value); }
    public bool IncludeLove { get => options.IncludeLovePlot; set => Set(options.IncludeLovePlot, value, () => options.IncludeLovePlot = value); }
    public bool IncludeAipw { get => options.IncludeAipw; set => Set(options.IncludeAipw, value, () => options.IncludeAipw = value); }
    public bool IncludeSensitivity { get => options.IncludeSensitivity; set => Set(options.IncludeSensitivity, value, () => options.IncludeSensitivity = value); }
    public PsmSensitivityAlternative SensitivityAlternative
    {
        get => options.SensitivityAlternative;
        set => Set(options.SensitivityAlternative, value, () => options.SensitivityAlternative = value);
    }
    public bool Supplied => ScoreMethod == PsmScoreMethod.Supplied;
    public PsmControlIntent Intent => new(Method, Estimand, ScoreMethod);
    public bool CanUseExact => Method != PsmBackendRunMethod.WeightingOnly;
    public bool CanRefit => !Supplied && TryTrim(out var lo, out var hi) && (lo != 0 || hi != 1);
    public bool CanBootstrap => Method == PsmBackendRunMethod.WeightingOnly && !string.IsNullOrWhiteSpace(Outcome);
    public bool CanAipw => CanBootstrap && CommonSupport == PsmCommonSupportMode.None && TryTrim(out var lo, out var hi) && lo == 0 && hi == 1;
    public bool CanUseSensitivity => !string.IsNullOrWhiteSpace(Outcome) &&
        (Intent.OptimalPair || Intent.NearestNeighbor && !Replacement && TryInteger(Ratio, out var k) && k == 1);

    public string ToleranceText(CultureInfo culture) => LocalNumber(tolerance, culture);
    public string RidgeText(CultureInfo culture) => LocalNumber(ridge, culture);
    public void SetTolerance(string text, CultureInfo culture) => SetChoice(ref tolerance, InvariantNumber(text, culture));
    public void SetRidge(string text, CultureInfo culture) => SetChoice(ref ridge, InvariantNumber(text, culture));
    public string CaliperText(CultureInfo culture) => LocalNumber(caliper, culture);
    public string LowerTrimText(CultureInfo culture) => LocalNumber(lowerTrim, culture);
    public string UpperTrimText(CultureInfo culture) => LocalNumber(upperTrim, culture);
    public void SetCaliper(string value, CultureInfo culture) => SetChoice(ref caliper, InvariantNumber(value, culture));
    public void SetLowerTrim(string value, CultureInfo culture) => ChangeTrim(ref lowerTrim, value, culture);
    public void SetUpperTrim(string value, CultureInfo culture) => ChangeTrim(ref upperTrim, value, culture);
    public string ThresholdText(CultureInfo culture) => LocalNumber(threshold, culture);
    public string ExtremeText(CultureInfo culture) => LocalNumber(extreme, culture);
    public string MaxGammaText(CultureInfo culture) => LocalNumber(maxGamma, culture);
    public string GammaStepText(CultureInfo culture) => LocalNumber(gammaStep, culture);
    public void SetThreshold(string value, CultureInfo culture) => SetChoice(ref threshold, InvariantNumber(value, culture));
    public void SetExtreme(string value, CultureInfo culture) => SetChoice(ref extreme, InvariantNumber(value, culture));
    public void SetMaxGamma(string value, CultureInfo culture) => SetChoice(ref maxGamma, InvariantNumber(value, culture));
    public void SetGammaStep(string value, CultureInfo culture) => SetChoice(ref gammaStep, InvariantNumber(value, culture));

    internal IReadOnlyList<TermDraft> Terms => terms;
    internal bool CanAddTerm => terms.Count < MaximumTerms;
    internal int[] CategoricalColumns => TryColumns(Categorical, out var columns) ? columns : [];

    internal void AddTerm(PsmModelTermKind kind)
    {
        if (!CanAddTerm) return;
        terms.Add(new(++nextTermId, kind, "", "2"));
        NotifyChanged();
    }

    internal void ChangeTerm(TermDraft term)
    {
        var index = terms.FindIndex(existing => existing.Id == term.Id);
        if (index < 0 || terms[index] == term) return;
        terms[index] = term;
        NotifyChanged();
    }

    internal void RemoveTerm(int id)
    {
        if (terms.RemoveAll(term => term.Id == id) > 0) NotifyChanged();
    }

    internal string ReferenceLevel(int column) => categoryReferences.GetValueOrDefault(column, "");
    internal IReadOnlyList<string> ReferenceSuggestions(int column) => referenceSuggestions.GetValueOrDefault(column, []);

    internal void SetReferenceLevel(int column, string value)
    {
        if (ReferenceLevel(column) == value) return;
        if (value.Length == 0) categoryReferences.Remove(column);
        else categoryReferences[column] = value;
        NotifyChanged();
    }

    internal void CaptureReferenceLevels(SpreadsheetRangeData source, bool header, CultureInfo culture)
    {
        referenceSuggestions.Clear();
        if (Supplied) return;
        var firstDataRow = header ? 1 : 0;
        foreach (var column in CategoricalColumns.Where(column => column < source.ColumnCount).Take(MaximumSuggestedReferenceColumns))
        {
            var levels = new HashSet<string>(StringComparer.Ordinal);
            for (var row = firstDataRow; row < source.Rows.Count && levels.Count < MaximumReferenceSuggestions; row++)
            {
                var cells = source.Rows[row];
                if (cells is null || column >= cells.Count || cells[column] is not { } cell) continue;
                var label = cell.Kind switch
                {
                    SpreadsheetCellKind.Text => cell.TextValue,
                    SpreadsheetCellKind.Bool => cell.BooleanValue ? "TRUE" : "FALSE",
                    SpreadsheetCellKind.Number when double.IsFinite(cell.NumberValue) => cell.NumberValue.ToString("R", culture),
                    _ => null
                };
                if (label is { Length: > 0 and <= 256 }) levels.Add(label);
            }
            referenceSuggestions[column] = levels.Order(StringComparer.Ordinal).ToArray();
        }
    }

    internal override void InvalidateInput() => referenceSuggestions.Clear();

    private void ChangeTrim(ref string current, string value, CultureInfo culture)
    {
        var next = InvariantNumber(value, culture);
        if (current == next) return;
        current = next;
        if (TryTrim(out var lo, out var hi) && lo == 0 && hi == 1) options.RefitAfterTrimming = false;
        NotifyChanged();
    }

    private bool TryTrim(out double lo, out double hi)
    {
        var lower = TryNumber(lowerTrim, out lo);
        var upper = TryNumber(upperTrim, out hi);
        return lower && upper && lo is >= 0 and < .5 && hi is > .5 and <= 1;
    }

    public string? ErrorKey
    {
        get
        {
            if (!TryColumn(Treatment, false, out _) || !TryColumn(Outcome, true, out _) ||
                !TryColumn(Id, true, out _) || Supplied && !TryColumn(Score, false, out _) ||
                !TryColumns(Covariates, out var xs) || !TryColumns(Categorical, out var categories) || CanUseExact && !TryColumns(Exact, out _))
                return "ColumnsError";
            if (Intent.NearestNeighbor && (!TryInteger(Ratio, out var k) || k < 1 || !TryInteger(Seed, out _)))
                return "MatchingError";
            if (Intent.Matching && (PsmControlIntent.NeedsCaliperDefault(Distance, CaliperScale) ||
                    CaliperScale != PsmCaliperScale.None && (!TryNumber(caliper, out var width) || width < 0)))
                return "CaliperError";
            if (!TryTrim(out _, out _)) return "TrimError";
            if (!Supplied && !TryModelTerms(xs, categories, out _)) return "TermsError";
            if (!Supplied && Intercept && categoryReferences.Values.Any(value => value.Length > 32_767)) return "ReferenceError";
            if (Intent.Subclassification && !TryBins(Strata, out _) ||
                    Intent.Cem && !TryBins(CemBins, out _) || IncludeOverlap && !TryBins(OverlapBins, out _))
                return "BinsError";
            if ((IncludeBalance || IncludeLove) && (!TryNumber(threshold, out var smd) || smd <= 0) ||
                    IncludeWeights && (!TryNumber(extreme, out var cutoff) || cutoff <= 0))
                return "DiagnosticsError";
            if (CanUseSensitivity && IncludeSensitivity && (!TryNumber(maxGamma, out var gamma) || gamma < 1 ||
                    !TryNumber(gammaStep, out var step) || step <= 0 || 1 + step == 1 || (gamma - 1) / step > 1000))
                return "SensitivityError";
            if (CanBootstrap && !string.IsNullOrWhiteSpace(Bootstrap) && (!TryBins(Bootstrap, out _) || !TryInteger(BootstrapSeed, out _)))
                return "BootstrapError";
            if (!Supplied && (!TryInteger(Iterations, out var max) || max < 1 ||
                !TryNumber(tolerance, out var stop) || stop <= 0 || !TryNumber(ridge, out var penalty) || penalty < 0))
                return "ModelError";
            return null;
        }
    }

    public PsmAnalysisOptions Capture(bool header, string culture)
    {
        if (!IsValid) throw new InvalidOperationException("The propensity matching options are invalid.");
        TryColumn(Treatment, false, out var t);
        TryColumn(Outcome, true, out var y);
        TryColumn(Id, true, out var subject);
        TryColumn(Score, true, out var p);
        TryColumns(Covariates, out var xs);
        TryColumns(Categorical, out var categories);
        TryColumns(Exact, out var strata);
        TryInteger(Ratio, out var k);
        TryInteger(Seed, out var matchingSeed);
        TryInteger(Iterations, out var max);
        TryNumber(tolerance, out var stop);
        TryNumber(ridge, out var penalty);
        TryNumber(caliper, out var width);
        TryTrim(out var lo, out var hi);
        TryBins(Strata, out var count);
        TryBins(CemBins, out var bins);
        TryBins(OverlapBins, out var displayBins);
        TryNumber(threshold, out var smd);
        TryNumber(extreme, out var cutoff);
        TryNumber(maxGamma, out var gamma);
        TryNumber(gammaStep, out var step);
        TryBins(Bootstrap, out var resamples);
        TryInteger(BootstrapSeed, out var resamplingSeed);
        TryModelTerms(xs, categories, out var modelTerms);
        var intent = Intent;
        return new()
        {
            Header = header ? SpreadsheetHeaderMode.Required : SpreadsheetHeaderMode.None,
            TreatmentColumn = t, TreatedText = TreatedLabel, ReverseTreatment = Reverse,
            Covariates = xs.Length == 0 ? null : xs, CategoricalCovariates = categories,
            OutcomeColumn = y, IdColumn = subject, ScoreColumn = Supplied ? p : -1, ExactColumns = CanUseExact ? strata : [],
            Method = Method, ScoreMethod = ScoreMethod, Estimand = Estimand,
            SuppliedProbabilityArm = Supplied ? SuppliedProbabilityArm : PsmSuppliedProbabilityArm.FinalTreated,
            AdditionalTerms = Supplied ? [] : modelTerms,
            CategoryReferences = Supplied || !Intercept ? [] : categoryReferences.OrderBy(item => item.Key)
                .Select(item => new PsmCategoryReference { Column = item.Key, Level = item.Value }).ToArray(),
            IncludeDesignMatrix = !Supplied && IncludeDesignMatrix,
            RefitAfterTrimming = CanRefit && RefitAfterTrimming,
            Distance = intent.Matching ? Distance : PsmDistanceMetric.PropensityScore,
            Order = intent.NearestNeighbor ? Order : PsmMatchingOrder.AsInput,
            Ratio = intent.NearestNeighbor ? k : 1, Seed = intent.NearestNeighbor ? matchingSeed : 12345,
            Replacement = intent.NearestNeighbor && Replacement, Intercept = Supplied || Intercept, Standardize = Supplied || Standardize,
            CaliperScale = intent.Matching ? CaliperScale : PsmCaliperScale.None,
            Caliper = intent.Matching && CaliperScale != PsmCaliperScale.None ? width : null,
            CommonSupport = CommonSupport, LowerTrim = lo, UpperTrim = hi,
            Strata = intent.Subclassification ? count : PsmSelectionDefaults.Strata,
            CemBins = intent.Cem ? bins : PsmSelectionDefaults.CemBins,
            Normalize = Normalize, IncludeOverlap = IncludeOverlap,
            OverlapBins = IncludeOverlap ? displayBins : PsmSelectionDefaults.OverlapBins,
            IncludeBalance = IncludeBalance, IncludeWeightDiagnostics = IncludeWeights, IncludeLovePlot = IncludeLove,
            IncludeAipw = CanAipw && IncludeAipw, IncludeSensitivity = CanUseSensitivity && IncludeSensitivity,
            SmdThreshold = IncludeBalance || IncludeLove ? smd : PsmSelectionDefaults.SmdThreshold,
            ExtremeWeightCutoff = IncludeWeights ? cutoff : PsmSelectionDefaults.ExtremeWeightCutoff,
            MaxGamma = gamma, GammaStep = step, SensitivityAlternative = SensitivityAlternative,
            BootstrapReplicates = CanBootstrap ? resamples : 0, BootstrapSeed = resamplingSeed,
            MaxIterations = Supplied ? PsmSelectionDefaults.MaximumIterations : max,
            Tolerance = Supplied ? PsmSelectionDefaults.LogisticTolerance : stop,
            Ridge = Supplied ? PsmSelectionDefaults.LogisticRidgePenalty : penalty, Culture = culture
        };
    }

    public override SpreadsheetAnalysisOptions Snapshot() => Capture(true, "en");

    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation,
        SpreadsheetHeaderMode header) => Capture(header == SpreadsheetHeaderMode.Required, "en");

    public override void Reset()
    {
        options = new();
        terms.Clear();
        categoryReferences.Clear();
        referenceSuggestions.Clear();
        treatment = "1"; treatedLabel = covariates = categorical = outcome = score = id = exact = "";
        ratio = "1"; seed = "12345"; iterations = "100";
        tolerance = "0.0000001"; ridge = "0.0000001";
        caliper = ""; lowerTrim = "0"; upperTrim = "1"; strata = cemBins = "5"; overlapBins = "20";
        threshold = "0.1"; extreme = "10"; maxGamma = "3"; gammaStep = "0.1"; bootstrap = ""; bootstrapSeed = "12345";
        NotifyChanged();
    }

    private bool TryModelTerms(int[] covariates, int[] categories, out PsmModelTerm[] values)
    {
        values = [];
        var parsed = new List<PsmModelTerm>(terms.Count);
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var term in terms)
        {
            if (!TryColumns(term.Columns, out var columns) || covariates.Length > 0 && columns.Except(covariates).Any()) return false;
            var degree = 2;
            if (term.Kind == PsmModelTermKind.Polynomial)
            {
                if (columns.Length != 1 || categories.Contains(columns[0]) || !TryInteger(term.Degree, out degree) || degree is < 2 or > 6) return false;
            }
            else if (term.Kind != PsmModelTermKind.Interaction || columns.Length is < 2 or > 4) return false;
            Array.Sort(columns);
            if (!seen.Add(FormattableString.Invariant($"{term.Kind}:{string.Join(',', columns)}:{degree}"))) return false;
            parsed.Add(new() { Kind = term.Kind, Columns = columns, Degree = degree });
        }
        values = parsed.ToArray();
        return true;
    }

    private void Set<T>(T before, T after, Action update)
    {
        if (EqualityComparer<T>.Default.Equals(before, after)) return;
        update();
        NotifyChanged();
    }

    private static bool TryColumn(string value, bool optional, out int index)
    {
        index = -1;
        if (optional && string.IsNullOrWhiteSpace(value)) return true;
        if (!TryInteger(value, out var number) || number is < 1 or > 16_384) return false;
        index = number - 1;
        return true;
    }

    private static bool TryColumns(string value, out int[] columns)
    {
        var parsed = new List<int>();
        columns = [];
        if (string.IsNullOrWhiteSpace(value)) return true;
        foreach (var token in value.Split([',', ';', ' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            if (!TryColumn(token, false, out var index)) return false;
            parsed.Add(index);
        }
        columns = parsed.ToArray();
        return columns.Length > 0 && columns.Distinct().Count() == columns.Length;
    }

    private static bool TryInteger(string value, out int number) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out number);

    private static bool TryBins(string value, out int number) => TryInteger(value, out number) && number is >= 2 and <= 1000;

    private static bool TryNumber(string value, out double number) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out number) && double.IsFinite(number);

    private static string LocalNumber(string value, CultureInfo culture) =>
        TryNumber(value, out var number) ? number.ToString("R", culture) : value;

    private static string InvariantNumber(string value, CultureInfo culture) =>
        double.TryParse(value, NumberStyles.Float, culture, out var number) && double.IsFinite(number)
            ? number.ToString("R", CultureInfo.InvariantCulture) : value;
}
