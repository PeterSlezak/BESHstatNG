using System.Globalization;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class DiscriminantInputOptionDraft : AnalysisOptionDraft
{
    private readonly DiscriminantInputAnalysisOptions defaults;
    private MultivariateDiscriminantOptions model = new();
    private string group = "", predictors = "", label = "", regularization = "", folds = "", fraction = "", seed = "";
    private readonly List<PriorEntry> priors = [];

    public sealed record PriorEntry(string Label, string Weight);

    public DiscriminantInputOptionDraft(DiscriminantInputAnalysisOptions? defaults = null) : base(0.05)
    {
        this.defaults = (defaults ?? new DiscriminantInputAnalysisOptions()).Copy();
        RestoreDefaults();
    }

    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }
    internal override bool UsePortableErrors => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => defaults.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => defaults.Header;

    public DiscriminantAnalysisMethod Method { get => model.Method; set => Edit(model.Method, value, () => model.Method = value); }
    public ClusterStandardizationMode Scaling { get => model.Standardization; set => Edit(model.Standardization, value, () => model.Standardization = value); }
    public ClusterMissingValuePolicy Missing { get => model.Missing; set => Edit(model.Missing, value, () => model.Missing = value); }
    public DiscriminantPriorMode PriorMode
    {
        get => model.Priors;
        set => Edit(model.Priors, value, () =>
        {
            model.Priors = value;
            priors.Clear();
        });
    }
    public DiscriminantValidationMode ValidationMode { get => model.Validation; set => Edit(model.Validation, value, () => model.Validation = value); }
    public bool Stratified { get => model.Stratified; set => Edit(model.Stratified, value, () => model.Stratified = value); }
    public string Group
    {
        get => group;
        set => Edit(group, value, () => { group = value; priors.Clear(); });
    }
    public string Predictors { get => predictors; set => SetChoice(ref predictors, value); }
    public string Label { get => label; set => SetChoice(ref label, value); }
    public string Folds { get => folds; set => SetChoice(ref folds, value); }
    public string Seed { get => seed; set => SetChoice(ref seed, value); }

    public bool UsesUserPriors => PriorMode == DiscriminantPriorMode.UserSpecified;
    public bool UsesFolds => ValidationMode == DiscriminantValidationMode.KFold;
    public bool UsesHoldout => ValidationMode == DiscriminantValidationMode.Holdout;
    public bool UsesResampling => UsesFolds || UsesHoldout;
    public IReadOnlyList<PriorEntry> Priors => priors.AsReadOnly();

    public string RegularizationText(CultureInfo culture) => LocalNumber(regularization, culture);
    public string FractionText(CultureInfo culture) => LocalNumber(fraction, culture);
    public string PriorWeightText(int index, CultureInfo culture) => LocalNumber(priors[index].Weight, culture);
    public void SetRegularization(string value, CultureInfo culture) => SetChoice(ref regularization, MultivariateOptionNumber.Invariant(value, culture));
    public void SetFraction(string value, CultureInfo culture) => SetChoice(ref fraction, MultivariateOptionNumber.Invariant(value, culture));

    public void AddPrior()
    {
        if (!base.IsValid || !UsesUserPriors) return;
        priors.Add(new("", ""));
        NotifyChanged();
    }

    public void RemovePrior(int index)
    {
        if (!base.IsValid || !UsesUserPriors) return;
        if (index < 0 || index >= priors.Count) return;
        priors.RemoveAt(index);
        NotifyChanged();
    }

    public void SetPriorLabel(int index, string value)
    {
        if (!base.IsValid || !UsesUserPriors) return;
        if (index < 0 || index >= priors.Count) return;
        Edit(priors[index].Label, value, () => priors[index] = priors[index] with { Label = value });
    }

    public void SetPriorWeight(int index, string value, CultureInfo culture)
    {
        if (!base.IsValid || !UsesUserPriors) return;
        if (index < 0 || index >= priors.Count) return;
        var normalized = MultivariateOptionNumber.Invariant(value, culture);
        Edit(priors[index].Weight, normalized, () => priors[index] = priors[index] with { Weight = normalized });
    }

    // The state changes source revision when a captured source or its headings change.
    internal override void InvalidateInput() => priors.Clear();

    public string? ErrorKey => OptionsError(defaults.Header, out _);
    public override bool IsValid => base.IsValid && ErrorKey is null;

    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        if (!base.IsValid || OptionsError(header, out var options) is not null)
            throw new InvalidOperationException("The discriminant inputs are invalid.");
        return options;
    }

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns, defaults.Header);

    public override void Reset()
    {
        RestoreDefaults();
        NotifyChanged();
    }

    private void RestoreDefaults()
    {
        model = defaults.Model.Copy();
        group = Invariant(defaults.GroupingColumnIndex + 1);
        label = Invariant(defaults.LabelColumnIndex + 1);
        predictors = defaults.PredictorColumnIndices is { } ordered
            ? string.Join(", ", ordered.Select(index => Invariant(index + 1))) : "";
        regularization = Invariant(model.Regularization);
        folds = Invariant(model.Folds);
        fraction = Invariant(model.HoldoutFraction);
        seed = model.Seed == int.MinValue ? "" : Invariant(model.Seed);
        priors.Clear();
        if (defaults.UserPriors is { } supplied)
            priors.AddRange(supplied.Entries.Select(entry => new PriorEntry(
                DiscriminantAnalysis.NormalizeGroupLabel(entry.SourceValue), Invariant(entry.Weight))));
    }

    private string? OptionsError(SpreadsheetHeaderMode header, out DiscriminantInputAnalysisOptions options)
    {
        options = new() { Header = header, Model = model.Copy(), ConfiguredSeed = defaults.ConfiguredSeed };
        if (!TryPosition(group, out int groupPosition)) return "discriminant.group-column";
        if (!TryPosition(label, out int labelPosition) || (labelPosition > 0 && labelPosition == groupPosition)) return "discriminant.label-column";
        options.GroupingColumnIndex = groupPosition - 1;
        options.LabelColumnIndex = labelPosition - 1;
        if (!MultivariateInputColumnPositions.TryParseList(predictors, out var ordered) ||
            ordered?.Any(index => index == groupPosition - 1 || index == labelPosition - 1) == true)
            return "discriminant.predictor-columns";
        options.PredictorColumnIndices = ordered;
        var ridge = defaults.Model.Regularization;
        if (!string.IsNullOrWhiteSpace(regularization) && !TryNumber(regularization, out ridge)) return "discriminant.regularization";
        options.Model.Regularization = ridge;
        if (UsesFolds)
        {
            if (!TryInteger(folds, out var count)) return "discriminant.folds";
            options.Model.Folds = count;
        }
        else options.Model.Folds = defaults.Model.Folds;
        if (UsesHoldout)
        {
            if (!TryNumber(fraction, out var holdout)) return "discriminant.holdout";
            options.Model.HoldoutFraction = holdout;
        }
        else options.Model.HoldoutFraction = defaults.Model.HoldoutFraction;
        options.Model.Seed = int.MinValue;
        options.Model.Stratified = UsesResampling && model.Stratified;
        if (UsesResampling && !string.IsNullOrWhiteSpace(seed))
        {
            if (!TryInteger(seed, out var value) || value == int.MinValue) return "ClusterInvalidSeed";
            options.Model.Seed = value;
        }
        if (UsesUserPriors && priors.Count > 0)
        {
            var labels = new object[priors.Count];
            var weights = new double[priors.Count];
            for (int i = 0; i < priors.Count; i++)
            {
                if (string.IsNullOrWhiteSpace(priors[i].Label)) return "discriminant.prior-label";
                if (!TryNumber(priors[i].Weight, out weights[i]) || weights[i] <= 0) return "discriminant.prior-weight";
                labels[i] = priors[i].Label;
            }
            options.UserPriors = MultivariateUserPriorIntent.FromEntries(labels, weights);
        }
        return DiscriminantInputApplicationService.ValidateOptions(options).Issues.FirstOrDefault()?.Code;
    }

    private void Edit<T>(T current, T updated, Action apply)
    {
        if (!base.IsValid || EqualityComparer<T>.Default.Equals(current, updated)) return;
        apply();
        NotifyChanged();
    }

    private static bool TryPosition(string text, out int value) =>
        TryInteger(text, out value) && value >= 0 && value <= SpreadsheetRangeAddress.ExcelMaxColumns;

    private static bool TryInteger(string text, out int value) =>
        int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out value);

    private static bool TryNumber(string text, out double value) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value);

    private static string LocalNumber(string text, CultureInfo culture) =>
        TryNumber(text, out var value) ? MultivariateOptionNumber.Display(value, culture) : text;

    private static string Invariant(int value) => value.ToString(CultureInfo.InvariantCulture);
    private static string Invariant(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    internal static string ChoiceKey<T>(T value) where T : struct, Enum => ((Enum)value) switch
    {
        ClusterStandardizationMode.None or DiscriminantValidationMode.None => "ClusterNone",
        ClusterStandardizationMode or ClusterMissingValuePolicy => "ClusterChoice" + value,
        _ => "DiscriminantChoice" + value
    };
}
