using BESHStatNG.Core;
using BESHStatNG.Core.regression;

namespace BESHStat.OfficeAddin.Services;

public sealed class StepwiseOptionDraft
{
    private bool enabled, customStart, fullTrace;
    private StepwiseDirection direction;
    private StepwiseCriterion criterion;
    private double penalty = 2, entry = .05, removal = .10;
    private int maximumSteps = 1000, fitBudget = 1000;
    private readonly HashSet<string> forced = new(StringComparer.Ordinal), start = new(StringComparer.Ordinal);
    private readonly Action changed;

    internal StepwiseOptionDraft(Action changed) => this.changed = changed;

    public bool Enabled
    {
        get => enabled;
        set
        {
            if (enabled == value) return;
            if (!value) Reset();
            else enabled = true;
            changed();
        }
    }

    public StepwiseDirection Direction { get => direction; set => Set(ref direction, value); }
    public StepwiseCriterion Criterion { get => criterion; set => Set(ref criterion, value); }
    public double Penalty { get => penalty; set => Set(ref penalty, value); }
    public double Entry { get => entry; set => Set(ref entry, value); }
    public double Removal { get => removal; set => Set(ref removal, value); }
    public int MaximumSteps { get => maximumSteps; set => Set(ref maximumSteps, value); }
    public int FitBudget { get => fitBudget; set => Set(ref fitBudget, value); }
    public bool FullTrace { get => fullTrace; set => Set(ref fullTrace, value); }
    public bool CustomStart
    {
        get => customStart;
        set
        {
            if (customStart == value) return;
            start.Clear();
            customStart = value;
            changed();
        }
    }

    internal void Reset()
    {
        enabled = customStart = fullTrace = false;
        direction = StepwiseDirection.Forward;
        criterion = StepwiseCriterion.Aic;
        penalty = 2;
        entry = .05;
        removal = .10;
        maximumSteps = fitBudget = 1000;
        forced.Clear();
        start.Clear();
    }

    internal void Reconcile(IReadOnlyList<string> ids)
    {
        forced.IntersectWith(ids);
        start.IntersectWith(ids);
    }

    public bool Forced(string id) => forced.Contains(id);
    public bool Starting(string id) => Forced(id) || (customStart ? start.Contains(id) : direction != StepwiseDirection.Forward);

    public void SetForced(string id, bool value) => SetTerm(forced, id, value);
    public void SetStarting(string id, bool value) => SetTerm(start, id, value);

    internal StepwiseOptions? Snapshot() => enabled ? new(direction, criterion, forced, customStart ? start.Union(forced) : null,
        penalty, entry, removal, maximumSteps, fitBudget, fullTrace) : null;

    internal bool IsValid
    {
        get
        {
            try { Snapshot(); return true; }
            catch (ArgumentException) { return false; }
        }
    }

    private void Set<T>(ref T field, T value)
    {
        if (EqualityComparer<T>.Default.Equals(field, value)) return;
        field = value;
        changed();
    }

    private void SetTerm(HashSet<string> scope, string id, bool value)
    {
        if (value ? scope.Add(id) : scope.Remove(id)) changed();
    }
}

public sealed record StepwiseTermChoice(string Id, string Caption)
{
    internal static IReadOnlyList<StepwiseTermChoice> ForDraft(SpecificationDraft spec, IReadOnlyList<SpecificationColumn> columns)
    {
        var predictors = spec.Predictors.ToArray();
        if (predictors.Length == 0 || predictors.Distinct().Count() != predictors.Length ||
            predictors.Any(i => i < 0 || i >= columns.Count)) return [];
        var catalog = RegressionVariableCatalog.Build(predictors.Select(i => columns[i].Name),
            predictors.Select(i => FormattableString.Invariant($"V{i + 1}")));
        RegressionFormulaDesignSpec parsed = null!;
        string error = "";
        return RegressionFormulaParser.TryParseFormulaToDesignSpec(spec.Rhs(columns), catalog, ref parsed, ref error)
            ? parsed.EffectItems.Select(id => new StepwiseTermChoice(id, parsed.TermSpecs[id].DisplayNameForCoef ?? id)).ToArray()
            : [];
    }
}
