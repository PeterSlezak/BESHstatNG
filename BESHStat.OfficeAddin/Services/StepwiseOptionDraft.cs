using BESHStatNG.Core;
using BESHStatNG.Core.regression;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class StepwiseOptionDraft
{
    private bool enabled, customStart, fullTrace;
    private bool pairs, triples, powers, blockEntry;
    private int degree = 2;
    private readonly HashSet<string> excludedPool = new(StringComparer.Ordinal);
    private string[] previousGenerated = [];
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
    public bool Pairs { get => pairs || triples; set => Set(ref pairs, value); }
    public bool Triples { get => triples; set => Set(ref triples, value); }
    public bool Powers { get => powers; set => Set(ref powers, value); }
    public bool BlockEntry { get => direction != StepwiseDirection.Backward && blockEntry; set => Set(ref blockEntry, value); }
    public int Degree { get => degree; set => Set(ref degree, value); }
    public int RemovedChoices { get; private set; }
    public bool InPool(string key) => !excludedPool.Contains(key);
    public void SetPool(string key, bool included) => SetTerm(excludedPool, key, !included);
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
        pairs = triples = powers = blockEntry = false;
        degree = 2;
        excludedPool.Clear();
        previousGenerated = [];
        RemovedChoices = 0;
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
        int before = forced.Count + start.Count;
        forced.IntersectWith(ids);
        start.IntersectWith(ids);
        RemovedChoices = before - forced.Count - start.Count;
    }

    internal void RememberGeneration(RegressionCandidateScope scope)
        => previousGenerated = scope.Generated.Select(effect => effect.Key).ToArray();

    internal static string PreviewInstruction(ArgumentException error, OfficeStrings strings)
        => error is RegressionGenerationException generation
            ? strings.Format("StepwiseGeneration" + generation.Issue, generation.Arguments.ToArray())
            : strings["StepwiseScopeInvalid"];

    internal RegressionGenerationOptions? Generation(RegressionEffectModel manual, bool authored)
    {
        if (!Enabled || !Pairs && !Powers && previousGenerated.Length == 0) return null;
        var pool = !authored ? [] : excludedPool.Count == 0 ? null : RegressionCandidateScope.MainEffects(manual)
            .Select(effect => effect.Spec.BaseVarKeys[0]).Where(InPool).ToArray();
        return new(Pairs, Triples, Powers, Powers ? Degree : 2, pool, previousGenerated);
    }

    public bool Forced(string id) => forced.Contains(id);
    public bool Starting(string id) => Forced(id) || (customStart ? start.Contains(id) : direction != StepwiseDirection.Forward);

    public void SetForced(string id, bool value) => SetTerm(forced, id, value);
    public void SetStarting(string id, bool value) => SetTerm(start, id, value);

    internal StepwiseOptions? Snapshot() => enabled ? new(direction, BlockEntry, criterion, forced, customStart ? start.Union(forced) : null,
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
    internal static RegressionEffectModel? ManualModel(SpecificationDraft spec, IReadOnlyList<SpecificationColumn> columns)
    {
        var predictors = spec.Predictors.ToArray();
        if (predictors.Length == 0 || predictors.Distinct().Count() != predictors.Length ||
            predictors.Any(i => i < 0 || i >= columns.Count)) return new(includeIntercept: spec.IncludeIntercept);
        var catalog = RegressionVariableCatalog.Build(predictors.Select(i => columns[i].Name),
            predictors.Select(i => FormattableString.Invariant($"V{i + 1}")));
        RegressionFormulaDesignSpec parsed = null!;
        string error = "";
        return RegressionFormulaParser.TryParseFormulaToDesignSpec(spec.Rhs(columns), catalog, ref parsed, ref error)
            ? RegressionEffectModel.FromProjection(parsed.EffectItems, parsed.TermSpecs, spec.IncludeIntercept)
            : null;
    }
}
