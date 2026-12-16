using System.Globalization;
using BESHStatNG.Core.Agreement;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class BlandAltmanOptionDraft(BlandAltmanAnalysisOptions options) : AgreementMethodOptionDraft(options.Alpha)
{
    private RepeatedBlandAltmanMode mode = options.Mode;
    private BlandAltmanScale scale = options.Scale;
    private AgreementCiMethod interval = options.CiMethod;
    private BlandAltmanXAxisMode xAxis = options.XAxisMode;
    private RepeatedBlandAltmanPlotMode plotMode = options.PlotMode;
    private bool useT = options.UseTDistribution;
    private bool excludeSingletons = options.ExcludeSingletonSubjects;
    private bool proportionalBias = options.CheckProportionalBias;
    private bool allowFallback = options.AllowFallbackToSimple;
    private bool useDecisionLimits = options.DecisionLimits is not null;
    private string replicates = options.BootstrapReplicates.ToString(CultureInfo.InvariantCulture);
    private string minSubjects = options.MinSubjects.ToString(CultureInfo.InvariantCulture);
    private string minPairs = options.MinPairsPerSubject.ToString(CultureInfo.InvariantCulture);
    private string lower = options.DecisionLimits?.Lower.ToString("R", CultureInfo.InvariantCulture) ?? "";
    private string upper = options.DecisionLimits?.Upper.ToString("R", CultureInfo.InvariantCulture) ?? "";

    public RepeatedBlandAltmanMode Mode { get => mode; set => SetChoice(ref mode, value); }
    public BlandAltmanScale Scale
    {
        get => scale;
        set
        {
            if (scale == value) return;
            lower = upper = "";
            SetChoice(ref scale, value);
        }
    }

    public AgreementCiMethod Interval { get => interval; set => SetChoice(ref interval, value); }
    public BlandAltmanXAxisMode XAxis { get => xAxis; set => SetChoice(ref xAxis, value); }
    public RepeatedBlandAltmanPlotMode PlotMode { get => plotMode; set => SetChoice(ref plotMode, value); }
    public bool UseT { get => useT; set => SetFlag(ref useT, value); }
    public bool ExcludeSingletons { get => excludeSingletons; set => SetFlag(ref excludeSingletons, value); }
    public bool ProportionalBias { get => proportionalBias; set => SetFlag(ref proportionalBias, value); }
    public bool AllowFallback { get => allowFallback; set => SetFlag(ref allowFallback, value); }
    public bool UseDecisionLimits
    {
        get => useDecisionLimits;
        set
        {
            if (!value) lower = upper = "";
            SetFlag(ref useDecisionLimits, value);
        }
    }

    public string ReplicatesText { get => replicates; set => SetChoice(ref replicates, value); }
    public string MinSubjectsText { get => minSubjects; set => SetChoice(ref minSubjects, value); }
    public string MinPairsText { get => minPairs; set => SetChoice(ref minPairs, value); }
    public string LowerText { get => lower; set => SetChoice(ref lower, value); }
    public string UpperText { get => upper; set => SetChoice(ref upper, value); }
    public bool UsesBootstrap => Interval is AgreementCiMethod.BootstrapPercentile or AgreementCiMethod.BootstrapBCa;
    public bool UsesTChoice => Interval is AgreementCiMethod.Analytical or AgreementCiMethod.Jackknife;
    public bool MayRepeat => Mode != RepeatedBlandAltmanMode.SimplePairs;
    public bool ReplicatesValid => IntegerOrZero(replicates) is >= 200 and <= 10_000_000;
    public bool MinSubjectsValid => IntegerOrZero(minSubjects) is >= 2 and <= 999;
    public bool MinPairsValid => IntegerOrZero(minPairs) is >= 2 and <= 999;
    public bool LimitsValid => double.IsFinite(NumberOrNaN(lower)) && double.IsFinite(NumberOrNaN(upper))
        && NumberOrNaN(lower) <= NumberOrNaN(upper);

    public override bool IsValid => base.IsValid && Enum.IsDefined(Mode) && Enum.IsDefined(Scale) && Enum.IsDefined(Interval)
        && Enum.IsDefined(XAxis) && Enum.IsDefined(PlotMode)
        && (!MayRepeat || MinSubjectsValid && MinPairsValid) && (!UsesBootstrap || ReplicatesValid)
        && (!UseDecisionLimits || LimitsValid);

    public override SpreadsheetAnalysisOptions Snapshot()
    {
        var alpha = ValidAlpha;
        var limits = UseDecisionLimits ? new BlandAgreementDecisionLimits(NumberOrNaN(lower), NumberOrNaN(upper)) : null;
        return new BlandAltmanAnalysisOptions(Mode, Scale, Interval, alpha, XAxis, PlotMode,
            !UsesTChoice || UseT, IntegerOrZero(replicates), ExcludeSingletons,
            MayRepeat ? IntegerOrZero(minSubjects) : 2, MayRepeat ? IntegerOrZero(minPairs) : 2, ProportionalBias, AllowFallback, limits);
    }

    public override void Reset()
    {
        Mode = RepeatedBlandAltmanMode.Auto;
        Scale = BlandAltmanScale.RawDifference;
        Interval = AgreementCiMethod.Analytical;
        XAxis = BlandAltmanXAxisMode.MeanOfMethods;
        PlotMode = RepeatedBlandAltmanPlotMode.AllObservationsAndSubjectMeans;
        UseT = ExcludeSingletons = ProportionalBias = AllowFallback = true;
        UseDecisionLimits = false;
        ReplicatesText = "2000";
        MinSubjectsText = MinPairsText = "2";
        RestoreInheritedAlpha();
    }
}
