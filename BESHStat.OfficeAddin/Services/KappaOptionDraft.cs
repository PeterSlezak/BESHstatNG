using System.Globalization;
using BESHStatNG.Core.Agreement;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class KappaOptionDraft(KappaAnalysisOptions options) : AgreementMethodOptionDraft(options.Alpha)
{
    private KappaWeightingScheme weighting = options.Weighting;
    private AgreementCiMethod interval = options.CiMethod;
    private string replicates = options.BootstrapReplicates.ToString(CultureInfo.InvariantCulture);

    public KappaWeightingScheme Weighting { get => weighting; set => SetChoice(ref weighting, value); }
    public AgreementCiMethod Interval
    {
        get => interval;
        set
        {
            if (value is not (AgreementCiMethod.BootstrapPercentile or AgreementCiMethod.BootstrapBCa))
                replicates = "2000";
            SetChoice(ref interval, value);
        }
    }

    public string ReplicatesText { get => replicates; set => SetChoice(ref replicates, value); }
    public bool AlphaValid => AlphaError is null && ParsedAlpha is >= .001 and <= .999;
    public bool UsesBootstrap => Interval is AgreementCiMethod.BootstrapPercentile or AgreementCiMethod.BootstrapBCa;
    public bool ReplicatesValid => IntegerOrZero(ReplicatesText) is >= 200 and <= 10_000_000;
    public override bool IsValid => base.IsValid && Weighting is >= KappaWeightingScheme.Unweighted and <= KappaWeightingScheme.FleissCohen
        && Enum.IsDefined(Interval) && (!UsesBootstrap || ReplicatesValid);

    public override SpreadsheetAnalysisOptions Snapshot() => new KappaAnalysisOptions(Weighting, Interval, ValidAlpha,
        IntegerOrZero(ReplicatesText));

    public override void Reset()
    {
        Weighting = KappaWeightingScheme.Unweighted;
        Interval = AgreementCiMethod.Analytical;
        ReplicatesText = "2000";
        RestoreInheritedAlpha();
    }
}
