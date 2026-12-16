using System.Globalization;
using BESHStatNG.Core.Agreement;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class LinOptionDraft(LinAnalysisOptions options) : AgreementMethodOptionDraft(options.Alpha)
{
    private AgreementCiMethod interval = options.CiMethod;
    private string nullValue = options.NullConcordance.ToString("R", CultureInfo.InvariantCulture);
    private string replicates = options.BootstrapReplicates.ToString(CultureInfo.InvariantCulture);

    public AgreementCiMethod Interval { get => interval; set => SetChoice(ref interval, value); }
    public string NullText { get => nullValue; set => SetChoice(ref nullValue, value); }
    public string ReplicatesText { get => replicates; set => SetChoice(ref replicates, value); }
    public bool UsesBootstrap => Interval is AgreementCiMethod.BootstrapPercentile or AgreementCiMethod.BootstrapBCa;
    public bool NullValid => NumberOrNaN(NullText) is >= -.99 and <= .99;
    public bool ReplicatesValid => IntegerOrZero(ReplicatesText) is >= 200 and <= 10_000_000;
    public override bool IsValid => base.IsValid && NullValid && (Interval == AgreementCiMethod.Analytical || UsesBootstrap && ReplicatesValid);

    public override SpreadsheetAnalysisOptions Snapshot() =>
        new LinAnalysisOptions(Interval, ValidatedAlpha, NumberOrNaN(NullText), IntegerOrZero(ReplicatesText));

    public override void Reset()
    {
        Interval = AgreementCiMethod.Analytical;
        NullText = "0";
        ReplicatesText = "2000";
        RestoreInheritedAlpha();
    }
}
