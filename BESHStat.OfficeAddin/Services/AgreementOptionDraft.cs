using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public abstract class AgreementOptionDraft(double alpha) : AnalysisOptionDraft(alpha)
{
    internal override bool RequiresObservationBinding => true;
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;
}

public sealed class PassingBablokOptionDraft : AgreementOptionDraft
{
    public PassingBablokOptionDraft(PassingBablokAnalysisOptions options) : base(.05) =>
        ArgumentNullException.ThrowIfNull(options);

    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }
    public override SpreadsheetAnalysisOptions Snapshot() => new PassingBablokAnalysisOptions();
    public override void Reset() { }
}

public sealed class IccOptionDraft(IccAnalysisOptions options) : AgreementOptionDraft(options.Alpha)
{
    private IccEstimatorChoice choice = options.Choice;
    private bool repeatability = options.Repeatability;

    public IccEstimatorChoice Choice { get => choice; set => SetChoice(ref choice, value); }
    public bool Repeatability { get => repeatability; set => SetFlag(ref repeatability, value); }
    public bool OneWay => Choice is IccEstimatorChoice.OneOne or IccEstimatorChoice.OneAverage;
    public override bool IsValid => base.IsValid && ParsedAlpha is >= .001 and <= .999 &&
        Choice is >= IccEstimatorChoice.OneOne and <= IccEstimatorChoice.ThreeAverage;

    internal override void FollowGlobalAlpha(double value) => base.FollowGlobalAlpha(Math.Clamp(value, .001, .999));

    public string LocalAlpha(CultureInfo culture) =>
        double.TryParse(AlphaText, NumberStyles.Float, CultureInfo.InvariantCulture, out var alpha)
            ? alpha.ToString("R", culture) : AlphaText;

    public void SetLocalAlpha(string? text, CultureInfo culture) =>
        SetAlpha(double.TryParse(text, NumberStyles.Float, culture, out var alpha)
            ? alpha.ToString("R", CultureInfo.InvariantCulture) : "");

    public override SpreadsheetAnalysisOptions Snapshot() => new IccAnalysisOptions(Choice, ValidAlpha, Repeatability);
    public override void Reset()
    {
        RestoreInheritedAlpha();
        Choice = IccEstimatorChoice.OneOne;
        Repeatability = true;
    }
}
