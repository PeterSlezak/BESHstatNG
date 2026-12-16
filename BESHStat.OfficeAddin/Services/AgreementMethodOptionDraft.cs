using System.Globalization;

namespace BESHStat.OfficeAddin.Services;

public abstract class AgreementMethodOptionDraft(double alpha) : AgreementOptionDraft(alpha)
{
    internal override void FollowGlobalAlpha(double value) => base.FollowGlobalAlpha(Math.Clamp(value, .001, .999));

    public override bool IsValid => base.IsValid && ParsedAlpha is >= .001 and <= .999;

    public string LocalAlpha(CultureInfo culture) => LocalNumber(AlphaText, culture);

    public void SetLocalAlpha(string? text, CultureInfo culture) => SetAlpha(InvariantNumber(text, culture));

    public static string LocalNumber(string text, CultureInfo culture) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString("R", culture) : text;

    public static string InvariantNumber(string? text, CultureInfo culture) =>
        double.TryParse(text, NumberStyles.Float, culture, out var value) && double.IsFinite(value)
            ? value.ToString("R", CultureInfo.InvariantCulture) : "";

    protected static double NumberOrNaN(string text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : double.NaN;

    protected static int IntegerOrZero(string text) =>
        int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;
}
