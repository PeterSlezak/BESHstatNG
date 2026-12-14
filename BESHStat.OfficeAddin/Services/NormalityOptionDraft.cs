using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class NormalityOptionDraft(NormalityAnalysisOptions options) : AnalysisOptionDraft(options.Alpha)
{
    private bool descriptive = options.IncludeDescriptive, box = options.IncludeBoxPlot, ks = options.KolmogorovSmirnov is not null;
    private KolmogorovSmirnovNormalityMode mode = options.KolmogorovSmirnov?.Mode ?? KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo;
    private int replicates = options.KolmogorovSmirnov?.Replicates ?? 9999;
    private string mean = (options.KolmogorovSmirnov?.Mean ?? 0).ToString("R", CultureInfo.InvariantCulture);
    private string sd = (options.KolmogorovSmirnov?.StandardDeviation ?? 1).ToString("R", CultureInfo.InvariantCulture);

    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public bool IncludeBoxPlot { get => box; set => SetFlag(ref box, value); }
    public bool IncludeKs { get => ks; set => SetFlag(ref ks, value); }
    public KolmogorovSmirnovNormalityMode Mode { get => mode; set => SetChoice(ref mode, value); }
    public int Replicates { get => replicates; set => SetChoice(ref replicates, value); }
    public bool FixedMode => IncludeKs && Mode == KolmogorovSmirnovNormalityMode.FixedNormal;
    public string MeanText(CultureInfo culture) => LocalText(mean, culture);
    public string SdText(CultureInfo culture) => LocalText(sd, culture);
    public void SetMean(string? text, CultureInfo culture) => SetChoice(ref mean, InvariantText(text, culture));
    public void SetSd(string? text, CultureInfo culture) => SetChoice(ref sd, InvariantText(text, culture));
    public string LocalAlpha(CultureInfo culture) => LocalText(AlphaText, culture);
    public void SetLocalAlpha(string? text, CultureInfo culture) => SetAlpha(InvariantText(text, culture));

    private static string InvariantText(string? text, CultureInfo culture)
    {
        if (double.TryParse(text, NumberStyles.Float, culture, out var value)) return value.ToString("R", CultureInfo.InvariantCulture);
        if (culture.NumberFormat.NumberDecimalSeparator != "." && text?.Contains('.') == true) return "";
        return text ?? "";
    }

    private static string LocalText(string invariant, CultureInfo culture) =>
        double.TryParse(invariant, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString("R", culture) : invariant;
    private static double Value(string text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : double.NaN;

    public override bool IsValid => base.IsValid && (!IncludeKs || (Mode switch {
        KolmogorovSmirnovNormalityMode.FixedNormal => double.IsFinite(Value(mean)) && double.IsFinite(Value(sd)) && Value(sd) > 0,
        KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo => Replicates is 1999 or 9999,
        _ => false
    }));

    internal override GroupedInputConstraints InputConstraints => new(MinimumGroups: 1, MinimumObservations: 1);
    internal override bool RequiresObservationBinding => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => SpreadsheetHeaderMode.Auto;
    internal override bool UsePortableErrors => true;
    internal override bool PreviewValues => true;
    internal override string? ValidateInput() => IsValid ? null : "options.normality-invalid";

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns, options.Header);
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        KolmogorovSmirnovNormalityOptions? selected = !IncludeKs ? null : FixedMode
            ? new(Mode, Value(mean), Value(sd)) : new(Mode, replicates: Replicates);
        return new NormalityAnalysisOptions(ValidAlpha, IncludeDescriptive, IncludeBoxPlot, selected, header, orientation);
    }

    public override void Reset()
    {
        RestoreInheritedAlpha();
        IncludeDescriptive = IncludeBoxPlot = true;
        IncludeKs = false;
        Mode = KolmogorovSmirnovNormalityMode.FittedNormalMonteCarlo;
        Replicates = 9999;
        SetChoice(ref mean, "0");
        SetChoice(ref sd, "1");
    }
}
