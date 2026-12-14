using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class UnivariateOutliersOptionDraft(UnivariateOutliersOptions options) : AnalysisOptionDraft(options.Alpha)
{
    private AssumptionOutlierMethod method = options.Method;
    private bool descriptive = options.IncludeDescriptive, box = options.IncludeBoxPlot;

    public AssumptionOutlierMethod Method { get => method; set => SetChoice(ref method, value); }
    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public bool IncludeBoxPlot { get => box; set => SetFlag(ref box, value); }
    protected override bool AlphaRequired => Method != AssumptionOutlierMethod.None;
    public bool EditAlpha => AlphaRequired;
    public override bool IsValid => base.IsValid &&
        (Method is AssumptionOutlierMethod.Grubbs or AssumptionOutlierMethod.Rosner or AssumptionOutlierMethod.None) &&
        (!AlphaRequired || ParsedAlpha is >= 0.001 and <= 0.999);

    public string LocalAlpha(CultureInfo culture) =>
        double.TryParse(AlphaText, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString("R", culture) : AlphaText;

    public void SetLocalAlpha(string? text, CultureInfo culture)
    {
        if (!EditAlpha) return;
        if (double.TryParse(text, NumberStyles.Float, culture, out var value))
            SetAlpha(value.ToString("R", CultureInfo.InvariantCulture));
        else
            SetAlpha(culture.NumberFormat.NumberDecimalSeparator != "." && text?.Contains('.') == true ? "" : text);
    }

    internal override GroupedInputConstraints InputConstraints => new(MinimumGroups: 1, MinimumObservations: 1);
    internal override bool RequiresObservationBinding => true;
    internal override bool UsePortableErrors => true;
    internal override bool PreviewValues => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => options.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => SpreadsheetHeaderMode.Auto;
    internal override string? ValidateInput() => IsValid ? null : "options.univariate-outliers-invalid";

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(options.Orientation, options.Header);
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        if (!IsValid) throw new InvalidOperationException("Outlier options draft is invalid or closed.");
        return new UnivariateOutliersOptions(Method, AlphaRequired ? ValidAlpha : 0.05, IncludeDescriptive, IncludeBoxPlot, header, orientation,
            options.CategoryColumnIndex, options.ValueColumnIndex);
    }

    public override void Reset()
    {
        RestoreInheritedAlpha();
        Method = AssumptionOutlierMethod.Grubbs;
        IncludeDescriptive = IncludeBoxPlot = true;
    }
}
