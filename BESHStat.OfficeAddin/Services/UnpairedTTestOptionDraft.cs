using System.Globalization;
using BESHStatNG.Excel.Common;
namespace BESHStat.OfficeAddin.Services;

/// <summary>Retires prepared results on every option edit; snapshots contain no mutable UI state.</summary>
public sealed class UnpairedTTestOptionDraft : AnalysisOptionDraft
{
    private IndependentMeanHypothesis hypothesis;
    private IndependentVariance variance;
    private bool descriptive, box;
    private string margin = "";
    public UnpairedTTestOptionDraft(UnpairedTTestAnalysisOptions options) : base(options.Alpha)
    {
        hypothesis = options.Hypothesis; variance = options.Variance;
        descriptive = options.IncludeDescriptive; box = options.IncludeBoxPlot;
        margin = options.Margin?.ToString("R", CultureInfo.InvariantCulture) ?? "";
    }
    public IndependentMeanHypothesis Hypothesis { get => hypothesis; set => SetChoice(ref hypothesis, value); }
    public IndependentVariance Variance { get => variance; set => SetChoice(ref variance, value); }
    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public bool IncludeBoxPlot { get => box; set => SetFlag(ref box, value); }
    public string MarginText { get => margin; set => SetChoice(ref margin, value ?? ""); }
    public bool Directional => hypothesis != IndependentMeanHypothesis.TwoSidedDifference;
    public bool MarginValid => double.TryParse(margin, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) && value > 0;
    public bool AlphaDomainValid => !Directional || double.TryParse(AlphaText, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && value < .5;
    public override bool IsValid => base.IsValid && Enum.IsDefined(hypothesis) && Enum.IsDefined(variance) && (!Directional || MarginValid) && AlphaDomainValid;
    internal override GroupedInputConstraints InputConstraints => new(MinimumGroups: 2, MaximumGroups: 2, MinimumObservations: 2);
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;
    internal override string? ValidateInput() => IsValid ? null : "options.unpaired-invalid";
    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns, SpreadsheetHeaderMode.Required);
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header) =>
        new UnpairedTTestAnalysisOptions(hypothesis, variance, ValidAlpha,
            Directional ? double.Parse(margin, NumberStyles.Float, CultureInfo.InvariantCulture) : null,
            descriptive, box, orientation != SpreadsheetGroupedOrientation.LongFormat, header, orientation);
    public override void Reset()
    {
        Hypothesis = IndependentMeanHypothesis.TwoSidedDifference; Variance = IndependentVariance.Welch;
        MarginText = ""; IncludeDescriptive = true; IncludeBoxPlot = true; RestoreInheritedAlpha();
    }
}
