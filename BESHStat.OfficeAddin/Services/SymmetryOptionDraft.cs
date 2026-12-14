using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class SymmetryOptionDraft(SymmetryAnalysisOptions options) : AnalysisOptionDraft(0.05)
{
    private AssumptionSymmetryMethod method = options.Method;
    private bool descriptive = options.IncludeDescriptive, plot = options.IncludeSymmetryPlot;

    public AssumptionSymmetryMethod Method { get => method; set => SetChoice(ref method, value); }
    public bool IncludeDescriptive { get => descriptive; set => SetFlag(ref descriptive, value); }
    public bool IncludeSymmetryPlot { get => plot; set => SetFlag(ref plot, value); }

    protected override bool AlphaRequired => false;
    public override bool IsValid => base.IsValid && Method is AssumptionSymmetryMethod.MiaoGelGastwirth or AssumptionSymmetryMethod.CabilioMasaro;
    internal override GroupedInputConstraints InputConstraints => new(MinimumGroups: 1, MinimumObservations: 1);
    internal override bool RequiresObservationBinding => true;
    internal override bool UsePortableErrors => true;
    internal override bool PreviewValues => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => options.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => SpreadsheetHeaderMode.Auto;

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(options.Orientation, options.Header);
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        if (!IsValid) throw new InvalidOperationException("The selected symmetry test is unavailable.");
        return new SymmetryAnalysisOptions(Method, IncludeDescriptive, IncludeSymmetryPlot, header, orientation,
            options.CategoryColumnIndex, options.ValueColumnIndex);
    }

    public override void Reset()
    {
        var defaults = new SymmetryAnalysisOptions();
        Method = defaults.Method;
        IncludeDescriptive = defaults.IncludeDescriptive;
        IncludeSymmetryPlot = defaults.IncludeSymmetryPlot;
    }
}
