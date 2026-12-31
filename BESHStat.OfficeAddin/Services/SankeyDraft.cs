using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

public enum SankeyRibbonColor { Source, Target, Neutral }
public enum SankeyPalette { Tableau, OkabeIto, Set1, Grayscale }

public sealed record SankeyAppearance(string Title = "", SankeyNodeOrderMode Order = SankeyNodeOrderMode.Automatic,
    int Passes = 8, SankeyVerticalAlignment Alignment = SankeyVerticalAlignment.Center, int Gap = 2,
    int NodeWidth = 18, int Curvature = 50, SankeyPalette Palette = SankeyPalette.Tableau,
    SankeyRibbonColor RibbonColor = SankeyRibbonColor.Source, int Transparency = 25, bool Outline = false,
    bool Labels = true, SankeyNodeLabelMode LabelMode = SankeyNodeLabelMode.NamePercentageAndValue,
    SankeyPercentageBasis Basis = SankeyPercentageBasis.ReferenceTotal, bool Headings = true, bool Legend = false);

public sealed class SankeyDraft : AnalysisOptionDraft
{
    private bool linkMode, bridge;
    private bool headings = true;
    public SankeyDraft() : base(.05) { }
    protected override bool AlphaRequired => false;
    internal override bool UsePortableErrors => true;
    internal override bool RequiresObservationBinding => true;
    public bool LinkMode { get => linkMode; set => SetFlag(ref linkMode, value); }
    public bool Bridge { get => bridge; set => SetFlag(ref bridge, value); }
    public bool Headings { get => headings; set => SetFlag(ref headings, value); }
    public SankeyAppearance Appearance { get; private set; } = new();
    public event Action? AppearanceChanged;

    internal void UpdateAppearance(SankeyAppearance value)
    {
        if (Appearance == value) return;
        Appearance = value;
        AppearanceChanged?.Invoke();
    }

    internal SankeyWorksheetOptions Capture(string culture) => new() { Headings = Headings, BridgeGaps = !LinkMode && Bridge, Culture = culture };
    public override SpreadsheetAnalysisOptions Snapshot() => Capture("en");
    public override void Reset()
    {
        linkMode = bridge = false;
        headings = true;
        UpdateAppearance(new());
        NotifyChanged();
    }
}
