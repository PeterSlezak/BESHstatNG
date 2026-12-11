using BESHStatNG.Excel.Common;
namespace BESHStat.OfficeAddin.Services;

public sealed class MannWhitneyOptionDraft : AnalysisOptionDraft
{
    private bool shift, descriptive, box;
    public MannWhitneyOptionDraft(MannWhitneyOptions options) : base(options.Alpha)
    { shift=options.IncludeShift; descriptive=options.IncludeDescriptive; box=options.IncludeBoxPlot; }
    public bool IncludeShift { get=>shift; set=>SetFlag(ref shift,value); }
    public bool IncludeDescriptive { get=>descriptive; set=>SetFlag(ref descriptive,value); }
    public bool IncludeBoxPlot { get=>box; set=>SetFlag(ref box,value); }
    internal override GroupedInputConstraints InputConstraints => new(MinimumGroups:2,MaximumGroups:2,MinimumObservations:1);
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;
    internal override string? ValidateInput() => IsValid ? null : "options.mann-whitney-invalid";
    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns,SpreadsheetHeaderMode.Required);
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation,SpreadsheetHeaderMode header) =>
        new MannWhitneyOptions(shift,descriptive,box,ValidAlpha,header,orientation);
    public override void Reset() { IncludeShift=true; IncludeDescriptive=true; IncludeBoxPlot=true; RestoreInheritedAlpha(); }
}
