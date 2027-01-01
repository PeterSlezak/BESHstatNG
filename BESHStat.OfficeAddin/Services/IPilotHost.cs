using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public interface IPilotDisclosureHost
{
    Task<PilotReply?> PrepareOutputWithDisclosureAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken,
        IReadOnlyList<WorksheetPlot> plots, string disclosure, CancellationToken token);
    bool? DisclosureSavedFor(string planIdentity);
}

public interface IPilotPlotHost
{
    Task<PilotReply?> PreparePlotOutputAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken,
        IReadOnlyList<WorksheetPlot> plots, CancellationToken token);
}

/// <summary>Private host protocol, separate from Common wire/physical workbook identities.</summary>
public sealed class PilotReply
{
    public string Code { get; set; } = "host.invalid-response";
    public string? ChartArtifactId { get; set; }
    public IReadOnlyDictionary<string, string>? ChartRoutes { get; set; }
    public PilotChartInspection? ChartInspection { get; set; }
    public IReadOnlyDictionary<string, PilotChartSeriesSource>? ChartSeriesSources { get; set; }
    public string? SourceToken { get; set; }
    public string? SessionIdentity { get; set; }
    public string? WorkbookIdentity { get; set; }
    public string? WorkbookDisplayName { get; set; }
    public OutputOccupancy State { get; set; } = OutputOccupancy.Unknown;
    public string? ObservationIdentity { get; set; }
    public List<string> OccupiedRegionIds { get; set; } = [];
    public bool HasValues { get; set; }
    public bool HasFormulas { get; set; }
    public bool? CanSaveDisclosure { get; set; }
    public IReadOnlyList<OutputRectangle>? PlotBounds { get; set; }
    public IReadOnlyList<PilotPlotDimensions>? PlotDimensions { get; set; }
    public IReadOnlyList<OutputRectangle>? ChartDataBounds { get; set; }
    public IReadOnlyList<PilotOccupiedCell>? OccupiedCells { get; set; }
    public PilotTargetFacts? Facts { get; set; }
}

public sealed record PilotPlotDimensions(double Width, double Height);

public sealed record PilotChartInspection(string PlanIdentity, string TargetIdentity, string ObservationIdentity,
    string? WorkbookIdentity, string? WorksheetIdentity, string WorksheetName, IReadOnlyList<string> PlotIds);

public sealed record PilotChartSeriesSource(string Kind, OutputRectangle? HelperBounds, string? TableArtifactId,
    IReadOnlyList<PilotSeriesBinding>? Series = null);

public sealed record PilotSeriesBinding(OutputRectangle X, OutputRectangle Y, OutputRectangle? Label = null,
    string? TableArtifactId = null);

public sealed record PilotOccupiedCell(string Address, string? Value, string? Formula);

public sealed class PilotTargetFacts
{
    public bool? WorkbookAvailable { get; set; }
    public bool? SheetExists { get; set; }
    public bool? IdentityUnambiguous { get; set; }
    public bool? Writable { get; set; }
    public bool? ProtectedSheet { get; set; }
    public bool? MergedConflict { get; set; }
    public bool? CanCreateWorksheet { get; set; }
    public bool? WorksheetNameValid { get; set; }
    public bool? NewWorksheetNameCollision { get; set; }
    public OutputTargetFacts ToCommon() => new(WorkbookAvailable, SheetExists, IdentityUnambiguous, Writable, ProtectedSheet,
        MergedConflict, CanCreateWorksheet, worksheetNameValid: WorksheetNameValid, newWorksheetNameCollision: NewWorksheetNameCollision);
    public bool Verified(SpreadsheetOutputDestination destination) => WorkbookAvailable == true && IdentityUnambiguous == true && Writable == true &&
        ProtectedSheet == false && MergedConflict == false && WorksheetNameValid == true &&
        (destination == SpreadsheetOutputDestination.CurrentWorksheet ? SheetExists == true : CanCreateWorksheet == true && NewWorksheetNameCollision == false);
}

public interface IPilotHost
{
    event Action? Invalidated;
    Task<PilotReply?> PinSourceAsync(SpreadsheetRangeData snapshot, CancellationToken token);
    Task<PilotReply?> CheckSourceAsync(string sourceToken, CancellationToken token);
    Task<PilotReply?> PrepareOutputAsync(OfficeOutputPlan plan, WriteIntent intent, string sourceToken, CancellationToken token);
    Task InvalidateAsync();
    Task InvalidateOutputAsync();
}

public sealed record EnteredCategoricalSourceReply(string Code, string? SourceToken, string? SessionIdentity,
    string? WorksheetId, string? WorksheetName);

/// <summary>Workbook placement lease for numeric fields entered in the task pane.</summary>
public interface IEnteredCategoricalSourceHost
{
    Task<EnteredCategoricalSourceReply?> PinEnteredCategoricalSourceAsync(CancellationToken token);
}

public sealed record ScalarWorkbookReply(string Code, string? DocumentIdentity);

/// <summary>Range-free document continuity and output placement for a scalar execution.</summary>
public interface IScalarPlacementHost
{
    Task<ScalarWorkbookReply?> GetScalarWorkbookContextAsync(CancellationToken token);
    Task<EnteredCategoricalSourceReply?> PinScalarPlacementAsync(string documentIdentity, CancellationToken token);
}

/// <summary>Host-scoped composite lease; each member is a real physical range and resolved handle.</summary>
public sealed record PhysicalSource(SpreadsheetRangeData Snapshot, string Handle);
public interface IWorksheetPrefixSourceHost
{
    Task<PilotReply?> PinWorksheetPrefixesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token);
}
internal interface IGraphicsSourceHost
{
    Task<PilotReply?> PinGraphicsSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token);
}
public interface IRegressionSourceHost
{
    Task<PilotReply?> PinRegressionSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token);
}
public interface ICompositeSourceHost
{
    Task<PilotReply?> PinSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token);
}

/// <summary>Host-scoped allocation, before Common plans an exact physical target. Names stay local to UI.</summary>
public sealed class WorksheetNameReply
{
    public string Code { get; set; } = "host.invalid-response";
    public string? RequestedName { get; set; }
    public string? ResolvedName { get; set; }
    public string? WarningCode { get; set; }
}
public interface IWorksheetNameHost
{
    Task<WorksheetNameReply?> ResolveNewWorksheetNameAsync(string requestedName, string sourceToken, CancellationToken token);
}
public sealed record WorksheetNameNotice(string RequestedName, string ResolvedName, string Code, bool Created = false);

/// <summary>Pane-scoped display of the native writer latch. Navigation and form reset cannot release it.</summary>
public interface IPilotSafetyHost
{
    bool RequiresRecovery { get; }
    WriteResult? LastWriteOutcome { get; }
    void RecordWriteOutcome(WriteResult outcome);
}

/// <summary>Explicit independent single-column ranges, each bound to its own resolved selection.</summary>
public interface IIndependentSourceHost
{
    Task<PilotReply?> PinIndependentSourcesAsync(IReadOnlyList<PhysicalSource> sources, CancellationToken token);
}
