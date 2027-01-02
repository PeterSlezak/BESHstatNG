using BESHStatNG.Excel.Common;
using BESHStatNG.Core.nonparametric;

namespace BESHStat.OfficeAddin.Services;

public sealed record InputIssue(string Code, string Field, int SelectedRow, int SelectedColumn, int WorksheetRow, int WorksheetColumn,
    SpreadsheetValidationSeverity Severity = SpreadsheetValidationSeverity.Error)
{
    public string? Message { get; init; }
}
public sealed record InputPreview(int Rows, int Columns, int Numbers, int Blanks, int Text, int Booleans, int Errors,
    IReadOnlyList<int> GroupCounts, IReadOnlyList<InputIssue> Issues, bool Valid, PairedInputPreview? Paired = null)
{
    public BlockedInputPreview? Blocked { get; init; }
    public CategoricalInputPreview? Categorical { get; init; }
    public AgreementInputPreview? Agreement { get; init; }
    public BlockedInputPreview? Survival { get; init; }
    public IReadOnlyList<MatrixInputPreview>? Matrices { get; init; }
}
public sealed record MatrixInputPreview(string Address, int Rows, int Columns);
public sealed record BlockedInputPreview(int Candidates, int Admitted, IReadOnlyList<int> ExcludedWorksheetRows);
public sealed record CategoricalInputPreview(IReadOnlyList<string> Rows, IReadOnlyList<string> Columns, long? Total,
    int SkippedPairs, IReadOnlyList<CategoricalRate> Rates, int? Strata);
public sealed record AgreementInputPreview(int Candidates, int Admitted, IReadOnlyList<int> ExcludedWorksheetRows,
    IReadOnlyList<string> RoleLabels, string CountLabel, string DesignLabel);
public sealed record PairedInputPreview(int FirstRows, int SecondRows, int Candidates, int Admitted, int Excluded)
{
    public WilcoxonDifferencePreview? Wilcoxon { get; init; }
}
public sealed record WilcoxonDifferencePreview(int Positive, int Negative, int Zero);
public sealed record TablePreview(string Id, int Rows, int Columns);

/// <summary>One component/operation owner. Common legacy data/results are private, never shared drafts.</summary>
public sealed partial class AnalysisPilotState : IAsyncDisposable
{
    private readonly IAnalysisDescriptor descriptor;
    private readonly AnalysisOptionDraft draft;
    private readonly IWorkbookAdapter workbook;
    private readonly IPilotHost host;
    private readonly GroupedInputConstraints constraints;
    private PreferenceSnapshot preferences;
    private readonly OfficePreferenceSession? preferenceSession;
    private readonly DiagnosticEmitter? diagnosticEmitter;
    private readonly IDisposable? preferenceParticipation;
    private DiagnosticRunContext? diagnosticRun;
    public ExecutionStage Stage { get; private set; } = ExecutionStage.None;
    public bool NativeWriteSubmitted => writing;
    public string? RunId => diagnosticRun?.RunId;
    private double runAlpha;
    private bool runPortableErrors;
    private long preferenceRevision;
    private readonly CancellationTokenSource lifetime = new();
    private CancellationTokenSource? pending;
    private Task retirement = Task.CompletedTask;
    private long generation;
    private long destinationGeneration;
    private long writtenDestinationGeneration = -1;
    private OutputDocument? writtenDocument;
    private long? activeDestinationGeneration;
    private bool settingDestination;
    private bool outputCellEdited;
    private bool disposed;
    private bool writing;
    private SpreadsheetRangeData? source;
    private readonly IGeeBackgroundExecution? geeBackground;
    private readonly OfficeStrings? strings;
    private string? geeSnapshot;
    private GeeWorkerRequest? geeRequest;
    private WorksheetWorkerRequest? worksheetWorkerRequest;
    private CoxAnalysisOptions? coxOptions;
    private CoxPredictionRequest? coxPrediction;
    private CompetingRiskConfiguration? competingRiskOptions;
    private SpreadsheetRangeData? competingRiskProfiles;
    private readonly FineGrayProjectionCache competingRiskCache = new();
    private MmrmAnalysisOptions? mmrmOptions;
    private LmmAnalysisOptions? lmmOptions;
    private sealed record LmmComparatorCapture(string Id, LmmComparisonSummary Summary,
        SpreadsheetRangeData Source, string SourceToken, string Session);
    private LmmComparatorCapture? lmmComparator;
    private LmmComparisonSummary? lmmSummary;
    public LmmModelComparison? LmmComparison { get; private set; }
    public string? LmmComparatorId => lmmComparator?.Id;
    public string? LmmComparatorLabel => lmmComparator?.Summary.Label;
    public bool CanKeepLmmComparator => CanStartOperation && Current && lmmSummary is not null &&
        fittedModel is not null && fittedModel.Id != lmmComparator?.Id;
    public bool CanCompareLmm => CanKeepLmmComparator && lmmComparator is not null;
    private PreparedSurvivalInput? survival;
    private SpreadsheetRangeSetData? survivalSources;
    private bool UseSurvivalWorker => IsSurvivalInput && (OperatingSystem.IsBrowser() || geeBackground?.UsesWorker == true);
    private RegressionPredictionRequest? predictionRequest;
    private bool UseRegressionWorker => (IsCox || IsMmrm || IsLmm || IsGee || IsCategoricalLogit || IsGaussianIdentity || IsNegativeBinomial2 || IsBinomialGlm || IsGammaGlm || IsZeroInflatedPoisson || draft is RegressionModelOptionDraft
        { FittedOutput: true } or RegressionModelOptionDraft { DiagnosticPlots: true } ||
        IsLinearModel || draft is RegressionModelOptionDraft { Selection.Enabled: true } ||
        IsRegressionModel && PredictionReference.Text.Length != 0) && (OperatingSystem.IsBrowser() || geeBackground?.UsesWorker == true);
    private string WorkerStatus(string code)
    {
        const string prefix = "gee.worker.";
        if (!code.StartsWith(prefix, StringComparison.Ordinal)) return code;
        if (IsCategoricalLogit) return "categorical-logit.worker." + code[prefix.Length..];
        if (IsGaussianIdentity) return "gaussian-identity.worker." + code[prefix.Length..];
        if (IsNegativeBinomial2) return "negative-binomial-2.worker." + code[prefix.Length..];
        if (IsBinomialGlm) return "binomial-glm.worker." + code[prefix.Length..];
        if (IsGammaGlm) return "gamma-glm.worker." + code[prefix.Length..];
        if (IsZeroInflatedPoisson) return "zero-inflated-poisson.worker." + code[prefix.Length..];
        if (IsCox) return "cox.worker." + code[prefix.Length..];
        if (IsMmrm) return "mmrm.worker." + code[prefix.Length..];
        if (IsLmm) return "lmm.worker." + code[prefix.Length..];
        if (draft is NormalityOptionDraft or KruskalWallisOptionDraft || IsBlockedInput || IsSurvivalInput || IsCompetingRisk || IsMultivariate || IsProcessOrMatching) return "analysis.worker." + code[prefix.Length..];
        return code;
    }
    private GroupedNumericData? grouped;
    private SpreadsheetPairedNumericInput? paired;
    private BlockedSubjectPreparation? blocked;
    private SpreadsheetAnalysisInput? categorical;
    private SpreadsheetAnalysisInput? agreement;
    private SpreadsheetAnalysisInput? regressionModel;
    private SampleSizeScalarRequest? scalarInput;
    private string? scalarDocumentIdentity;
    private EnteredCategoricalSourceReply? enteredSource;
    private string? sourceToken, session;
    private long sourceRevision, sourcePreferenceRevision;
    private IReadOnlyList<InputIssue> skippedObservations = [];
    private AnalysisResultDocument? result;
    private OutputDocument? document;
    private FittedModelReceipt? fittedModel;
    public string? FittedModelId => fittedModel?.Id;
    public IReadOnlyList<FittedArtifactChoice> FittedArtifactChoices => fittedModel?.Choices ?? [];
    public string? SelectedFittedArtifact { get; private set; }
    internal OutputTableArtifact? SelectedFittedTable => SelectedFittedArtifact is { } id
        ? document?.Artifacts.OfType<OutputTableArtifact>().FirstOrDefault(table => table.Id == id)
        : null;
    private OfficeOutputPlan? plan;
    private WriteIntent? intent;
    public InputPreview? Preview { get; private set; }
    public bool ShowPreview { get; private set; }
    private bool HasSkippedWarning => skippedObservations.Count > 0 &&
        skippedObservations[0].Severity == SpreadsheetValidationSeverity.Warning;
    public int UnexpectedCellWarningCount => (Current || document is not null) && HasSkippedWarning ? skippedObservations.Count : 0;
    public IReadOnlyList<InputNotice> InputNotices { get; private set; } = [];
    public string? InputTruncationNotice { get; private set; }
    private SpreadsheetAnalysisInput? pendingInputConsent;
    private SpreadsheetAnalysisInput? acceptedInputConsent;
    public bool RequiresInputConsent => pendingInputConsent is not null;
    private bool validationRequested;
    public string? InputRole { get; private set; }
    public WriteInspection? Inspection { get; private set; }
    private bool awaitingEmptyConfirmation;
    public bool ShowsEmptyConfirmation => (RequiresEmptyConfirmation || HasInspectedChartDecisions) && Inspection?.State == OutputOccupancy.Empty;
    public IReadOnlyList<PilotOccupiedCell> OccupiedCells { get; private set; } = [];
    public WriteResult? WriteOutcome { get; private set; }
    public WorksheetNameNotice? SheetNameNotice { get; private set; }
    public string? ResolvedWorksheetName { get; private set; }
    public string? CreatedWorksheetName { get; private set; }
    private bool requiresRecovery;
    public bool RequiresRecovery => requiresRecovery || (host as IPilotSafetyHost)?.RequiresRecovery == true;
    public const string RecoveryGuidance = "Inspect the workbook manually and wait for the previous native operation to finish. Do not retry this write. Close and reopen the task pane before another operation. No rollback is available.";
    public IReadOnlyList<TablePreview> Tables { get; private set; } = [];
    public IReadOnlyList<AnalysisMetricArtifact> Metrics => result?.Metrics ?? Array.Empty<AnalysisMetricArtifact>();
    public IReadOnlyList<AnalysisWarning> RankWarnings => IsRankPair ? result?.Warnings ?? [] : [];
    public IReadOnlyList<AnalysisWarning> SurvivalWarnings => IsSurvivalInput ? result?.Warnings ?? [] : [];
    public IReadOnlyList<AnalysisWarning> CoxWarnings => IsCox ? result?.Warnings ?? [] : [];
    public IReadOnlyList<AnalysisWarning> MmrmWarnings => IsMmrm ? result?.Warnings ?? [] : [];
    public IReadOnlyList<AnalysisWarning> LmmWarnings => IsLmm ? result?.Warnings ?? [] : [];
    internal IEnumerable<AnalysisWarning> ResultWarnings => result?.Warnings.Where(warning =>
        warning.Code != "mann-whitney.histogram-data-only" || !Plots.Any(plot =>
            plot.ReferenceKey == "mann-whitney-comparative-histogram" && PreviewPlot(plot) is not null)) ?? [];
    public IReadOnlyList<string> WarningCodes => ResultWarnings.Select(warning => warning.Code).ToArray();
    public IReadOnlyList<string> FaultCodes => result?.Faults.Select(w => w.Code).ToArray() ?? [];
    public UserFault? Fault => RequiresRecovery ? UserFaultMapper.FromWriteState(OutputWriteState.PartiallyWritten, WriteCodes.MutationUncertain, true)
        : WriteOutcome is { } outcome && outcome.Code == Code ? UserFaultMapper.FromWriteResult(outcome)
        : result?.Faults.FirstOrDefault() is { } fault ? UserFaultMapper.FromAnalysisFault(fault) : null;
    public IReadOnlyList<OutputPlotArtifact> Plots => document?.Artifacts.OfType<OutputPlotArtifact>().ToArray() ?? [];
    private BlockedPlotPreview? coxCurve;
    private BlockedPlotPreview? sizedCoxCurve;
    internal BlockedPlotPreview? CoxCurvePreview
    {
        get => sizedCoxCurve ?? coxCurve;
        private set { coxCurve = value; sizedCoxCurve = null; }
    }
    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<OutputPlotArtifact, SurvivalPresentation> survivalPreviews = new();
    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<OutputPlotArtifact, PortablePreview> portablePreviews = new();
    private sealed record PortablePreview(BlockedPlotPreview? Preview, string? LabelNotice);
    private sealed record LegacyPlotPreview(BlockedPlotPreview? Preview);
    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<OutputPlotArtifact, LegacyPlotPreview> legacyPreviews = new();
    private sealed record SurvivalPresentation(KaplanMeierPlotArtifactData? Curve, BlockedPlotPreview? Preview);
    private SurvivalPresentation PresentSurvival(OutputPlotArtifact plot) => survivalPreviews.GetValue(plot, artifact =>
    {
        var curve = artifact.Data?.KaplanMeier;
        return new(curve, curve is null ? null : SurvivalWorksheetPlots.Preview(artifact, curve, strings));
    });
    internal KaplanMeierPlotArtifactData? SurvivalCurve(OutputPlotArtifact plot) => IsSurvivalInput ? PresentSurvival(plot).Curve : null;
    internal BlockedPlotPreview? PreviewPlot(OutputPlotArtifact plot) => (host is IOfficeChartHost || GraphicsSvg.IsGraphics(plot)) && PortableWorksheetCharts.Supports(plot)
        ? PresentPortable(plot).Preview
        : ResizeLegacy(LegacyPreviewPlot(plot), ChartSize(plot));
    private BlockedPlotPreview? LegacyPreviewPlot(OutputPlotArtifact plot) =>
        legacyPreviews.GetValue(plot, artifact => new(BuildLegacyPreview(artifact))).Preview;
    private BlockedPlotPreview? BuildLegacyPreview(OutputPlotArtifact plot) => IsCategoricalInput ? CategoricalWorksheetPlots.Preview(plot)
        : (IsAgreementPair || IsTheilSen) ? AgreementWorksheetPlots.Preview(plot)
        : IsBlockedInput ? BlockedWorksheetPlots.Preview(plot)
        : IsRegressionModel ? AgreementWorksheetPlots.Preview(plot)
        : IsSurvivalInput ? PresentSurvival(plot).Preview
        : SupplementaryWorksheetPlots.Preview(plot, PreparedHistogram, strings?.Culture.TwoLetterISOLanguageName == "sk");
    internal OutputDocument? PreparedDocument => document;
    private PortablePreview PresentPortable(OutputPlotArtifact plot) => portablePreviews.GetValue(plot, artifact =>
    {
        if (GraphicsSvg.IsGraphics(artifact))
            return Graphics?.ViewValid == false ? new(null, "GraphicsInvalidOption")
                : new(GraphicsSvg.Preview(artifact, Graphics?.Capture(GraphicsCulture), ChartSize(artifact), lifetime.Token, out var graphicsNotice), graphicsNotice);
        if (PolarSvg.IsPolar(artifact))
            return new(PolarSvg.Preview(artifact, Polar, strings, ChartSize(artifact), lifetime.Token, out var polarNotice), polarNotice);
        var preview = SankeySvg.IsSankey(artifact)
            ? SankeySvg.Preview(artifact, Sankey?.Appearance ?? new(), strings, ChartSize(artifact), lifetime.Token, out var notice)
            : PortableWorksheetCharts.Preview(artifact, strings, CdfAppearance, lifetime.Token, out notice, ChartSize(artifact));
        return new(preview, notice);
    });

    internal string? VectorLabelNotice(OutputPlotArtifact plot) =>
        (host is IOfficeChartHost || GraphicsSvg.IsGraphics(plot)) && PortableWorksheetCharts.Supports(plot) ? PresentPortable(plot).LabelNotice : null;
    internal BlockedSubjectPreparation? PreparedBlockedInput => blocked;
    internal SpreadsheetAnalysisInput? PreparedCategoricalInput => categorical;
    internal SpreadsheetAnalysisInput? PreparedAgreementInput => agreement;
    public PreparedLinearModelInput? ValidatedLinearModel => Current ? regressionModel as PreparedLinearModelInput : null;
    public PreparedGeeInput? ValidatedGee => Current ? regressionModel as PreparedGeeInput : null;
    public PreparedCategoricalLogitInput? ValidatedCategoricalLogit => Current ? regressionModel as PreparedCategoricalLogitInput : null;
    public PreparedPoissonLogInput? ValidatedPoissonLog => Current ? regressionModel as PreparedPoissonLogInput : null;
    public PreparedGaussianIdentityInput? ValidatedGaussianIdentity => Current ? regressionModel as PreparedGaussianIdentityInput : null;
    public PreparedNegativeBinomial2Input? ValidatedNegativeBinomial2 => Current ? regressionModel as PreparedNegativeBinomial2Input : null;
    public PreparedBinomialGlmInput? ValidatedBinomialGlm => Current ? regressionModel as PreparedBinomialGlmInput : null;
    public PreparedGammaGlmInput? ValidatedGammaGlm => Current ? regressionModel as PreparedGammaGlmInput : null;
    public PreparedZeroInflatedPoissonInput? ValidatedZeroInflatedPoisson => Current ? regressionModel as PreparedZeroInflatedPoissonInput : null;
    public PreparedCoxInput? ValidatedCox => Current ? regressionModel as PreparedCoxInput : null;
    public PreparedMmrmInput? ValidatedMmrm => Current ? regressionModel as PreparedMmrmInput : null;
    public PreparedLmmInput? ValidatedLmm => Current ? regressionModel as PreparedLmmInput : null;
    private static bool IsRegressionWriteBlock(string code) => code is
        "gee.unsafe-write" or "categorical-logit.unsafe-write" or "linear-model.unsafe-write" or
        "poisson-log.unsafe-write" or "gaussian-identity.unsafe-write" or "negative-binomial-2.unsafe-write" or
        "binomial-glm.unsafe-write" or "gamma-glm.unsafe-write" or
        ZeroInflatedPoissonResult.UnsafeWriteCode or CoxAnalysisResult.UnsafeWriteCode or MmrmAnalysisResult.UnsafeWriteCode or LmmAnalysisResult.UnsafeWriteCode;
    internal IReadOnlyList<AnalysisFault> StepwiseFaults => result?.Faults ?? Array.Empty<AnalysisFault>();
    public string? AgreementRunFaultMessage => IsDeming || IsBlandAltman || IsKappa || IsLin || IsRankPair || IsRegressionModel ||
        IsCompetingRisk ? result?.Faults.FirstOrDefault()?.Message : null;
    public string? AgreementWriteBlockReason
    {
        get
        {
            if (IsRegressionModel) return document?.Artifacts.OfType<OutputDiagnosticArtifact>().FirstOrDefault(
                diagnostic => IsRegressionWriteBlock(diagnostic.Code))?.Message;
            if (result?.TypedDetail is not { } detail) return null;
            KendallCorrelationAnalysisResult? kendall = null;
            TheilSenAnalysisResult? theilSen = null;
            if (IsKendall && detail.TryGet(ref kendall)) return kendall!.Inference.Tau.HasValue
                ? null : "Kendall’s tau-b is unavailable. Review the diagnostic and select two varying measurement columns in a supported range.";
            BlockedOmnibusResult? blockedOmnibus = null;
            if (detail.TryGet(ref blockedOmnibus)) return blockedOmnibus!.WriteBlockReason;
            if (IsTheilSen && detail.TryGet(ref theilSen)) return theilSen!.WriteBlockReason;
            DemingAnalysisResult? deming = null;
            BlandAltmanAnalysisResult? bland = null;
            KappaAnalysisResult? kappa = null;
            LinAnalysisResult? lin = null;
            if (IsDeming && detail.TryGet(ref deming)) return deming!.WriteBlockReason;
            if (IsKappa && detail.TryGet(ref kappa)) return kappa!.WriteBlockReason;
            if (IsLin && detail.TryGet(ref lin)) return lin!.WriteBlockReason;
            return IsBlandAltman && detail.TryGet(ref bland) ? bland!.WriteBlockReason : null;
        }
    }
    public SampleSizeScalarRequest? ValidatedSampleSizeRequest => Current ? scalarInput : null;
    public IReadOnlyList<SpreadsheetValidationIssue> ScalarIssues { get; private set; } = [];
    public IReadOnlyList<OutputTableArtifact> ValueTables => document?.Artifacts.OfType<OutputTableArtifact>()
        .Where(table => draft.PreviewValues || IsPca && table.Id == "pca-summary" || IsPcoa && table.Id == PcoaReport.SummaryId)
        .Select(table => PcoaReportPresentation.LocalizeTable(RocReportPresentation.LocalizeTable(table, strings), strings)).ToArray() ?? [];
    public int MinimumGroups => constraints.MinimumGroups;
    public int MinimumObservations => constraints.MinimumObservations;
    public int NonCellArtifacts => document?.Artifacts.Count(a => a is not OutputTableArtifact) ?? 0;
    public string Code { get; private set; } = "input.not-acquired";
    internal bool CategoricalInputRequiresRevalidation => IsCategoricalInput &&
        (Code is "input.preview-stale" or "user.document-changed" || Code == "output.consent-stale" && !Current);
    internal string? CorrespondenceOperationNotice(OfficeStrings text) => IsCorrespondence
        ? Code == "correspondence.chart-unavailable" ? ChartNotice ?? text["PortableChartUnavailable"]
            : CorrespondenceDiagnosticText.Message(Code, correspondenceInputDiagnostic, text)
        : null;

    public string Guidance => CanCheckManovaRecovery ? strings?["ManovaRecoveryOffer"] ?? RecoveryGuidance :
        RequiresRecovery ? RecoveryGuidance :
        strings is not null && CorrespondenceOperationNotice(strings) is { } correspondenceNotice ? correspondenceNotice : Code switch {
        "office.unsupported-api" => "The pilot requires ExcelApi 1.17. The existing read-only diagnostic remains independent.",
        _ when CategoricalInputRequiresRevalidation => "Run again to check the current references and options. If the source worksheet changed, update its reference first.",
        _ when IsAgreementInput && Code is ("input.preview-stale" or "user.document-changed") =>
            "Run again to check the current agreement input. Update any changed worksheet references first.",
        "input.preview-stale" or "user.document-changed" or "output.consent-stale" => "Click Run analysis to read and validate the current input references again. If a sheet was renamed or replaced, correct its reference first. Write results checks sources and destination afresh.",
        "input.validation-failed" => "Correct the input using the issue codes and physical row/column locations below, then Run again.",
        "input.truncation-declined" => strings?["ReducedInputDeclined"] ??
            "Analysis cancelled. No model was fitted and no results were written.",
        "input.long-shape" => $"{InputRole}: choose one column only. Category and values must be distinct columns on the same worksheet with overlapping rows.",
        "input.invalid-reference" => $"{InputRole ?? "Input range"}: enter one worksheet-qualified A1 range. External workbooks and multiple areas are unavailable.",
        "input.invalid-selection" => $"{InputRole ?? "Input range"}: select one contiguous range. In long format select one column for each role; multiple areas cannot be used.",
        "input.long-alignment" => $"{InputRole ?? "Group/category and numeric values ranges"}: use distinct single columns on the same worksheet with overlapping worksheet rows.",
        "input.long-header-alignment" => "Category and values must start on the same worksheet row for Required/Auto headers. Align the first rows or explicitly choose None for data without headers.",
        "input.paired-shape" => "Choose one numeric measurement column for each paired role.",
        "input.paired-alignment" => "Choose distinct columns on the same worksheet with overlapping worksheet rows.",
        "input.agreement-headers" => "Choose whether the agreement selections include column headings.",
        "input.empty-columns" => "The selected columns contain no used values. Choose columns with data or type a bounded input range.",
        "input.range-count" => "Whole-column verification found too many separate formula areas. Type a smaller bounded input range.",
        "output.inspecting" => "Checking sources and destination. No cells have been changed.",
        "output.agreement-uncertainty" => AgreementWriteBlockReason ?? "Run an eligible agreement design before writing.",
        "output.writing" => "Writing results. Submitted Excel writes cannot be interrupted safely.",
        "input.total-cells" => "The combined input ranges exceed 10,000 cells. Select fewer rows in both ranges.",
        "correspondence.report-capacity" => strings?["correspondence.report-capacity"] ?? "The correspondence report exceeds the retained-result capacity. Select fewer count rows or columns and run again.",
        "input.estimated-bytes" when IsCorrespondence => strings?["CorrespondenceSnapshotBudget"] ?? "This selection exceeds the 64 MiB snapshot budget. Select fewer rows or columns and use shorter labels.",
        "input.estimated-bytes" => "The combined input exceeds the memory budget. Select fewer rows or smaller cell contents.",
        "input.time-budget" => "Input verification exceeded its time budget. Select less data and Run again.",
        "input.range-cells" => "Select a single rectangle of at most 10,000 cells.",
        "output.target-unwritable" => "Choose an unprotected writable workbook and worksheet.",
        "output.target-merged" => "Choose output cells that do not intersect merged areas.",
        "output.sheet-name-collision" => "A worksheet appeared after name allocation. No write was submitted. Click Write results again for a fresh available name.",
        "output.sheet-name-unavailable" => "No available numbered worksheet name could be verified within the bounded search. Choose another base name. No write was submitted.",
        "output.target-invalid" or "output.rejected" => "Check the start cell and sheet name. Output must avoid the input, tables, pivot tables and spill ranges.",
        "output.resource-limit" => strings?["OutputResourceLimit"] ??
            "The retained report exceeds the worksheet publication memory budget. Choose a smaller Output or reduce optional diagnostics.",
        "output.mutation-uncertain" => RecoveryGuidance,
        "analysis.completed" => "Results are ready. Choose an output destination and click Write results. Occupied cells require confirmation.",
        "host.busy" => "Wait for the current operation or request cancellation.",
        _ => "Run reads and validates the input before calculation. Validate input is optional. Save results requires a separate explicit write."
    };
    public bool Busy { get; private set; }
    public bool Current => (IsScalarInput ? scalarInput is not null && scalarDocumentIdentity is not null
        : (source is not null || enteredSource is not null) && sourceToken is not null) && sourceRevision == draft.Revision && draft.IsValid &&
        sourcePreferenceRevision == (preferenceSession?.InputRevision ?? 0);
    internal bool Supported
    {
        get
        {
            if (Graphics is { } graphics) return GraphicsWorkflow.Registered(descriptor) && graphics.IsValid && graphics.Method == descriptor.Id;
            if (Nca is { } nca) return NcaPaneMethod.Registered(descriptor) && nca.IsValid;
            IAnalysisDescriptor registered = null!;
            return (IsMultivariateInputReview ? AnalysisCatalog.TryGetInputReviewById(descriptor.Id, ref registered)
                    : AnalysisCatalog.TryGetById(descriptor.Id, ref registered)) && ReferenceEquals(registered, descriptor)
                && draft.IsValid && descriptor.OptionsType == draft.Snapshot().GetType()
                && (draft is CategoricalOptionDraft
                    ? descriptor.InputTypes.Any(type => type == typeof(PreparedContingencyInput) ||
                        type == typeof(PreparedProportionsInput) || type == typeof(MantelHaenszelInput))
                    : descriptor.InputTypes.Contains(IsScalarInput ? typeof(SampleSizeScalarRequest) : IsAgreementPair ? typeof(PreparedAgreementPairs)
                        : IsAgreementInput ? typeof(PreparedAgreementIcc) : IsBlockedInput ? typeof(BlockedSubjectPreparation)
                        : IsSurvivalInput ? typeof(PreparedSurvivalInput)
                        : IsHotelling || IsClustering ? typeof(SpreadsheetRangeSetData)
                        : Polar is not null ? typeof(PolarWorksheetInput)
                        : Sankey is not null ? typeof(SankeyWorksheetInput)
                        : IsMultivariate || UsesColumnRoleReview || IsProcessOrMatching ? typeof(SpreadsheetRangeData)
                        : IsCompetingRisk ? IsFineGray ? typeof(PreparedFineGrayInput) : typeof(PreparedCompetingRiskInput)
                        : IsCox ? typeof(PreparedCoxInput)
                        : IsMmrm ? typeof(PreparedMmrmInput)
                        : IsLmm ? typeof(PreparedLmmInput)
                        : IsLinearModel ? typeof(PreparedLinearModelInput)
                        : IsPoissonLog ? typeof(PreparedPoissonLogInput)
                        : IsGaussianIdentity ? typeof(PreparedGaussianIdentityInput)
                        : IsNegativeBinomial2 ? typeof(PreparedNegativeBinomial2Input)
                        : IsBinomialGlm ? typeof(PreparedBinomialGlmInput)
                        : IsGammaGlm ? typeof(PreparedGammaGlmInput)
                        : IsZeroInflatedPoisson ? typeof(PreparedZeroInflatedPoissonInput)
                        : IsGee ? typeof(PreparedGeeInput)
                        : IsCategoricalLogit ? typeof(PreparedCategoricalLogitInput)
                        : IsPairedInput ? typeof(SpreadsheetPairedNumericInput)
                        : UsesLabelFrequencies ? typeof(SpreadsheetRangeData) : typeof(GroupedNumericData)));
        }
    }
    private bool CanStartOperation => !disposed && preferenceSession?.Applying != true && !RequiresRecovery && !Picking && !Busy;
    private bool CanUseSelectedRange => !UsesAlignedChartInput && !IsScalarInput && !IsRegressionModel && !IsAgreementInput && !IsPairedInput && !IsSurvivalInput &&
        !IndependentSamples && !IsHotelling && (UsesLabelFrequencies || Orientation != SpreadsheetGroupedOrientation.LongFormat);
    private bool HasInputDraft => IsScalarInput || EnteredCategoricalInput || CanUseSelectedRange ||
        IsHotelling && FirstPairedReference.Text.Length > 0 && SecondPairedReference.Text.Length > 0 ||
        IsSurvivalInput && References.Take(4).Any(reference => reference.Text.Length > 0) ||
        (IndependentSamples || IsPairedInput || IsAgreementPair || Orientation == SpreadsheetGroupedOrientation.LongFormat
            ? CategoryReference.Text.Length > 0 || ValueReference.Text.Length > 0 || InputReference.Text.Length > 0
            : InputReference.Text.Length > 0);
    public bool CanRun => Nca is not null ? CanRunNca :
        !IsMultivariateInputReview && CanStartOperation && !RequiresInputConsent && Supported && HasInputDraft &&
        draft is not RegressionModelOptionDraft { SelectionPreviewError: not null } &&
        (!(IsRegressionModel || IsSurvivalInput || IsCompetingRisk || IsMultivariate || UsesColumnRoleReview || IsProcessOrMatching) || !HasBlockingRunResult);
    private bool HasBlockingRunResult => result is not null && (!(IsDiscriminant || UsesColumnRoleReview || IsProcessOrMatching) || result.Faults.Count == 0);
    public bool CanRequestWrite => !IsMultivariateInputReview && CanStartOperation && Current && AgreementWriteBlockReason is null &&
        LmmComparison?.Eligible != false && document is not null && Tables.Count > 0 &&
        result?.Faults.Count == 0 && !AlreadyWroteDestination;
    private bool AlreadyWroteDestination => document is not null && ReferenceEquals(document, writtenDocument) &&
        writtenDestinationGeneration == destinationGeneration;
    public bool CanInspect => CanRequestWrite && OutputDraftValid;
    internal bool OutputDraftValid => (Destination == SpreadsheetOutputDestination.NewWorksheet && IsSingleOutputCell(StartCell)) ||
        (Destination == SpreadsheetOutputDestination.CurrentWorksheet && OutputReference.IsValid);
    private static bool IsSingleOutputCell(string address)
    {
        try {
            var cell = SpreadsheetRangeAddress.Parse(address);
            return cell.RowCount == 1 && cell.ColumnCount == 1 && cell.WorkbookName.Length == 0;
        } catch (ArgumentException) { return false; }
    }
    public bool CanWrite => CanInspect && plan is not null && intent is not null && Inspection is not null;
    public SpreadsheetOutputDestination Destination { get; private set; }
    public string StartCell { get; private set; } = "J1";
    public string NewSheetName { get; private set; } = "BESHStat results";
    public ChartPlacement ChartPlacement { get; private set; }
    public bool AllowChartImage { get; private set; }
    public bool HasPortableChart => host is IOfficeChartHost && Plots.Any(PortableWorksheetCharts.UsesGuardedPublication);
    public string? ChartNotice { get; private set; }
    internal string? ChartDiagnostic { get; private set; }
    private string newSheetCell = "A1";
    public string? Geometry { get; private set; }
    public string? OutputTruncationNotice { get; private set; }
    public RangeReferenceState InputReference { get; }
    public RangeReferenceState CategoryReference { get; }
    public RangeReferenceState ValueReference { get; }
    public RangeReferenceState TestSdReference { get; }
    public RangeReferenceState PredictionReference { get; }
    public RangeReferenceState OutputReference { get; }
    public SpreadsheetGroupedOrientation Orientation { get; private set; } = SpreadsheetGroupedOrientation.GroupsInColumns;
    public SpreadsheetHeaderMode Header { get; private set; } = SpreadsheetHeaderMode.Required;
    public bool Picking => References.Any(r => r.Armed || r.Busy);
    private RangeReferenceState[] References => [InputReference, CategoryReference, ValueReference, TestSdReference, PredictionReference, OutputReference, .. graphicsExtraReferences];
    public bool IndependentSamples => (descriptor.Id == AnalysisIds.UnpairedTTest || IsMannWhitney) && Orientation == SpreadsheetGroupedOrientation.GroupsInColumns;
    public bool IsIndependentTTest => descriptor.Id == AnalysisIds.UnpairedTTest;
    public bool IsPairedTTest => descriptor.Id == AnalysisIds.PairedTTest;
    public bool IsKendall => descriptor.Id == AnalysisIds.KendallRankCorrelation;
    public bool IsTheilSen => descriptor.Id == AnalysisIds.TheilSenSimpleRegression;
    public bool IsRankPair => IsKendall || IsTheilSen;
    public bool IsSpearman => descriptor.Id == AnalysisIds.SpearmanRankCorrelation;
    public bool IsWilcoxon => draft is WilcoxonOptionDraft;
    public bool IsPairedInput => descriptor.InputTypes.Contains(typeof(SpreadsheetPairedNumericInput));
    public bool IsCochranQ => descriptor.Id == AnalysisIds.CochranQ;
    public bool IsSkillingsMack => descriptor.Id == AnalysisIds.SkillingsMack;
    public bool IsBlockedInput => descriptor.InputTypes.Contains(typeof(BlockedSubjectPreparation));
    public bool IsCategoricalInput => draft is CategoricalOptionDraft;
    public bool IsAgreementInput => draft is AgreementOptionDraft;
    public bool IsSurvivalInput => draft is SurvivalOptionDraft;
    public bool IsCox => draft is CoxOptionDraft;
    public bool IsCompetingRisk => draft is CompetingRiskOptionDraft;
    public bool IsFineGray => draft is CompetingRiskOptionDraft { IsFineGray: true };
    public bool IsMmrm => draft is MmrmOptionDraft;
    public bool IsLmm => draft is LmmOptionDraft;
    public bool RequiresSurvivalGroup => draft is SurvivalOptionDraft { RequiresGroup: true };
    public SurvivalOptionDraft? SurvivalDraft => draft as SurvivalOptionDraft;
    public RangeReferenceState SurvivalTimeReference => InputReference;
    public RangeReferenceState SurvivalStatusReference => CategoryReference;
    public RangeReferenceState SurvivalGroupReference => ValueReference;
    public RangeReferenceState SurvivalStratumReference => TestSdReference;
    public bool IsPassingBablok => draft is PassingBablokOptionDraft;
    public bool IsDeming => draft is DemingOptionDraft;
    public bool IsBlandAltman => draft is BlandAltmanOptionDraft;
    public bool IsKappa => draft is KappaOptionDraft;
    public bool IsLin => draft is LinOptionDraft;
    public bool IsAgreementPair => IsPassingBablok || IsDeming || IsBlandAltman || IsKappa || IsLin;
    public bool RequiresStandardDeviations => draft is DemingOptionDraft { RequiresStandardDeviations: true };
    public bool EnteredCategoricalInput => draft is CategoricalOptionDraft { EnteredInput: true };
    public bool CategoricalHeadersAvailable => draft is CategoricalOptionDraft { AllowsHeaders: true };
    public bool IsScalarInput => draft is SampleSizeOptionDraft;
    public bool IsLinearModel => draft is LinearModelOptionDraft;
    public bool IsGee => draft is GeeOptionDraft;
    public bool IsCategoricalLogit => draft is CategoricalLogitOptionDraft;
    public bool IsPoissonLog => draft is PoissonLogOptionDraft;
    public bool IsGaussianIdentity => draft is GaussianIdentityOptionDraft;
    public bool IsBinomialGlm => draft is BinomialGlmOptionDraft;
    public bool IsGammaGlm => draft is GammaGlmOptionDraft;
    public bool IsNegativeBinomial2 => draft is NegativeBinomial2OptionDraft;
    public bool IsZeroInflatedPoisson => draft is ZeroInflatedPoissonOptionDraft;
    public bool IsRegressionModel => draft is RegressionModelOptionDraft;
    public bool UsesTypedInputPresentation => UsesAlignedChartInput || IsBlockedInput || IsCategoricalInput || IsAgreementInput || IsScalarInput || IsRankPair || IsRegressionModel || IsSurvivalInput || IsCompetingRisk || IsMultivariate || UsesColumnRoleReview || IsProcessOrMatching;
    private bool RequiresEmptyConfirmation => Nca is not null || HasBoundedCorrespondenceReport || UsesTypedInputPresentation && !IsMultivariate;
    public RangeReferenceState FirstPairedReference => CategoryReference;
    public RangeReferenceState SecondPairedReference => ValueReference;
    public bool UsesLabelFrequencies => draft is DistributionPlotDraft { Options.DiscreteFrequencies: true };
    public bool IsMannWhitney => descriptor.Id == AnalysisIds.MannWhitney;
    public bool IsUnivariateOutliers => descriptor.Id == AnalysisIds.UnivariateOutliers;
    public bool IsVarianceOrSymmetry => descriptor.Id is AnalysisIds.HomogeneityOfVariance or AnalysisIds.Symmetry;
    public string? HistogramPayload => MannWhitneyResult?.HistogramPayload;
    private BESHStatNG.Core.CategoricalHistogramResult? PreparedHistogram => MannWhitneyResult?.Histogram;
    private MannWhitneyApplicationResult? MannWhitneyResult
    {
        get { MannWhitneyApplicationResult? prepared = null;
            return result?.TypedDetail is { } detail && detail.TryGet(ref prepared) ? prepared : null; }
    }
    public string Interpretation => UsesAlignedChartInput || IsCategoricalInput || IsAgreementInput || IsRegressionModel || IsSurvivalInput || IsProcessOrMatching ? ""
        : IsBlockedInput ? $"Subjects in worksheet rows, treatments in columns. Headers: {Header}."
        : IsPairedInput ? $"Paired worksheet rows; headers: {Header}" : $"{Orientation}; headers: {Header}";
    public event Action? Changed;

    public AnalysisPilotState(IAnalysisDescriptor descriptor, AnalysisOptionDraft draft, IWorkbookAdapter workbook, IPilotHost host,
        GroupedInputConstraints? constraints = null, PreferenceSnapshot? preferences = null,
        OfficePreferenceSession? preferenceSession = null, DiagnosticEmitter? diagnostics = null,
        IGeeBackgroundExecution? geeBackground = null, OfficeStrings? strings = null)
    {
        this.descriptor = descriptor; this.draft = draft; this.workbook = workbook; this.host = host;
        this.geeBackground = geeBackground;
        this.strings = strings;
        this.constraints = constraints ?? draft.InputConstraints; this.preferences = preferences ?? PreferenceSnapshot.Defaults();
        Header = draft.InitialInputHeader;
        this.preferenceSession = preferenceSession; diagnosticEmitter = diagnostics;
        preferenceRevision = preferenceSession?.Revision ?? 0;
        preferenceParticipation = preferenceSession?.Participate(() => !Busy && !Picking, RetirePreferencesAsync);
        if (preferenceSession is not null) { draft.FollowGlobalAlpha(preferenceSession.Effective.DefaultAlpha); preferenceSession.Changed += PreferencesChanged; }
        WriteOutcome = (host as IPilotSafetyHost)?.LastWriteOutcome;
        InputReference = new(host as IRangeCaptureHost, false, Invalidate, WaitForRetirementsAsync, draft is LinearModelOptionDraft or ManovaOptionDraft);
        if (draft is PcoaOptionDraft pcoa) pcoa.InputWidth = () =>
        {
            if (InputReference.Text.Length == 0) return null;
            try { return SpreadsheetRangeAddress.Parse(InputReference.Text).ColumnCount; }
            catch (ArgumentException) { return null; }
        };
        CategoryReference = new(host as IRangeCaptureHost, false, Invalidate, WaitForRetirementsAsync);
        ValueReference = new(host as IRangeCaptureHost, false, Invalidate, WaitForRetirementsAsync);
        TestSdReference = new(host as IRangeCaptureHost, false, Invalidate, WaitForRetirementsAsync);
        PredictionReference = new(host as IRangeCaptureHost, false, Invalidate, WaitForRetirementsAsync);
        PredictionReference.Changed += ReferenceChanged;
        TestSdReference.Changed += ReferenceChanged;
        OutputReference = new(host as IRangeCaptureHost, true, OutputReferenceEdited, WaitForRetirementsAsync);
        if (IsScalarInput) OutputReference.SetDefault(StartCell);
        InputReference.Changed += ReferenceChanged; OutputReference.Changed += OutputReferenceChanged;
        CategoryReference.Changed += ReferenceChanged; ValueReference.Changed += ReferenceChanged;
        if (IsSurvivalInput || IsCox || IsMmrm || IsLmm || IsCompetingRisk || Polar is not null || Graphics is not null || Nca is not null) { Destination = SpreadsheetOutputDestination.NewWorksheet; StartCell = newSheetCell; }
        if (strings is not null) strings.Changed += PreviewLanguageChanged;
        if (draft is DistributionCurveDraft curves) curves.AppearanceChanged += CurveAppearanceChanged;
        if (Sankey is { } sankey) sankey.AppearanceChanged += CurveAppearanceChanged;
        if (Polar is { } polar) polar.AppearanceChanged += CurveAppearanceChanged;
        InitGraphics();
        draft.Changed += OptionsChanged; host.Invalidated += Invalidate;
        if (draft is LinearModelOptionDraft linearDraft) linearDraft.ObservationPresentationChanged += ProjectLinearObservationWeights;
    }
    private void PreviewLanguageChanged() => portablePreviews.Clear();
    private CdfWorksheetAppearance? CdfAppearance =>
        draft is DistributionCurveDraft { Kind: SpreadsheetAnalysisKind.CumulativeDistributionPlot } curves ? curves.Appearance : null;
    private void CurveAppearanceChanged()
    {
        portablePreviews.Clear();
        DestinationEdited();
    }

    private void PreferencesChanged()
    {
        if (disposed || preferenceSession is null) return;
        if (!preferenceSession.Applying && preferenceRevision != preferenceSession.Revision) {
            preferenceRevision = preferenceSession.Revision;
            var previousCode = Code;
            draft.FollowGlobalAlpha(preferenceSession.Effective.DefaultAlpha);
            if (RequiresRecovery) Code = "output.mutation-uncertain";
            else if (previousCode == WriteCodes.Completed && WriteOutcome?.State == OutputWriteState.Completed) Code = previousCode;
        }
        Changed?.Invoke();
    }
    private async Task RetirePreferencesAsync()
    {
        if (preferenceSession?.ApplyingPresentationOnly == true)
        {
            DestinationEdited();
            await WaitForRetirementsAsync(lifetime.Token);
            return;
        }
        Invalidate();
        await WaitForRetirementsAsync(lifetime.Token);
        if (RequiresRecovery) Code = "output.mutation-uncertain";
        else if (WriteOutcome?.State == OutputWriteState.Completed) Code = WriteOutcome.Code;
    }
    private void SetStage(ExecutionStage stage) { Stage = stage; Changed?.Invoke(); }
    private Task ReportAsync(string code, string stage, string? outcome = null)
    {
        if (diagnosticRun is not { } run) return Task.CompletedTask;
        var metadata = new Dictionary<string, string> { ["host"] = "office" };
        if (outcome is not null) metadata["outcome"] = outcome;
        return run.ReportAsync(code, stage, metadata);
    }
    private async Task EnsureDiagnosticRunAsync()
    {
        if (diagnosticRun is null && diagnosticEmitter is not null)
            diagnosticRun = await diagnosticEmitter.StartAsync(descriptor.Id, (preferenceSession?.Effective ?? preferences).TraceEnabled);
    }
    private void ReferenceChanged() => Changed?.Invoke();
    private void OutputReferenceChanged()
    {
        if (settingDestination) return;
        if (OutputReference.Code == "user.document-changed" && Current) { Invalidate(); return; }
        if (Destination == SpreadsheetOutputDestination.CurrentWorksheet &&
            !OutputReference.Armed && !OutputReference.Busy && StartCell != OutputReference.Text)
            OutputReferenceEdited();
        Changed?.Invoke();
    }
    private void OutputReferenceEdited()
    {
        if (settingDestination || Destination != SpreadsheetOutputDestination.CurrentWorksheet) return;
        outputCellEdited = true;
        StartCell = OutputReference.Text;
        AllowChartImage = false;
        ResetCorrespondenceOutputPosition();
        DestinationEdited();
    }
    private void DestinationEdited()
    {
        destinationGeneration++;
        if (activeDestinationGeneration.HasValue && !writing) pending?.Cancel();
        ClearOutput();
        if (document is not null)
            Code = RequiresRecovery ? "output.mutation-uncertain" : "analysis.completed";
        QueueRetirement(true);
        Changed?.Invoke();
    }
    private void QueueRetirement(bool outputOnly = false) => retirement = RetireAfterAsync(retirement, outputOnly);
    private async Task RetireAfterAsync(Task previous, bool outputOnly)
    {
        await previous;
        if (outputOnly) await host.InvalidateOutputAsync(); else await host.InvalidateAsync();
    }
    private async Task WaitForRetirementsAsync(CancellationToken token)
    {
        Task observed;
        do { observed = retirement; await observed.WaitAsync(token); } while (!ReferenceEquals(observed, retirement));
    }
    public void SetInterpretation(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        if (IsPairedInput || UsesTypedInputPresentation) orientation = SpreadsheetGroupedOrientation.GroupsInColumns;
        if (disposed || (Orientation == orientation && Header == header)) return;
        Orientation = orientation; Header = header; Invalidate();
    }
    public Task AcquireSelectionAsync()
    {
        // Fallback is independent of event support. The existing reader acquires the selection.
        InputReference.Edit(""); return AcquireAsync();
    }
    private void OptionsChanged()
    {
        if (!InvalidateManovaProjection()) InvalidateCore(clearChoices: false);
    }
    public void Invalidate() => InvalidateCore(clearChoices: true);
    private void InvalidateCore(bool clearChoices)
    {
        if (disposed) return;
        if (clearChoices)
        {
            draft.InvalidateInput();
            discriminantPriorSource = null;
            lmmComparator = null;
        }
        foreach (var reference in References) reference.Stop();
        generation++; pending?.Cancel(); source = null; grouped = null; paired = null; blocked = null; categorical = null; agreement = null;
        ClearMultivariate();
        ClearNcaValidation();
        AncovaReview = null;
        ancovaConsentIsReview = false;
        manovaSourceBinding = manovaFitIdentity = null;
        scalarInput = null; scalarDocumentIdentity = null; ScalarIssues = []; regressionModel = null; geeSnapshot = null; geeRequest = null;
        worksheetWorkerRequest = null; predictionRequest = null;
        survival = null; survivalSources = null; coxOptions = null; coxPrediction = null; mmrmOptions = null; lmmOptions = null;
        enteredSource = null; sourceToken = session = null;
        retainedLinearWeights = null;
        sankeyInput = null;
        polarInput = null; polarConsentWasValidation = false;
        InvalidateGraphics();
        result = null; document = null; writtenDocument = null; fittedModel = null; SelectedFittedArtifact = null;
        lmmSummary = null; LmmComparison = null;
        AllowChartImage = TablesOnly = false;
        CoxCurvePreview = null; Tables = []; ClearOutput(); Code = RequiresRecovery ? "output.mutation-uncertain" : "input.preview-stale";
        Preview = null; skippedObservations = []; ShowPreview = false; validationRequested = false; InputRole = null; InputNotices = []; InputTruncationNotice = null;
        pendingInputConsent = acceptedInputConsent = null;
        QueueRetirement(outputOnly: lmmComparator is not null); Changed?.Invoke();
    }
    private void ClearOutput()
    {
        correspondencePlannedWindow = null; plan = null; intent = null; Inspection = null; awaitingEmptyConfirmation = false;
        OccupiedCells = []; Geometry = null; OutputTruncationNotice = null; ChartNotice = null; ChartDiagnostic = null;
        SheetNameNotice = null; ResolvedWorksheetName = null;
        chartReviewInspection = null; inspectedChartDecisions = null; inspectedImageCapability = null;
    }
    public void Reset()
    {
        if (Busy || disposed) return;
        Invalidate(); foreach (var reference in References) reference.Reset();
        Orientation = SpreadsheetGroupedOrientation.GroupsInColumns; Header = draft.ResetInputHeader;
        Destination = SpreadsheetOutputDestination.CurrentWorksheet; StartCell = "J1"; NewSheetName = "BESHStat results";
        newSheetCell = "A1"; ChartPlacement = default; AllowChartImage = false; outputCellEdited = false;
        if (IsSurvivalInput || IsCox || IsMmrm || IsLmm || IsCompetingRisk || Polar is not null || Graphics is not null || Nca is not null) { Destination = SpreadsheetOutputDestination.NewWorksheet; StartCell = newSheetCell; }
        if (IsScalarInput) OutputReference.SetDefault(StartCell);
        draft.Reset(); Code = RequiresRecovery ? "output.mutation-uncertain" : "input.not-acquired";
        Changed?.Invoke();
    }
    public void SetDestination(SpreadsheetOutputDestination destination, string cell, string name)
    {
        if (disposed || (Destination == destination && StartCell == cell && NewSheetName == name)) return;
        ResetCorrespondenceOutputPosition();
        AllowChartImage = false;
        Destination = destination; StartCell = cell; NewSheetName = name;
        if (destination == SpreadsheetOutputDestination.NewWorksheet) newSheetCell = cell;
        if (destination == SpreadsheetOutputDestination.CurrentWorksheet && OutputReference.Text != cell)
        {
            outputCellEdited = true;
            settingDestination = true;
            try { OutputReference.Edit(cell); }
            finally { settingDestination = false; }
        }
        DestinationEdited();
    }
    public void SwitchDestination(SpreadsheetOutputDestination destination)
    {
        var cell = destination == SpreadsheetOutputDestination.NewWorksheet ? newSheetCell : OutputReference.Text;
        if (destination == SpreadsheetOutputDestination.CurrentWorksheet && !IsScalarInput && !outputCellEdited && cell.Length == 0)
        {
            ResetCorrespondenceOutputPosition();
            AllowChartImage = false;
            Destination = destination; StartCell = "J1";
            DestinationEdited();
            return;
        }
        SetDestination(destination, cell, NewSheetName);
    }
    public void SetAllowChartImage(bool allow)
    {
        if (disposed || AllowChartImage == allow && !TablesOnly) return;
        TablesOnly = false;
        AllowChartImage = allow;
        DestinationEdited();
    }

    public void SetChartPlacement(ChartPlacement placement)
    {
        if (disposed || !Enum.IsDefined(placement) || ChartPlacement == placement) return;
        ChartPlacement = placement;
        DestinationEdited();
    }
    public void Cancel()
    {
        _ = ReportAsync("diagnostic.user.cancelled", "invocation");
        if (writing)
        {
            if (manovaWritingPlan is { } attempt && host is WorkbookTransport concrete)
                _ = concrete.CancelManovaWriteAsync(attempt);
            else { pending?.Cancel(); QueueRetirement(); }
            Code = "output.cancellation-requested";
        }
        else if (!Busy && chartReviewInspection is not null)
        {
            ClearOutput(); QueueRetirement(true); Code = "user.cancelled";
        }
        else if (Busy && (activeDestinationGeneration.HasValue || Stage == ExecutionStage.Analysis))
        {
            generation++; pending?.Cancel(); ClearOutput(); QueueRetirement(true); Code = "user.cancelled";
        }
        else { Invalidate(); Code = "user.cancelled"; }
        Changed?.Invoke();
    }
    private WorksheetCellPolicy? worksheetPolicy;

    private WorksheetCellPolicy WorksheetPolicy => worksheetPolicy ??
        throw new InvalidOperationException("Worksheet work requires an active analysis operation.");

    private Task<WorkbookResult<SpreadsheetRangeData>> ReadWorkbookInputAsync(SpreadsheetRangeReference? reference,
        CancellationToken token, long version)
    {
        if (workbook is WorkbookAdapter workbookAdapter)
            return workbookAdapter.ReadForOperationAsync(reference, WorksheetPolicy.Input, token,
                () => { if (Accept(version, token)) pending?.CancelAfter(TimeSpan.FromSeconds(30)); });
        return reference is null ? workbook.ReadSelectionAsync(cancellationToken: token)
            : workbook.ReadRangeAsync(reference, cancellationToken: token);
    }

    private bool receivingCorrespondenceReport;
    private Action<int>? beginCorrespondenceTransfer;

    internal static TimeSpan CorrespondenceTransferCeiling(int pages)
    {
        if (pages <= 0) throw new ArgumentOutOfRangeException(nameof(pages));
        // The large report sends hundreds of validated slices. Its transfer budget
        // covers two seconds per slice plus one minute of fixed overhead. The
        // separate 30-second inactivity watchdog still stops the first stalled slice.
        return TimeSpan.FromSeconds(Math.Min(1200L, 60L + 2L * pages));
    }

    private async Task Operation(Func<CancellationToken, long, Task> action, bool usesDestination = false)
    {
        if (disposed || Busy || preferenceSession?.Applying == true) return;
        Stage = ExecutionStage.None;
        Busy = true;
        worksheetPolicy = WorksheetCellPolicy.Office(preferenceSession?.Effective ?? preferences);
        var version = generation;
        // Acquisition and publication have their own bounded phase. The worker
        // watchdog starts at dispatch and needs its full allocation.
        using var overall = CancellationTokenSource.CreateLinkedTokenSource(lifetime.Token);
        overall.CancelAfter(TimeSpan.FromSeconds(215));
        receivingCorrespondenceReport = false;
        beginCorrespondenceTransfer = pages =>
        {
            if (receivingCorrespondenceReport) return;
            overall.Token.ThrowIfCancellationRequested();
            receivingCorrespondenceReport = true;
            overall.CancelAfter(CorrespondenceTransferCeiling(pages));
        };
        using var bound = CancellationTokenSource.CreateLinkedTokenSource(overall.Token);
        bound.CancelAfter(TimeSpan.FromSeconds(30));
        pending = bound;
        activeDestinationGeneration = usesDestination ? destinationGeneration : null;
        try { Changed?.Invoke(); await WaitForRetirementsAsync(bound.Token); if (Accept(version, bound.Token)) await action(bound.Token, version); }
        catch (OperationCanceledException)
        {
            if (VersionsCurrent(version))
            {
                var fitDeadline = (UseRegressionWorker || UseSurvivalWorker || IsCompetingRisk || IsBlockedInput || IsMultivariate || IsProcessOrMatching ||
                    draft is NormalityOptionDraft { IncludeKs: true } or
                        KruskalWallisOptionDraft { PostHocMethod: not KruskalWallisPostHocMethod.None }) && Stage == ExecutionStage.Analysis ||
                    IsProcessOrMatching && Stage == ExecutionStage.Validation ||
                    Nca is not null && Stage is (ExecutionStage.Validation or ExecutionStage.Analysis);
                if (usesDestination || fitDeadline) { ClearOutput(); QueueRetirement(true); }
                else Invalidate();
                Code = lifetime.IsCancellationRequested ? "user.cancelled"
                    : receivingCorrespondenceReport && overall.IsCancellationRequested ? "correspondence.transfer-deadline"
                    : fitDeadline ? WorkerStatus("gee.worker.timeout")
                    : usesDestination ? "output.time-budget" : "input.time-budget";
                ShowPreview = !lifetime.IsCancellationRequested;
            }
        }
        catch (SpreadsheetInputValidationException ex)
        {
            if (VersionsCurrent(version))
            {
                ClearOutput(); ShowPreview = true;
                if (IsScalarInput) { ScalarIssues = ex.Report.Issues; Code = "input.validation-failed"; }
                else Code = Safe(ex.Report.Issues[0].Code);
            }
        }
        catch (GroupedInputException ex) { if (VersionsCurrent(version)) { ClearOutput(); Code = ex.Code; ShowPreview = true; } }
        catch (Exception) { if (VersionsCurrent(version)) { ClearOutput(); Code = "host.operation-failed"; } }
        finally {
            try
            {
                if (diagnosticRun is not null && !disposed) {
                    if (Code is "input.validation-failed" || Code.StartsWith("input.", StringComparison.Ordinal) && Code != "input.not-acquired") await ReportAsync("diagnostic.validation.rejected", "validation");
                    else if (Code == "host.operation-failed") await ReportAsync("diagnostic.run.failed", "invocation");
                }
            }
            finally
            {
                if (pending == bound) pending = null;
                beginCorrespondenceTransfer = null;
                worksheetPolicy = null;
                activeDestinationGeneration = null;
                Busy = false;
                if (!disposed) Changed?.Invoke();
            }
        }
    }

    private void StartWorkerDeadline(long version, CancellationToken token, bool normality = false)
    {
        token.ThrowIfCancellationRequested();
        if (!Accept(version, token) || pending is null || pending.Token != token)
            throw new OperationCanceledException(token);
        // The bridge allows longer runs for normality simulations and Kruskal-Wallis families.
        // Keep five seconds for invoking the bridge and releasing a timed-out worker.
        pending.CancelAfter(TimeSpan.FromSeconds(normality ? 185 : 35));
    }
    private bool VersionsCurrent(long version) => !disposed && version == generation &&
        (!activeDestinationGeneration.HasValue || activeDestinationGeneration == destinationGeneration);
    private bool Accept(long version, CancellationToken token)
    {
        if (!VersionsCurrent(version)) return false;
        // A deadline is a visible failed operation even if an adapter returned a cancellation reply.
        token.ThrowIfCancellationRequested();
        return true;
    }
    private static string Safe(string? code) => code is "workbook.ok" or "host.busy" or "user.cancelled" or "user.document-changed" or
        "office.unavailable" or "office.unsupported-api" or "input.range-cells" or "input.range-count" or "input.empty-columns" or "input.invalid-selection" or "input.time-budget" or
        "input.estimated-bytes" or "input.preview-stale" or "input.total-cells" or "input.validation-failed" or "input.invalid-reference" or "input.paired-alignment" or "input.linear-area-alignment" or "discriminant.capacity-input" or "range.capture-unavailable" or "output.rejected" or "output.resource-limit" or "output.mutation-uncertain" or "output.target-unwritable" or
        "output.target-merged" or "output.target-invalid" or "output.chart-placement-unavailable" or "output.sheet-name-collision" or "output.sheet-name-adjusted" or "output.sheet-name-unavailable" or "output.consent-stale" ? code : "host.operation-failed";

    public Task AcquireAsync() => Operation(async (token, version) => {
        await EnsureDiagnosticRunAsync();
        ShowPreview = validationRequested = true;
        await AcquireWithinOperationAsync(token, version, allowSelection: true, reviewMultivariate: HasMultivariateInputReview || UsesColumnRoleReview,
            validateProcessOrMatching: IsProcessOrMatching);
    });
    public Task ValidateAsync() => Operation(async (token, version) => {
        await EnsureDiagnosticRunAsync();
        ShowPreview = validationRequested = true;
        if (Nca is { } nca)
        {
            if (Accept(version, token)) await ValidateNcaAsync(nca, token, version);
            return;
        }
        if (IsManova && Current && source is { } manovaInput)
        {
            await ValidateColumnRoleAsync(manovaInput, token, version);
            return;
        }
        if (HasMultivariateInputReview && Current && document is not null && source is { } retained)
        {
            await ValidateFactorOrDiscriminantAsync(retained, true, token, version);
            return;
        }
        if (IsProcessOrMatching && Current)
        {
            if (document is null) await ValidateProcessOrMatchingAsync(source!, token, version);
            else if (await CheckPreparedSourceAsync(token, version)) Code = "workbook.ok";
            return;
        }
        await AcquireWithinOperationAsync(token, version, allowSelection: IsPcoa || HasMultivariateInputReview || UsesColumnRoleReview || IsProcessOrMatching,
            reviewMultivariate: HasMultivariateInputReview || UsesColumnRoleReview, validateProcessOrMatching: IsProcessOrMatching);
    });

    private async Task AcquireWithinOperationAsync(CancellationToken token, long version, bool allowSelection = false,
        bool reviewMultivariate = false, bool validateProcessOrMatching = false)
    {
        SetStage(ExecutionStage.Acquisition);
        await ReportAsync("diagnostic.stage.entered", "acquisition");
        if (!Accept(version, token)) return;
        if (draft is SampleSizeOptionDraft sizing)
        {
            await ValidateScalarAsync(sizing, token, version);
            return;
        }
        if (RequiresRecovery) { Code = "output.mutation-uncertain"; return; }
        source = null; grouped = null; paired = null; blocked = null; categorical = null; agreement = null;
        regressionModel = null; geeSnapshot = null; geeRequest = null; worksheetWorkerRequest = null; enteredSource = null;
        survival = null; survivalSources = null; coxOptions = null; coxPrediction = null; mmrmOptions = null; lmmOptions = null;
        sourceToken = session = null; result = null; document = null; writtenDocument = null;
        retainedLinearWeights = null;
        fittedModel = null; SelectedFittedArtifact = null; CoxCurvePreview = null; Tables = []; ClearOutput();
        lmmSummary = null; LmmComparison = null;
        Preview = null; skippedObservations = []; InputRole = null; InputNotices = []; InputTruncationNotice = null;
        pendingInputConsent = acceptedInputConsent = null;
        AncovaReview = null;
        draft.CaptureInput(null);
        if (Picking || !Supported || !Enum.IsDefined(Orientation) || !Enum.IsDefined(Header) ||
            IsProcessOrMatching && Header == SpreadsheetHeaderMode.Auto) { Code = "analysis.invalid-request"; return; }
        if (IsMultivariate)
        {
            ClearMultivariate();
            await AcquireMultivariateAsync(allowSelection, reviewMultivariate, token, version);
            return;
        }
        if (draft is LmmOptionDraft lmm && lmmComparator is { } comparator)
        {
            var check = await host.CheckSourceAsync(comparator.SourceToken, token);
            if (!Accept(version, token)) return;
            if (check?.Code != "workbook.ok") { Invalidate(); Code = Safe(check?.Code); return; }
            SetStage(ExecutionStage.Validation);
            await ValidateRegressionCaptureAsync(lmm, new(comparator.Source, ""), null,
                preferenceSession?.InputRevision ?? 0, token, version, comparator);
            return;
        }
        if (draft is CategoricalOptionDraft categoricalDraft)
        {
            await AcquireCategoricalWithinOperationAsync(categoricalDraft, allowSelection, token, version);
            return;
        }
        if (draft is AgreementOptionDraft agreementDraft)
        {
            await AcquireAgreementWithinOperationAsync(agreementDraft, token, version);
            return;
        }
        if (Graphics is { } graphics)
        {
            await AcquireGraphicsAsync(graphics, token, version);
            if (validationRequested && Accept(version, token)) await ValidateGraphicsAsync(graphics, token, version);
            return;
        }
        if (Polar is { } polar)
        {
            await AcquirePolarAsync(polar, token, version);
            if (validationRequested && Accept(version, token)) await ValidatePolarAsync(polar, token, version);
            return;
        }
        if (Sankey is { } sankey)
        {
            await AcquireSankeyAsync(sankey, token, version);
            if (validationRequested && Accept(version, token)) await ValidateSankeyAsync(sankey, token, version);
            return;
        }
        if (draft is SurvivalOptionDraft survivalDraft)
        {
            await AcquireSurvivalWithinOperationAsync(survivalDraft, token, version);
            return;
        }
        if (IsPairedInput)
        {
            await AcquirePairedWithinOperationAsync(token, version);
            return;
        }
        if (draft is LinearModelOptionDraft or ManovaOptionDraft && host is ILinearRangeCaptureHost linearHost &&
            workbook is WorkbookAdapter linearAdapter &&
            await TryAcquireAlignedAreasAsync(draft as LinearModelOptionDraft, linearHost, linearAdapter,
                allowSelection, reviewMultivariate, token, version)) return;
        var longFormat = !UsesLabelFrequencies && Orientation == SpreadsheetGroupedOrientation.LongFormat;
        var cellPolicy = preferenceSession?.UnexpectedCells ?? UnexpectedNumericCellPolicy.Ignore;
        var acquisitionPreferenceRevision = preferenceSession?.InputRevision ?? 0;
        var multiple = longFormat || IndependentSamples;
        var maximumInput = WorksheetPolicy.Input.Maximum!.Value;
        var usePrefix = workbook is WorkbookAdapter && host is IRangeCaptureHost &&
            (!multiple || host is IWorksheetPrefixSourceHost);
        WorksheetCellPrefix? trainingPrefix = null;
        var retainedTrainingFragments = new List<SpreadsheetRangeData>();
        var inputs = multiple ? new[] { CategoryReference, ValueReference } : new[] { InputReference };
        var refs = new List<SpreadsheetRangeReference>();
        var limits = new InputSizeLimits();
        var budget = new InputAcquisitionBudget(limits, token);
        var effectiveBudget = new InputAcquisitionBudget(limits, token);
        foreach (var input in inputs)
        {
            InputRole = IndependentSamples ? (IsMannWhitney ? (input == CategoryReference ? "Sample 1 / Group 1" : "Sample 2 / Group 2") : (input == CategoryReference ? "Control/reference input 1" : "Experimental/test input 2")) : longFormat ? (input == CategoryReference ? "Group/category (ID) range" : "Numeric values range") : "Input range";
            if (allowSelection && !multiple && input.Text.Length == 0) break;
            SpreadsheetRangeReference reference;
            try { reference = RangeReferenceState.Parse(input.Text, false); }
            catch (ArgumentException) { Code = "input.invalid-reference"; return; }
            if (multiple && reference.ColumnCount != 1) { Code = "input.long-shape"; return; }
            if (!usePrefix && !RangeReferenceState.WholeColumns(reference)) budget.AddRange(reference.RowCount, reference.ColumnCount);
            refs.Add(reference);
        }
        if (longFormat && (refs[0].WorksheetName != refs[1].WorksheetName || refs[0].StartColumn == refs[1].StartColumn ||
            Math.Max(refs[0].StartRow, refs[1].StartRow) > Math.Min(refs[0].StartRow + refs[0].RowCount - 1, refs[1].StartRow + refs[1].RowCount - 1)))
        { Code = "input.long-alignment"; return; }
        if (longFormat && !refs.Any(RangeReferenceState.WholeColumns) && Header != SpreadsheetHeaderMode.None && refs[0].StartRow != refs[1].StartRow)
        { Code = "input.long-header-alignment"; return; }
        await host.InvalidateAsync();
        var physical = new List<PhysicalSource>();
        var resolvedInputs = new List<RangeCaptureReply?>();
        double bytes = 0;
        foreach (var input in inputs)
        {
            InputRole = IndependentSamples ? (IsMannWhitney ? (input == CategoryReference ? "Sample 1 / Group 1" : "Sample 2 / Group 2") : (input == CategoryReference ? "Control/reference input 1" : "Experimental/test input 2")) : longFormat ? (input == CategoryReference ? "Group/category (ID) range" : "Numeric values range") : "Input range";
            var reference = input.Text.Length > 0 ? await input.ResolveAsync(token)
                : usePrefix ? await ((IRangeCaptureHost)host).CaptureSelectionAsync(false, token) : null;
            if (!Accept(version, token)) return;
            if (input.Text.Length > 0 && reference?.Reference is null) { Code = input.Code; return; }
            if (usePrefix && (reference?.Code != "workbook.ok" || reference.Reference is null))
            { Code = Safe(reference?.Code); return; }
            if (reference?.Reference is { } effective)
            {
                if (!usePrefix) effectiveBudget.AddRange(effective.RowCount, effective.ColumnCount);
                if (reference.OriginalReference is { } original && RangeReferenceState.WholeColumns(original))
                    InputNotices = InputNotices.Append(new("input.columns-narrowed", InputRole!, effective.RowCount, 0)).ToArray();
            }
            if (reference is not null && input.Text.Length == 0) input.RememberSelection(reference);
            resolvedInputs.Add(reference);
        }
        if (multiple && usePrefix)
        {
            var resolved = resolvedInputs.Select(reply => new PairedSourceReference(reply!.Reference!, reply.Handle!)).ToArray();
            var retainedColumns = await ReadLimitedColumnsAsync(resolved, maximumInput, IndependentSamples, token, version);
            if (retainedColumns is null || !Accept(version, token)) return;
            physical.AddRange(retainedColumns.Select((snapshot, role) => new PhysicalSource(snapshot, resolved[role].Handle)));
        }
        else
        foreach (var reference in resolvedInputs)
        {
            InputRole = IndependentSamples ? (IsMannWhitney ? (physical.Count == 0 ? "Sample 1 / Group 1" : "Sample 2 / Group 2") : (physical.Count == 0 ? "Control/reference input 1" : "Experimental/test input 2")) : longFormat ? (physical.Count == 0 ? "Group/category (ID) range" : "Numeric values range") : "Input range";
            WorkbookResult<SpreadsheetRangeData> acquired;
            if (usePrefix && reference?.Reference is { } shape)
            {
                acquired = await ((WorkbookAdapter)workbook).CaptureWorksheetPrefixAsync(shape, WorksheetPolicy.Input, token,
                    draft is RegressionModelOptionDraft or CompetingRiskOptionDraft ? retainedTrainingFragments.Add : null,
                    descriptor.Id == AnalysisIds.DescriptiveStatistics ? () =>
                    {
                        if (Accept(version, token)) pending?.CancelAfter(TimeSpan.FromSeconds(30));
                    } : null);
                trainingPrefix = acquired.InputExtract;
                if (trainingPrefix?.WasTruncated == true && (acquired.Succeeded || acquired.Code == "input.validation-failed"))
                    InputTruncationNotice = InputLimitMessage(shape, trainingPrefix);
            }
            else acquired = await ReadWorkbookInputAsync(reference?.Reference, token, version);
            if (!Accept(version, token)) return;
            if (acquired.InputExtract is { WasTruncated: true } extract && reference?.Reference is { } selected)
                InputTruncationNotice = InputLimitMessage(selected, extract);
            if (!usePrefix) budget.Checkpoint();
            Code = Safe(acquired.Code);
            if (IsProcessOrMatching && acquired.InputExtract?.WasTruncated == true)
            {
                if (InputTruncationNotice is null && acquired.Value is { } partial)
                    InputTruncationNotice = InputLimitMessage(partial.ToReference(), acquired.InputExtract);
                Code = "input.process-matching-complete-range";
                return;
            }
            if (!acquired.Succeeded) return;
            var copy = usePrefix ? acquired.Value! : CopySource(acquired.Value!);
            // The retained-prefix reader owns its detached-object estimate. Legacy hosts
            // still use the aggregate transfer estimate their admission contract requires.
            if (!usePrefix) bytes += copy.Rows.Where(r => r is not null).SelectMany(r => r).Where(c => c is not null)
                .Sum(c => limits.EstimatedBytesPerCell +
                    2d * ((c.TextValue?.Length ?? 0) + (c.NumberFormat?.Length ?? 0)));
            if (bytes > limits.MaxEstimatedBytes) { Code = "input.estimated-bytes"; return; }
            physical.Add(new(copy, reference?.Handle ?? ""));
        }
        if (longFormat && !PhysicalInputView.Aligned(physical[0].Snapshot, physical[1].Snapshot)) { Code = "input.long-alignment"; return; }
        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return;
        if (draft is RegressionModelOptionDraft modelDraft)
        {
            await ValidateRegressionCaptureAsync(modelDraft, physical[0], resolvedInputs[0]?.OriginalReference,
                acquisitionPreferenceRevision, token, version, remainingInput: trainingPrefix is null ? null : WorksheetPolicy.Input.Remaining,
                retainedTrainingFragments: retainedTrainingFragments);
            return;
        }
        if (UsesColumnRoleReview)
        {
            await CaptureColumnRoleAsync(physical[0], resolvedInputs[0], acquisitionPreferenceRevision,
                token, version, reviewMultivariate);
            return;
        }
        if (IsProcessOrMatching)
        {
            await CaptureProcessOrMatchingAsync(physical[0], resolvedInputs[0], acquisitionPreferenceRevision, token, version);
            if (validateProcessOrMatching && Current) await ValidateProcessOrMatchingAsync(source!, token, version);
            return;
        }
        if (draft is CompetingRiskOptionDraft competingRisk)
        {
            await ValidateCompetingRiskCaptureAsync(competingRisk, physical[0], resolvedInputs[0]?.OriginalReference,
                acquisitionPreferenceRevision, token, version, trainingPrefix is null ? null : WorksheetPolicy.Input.Remaining,
                retainedTrainingFragments);
            return;
        }
        if (IsBlockedInput)
        {
            await ValidateBlockedCaptureAsync(physical[0], resolvedInputs[0]?.OriginalReference, cellPolicy,
                acquisitionPreferenceRevision, token, version);
            return;
        }
        var snapshots = physical.Select(p => p.Snapshot).ToArray();
        var parsed = UsesLabelFrequencies ? null
            : IndependentSamples ? IndependentInput.Parse(snapshots, Header, constraints.MinimumObservations, cellPolicy)
            : GroupedInput.Parse(snapshots, new(Orientation, Header, constraints, cellPolicy), verifyObservations: draft.RequiresObservationBinding);
        var primary = physical[0].Snapshot;
        var snapshot = parsed?.ParserInput ?? primary;
        InputNotices = InputNotices.Concat(parsed?.Notices ?? []).ToArray();
        InputRole = null;
        SetDefaultOutput(primary);
        var labelValidation = UsesLabelFrequencies ? DistributionPlotApplication.ValidateFrequencyRange(primary, Header, token) : null;
        var valid = parsed?.Valid ?? labelValidation?.IsValid == true;
        skippedObservations = parsed?.SkippedObservations ?? [];
        var inputIssues = parsed?.Issues ?? labelValidation?.Issues.Select(issue => new InputIssue(issue.Code, issue.FieldPath,
            issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn) { Message = issue.Message }).ToArray() ?? [];
        var issues = HasSkippedWarning ? inputIssues.Concat(skippedObservations).ToArray() : inputIssues;
        var cells = snapshot.Rows.Where(r => r is not null).SelectMany(r => r).ToArray();
        int Count(SpreadsheetCellKind kind) => cells.Count(c => c?.Kind == kind);
        Preview = new(snapshot.RowCount, snapshot.ColumnCount, Count(SpreadsheetCellKind.Number), Count(SpreadsheetCellKind.Blank),
            Count(SpreadsheetCellKind.Text), Count(SpreadsheetCellKind.Bool), Count(SpreadsheetCellKind.CellError),
            Array.AsReadOnly(parsed?.Data?.GroupCounts ?? []), issues, valid);
        if (!valid) { Code = "input.validation-failed"; return; }
        PilotReply? pin;
        SetStage(ExecutionStage.Acquisition);
        if (multiple && usePrefix)
            pin = await ((IWorksheetPrefixSourceHost)host).PinWorksheetPrefixesAsync(physical, token);
        else if (IndependentSamples)
        {
            if (host is not IIndependentSourceHost independentHost || physical.Any(p => string.IsNullOrWhiteSpace(p.Handle)))
            { Code = "office.unsupported-api"; return; }
            pin = await independentHost.PinIndependentSourcesAsync(physical, token);
        }
        else if (longFormat)
        {
            if (host is not ICompositeSourceHost composite || physical.Any(p => string.IsNullOrWhiteSpace(p.Handle)))
            { Code = "office.unsupported-api"; return; }
            pin = await composite.PinSourcesAsync(physical, token);
        }
        else pin = physical[0].Handle.Length > 0 && host is IRangeCaptureHost rangeHost
            ? await rangeHost.PinReferenceSourceAsync(primary, physical[0].Handle, token) : await host.PinSourceAsync(primary, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrWhiteSpace(pin.SourceToken) || string.IsNullOrWhiteSpace(pin.SessionIdentity)) return;
        if (draft is DistributionCurveDraft { Kind: SpreadsheetAnalysisKind.RocCurve } roc)
            roc.CaptureRocInput(parsed?.Data, Orientation, Header);
        else
            draft.CaptureInput(parsed?.Data);
        source = primary; grouped = parsed?.Data; sourceToken = pin.SourceToken; session = pin.SessionIdentity; sourceRevision = draft.Revision;
        sourcePreferenceRevision = acquisitionPreferenceRevision;
        if (!multiple && trainingPrefix?.WasTruncated != true) InputReference.FromSnapshot(primary, pin.SourceToken, resolvedInputs[0]?.OriginalReference);
    }

    private async Task<IReadOnlyList<SpreadsheetRangeData>?> ReadLimitedColumnsAsync(
        IReadOnlyList<PairedSourceReference> sources, long maximum, bool independent, CancellationToken token, long version)
    {
        var shapes = sources.Select(source =>
        {
            var original = source.Reference;
            var shape = SpreadsheetRangeReference.FromAddress(original.Address, original.WorksheetName);
            shape.WorkbookId = "active-document";
            shape.WorksheetId = original.WorksheetId;
            return shape;
        }).ToArray();
        var allowance = WorksheetPolicy.Input;
        var reservation = allowance.BeginAcquisition();
        var prefix = new WorksheetColumnReadPlan(shapes, Math.Min(maximum, reservation.Remaining!.Value), independent, reservation);
        var acquired = await ((WorkbookAdapter)workbook).ReadWorksheetColumnsAsync(shapes, prefix, token);
        if (!Accept(version, token)) return null;
        if (acquired.Succeeded) allowance.CommitAcquisition(reservation);
        Code = Safe(acquired.Code);
        if (prefix.Retained < prefix.Requested && (acquired.Succeeded || acquired.Code == "input.validation-failed"))
        {
            var addresses = string.Join(", ", shapes.Select(shape => shape.QualifiedAddress));
            var rows = independent ? prefix.RoleRows.Sum() : Math.Max(0,
                shapes.Select((shape, role) => shape.StartRow + prefix.RoleRows[role]).Min() - shapes.Max(shape => shape.StartRow));
            int incomplete = prefix.FirstIncompleteRow > 0 ? 1 : 0;
            InputTruncationNotice = strings?.Format("InputTruncated", addresses, prefix.Retained, prefix.Requested,
                prefix.Requested - prefix.Retained, rows, incomplete) ??
                $"Input truncated in {addresses}. Read {prefix.Retained} of {prefix.Requested} cells at the configured limit {maximum}. " +
                $"Retained {rows} worksheet observations including headers. Excluded {incomplete} incomplete physical rows. " +
                "Changing the retained observations can change estimates, tests and confidence intervals. Increase Input in Options to include more data.";
        }
        return acquired.Succeeded ? acquired.Value : null;
    }

    private string InputLimitMessage(SpreadsheetRangeReference reference, WorksheetCellPrefix prefix, long reused = 0) =>
        (strings?.Format("InputTruncated", reference.QualifiedAddress, prefix.Retained, prefix.Requested,
            prefix.Requested - prefix.Retained, prefix.CompleteRows, prefix.PartialColumns > 0 ? 1 : 0)
        ?? prefix.Describe(reference.QualifiedAddress)) +
        (reused == 0 ? "" : " " + (strings?.Format("InputReusedCells", reused, prefix.Retained - reused) ??
            $"Reused {reused} admitted cells from training and read {prefix.Retained - reused} additional cells."));

    private async Task ValidateCompetingRiskCaptureAsync(CompetingRiskOptionDraft options, PhysicalSource physical,
        SpreadsheetRangeReference? original, long preferenceRevision, CancellationToken token, long version, long? remainingInput,
        IReadOnlyList<SpreadsheetRangeData> retainedTrainingFragments)
    {
        var training = physical.Snapshot;
        options.DiscoverColumns(training, Header);
        if (InputReference.Text.Length == 0 && InputTruncationNotice is null) InputReference.FromSnapshot(training);
        var issues = new List<InputIssue>();
        SpreadsheetAnalysisInput? prepared = null;
        CompetingRiskConfiguration? config = null;
        PhysicalSource? prediction = null;
        InputRole = null;
        try
        {
            if (IsFineGray && PredictionReference.Text.Length != 0)
            {
                var reference = await PredictionReference.ResolveAsync(token);
                if (!Accept(version, token)) return;
                if (reference?.Reference is null) { Code = PredictionReference.Code; return; }
                if (reference.Reference.RowCount > 513 || (long)reference.Reference.RowCount * reference.Reference.ColumnCount > 8705)
                { Code = "input.range-cells"; return; }
                var (capture, prefix, reused) = await ReadProfilesAsync(reference.Reference, training, remainingInput, token, version, retainedTrainingFragments);
                if (!Accept(version, token)) return;
                if (prefix.WasTruncated && (capture.Succeeded || capture.Code == "input.validation-failed"))
                    InputTruncationNotice = (InputTruncationNotice + " " + InputLimitMessage(reference.Reference, prefix, reused)).Trim();
                if (capture.Succeeded && capture.Value!.RowCount >= 2)
                    prediction = new(CopySource(capture.Value), reference.Handle ?? "");
                else if (prefix.WasTruncated && prefix.CompleteRows < 2 && remainingInput.HasValue &&
                    (capture.Succeeded || capture.Code == "input.validation-failed"))
                    InputTruncationNotice += " " + (strings?["ProfilesOmittedByLimit"] ?? "No complete prediction profile was retained.");
                else { Code = Safe(capture.Code); return; }
            }
            config = options.Capture(Header);
            if (prediction is null && remainingInput.HasValue && InputTruncationNotice is not null)
                config = config with { Horizons = null };
            var bound = config.Bind(IsFineGray, prediction?.Snapshot, training);
            SpreadsheetValidationReport validation;
            if (IsFineGray)
            {
                var parsed = FineGrayPreparation.Prepare(training, bound.Model, cancellation: token, limits: CompetingRiskWorkerContract.InputLimits);
                prepared = parsed.Data;
                validation = parsed.Validation;
            }
            else
            {
                var parsed = CompetingRiskPreparation.Prepare(training, bound.FirstEvent, cancellation: token, limits: CompetingRiskWorkerContract.InputLimits);
                prepared = parsed.Data;
                validation = parsed.Validation;
            }
            issues.AddRange(validation.Issues.Select(issue => new InputIssue(issue.Code, issue.FieldPath,
                issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn, issue.Severity) { Message = issue.Message }));
            if (prepared is not null)
                CompetingRiskWorkerContract.Capture(new(GeeWorkerContract.Version, descriptor.Id, Guid.NewGuid().ToString("N"),
                    training, config, prediction?.Snapshot));
        }
        catch (Exception ex) when (ex is ArgumentException or FormatException or OverflowException or System.Text.Json.JsonException)
        {
            issues.Add(new("competing-risk.options", "options", 0, 0, 0, 0) { Message = ex.Message });
        }
        var valid = prepared is not null && issues.All(issue => issue.Severity != SpreadsheetValidationSeverity.Error);
        var cells = training.Rows.SelectMany(row => row).ToArray();
        int Count(SpreadsheetCellKind kind) => cells.Count(value => value?.Kind == kind);
        Preview = new(training.RowCount, training.ColumnCount, Count(SpreadsheetCellKind.Number), Count(SpreadsheetCellKind.Blank),
            Count(SpreadsheetCellKind.Text), Count(SpreadsheetCellKind.Bool), Count(SpreadsheetCellKind.CellError), [], issues, valid);
        if (!valid) { Code = "input.validation-failed"; return; }
        SetDefaultOutput(training);
        if (prediction is not null && host is not IRegressionSourceHost) { Code = "office.unsupported-api"; return; }
        var pin = prediction is not null ? await ((IRegressionSourceHost)host).PinRegressionSourcesAsync([physical, prediction], token)
            : physical.Handle.Length > 0 && host is IRangeCaptureHost rangeHost
                ? await rangeHost.PinReferenceSourceAsync(training, physical.Handle, token) : await host.PinSourceAsync(training, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrWhiteSpace(pin.SourceToken) || string.IsNullOrWhiteSpace(pin.SessionIdentity)) return;
        source = training;
        regressionModel = prepared;
        competingRiskOptions = config;
        competingRiskProfiles = prediction?.Snapshot;
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = draft.Revision;
        sourcePreferenceRevision = preferenceRevision;
        if (InputTruncationNotice is null) InputReference.FromSnapshot(training, pin.SourceToken, original);
    }

    private async Task ValidateRegressionCaptureAsync(RegressionModelOptionDraft options, PhysicalSource physical,
        SpreadsheetRangeReference? originalReference, long acquisitionPreferenceRevision, CancellationToken token, long version,
        LmmComparatorCapture? comparator = null, long? remainingInput = null,
        IReadOnlyList<SpreadsheetRangeData>? retainedTrainingFragments = null, IReadOnlyList<PhysicalSource>? linearParts = null)
    {
        var snapshot = physical.Snapshot;
        if (IsLmm && string.IsNullOrEmpty(snapshot.SelectionRevision))
            snapshot.SelectionRevision = "capture-" + Guid.NewGuid().ToString("N");
        predictionRequest = null;
        coxPrediction = null;
        var frame = RectangularCategoricalParsers.ParseDataFrame(snapshot, new() { Header = Header, DisambiguateDuplicateNames = options is LinearModelOptionDraft }, token);
        var columns = frame.Success ? frame.Data.Columns.Select((column, index) => new SpecificationColumn(index,
            column.Name, column.WorksheetColumn) { WorksheetId = snapshot.WorksheetId, DocumentIdentity = snapshot.WorkbookId }).ToArray() : [];
        options.Discover(snapshot, Header, columns);
        if ((IsCox || IsMmrm || IsLmm) && InputReference.Text.Length == 0 && columns.Length > 0)
            InputReference.FromSnapshot(snapshot);
        var spec = options.Specification;
        var config = spec.ModelOptions(columns);
        if (options.Selection.Enabled && (!options.Selection.IsValid || options.SelectionPreviewError is not null))
        {
            Code = "input.validation-failed";
            return;
        }
        options.ConfigureSelection(config);
        SpreadsheetModelInput? model;
        SpreadsheetAnalysisInput? prepared;
        SpreadsheetValidationReport validation;
        GeeAnalysisOptions? geeOptions = null;
        CategoricalLogitOptions? categoricalLogitOptions = null;
        PreparedZeroInflatedPoissonInput? zipInput = null;
        SpreadsheetModelParseOptions? zeroDesign = null;
        if (options is CoxOptionDraft cox)
        {
            coxOptions = cox.Capture(config);
            var parsed = CoxApplicationService.Prepare(snapshot, coxOptions, token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Validation;
            cox.CaptureCoefficients(model?.PredictorNames ?? []);
        }
        else if (options is MmrmOptionDraft mmrm)
        {
            mmrmOptions = mmrm.Capture(config);
            var parsed = MmrmApplicationService.Prepare(snapshot, mmrmOptions, token);
            mmrm.CaptureAxes(parsed.Data ?? (mmrm.Advanced
                ? MmrmApplicationService.Prepare(snapshot, mmrm.Capture(config, designOnly: true), token).Data
                : null));
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Validation;
        }
        else if (options is LmmOptionDraft lmm)
        {
            if (lmm.ValidateInput() is { } invalidTerm)
            {
                Code = invalidTerm;
                return;
            }
            lmmOptions = lmm.Capture(config);
            var parsed = LmmApplicationService.Prepare(snapshot, lmmOptions, token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Validation;
        }
        else if (options is GeeOptionDraft gee)
        {
            geeOptions = (GeeAnalysisOptions)gee.Snapshot();
            var parsed = GeeApplicationService.Prepare(snapshot, config, geeOptions, token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Validation;
        }
        else if (options is CategoricalLogitOptionDraft logit)
        {
            categoricalLogitOptions = (CategoricalLogitOptions)logit.Snapshot();
            var parsed = CategoricalLogitApplicationService.Prepare(snapshot, config, categoricalLogitOptions, token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Validation;
            if (parsed.Data is { } logitInput) logit.CaptureOutcome(logitInput);
        }
        else if (options is PoissonLogOptionDraft count)
        {
            var parsed = PoissonLogApplicationService.Prepare(snapshot, config, count.Weight, count.Offset, token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Validation;
        }
        else if (options is GaussianIdentityOptionDraft gaussian)
        {
            var parsed = GaussianIdentityApplicationService.Prepare(snapshot, config, gaussian.Weight, gaussian.Offset, token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Validation;
        }
        else if (options is NegativeBinomial2OptionDraft nb2)
        {
            var parsed = NegativeBinomial2ApplicationService.Prepare(snapshot, config, nb2.Weight, nb2.Offset, token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Data is null ? parsed.Validation : new SpreadsheetValidationReport(
                parsed.Validation.Issues.Concat(NegativeBinomial2ApplicationService.Validate(parsed.Data,
                    (NegativeBinomial2AnalysisOptions)nb2.Snapshot()).Issues));
        }
        else if (options is BinomialGlmOptionDraft binomial)
        {
            var parsed = BinomialGlmApplicationService.Prepare(snapshot, config, binomial.Weight, binomial.Offset, token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Data is null ? parsed.Validation : new SpreadsheetValidationReport(
                parsed.Validation.Issues.Concat(BinomialGlmApplicationService.Validate(parsed.Data,
                    (BinomialGlmAnalysisOptions)binomial.Snapshot(), token).Issues));
        }
        else if (options is GammaGlmOptionDraft gamma)
        {
            var parsed = GammaGlmApplicationService.Prepare(snapshot, config, gamma.Weight, gamma.Offset, token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Data is null ? parsed.Validation : new SpreadsheetValidationReport(
                parsed.Validation.Issues.Concat(GammaGlmApplicationService.Validate(parsed.Data,
                    (GammaGlmAnalysisOptions)gamma.Snapshot(), token).Issues));
        }
        else if (options is ZeroInflatedPoissonOptionDraft zip)
        {
            zeroDesign = zip.ZeroModelOptions(columns);
            var parsed = ZeroInflatedPoissonApplicationService.Prepare(snapshot, config, zeroDesign, zip.Offset, token);
            zipInput = parsed.Data;
            prepared = zipInput;
            model = zipInput?.CountModel;
            validation = zipInput is null ? parsed.Validation : new SpreadsheetValidationReport(
                parsed.Validation.Issues.Concat(ZeroInflatedPoissonApplicationService.Validate(zipInput,
                    (ZeroInflatedPoissonAnalysisOptions)zip.Snapshot(), token).Issues));
            if (zipInput is not null) zip.CaptureZeroLevels(zipInput.ZeroModel.CategoricalColumns);
        }
        else
        {
            var parsed = LinearModelApplicationService.Prepare(snapshot, config, options.Weight, ((LinearModelOptionDraft)options).WeightingSnapshot(), token);
            prepared = parsed.Data;
            model = parsed.Data?.Model;
            validation = parsed.Validation;
        }
        var issues = validation.Issues.Select(issue => new InputIssue(issue.Code, issue.FieldPath,
            issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn, issue.Severity) { Message = issue.Message }).ToList();
        if (options is GeeOptionDraft { Cluster: < 0 } && !issues.Any(issue => issue.Field == "options.cluster"))
            issues.Add(new("gee.cluster.role", "options.cluster", 0, 0, 0, 0) { Message = "Select a subject or cluster ID column." });
        if (model is not null)
        {
            var levels = model.CategoricalColumns;
            options.CaptureLevels(levels);
            if (!IsNegativeBinomial2 && !IsBinomialGlm && !IsGammaGlm && options is GlmOptionDraft glm && !glm.StartsMatch(model.DesignColumnCount))
                issues.Add(new(IsGaussianIdentity ? "gaussian-identity.starts-count" : "poisson-log.starts-count", "options.starts", 0, 0, 0, 0) {
                    Message = "Enter one starting value for each expanded coefficient, including the intercept when selected."
                });
            if (HasStaleReference(spec, levels))
                issues.Add(new(IsLmm ? "lmm.reference-stale" : "spec.reference-stale", "factors.reference", 0, 0, 0, 0) {
                    Message = "The typed level for this code changed. Choose the reference again from the current levels."
                });
        }
        if (options is ZeroInflatedPoissonOptionDraft zipDraft)
        {
            if (zipDraft.Weight != -1)
                issues.Add(new("zero-inflated-poisson.weights", "options.weights", 0, 0, 0, 0)
                    { Message = "Remove prior weights for zero-inflated Poisson regression." });
            if (zipInput is not null && HasStaleReference(zipDraft.ZeroSpecification, zipInput.ZeroModel.CategoricalColumns))
                issues.Add(new("spec.reference-stale", "zero.factors.reference", 0, 0, 0, 0)
                    { Message = "Choose the zero component's reference again from the current levels." });
        }
        PhysicalSource? predictionSource = null;
        RegressionPredictionRequest? prediction = null;
        if (!IsMmrm && !IsLmm && model is not null && issues.All(issue => issue.Severity != SpreadsheetValidationSeverity.Error) &&
            PredictionReference.Text.Length != 0)
        {
            if (options is CoxOptionDraft coxDraft && coxDraft.PredictionTimes is null)
            {
                Code = "cox.prediction.times";
                return;
            }
            var reference = await PredictionReference.ResolveAsync(token);
            if (!Accept(version, token)) return;
            if (reference?.Reference is null) { Code = PredictionReference.Code; return; }
            if (reference.Reference.RowCount > 513 || (long)reference.Reference.RowCount * reference.Reference.ColumnCount > 8192)
            { Code = "input.range-cells"; return; }
            var (acquired, prefix, reused) = await ReadProfilesAsync(reference.Reference, linearParts?[0].Snapshot ?? snapshot, remainingInput, token, version, retainedTrainingFragments);
            if (!Accept(version, token)) return;
            if (prefix.WasTruncated && (acquired.Succeeded || acquired.Code == "input.validation-failed"))
                InputTruncationNotice = (InputTruncationNotice + " " + InputLimitMessage(reference.Reference, prefix, reused)).Trim();
            if (prefix.WasTruncated && prefix.CompleteRows < 2 && (acquired.Succeeded || acquired.Code == "input.validation-failed"))
                InputTruncationNotice += " " + (strings?["ProfilesOmittedByLimit"] ?? "No complete prediction profile was retained.");
            else
            {
                if (!acquired.Succeeded) { Code = Safe(acquired.Code); return; }
                try
                {
                    prediction = new(acquired.Value!);
                    if (options is CoxOptionDraft coxProfileDraft)
                    {
                        coxPrediction = new(prediction, coxProfileDraft.PredictionTimes!);
                        predictionSource = new(prediction.CopySource(), reference.Handle ?? "");
                    }
                    else
                    {
                        var preflight = options.Selection.Enabled
                            ? new SpreadsheetValidationReport([])
                            : zipInput is null ? model.ValidatePrediction(prediction, token) : zipInput.ValidatePrediction(prediction, token);
                        foreach (var issue in preflight.Issues)
                            issues.Add(new(issue.Code, issue.FieldPath, issue.SelectedRow, issue.SelectedColumn,
                                issue.WorksheetRow, issue.WorksheetColumn, issue.Severity) { Message = issue.Message });
                        if (!preflight.HasErrors) predictionSource = new(prediction.CopySource(), reference.Handle ?? "");
                    }
                }
                catch (SpreadsheetInputValidationException ex)
                {
                    foreach (var issue in ex.Report.Issues)
                        issues.Add(new(issue.Code, issue.FieldPath, issue.SelectedRow, issue.SelectedColumn,
                            issue.WorksheetRow, issue.WorksheetColumn, issue.Severity) { Message = issue.Message });
                }
            }
        }
        var valid = model is not null && issues.All(issue => issue.Severity != SpreadsheetValidationSeverity.Error);
        var cells = snapshot.Rows.SelectMany(row => row).ToArray();
        int Count(SpreadsheetCellKind kind) => cells.Count(cell => cell?.Kind == kind);
        Preview = new(snapshot.RowCount, snapshot.ColumnCount, Count(SpreadsheetCellKind.Number), Count(SpreadsheetCellKind.Blank),
            Count(SpreadsheetCellKind.Text), Count(SpreadsheetCellKind.Bool), Count(SpreadsheetCellKind.CellError), [], issues.AsReadOnly(), valid);
        var excludedRows = prepared switch
        {
            PreparedCoxInput coxInput => coxInput.ExcludedRowIds,
            PreparedMmrmInput mmrmInput => mmrmInput.ExcludedRowIds,
            PreparedLmmInput lmmInput => lmmInput.ExcludedRowIds,
            _ => null
        };
        if (model is not null && excludedRows is not null)
            Preview = Preview with { Survival = new(model.ObservationCount + excludedRows.Count, model.ObservationCount, excludedRows) };
        InputRole = null;
        if (!valid) { Code = "input.validation-failed"; return; }
        string? workerInput = null;
        GeeWorkerRequest? fragmentedGee = null;
        WorksheetWorkerRequest? preparedWorker = null;
        if (UseRegressionWorker)
        {
            try
            {
                if (coxOptions is not null) preparedWorker = CoxWorkerContract.PrepareRequest(snapshot, coxOptions, prediction: coxPrediction);
                else if (mmrmOptions is not null) preparedWorker = MmrmWorkerContract.PrepareRequest(snapshot, mmrmOptions);
                else if (lmmOptions is not null) preparedWorker = LmmWorkerContract.PrepareRequest(snapshot, lmmOptions);
                else if (geeOptions is not null)
                {
                    var configured = (GeeAnalysisOptions)geeOptions.WithPrediction(prediction);
                    if (geeBackground is GeeBackgroundExecution) fragmentedGee = GeeWorkerContract.PrepareRequest(snapshot, config, configured);
                    else workerInput = GeeWorkerContract.Capture(snapshot, config, configured);
                }
                else if (categoricalLogitOptions is not null) preparedWorker = CategoricalLogitWorkerContract.PrepareRequest(snapshot, config,
                    (CategoricalLogitOptions)categoricalLogitOptions.WithPrediction(prediction));
                else if (options is ZeroInflatedPoissonOptionDraft zip)
                    preparedWorker = BasicRegressionWorkerContract.PrepareRequestZip(snapshot, config, zeroDesign,
                        (ZeroInflatedPoissonAnalysisOptions)((ZeroInflatedPoissonAnalysisOptions)zip.Snapshot()).WithPrediction(prediction),
                        zip.Offset);
                else preparedWorker = BasicRegressionWorkerContract.PrepareRequest(snapshot, config,
                    ((RegressionSpreadsheetAnalysisOptions)options.Snapshot()).WithPrediction(prediction), options.Weight,
                    options is GlmOptionDraft glmOptions ? glmOptions.Offset : -1, retainObservationWeights: IsLinearModel);
                if (preparedWorker is not null && geeBackground is not GeeBackgroundExecution)
                    workerInput = preparedWorker.EncodeStandalone();
            }
            catch (System.Text.Json.JsonException) { Code = WorkerStatus("gee.worker.input-budget"); return; }
        }
        SetDefaultOutput(snapshot);
        if (predictionSource is not null && host is not IRegressionSourceHost) { Code = "office.unsupported-api"; return; }
        var pin = linearParts is not null
            ? await ((ILinearRangeCaptureHost)host).PinLinearTrainingAreasAsync(
                predictionSource is null ? linearParts : linearParts.Append(predictionSource).ToArray(), token)
            : comparator is not null
            ? new PilotReply { Code = "workbook.ok", SourceToken = comparator.SourceToken, SessionIdentity = comparator.Session }
            : predictionSource is not null ? await ((IRegressionSourceHost)host).PinRegressionSourcesAsync([physical, predictionSource], token)
            : physical.Handle.Length > 0 && host is IRangeCaptureHost rangeHost
            ? await rangeHost.PinReferenceSourceAsync(snapshot, physical.Handle, token)
            : await host.PinSourceAsync(snapshot, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrWhiteSpace(pin.SourceToken) || string.IsNullOrWhiteSpace(pin.SessionIdentity)) return;
        if ((IsCox || IsMmrm || IsLmm) && string.IsNullOrEmpty(snapshot.SelectionRevision))
            snapshot.SelectionRevision = "capture-" + Guid.NewGuid().ToString("N");
        source = snapshot;
        regressionModel = prepared;
        predictionRequest = prediction;
        geeSnapshot = workerInput;
        geeRequest = fragmentedGee;
        worksheetWorkerRequest = preparedWorker;
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = draft.Revision;
        sourcePreferenceRevision = acquisitionPreferenceRevision;
        if (linearParts is null && comparator is null && InputTruncationNotice is null) InputReference.FromSnapshot(snapshot, pin.SourceToken, originalReference);
    }

    private async Task<(WorkbookResult<SpreadsheetRangeData> Capture, WorksheetCellPrefix Prefix, long Reused)>
        ReadProfilesAsync(SpreadsheetRangeReference reference, SpreadsheetRangeData training, long? remaining, CancellationToken token, long version,
                          IReadOnlyList<SpreadsheetRangeData>? retainedTrainingFragments)
    {
        if (remaining.HasValue && workbook is WorkbookAdapter bounded)
            return await bounded.ReadWorksheetProfileAsync(reference, training, remaining.Value, token, retainedTrainingFragments);
        return (await ReadWorkbookInputAsync(reference, token, version),
            new WorksheetCellPrefix(reference.RowCount, reference.ColumnCount, remaining), 0);
    }

    private static bool HasStaleReference(SpecificationDraft spec, IReadOnlyList<SpreadsheetModelCategoricalColumn> levels) =>
        !spec.ManualFormula && spec.Factors.Any(column => spec.ReferenceKey(column) is { } key &&
            levels.FirstOrDefault(c => c.SelectedColumn == column + 1)?.Levels
                .FirstOrDefault(level => level.Code == spec.Reference(column))?.Value.Key != key);

    private async Task ValidateBlockedCaptureAsync(PhysicalSource physical, SpreadsheetRangeReference? originalReference,
        UnexpectedNumericCellPolicy cellPolicy, long acquisitionPreferenceRevision, CancellationToken token, long version)
    {
        var snapshot = physical.Snapshot;
        if (Header == SpreadsheetHeaderMode.Auto)
        {
            Code = "input.blocked-headers";
            return;
        }
        var policy = new BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks, 1, 2);
        var omnibus = IsCochranQ || IsSkillingsMack;
        var parsed = omnibus
            ? BlockedOmnibusApplicationService.Prepare(snapshot, Header, IsCochranQ, UnexpectedNumericCellPolicy.Error, token)
            : BlockedSubjectCompilation.CompileWide(snapshot, Header, policy, cellPolicy, token);
        await ReportAsync("diagnostic.stage.entered", "validation", parsed.Success ? "completed" : "rejected");
        if (!Accept(version, token)) return;
        var issues = parsed.Validation.Issues.Select(issue => new InputIssue(issue.Code, issue.FieldPath,
            issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn, issue.Severity) { Message = issue.Message }).ToArray();
        var excludedRows = issues.Where(issue => issue.Code == "blocks.incomplete-skipped" && issue.WorksheetRow > 0)
            .Select(issue => issue.WorksheetRow).Distinct().ToArray();
        var included = parsed.Data?.IncludedSubjects.Count ?? 0;
        if (omnibus && parsed.Data is { } data)
        {
            var eligible = BlockedOmnibusApplicationService.EligibleBlocks(data, IsCochranQ);
            included = eligible.Length;
            excludedRows = Enumerable.Range(0, data.Subjects.Count).Except(eligible)
                .Select(index => data.Cell(index, 0).ResponseSource.WorksheetRow).ToArray();
        }
        var cells = snapshot.Rows.SelectMany(row => row).ToArray();
        int Count(SpreadsheetCellKind kind) => cells.Count(cell => cell?.Kind == kind);
        Preview = new(snapshot.RowCount, snapshot.ColumnCount, Count(SpreadsheetCellKind.Number), Count(SpreadsheetCellKind.Blank),
            Count(SpreadsheetCellKind.Text), Count(SpreadsheetCellKind.Bool), Count(SpreadsheetCellKind.CellError), [], issues,
            parsed.Success)
        {
            Blocked = new(snapshot.RowCount - (Header == SpreadsheetHeaderMode.Required ? 1 : 0),
                included, Array.AsReadOnly(excludedRows))
        };
        InputRole = null;
        if (!parsed.Success) { Code = "input.validation-failed"; return; }
        SetDefaultOutput(snapshot);
        SetStage(ExecutionStage.Acquisition);
        var pin = physical.Handle.Length > 0 && host is IRangeCaptureHost rangeHost
            ? await rangeHost.PinReferenceSourceAsync(snapshot, physical.Handle, token)
            : await host.PinSourceAsync(snapshot, token);
        if (!Accept(version, token)) return;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || string.IsNullOrWhiteSpace(pin.SourceToken) || string.IsNullOrWhiteSpace(pin.SessionIdentity)) return;
        source = snapshot;
        blocked = parsed.Data;
        sourceToken = pin.SourceToken;
        session = pin.SessionIdentity;
        sourceRevision = draft.Revision;
        sourcePreferenceRevision = acquisitionPreferenceRevision;
        InputReference.FromSnapshot(snapshot, pin.SourceToken, originalReference);
    }

    private async Task AcquireCategoricalWithinOperationAsync(CategoricalOptionDraft options, bool allowSelection,
        CancellationToken token, long version)
    {
        var acquisitionPreferenceRevision = preferenceSession?.InputRevision ?? 0;
        var sourceDraftRevision = options.Revision;
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        SpreadsheetRangeData? snapshot = null;
        RangeCaptureReply? reference = null;
        WorksheetCellPrefix? prefix = null;
        if (!options.EnteredInput)
        {
            InputRole = "Input range";
            var bounded = workbook as WorkbookAdapter;
            var rangeHost = host as IRangeCaptureHost;
            if (InputReference.Text.Length > 0) reference = await InputReference.ResolveAsync(token);
            else if (allowSelection && bounded is not null && rangeHost is not null)
                reference = await rangeHost.CaptureSelectionAsync(false, token);
            if (!Accept(version, token)) return;
            if (reference?.Reference is null && (InputReference.Text.Length > 0 || !allowSelection))
            {
                Code = InputReference.Text.Length == 0 ? "input.invalid-reference" : InputReference.Code;
                return;
            }
            WorkbookResult<SpreadsheetRangeData> read;
            if (bounded is not null && rangeHost is not null)
            {
                if (reference?.Reference is not { } shape) { Code = Safe(reference?.Code); return; }
                InputReference.RememberSelection(reference);
                read = await bounded.CaptureWorksheetPrefixAsync(shape, WorksheetPolicy.Input, token);
                prefix = read.InputExtract;
                if (prefix?.WasTruncated == true && (read.Succeeded || read.Code == "input.validation-failed"))
                    InputTruncationNotice = InputLimitMessage(shape, prefix);
            }
            else read = await ReadWorkbookInputAsync(reference?.Reference, token, version);
            if (!Accept(version, token)) return;
            Code = Safe(read.Code);
            if (!read.Succeeded) return;
            snapshot = CopySource(read.Value!);
        }
        InputRole = null;
        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return;
        var admitted = prefix?.WasTruncated == true && options is TwoByTwoOptionDraft or RxCOptionDraft { CategoryPairs: false }
            ? CategoricalAdmission.Fail("contingency.truncated-count-table",
                strings?["TruncatedCountTable"] ?? "The retained cells do not contain the full count table. Increase Input in Options.", "counts")
            : options.Admit(snapshot, options.AllowsHeaders ? Header : SpreadsheetHeaderMode.None, token);
        Preview = CreateCategoricalPreview(snapshot, admitted);
        if (!admitted.Valid || admitted.Input is null || !descriptor.InputTypes.Contains(admitted.Input.GetType()))
        { Code = "input.validation-failed"; return; }
        SetStage(ExecutionStage.Acquisition);
        string? leaseToken, leaseSession;
        string worksheetName;
        if (options.EnteredInput)
        {
            if (host is not IEnteredCategoricalSourceHost enteredHost) { Code = "office.unsupported-api"; return; }
            var pin = await enteredHost.PinEnteredCategoricalSourceAsync(token);
            if (!Accept(version, token)) return;
            Code = Safe(pin?.Code);
            if (pin?.Code != "workbook.ok") return;
            if (string.IsNullOrWhiteSpace(pin.WorksheetId) || string.IsNullOrWhiteSpace(pin.WorksheetName))
            { Code = "host.operation-failed"; return; }
            leaseToken = pin.SourceToken;
            leaseSession = pin.SessionIdentity;
            worksheetName = pin.WorksheetName;
            enteredSource = pin;
        }
        else
        {
            var pin = reference?.Handle is { Length: > 0 } handle && host is IRangeCaptureHost rangeHost
                ? await rangeHost.PinReferenceSourceAsync(snapshot!, handle, token) : await host.PinSourceAsync(snapshot!, token);
            if (!Accept(version, token)) return;
            Code = Safe(pin?.Code);
            if (pin?.Code != "workbook.ok") return;
            leaseToken = pin.SourceToken;
            leaseSession = pin.SessionIdentity;
            worksheetName = snapshot!.WorksheetName;
        }
        if (string.IsNullOrWhiteSpace(leaseToken) || string.IsNullOrWhiteSpace(leaseSession) || options.Revision != sourceDraftRevision)
        { Code = "host.operation-failed"; return; }
        SetDefaultOutput(worksheetName);
        source = snapshot;
        categorical = admitted.Input;
        sourceToken = leaseToken;
        session = leaseSession;
        sourceRevision = sourceDraftRevision;
        sourcePreferenceRevision = acquisitionPreferenceRevision;
        if (snapshot is not null && prefix?.WasTruncated != true) InputReference.FromSnapshot(snapshot, leaseToken, reference?.OriginalReference);
    }

    private static InputPreview CreateCategoricalPreview(SpreadsheetRangeData? snapshot, CategoricalAdmission admitted)
    {
        var cells = snapshot?.Rows.Where(row => row is not null).SelectMany(row => row).ToArray() ?? [];
        int Count(SpreadsheetCellKind kind) => cells.Count(cell => cell?.Kind == kind);
        var issues = admitted.Issues.Select(issue => new InputIssue(issue.Code, issue.FieldPath,
            issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn, issue.Severity)
            { Message = issue.Message }).ToArray();
        var summary = admitted.Input switch
        {
            PreparedContingencyInput table => new CategoricalInputPreview(DisplayCategoricalLevels(table.RowLevels),
                DisplayCategoricalLevels(table.ColumnLevels), table.Table.GrandTotal, table.ExcludedPairs.Count, [], null),
            PreparedProportionsInput proportions => new CategoricalInputPreview([], [], null, 0, proportions.Rates, null),
            MantelHaenszelInput strata => new CategoricalInputPreview([], [], null, 0, [], strata.StrataCount),
            _ => new CategoricalInputPreview([], [], null, 0, [], null)
        };
        return new(snapshot?.RowCount ?? 0, snapshot?.ColumnCount ?? 0,
            Count(SpreadsheetCellKind.Number), Count(SpreadsheetCellKind.Blank), Count(SpreadsheetCellKind.Text),
            Count(SpreadsheetCellKind.Bool), Count(SpreadsheetCellKind.CellError), [], issues, admitted.Valid) { Categorical = summary };
    }

    private static IReadOnlyList<string> DisplayCategoricalLevels(IReadOnlyList<CategoricalAxisLevel> levels)
    {
        var repeatedLabels = levels.GroupBy(level => level.Value.DisplayText, StringComparer.Ordinal)
            .Where(group => group.Count() > 1).Select(group => group.Key).ToHashSet(StringComparer.Ordinal);
        return levels.Select(level => repeatedLabels.Contains(level.Value.DisplayText)
            ? $"{level.Value.DisplayText} ({level.Value.Kind})" : level.Value.DisplayText).ToArray();
    }

    private void SetDefaultOutput(SpreadsheetRangeData primary) => SetDefaultOutput(primary.WorksheetName);

    private void SetDefaultOutput(string worksheetName)
    {
        if (IsScalarInput || outputCellEdited || OutputReference.Text.Length != 0) return;
        var defaultOutput = SpreadsheetRangeReference.FromAddress("J1", worksheetName).QualifiedAddress;
        if (Destination == SpreadsheetOutputDestination.CurrentWorksheet) StartCell = defaultOutput;
        OutputReference.SetDefault(defaultOutput);
    }

    private async Task AcquireAgreementWithinOperationAsync(AgreementOptionDraft agreementDraft, CancellationToken token, long version)
    {
        if (Header == SpreadsheetHeaderMode.Auto) { Code = "input.agreement-headers"; return; }
        RangeReferenceState[] inputs = !IsAgreementPair ? [InputReference]
            : RequiresStandardDeviations ? [FirstPairedReference, SecondPairedReference, InputReference, TestSdReference]
            : (IsPassingBablok || IsBlandAltman) && InputReference.Text.Length != 0 ? [FirstPairedReference, SecondPairedReference, InputReference]
            : [FirstPairedReference, SecondPairedReference];
        string[] names = !IsAgreementPair ? ["Subject-by-rater range"]
            : RequiresStandardDeviations ? ["Reference method (X)", "Test method (Y)", "SD of X", "SD of Y"]
            : IsKappa ? ["Rater 1", "Rater 2"] : ["Reference method (X)", "Test method (Y)", IsBlandAltman ? "Subject ID" : "Group"];
        var unexpected = preferenceSession?.UnexpectedCells ?? UnexpectedNumericCellPolicy.Ignore;
        var acquisitionPreferenceRevision = preferenceSession?.InputRevision ?? 0;
        var capture = await ReadRoleSourcesAsync(inputs, names, IsAgreementPair, token, version);
        if (capture is not { } captured) return;
        var (snapshots, read) = captured;
        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return;
        var admitted = AgreementCompilation.Compile(snapshots, agreementDraft, Header, unexpected, token);
        var cells = snapshots.SelectMany(part => part.Rows).SelectMany(row => row).ToArray();
        int Count(SpreadsheetCellKind kind) => cells.Count(cell => cell.Kind == kind);
        skippedObservations = admitted.SkippedObservations;
        var issues = HasSkippedWarning ? admitted.Issues.Concat(skippedObservations).ToArray() : admitted.Issues;
        Preview = new(snapshots.Max(part => part.RowCount), snapshots.Sum(part => part.ColumnCount), Count(SpreadsheetCellKind.Number),
            Count(SpreadsheetCellKind.Blank), Count(SpreadsheetCellKind.Text), Count(SpreadsheetCellKind.Bool), Count(SpreadsheetCellKind.CellError),
            [], issues, admitted.Input is not null) { Agreement = admitted.Preview };
        if (admitted.Input is null) { Code = "input.validation-failed"; await host.InvalidateAsync(); return; }
        var check = await host.CheckSourceAsync(read.SourceToken!, token);
        if (!Accept(version, token)) return;
        if (check?.Code != "workbook.ok") { Invalidate(); Code = Safe(check?.Code); return; }
        SetDefaultOutput(snapshots[0]);
        source = snapshots[0]; agreement = admitted.Input; sourceToken = read.SourceToken; session = read.SessionIdentity;
        sourceRevision = draft.Revision; sourcePreferenceRevision = acquisitionPreferenceRevision;
    }

    private async Task<(IReadOnlyList<SpreadsheetRangeData> Snapshots, PairedSourceReply Read)?> ReadRoleSourcesAsync(
        IReadOnlyList<RangeReferenceState> inputs, IReadOnlyList<string> names, bool columnRanges, CancellationToken token, long version)
    {
        if (host is not IAgreementSourceHost sourceHost) { Code = "office.unsupported-api"; return null; }
        var usePrefix = workbook is WorkbookAdapter && host is IWorksheetPrefixSourceHost;
        var maximum = WorksheetPolicy.Input.Maximum!.Value;
        var budget = new InputAcquisitionBudget(new InputSizeLimits(), token);
        for (var index = 0; index < inputs.Count; index++)
        {
            InputRole = names[index];
            SpreadsheetRangeReference reference;
            try { reference = RangeReferenceState.Parse(inputs[index].Text, false); }
            catch (ArgumentException) { Code = "input.invalid-reference"; return null; }
            if (columnRanges && reference.ColumnCount != 1) { Code = "input.paired-shape"; return null; }
            if (!usePrefix && !RangeReferenceState.WholeColumns(reference)) budget.AddRange(reference.RowCount, reference.ColumnCount);
        }
        await host.InvalidateAsync();
        if (!Accept(version, token)) return null;
        var resolved = new PairedSourceReference[inputs.Count];
        budget = new InputAcquisitionBudget(new InputSizeLimits(), token);
        for (var index = 0; index < inputs.Count; index++)
        {
            InputRole = names[index];
            var reply = await inputs[index].ResolveAsync(token);
            if (!Accept(version, token)) return null;
            if (reply?.Reference is not { } effective || string.IsNullOrEmpty(reply.Handle))
            { Code = inputs[index].Code; return null; }
            if (columnRanges && effective.ColumnCount != 1) { Code = "input.paired-shape"; return null; }
            if (!usePrefix) budget.AddRange(effective.RowCount, effective.ColumnCount);
            if (reply.OriginalReference is { } original && RangeReferenceState.WholeColumns(original))
                InputNotices = InputNotices.Append(new("input.columns-narrowed", names[index], effective.RowCount, 0)).ToArray();
            resolved[index] = new(effective, reply.Handle);
        }
        InputRole = null;
        if (usePrefix)
            return await AcquireRolePrefixesAsync(resolved, columnRanges, maximum, token, version);
        var read = await sourceHost.ReadAgreementSourcesAsync(resolved, columnRanges, token);
        if (!Accept(version, token)) return null;
        Code = Safe(read?.Code);
        return read?.Code == "workbook.ok" ? (PairedSourceRead.Decode(read, resolved), read) : null;
    }

    private async Task<(IReadOnlyList<SpreadsheetRangeData> Snapshots, PairedSourceReply Read)?> AcquireRolePrefixesAsync(
        IReadOnlyList<PairedSourceReference> sources, bool columns, long maximum, CancellationToken token, long version)
    {
        IReadOnlyList<SpreadsheetRangeData>? snapshots;
        if (columns)
        {
            var first = sources[0].Reference;
            if (sources.Any(source => source.Reference.WorksheetId != first.WorksheetId ||
                source.Reference.WorksheetName != first.WorksheetName) ||
                sources.Select(source => source.Reference.StartColumn).Distinct().Count() != sources.Count)
            { Code = "input.paired-alignment"; return null; }
            snapshots = await ReadLimitedColumnsAsync(sources, maximum, false, token, version);
        }
        else
        {
            if (sources.Count != 1) { Code = "input.invalid-reference"; return null; }
            var reference = sources[0].Reference;
            var prefix = new WorksheetCellPrefix(reference.RowCount, reference.ColumnCount, maximum);
            var captured = await ((WorkbookAdapter)workbook).ReadWorksheetPrefixAsync(reference, prefix, token);
            if (!Accept(version, token)) return null;
            Code = Safe(captured.Code);
            if (prefix.WasTruncated && (captured.Succeeded || captured.Code == "input.validation-failed"))
                InputTruncationNotice = InputLimitMessage(reference, prefix);
            snapshots = captured.Succeeded ? [captured.Value!] : null;
        }
        if (snapshots is null || !Accept(version, token)) return null;
        var parts = snapshots.Select((snapshot, index) => new PhysicalSource(snapshot, sources[index].Handle)).ToArray();
        var pin = await ((IWorksheetPrefixSourceHost)host).PinWorksheetPrefixesAsync(parts, token);
        if (!Accept(version, token)) return null;
        Code = Safe(pin?.Code);
        if (pin?.Code != "workbook.ok" || !WorkbookAdapter.Bounded(pin.SourceToken, 1024) ||
            !WorkbookAdapter.Bounded(pin.SessionIdentity, 1024) || !WorkbookAdapter.Bounded(pin.WorkbookIdentity, 1024))
            return null;
        foreach (var snapshot in snapshots)
        {
            snapshot.WorkbookId = pin.WorkbookIdentity!;
            snapshot.SelectionRevision = pin.SourceToken!;
        }
        return (snapshots, new PairedSourceReply
        {
            Code = pin.Code, SessionIdentity = pin.SessionIdentity, SourceToken = pin.SourceToken,
            WorkbookIdentity = pin.WorkbookIdentity
        });
    }

    private async Task AcquireSurvivalWithinOperationAsync(SurvivalOptionDraft survivalDraft, CancellationToken token, long version)
    {
        var selected = new List<(RangeReferenceState Reference, string Label)>
        {
            (SurvivalTimeReference, "SurvivalTime"),
            (SurvivalStatusReference, "SurvivalStatus")
        };
        if (survivalDraft.RequiresGroup || SurvivalGroupReference.Text.Length != 0)
            selected.Add((SurvivalGroupReference, "SurvivalGroup"));
        if (survivalDraft.RequiresGroup && SurvivalStratumReference.Text.Length != 0)
            selected.Add((SurvivalStratumReference, "SurvivalStratum"));
        var acquisitionPreferenceRevision = preferenceSession?.InputRevision ?? 0;
        var capture = await ReadRoleSourcesAsync(selected.Select(role => role.Reference).ToArray(),
            selected.Select(role => strings?[role.Label] ?? role.Label).ToArray(), true, token, version);
        if (capture is not { } captured) return;
        var (snapshots, read) = captured;
        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return;
        var ranges = new SpreadsheetRangeSetData { Ranges = snapshots.ToList() };
        var prepared = SurvivalApplicationService.Prepare(ranges, survivalDraft.Capture(snapshots.Count, Header), token);
        var issues = prepared.Validation.Issues.Select(issue => new InputIssue(issue.Code, issue.FieldPath,
            issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn, issue.Severity) { Message = issue.Message }).ToArray();
        var headerRows = Header == SpreadsheetHeaderMode.Required ? 1 : 0;
        var firstRow = snapshots.Max(snapshot => snapshot.StartRow) + headerRows;
        var lastRow = snapshots.Min(snapshot => snapshot.StartRow + snapshot.RowCount - 1);
        var candidateCount = Math.Max(0, lastRow - firstRow + 1);
        var excluded = prepared.Data?.ExcludedRowIds ?? [];
        Preview = new(candidateCount, snapshots.Count, 0, 0, 0, 0, 0, [], issues, prepared.Success)
        {
            Survival = new(candidateCount + excluded.Count(row => row < firstRow || row > lastRow),
                prepared.Data?.Input.Time.RowIds.Length ?? 0, excluded)
        };
        ShowPreview = true;
        if (!prepared.Success) { Code = "input.validation-failed"; await host.InvalidateAsync(); return; }
        var check = await host.CheckSourceAsync(read.SourceToken!, token);
        if (!Accept(version, token)) return;
        if (check?.Code != "workbook.ok") { Invalidate(); Code = Safe(check?.Code); return; }
        SetDefaultOutput(snapshots[0]);
        source = snapshots[0]; survival = prepared.Data; survivalSources = ranges;
        sourceToken = read.SourceToken; session = read.SessionIdentity;
        sourceRevision = draft.Revision; sourcePreferenceRevision = acquisitionPreferenceRevision;
    }

    private async Task AcquirePairedWithinOperationAsync(CancellationToken token, long version)
    {
        if (host is not IPairedSourceHost pairedHost) { Code = "office.unsupported-api"; return; }
        if (draft is not IPairedOptionDraft pairedDraft) { Code = "analysis.invalid-request"; return; }
        var roleNames = IsTheilSen ? new[] { "Predictor X", "Response Y" }
            : IsSpearman || IsKendall ? new[] { "Measurement X", "Measurement Y" }
            : new[] { "First measurement", "Second measurement" };
        var inputs = new[] { FirstPairedReference, SecondPairedReference };
        var references = new SpreadsheetRangeReference[2];
        var usePrefix = workbook is WorkbookAdapter && host is IWorksheetPrefixSourceHost;
        var maximum = WorksheetPolicy.Input.Maximum!.Value;
        var budget = new InputAcquisitionBudget(new InputSizeLimits(), token);
        for (int role = 0; role < inputs.Length; role++)
        {
            InputRole = roleNames[role];
            try { references[role] = RangeReferenceState.Parse(inputs[role].Text, false); }
            catch (ArgumentException) { Code = "input.invalid-reference"; return; }
            if (references[role].ColumnCount != 1) { Code = "input.paired-shape"; return; }
            if (!usePrefix && !RangeReferenceState.WholeColumns(references[role])) budget.AddRange(references[role].RowCount, 1);
        }
        if (!PairedSourceRead.Aligned(references[0], references[1])) { Code = "input.paired-alignment"; return; }
        var cellPolicy = preferenceSession?.UnexpectedCells ?? UnexpectedNumericCellPolicy.Ignore;
        var acquisitionPreferenceRevision = preferenceSession?.InputRevision ?? 0;
        await host.InvalidateAsync();
        if (!Accept(version, token)) return;
        var resolved = new PairedSourceReference[2];
        budget = new InputAcquisitionBudget(new InputSizeLimits(), token);
        for (int role = 0; role < inputs.Length; role++)
        {
            InputRole = roleNames[role];
            var reply = await inputs[role].ResolveAsync(token);
            if (!Accept(version, token)) return;
            if (reply?.Reference is not { } effective || string.IsNullOrEmpty(reply.Handle))
            { Code = inputs[role].Code; return; }
            if (effective.ColumnCount != 1) { Code = "input.paired-shape"; return; }
            if (!usePrefix) budget.AddRange(effective.RowCount, 1);
            if (reply.OriginalReference is { } original && RangeReferenceState.WholeColumns(original))
                InputNotices = InputNotices.Append(new("input.columns-narrowed", InputRole, effective.RowCount, 0)).ToArray();
            resolved[role] = new(effective, reply.Handle);
        }
        if (!PairedSourceRead.Aligned(resolved[0].Reference, resolved[1].Reference))
        { Code = "input.paired-alignment"; return; }
        InputRole = null;
        PairedSourceReply? read;
        IReadOnlyList<SpreadsheetRangeData> snapshots;
        if (usePrefix)
        {
            var retained = await AcquireRolePrefixesAsync(resolved, true, maximum, token, version);
            if (retained is null) return;
            (snapshots, read) = retained.Value;
        }
        else
        {
            read = await pairedHost.ReadPairedSourcesAsync(resolved, token);
            if (!Accept(version, token)) return;
            Code = Safe(read?.Code);
            if (read?.Code != "workbook.ok") return;
            snapshots = PairedSourceRead.Decode(read, resolved);
        }
        var primary = snapshots[0];
        var matchingFirst = snapshots.Max(s => s.StartRow);
        var matchingLast = snapshots.Min(s => s.StartRow + s.RowCount - 1);
        InputNotices = InputNotices.Concat(snapshots.Select((part, role) => {
            var overhang = part.Rows.Where((_, row) => part.StartRow + row < matchingFirst || part.StartRow + row > matchingLast).ToArray();
            return new InputNotice("input.paired-overhang", roleNames[role], overhang.Length,
                overhang.Count(row => row[0].Kind != SpreadsheetCellKind.Blank));
        }).Where(notice => notice.Count != 0)).ToArray();
        SetStage(ExecutionStage.Validation);
        await ReportAsync("diagnostic.stage.entered", "validation");
        if (!Accept(version, token)) return;
        IReadOnlyList<SpreadsheetValidationIssue> skipped = [];
        var range = new SpreadsheetPairedRangeInput(snapshots[0], snapshots[1]);
        var parsed = IsRankPair
            ? PairedRankWorkflowSupport.AdmitWithDiagnostics(range, Header, cellPolicy, ref skipped, token, System.Globalization.CultureInfo.CurrentCulture)
            : pairedDraft.Admit(range, Header, cellPolicy, ref skipped, token);
        InputIssue Project(SpreadsheetValidationIssue issue) => new(issue.Code, issue.FieldPath,
            issue.SelectedRow, issue.SelectedColumn, issue.WorksheetRow, issue.WorksheetColumn, issue.Severity)
            { Message = IsRankPair ? issue.Message : null };
        skippedObservations = Array.AsReadOnly(skipped.Select(Project).ToArray());
        var issues = parsed.Validation.Issues.Select(Project);
        if (HasSkippedWarning) issues = issues.Concat(skippedObservations);
        var cells = snapshots.SelectMany(part => part.Rows).Select(row => row[0]).ToArray();
        int Count(SpreadsheetCellKind kind) => cells.Count(cell => cell.Kind == kind);
        var admitted = parsed.Data;
        var valid = parsed.Success;
        if (valid && IsRankPair)
        {
            try
            {
                if (IsTheilSen) TheilSenApplicationService.ValidateDesign(admitted, token);
                else if (admitted!.Count < 2) throw new ArgumentException("Select at least two complete measurement pairs.");
            }
            catch (ArgumentException failure)
            {
                valid = false;
                issues = issues.Append(new InputIssue("input.validation-failed", "pairs", 0, 0, 0, 0) { Message = failure.Message });
            }
        }
        var provenance = admitted?.Provenance;
        WilcoxonDifferencePreview? wilcoxon = null;
        if (IsWilcoxon && admitted is not null)
        {
            var positive = admitted.Pairs.Count(pair => pair.First.Value > pair.Second.Value);
            var negative = admitted.Pairs.Count(pair => pair.First.Value < pair.Second.Value);
            wilcoxon = new(positive, negative, admitted.Count - positive - negative);
        }
        Preview = new(snapshots.Sum(part => part.RowCount), 2, Count(SpreadsheetCellKind.Number), Count(SpreadsheetCellKind.Blank),
            Count(SpreadsheetCellKind.Text), Count(SpreadsheetCellKind.Bool), Count(SpreadsheetCellKind.CellError), [], issues.ToArray(),
            valid, new(primary.RowCount, snapshots[1].RowCount, provenance?.CandidateRowCount ?? 0,
                admitted?.Count ?? 0, provenance?.ExcludedPairCount ?? 0) { Wilcoxon = wilcoxon });
        if (!valid) { Code = "input.validation-failed"; await host.InvalidateAsync(); return; }
        var check = await host.CheckSourceAsync(read.SourceToken!, token);
        if (!Accept(version, token)) return;
        if (check?.Code != "workbook.ok") { Invalidate(); Code = Safe(check?.Code); return; }
        SetDefaultOutput(primary);
        source = primary; paired = admitted; sourceToken = read.SourceToken; session = read.SessionIdentity;
        sourceRevision = draft.Revision; sourcePreferenceRevision = acquisitionPreferenceRevision;
    }

    private async Task ValidateScalarAsync(SampleSizeOptionDraft sizing, CancellationToken token, long version)
    {
        scalarInput = null; scalarDocumentIdentity = null; result = null; document = null; writtenDocument = null; Tables = []; ClearOutput();
        if (sourceToken is not null)
        {
            enteredSource = null; sourceToken = session = null;
            await host.InvalidateAsync();
            if (!Accept(version, token)) return;
        }
        var (request, validation) = sizing.Compile();
        ScalarIssues = validation.Issues;
        if (request is null) { Code = "input.validation-failed"; return; }
        if (host is not IScalarPlacementHost scalarHost) { Code = "office.unsupported-api"; return; }
        var context = await scalarHost.GetScalarWorkbookContextAsync(token);
        if (!Accept(version, token)) return;
        if (context?.Code != "workbook.ok" || string.IsNullOrEmpty(context.DocumentIdentity))
        { Code = context?.Code == "workbook.ok" ? "host.invalid-response" : Safe(context?.Code); return; }
        scalarInput = request; scalarDocumentIdentity = context.DocumentIdentity;
        sourceRevision = draft.Revision; sourcePreferenceRevision = preferenceSession?.InputRevision ?? 0;
        Code = "workbook.ok";
    }

    private async Task<bool> ScalarContextCurrentAsync(CancellationToken token, long version)
    {
        var context = host is IScalarPlacementHost scalarHost
            ? await scalarHost.GetScalarWorkbookContextAsync(token) : null;
        if (!Accept(version, token)) return false;
        if (context?.Code == "workbook.ok" && context.DocumentIdentity == scalarDocumentIdentity) return true;
        Invalidate(); Code = "user.document-changed";
        return false;
    }

    private SpreadsheetAnalysisInput? PreparedInput => Graphics is not null ? graphicsInput : Polar is not null ? polarInput : Sankey is not null ? sankeyInput : IsScalarInput ? scalarInput : IsAgreementInput ? agreement : IsSurvivalInput ? survival
        : IsMultivariate ? multivariateInput : IsCategoricalInput ? categorical : IsBlockedInput ? blocked : IsPairedInput ? paired : IsRegressionModel || IsCompetingRisk ? regressionModel : UsesLabelFrequencies || UsesColumnRoleReview || IsProcessOrMatching ? source : grouped;

    private async Task<bool> CheckPreparedSourceAsync(CancellationToken token, long version)
    {
        if (IsScalarInput) return await ScalarContextCurrentAsync(token, version);
        var check = await host.CheckSourceAsync(sourceToken!, token);
        if (!Accept(version, token)) return false;
        if (check?.Code == "workbook.ok") return true;
        Invalidate();
        Code = Safe(check?.Code);
        return false;
    }

    public Task ConfirmReducedInputAsync(bool approve)
    {
        if (disposed || Busy || pendingInputConsent is not { } cohort || !ReferenceEquals(cohort, PreparedInput))
            return Task.CompletedTask;
        pendingInputConsent = null;
        var reviewOnly = reducedInputIsReview;
        reducedInputIsReview = false;
        if (!approve)
        {
            if (reviewOnly || IsDiscriminant || UsesColumnRoleReview || UsesAlignedChartInput) Invalidate();
            Code = "input.truncation-declined";
            Changed?.Invoke();
            return Task.CompletedTask;
        }
        if (reviewOnly && cohort is SpreadsheetRangeData snapshot)
            return Operation((token, version) => ValidateFactorOrDiscriminantAsync(snapshot, true, token, version));
        acceptedInputConsent = cohort;
        if (Graphics is { } graphics && graphicsConsentWasValidation)
        {
            graphicsConsentWasValidation = false;
            return Operation((token, version) => ValidateGraphicsAsync(graphics, token, version));
        }
        if (Polar is { } polar && polarConsentWasValidation)
        {
            polarConsentWasValidation = false;
            return Operation((token, version) => ValidatePolarAsync(polar, token, version));
        }
        if (UsesColumnRoleReview && ancovaConsentIsReview && cohort is SpreadsheetRangeData ancovaSource)
            return Operation((token, version) => ValidateColumnRoleAsync(ancovaSource, token, version));
        return RunAsync();
    }

    public Task RunAsync() => Operation(async (token, version) => {
        if (IsMultivariateInputReview) return;
        if (Nca is { } nca)
        {
            await RunNcaAsync(nca, token, version);
            return;
        }
        if (draft is RegressionModelOptionDraft { SelectionPreviewError: not null })
        {
            Code = "input.validation-failed";
            ShowPreview = true;
            return;
        }
        if ((IsRegressionModel || IsSurvivalInput || IsCompetingRisk || IsMultivariate || UsesColumnRoleReview || IsProcessOrMatching) && HasBlockingRunResult && Current) return;
        if (diagnosticRun is not null) await diagnosticRun.EndAsync();
        preferences = preferenceSession?.Effective ?? preferences;
        diagnosticRun = diagnosticEmitter is null ? null : await diagnosticEmitter.StartAsync(descriptor.Id, preferences.TraceEnabled);
        ShowPreview = validationRequested;
        if (Picking || !Supported) { Code = "analysis.invalid-request"; return; }
        if (draft is UnpairedTTestOptionDraft { Directional: true } && Orientation == SpreadsheetGroupedOrientation.LongFormat)
        { Invalidate(); Code = "options.unpaired-direction"; return; }
        if (!Accept(version, token)) return;
        if (!Current || PreparedInput is null || result is not null ||
            HasMultivariateInputReview && !ReferenceEquals(acceptedInputConsent, PreparedInput))
            await AcquireWithinOperationAsync(token, version, allowSelection: CanUseSelectedRange);
        if (!Accept(version, token)) return;
        var preparedInput = PreparedInput;
        if (UsesAlignedChartInput && RequiresInputConsent) return;
        if (UsesColumnRoleReview && Current && preparedInput is SpreadsheetRangeData ancovaSource &&
            ReferenceEquals(acceptedInputConsent, ancovaSource) && Preview is null)
        {
            await ValidateColumnRoleAsync(ancovaSource, token, version);
            if (!Accept(version, token)) return;
        }
        if (IsDiscriminant && Current && preparedInput is SpreadsheetRangeData confirmed &&
            ReferenceEquals(acceptedInputConsent, confirmed) && Preview is null)
        {
            await ValidateFactorOrDiscriminantAsync(confirmed, false, token, version);
            if (!Accept(version, token)) return;
            if (Preview?.Valid == true) SetDefaultOutput(confirmed);
        }
        if (!Current || (!IsScalarInput && Preview?.Valid != true) || preparedInput is null)
        {
            ShowPreview = true;
            return;
        }
        if (!await CheckPreparedSourceAsync(token, version)) return;
        AllowChartImage = TablesOnly = false;
        ClearOutput(); result = null; document = null; writtenDocument = null; retainedLinearWeights = null; fittedModel = null; SelectedFittedArtifact = null;
        lmmSummary = null; LmmComparison = null;
        CoxCurvePreview = null; Tables = [];
        if (draft.ValidateInput() is { } optionError) { Code = optionError; ShowPreview = true; return; }
        if (InputTruncationNotice is not null && !ReferenceEquals(acceptedInputConsent, preparedInput))
        {
            pendingInputConsent = preparedInput;
            Code = "input.truncation-confirmation-required";
            ShowPreview = true;
            SetStage(ExecutionStage.Confirmation);
            return;
        }
        var options = draft switch
        {
            IPairedOptionDraft pairedDraft => pairedDraft.SnapshotForPairedInput(Header, preferenceSession?.UnexpectedCells ?? UnexpectedNumericCellPolicy.Ignore),
            SurvivalOptionDraft survivalDraft => survivalDraft.Capture(survivalSources!.Ranges.Count, Header),
            CoxOptionDraft => coxOptions!,
            MmrmOptionDraft => mmrmOptions!,
            LmmOptionDraft => lmmOptions!,
            ManovaOptionDraft manovaDraft => manovaDraft.Capture(Header, AncovaReportCulture),
            AncovaOptionDraft ancovaDraft => ancovaDraft.Capture(Header, AncovaReportCulture),
            SpcOptionDraft or PsmOptionDraft => CaptureProcessOrMatchingOptions(),
            GraphicsDraft graphics => graphics.Capture(GraphicsCulture),
            PolarDraft polar => polar.Capture(strings?.Culture.TwoLetterISOLanguageName ?? "en"),
            SankeyDraft sankey => sankey.Capture(strings?.Culture.TwoLetterISOLanguageName ?? "en"),
            _ => draft.SnapshotForInput(Orientation, Header)
        };
        if (options is RegressionSpreadsheetAnalysisOptions regressionOptions)
            options = regressionOptions.WithPrediction(predictionRequest);
        runAlpha = preparedInput is SampleSizeScalarRequest sizing ? sizing.Alpha : options switch {
            OneWayAnovaAnalysisOptions a => a.Alpha,
            KruskalWallisAnalysisOptions k => k.Alpha,
            RepeatedMeasuresAnovaAnalysisOptions a => a.Alpha,
            FriedmanAnalysisOptions f => f.Alpha,
            UnivariateOutliersOptions o => o.Alpha,
            CoxAnalysisOptions cox => cox.Options.Alpha,
            CompetingRiskWorksheetOptions when IsFineGray => 1.0 - competingRiskOptions!.ConfidenceLevel,
            MmrmAnalysisOptions mmrm => mmrm.Report.Alpha,
            LmmAnalysisOptions lmm => lmm.Report.Alpha,
            _ => draft.ValidatedAlpha
        };
        runPortableErrors = draft.UsePortableErrors || (options switch {
            OneWayAnovaAnalysisOptions a => a.IncludeDescriptive || a.IncludeBoxPlot || a.Homogeneity != HomogeneityMethods.None || a.Dunnett is not null || a.HsuMcb is not null || a.CochranC is not null,
            KruskalWallisAnalysisOptions k => k.PostHoc is not null || k.IncludeDescriptive || k.IncludeBoxPlot || k.Homogeneity != HomogeneityMethods.None,
            _ => false
        });
        SetStage(ExecutionStage.Analysis);
        await ReportAsync("diagnostic.stage.entered", "analysis");
        await Task.Yield(); // Allow the busy state to render before invoking computation.
        if (!Accept(version, token)) return;
        var fitId = IsCox || IsMmrm || IsLmm ? Guid.NewGuid().ToString("N") : null;
        AnalysisResultDocument computed;
        OutputDocument? workerDocument = null;
        var offload = geeBackground?.UsesWorker == true && options is
            (NormalityAnalysisOptions { KolmogorovSmirnov: not null } or RepeatedMeasuresAnovaAnalysisOptions or FriedmanAnalysisOptions);
        var kruskalOffload = options is KruskalWallisAnalysisOptions { PostHoc.Method: not KruskalWallisPostHocMethod.None } &&
            (OperatingSystem.IsBrowser() || geeBackground?.UsesWorker == true);
        if (kruskalOffload)
        {
            if (geeBackground is not GeeBackgroundExecution browser || !browser.UsesWorker)
            { Code = WorkerStatus("gee.worker.startup"); return; }
            var request = KruskalWallisWorkerContract.Capture((GroupedNumericData)preparedInput, (KruskalWallisAnalysisOptions)options);
            void Progress() => StartWorkerDeadline(version, token, true);
            Progress();
            var background = await browser.RunWorksheetAsync(KruskalWallisWorkerContract.Prepare(request), token, Progress);
            if (!Accept(version, token)) return;
            pending?.CancelAfter(TimeSpan.FromSeconds(30));
            if (background.Document is null) { Code = WorkerStatus(background.Code); return; }
            try
            {
                var response = KruskalWallisWorkerContract.ReadCompleted(background.Document, request);
                workerDocument = response.Output;
                computed = ResultFromWorker(workerDocument, response.Metrics);
            }
            catch (FormatException) { Code = WorkerStatus("gee.worker.protocol"); return; }
        }
        else if (options is ManovaOptions manovaOptions)
        {
            workerDocument = await ExecuteManovaAsync((SpreadsheetRangeData)preparedInput, manovaOptions, false, token, version);
            if (!Accept(version, token) || workerDocument is null) return;
            computed = ResultFromWorker(workerDocument);
        }
        else if (options is AncovaOptions ancovaOptions)
        {
            workerDocument = await ExecuteAncovaAsync((SpreadsheetRangeData)preparedInput, ancovaOptions, false, token, version);
            if (!Accept(version, token) || workerDocument is null) return;
            computed = ResultFromWorker(workerDocument);
        }
        else if (IsProcessOrMatching)
        {
            workerDocument = await RunProcessOrMatchingAsync((SpreadsheetRangeData)preparedInput, options, token, version);
            if (workerDocument is null) return;
            computed = ResultFromWorker(workerDocument);
        }
        else if (IsMultivariate)
        {
            var destinationAtDispatch = destinationGeneration;
            workerDocument = await RunMultivariateAsync(preparedInput, options, token, version);
            if (!Accept(version, token) || workerDocument is null) return;
            if (IsPcoa && !await CheckPreparedSourceAsync(token, version)) return;
            if (IsPcoa && destinationAtDispatch != destinationGeneration)
            {
                Code = "output.consent-stale";
                return;
            }
            computed = ResultFromWorker(workerDocument);
        }
        else if (options is GraphicsOptions graphicsOptions && preparedInput is GraphicsInput graphicsSource)
        {
            workerDocument = graphicsValidationDocument ?? await ComputeGraphicsAsync(graphicsSource, graphicsOptions, token, version);
            if (workerDocument is null) return;
            computed = ResultFromWorker(workerDocument);
        }
        else if (options is PolarWorksheetOptions polarOptions && preparedInput is PolarWorksheetInput polarSource)
        {
            workerDocument = await ComputePolarAsync(polarSource, polarOptions, token, version);
            if (!Accept(version, token) || workerDocument is null) return;
            computed = ResultFromWorker(workerDocument);
        }
        else if (options is SankeyWorksheetOptions sankeyOptions && preparedInput is SankeyWorksheetInput sankeySource)
        {
            workerDocument = await ComputeSankeyAsync(sankeySource, sankeyOptions, token, version);
            if (!Accept(version, token) || workerDocument is null) return;
            computed = ResultFromWorker(workerDocument);
        }
        else if (options is (DistributionPlotOptions or DistributionCurveOptions) &&
            geeBackground is GeeBackgroundExecution { UsesWorker: true } distributionWorker)
        {
            void Progress() => StartWorkerDeadline(version, token);
            Progress();
            var request = options is DistributionPlotOptions distributionOptions
                ? DistributionWorkerContract.Prepare(preparedInput, distributionOptions)
                : DistributionCurveWorkerContract.Prepare(preparedInput, (DistributionCurveOptions)options);
            var background = await distributionWorker.RunWorksheetAsync(request, token, Progress);
            if (!Accept(version, token)) return;
            pending?.CancelAfter(TimeSpan.FromSeconds(30));
            workerDocument = background.Document;
            if (workerDocument is null) { Code = WorkerStatus(background.Code); return; }
            computed = ResultFromWorker(workerDocument);
        }
        else if (IsCompetingRisk)
        {
            var request = new CompetingRiskWorkerRequest(GeeWorkerContract.Version, descriptor.Id, Guid.NewGuid().ToString("N"),
                source!, competingRiskOptions!, competingRiskProfiles, ((CompetingRiskOptionDraft)draft).TrainingOwner);
            OutputDocument? response;
            if (OperatingSystem.IsBrowser() || geeBackground?.UsesWorker == true)
            {
                if (geeBackground is null) { Code = WorkerStatus("gee.worker.startup"); return; }
                StartWorkerDeadline(version, token);
                var background = await (geeBackground is GeeBackgroundExecution browserWorker
                    ? browserWorker.RunCompetingRiskWithProgressAsync(request, token,
                        () => StartWorkerDeadline(version, token))
                    : geeBackground.RunCompetingRiskAsync(CompetingRiskWorkerContract.Capture(request), token));
                if (!Accept(version, token)) return;
                pending?.CancelAfter(TimeSpan.FromSeconds(30));
                response = background.Document;
                if (response is null) { Code = WorkerStatus(background.Code); return; }
            }
            else response = await Task.Run(() => CompetingRiskWorkerContract.Compute(request, token, competingRiskCache), token);
            if (!Accept(version, token)) return;
            try { workerDocument = CompetingRiskWorkerContract.ReadCompleted(response, request.Method, request.RunId,
                request.Profiles is not null, request.Configuration.Gray, request.Configuration.ConfidenceLevel,
                observedCif: request.Configuration.ObservedCif, predictedCif: request.Configuration.PredictedCif); }
            catch (FormatException) { Code = WorkerStatus("gee.worker.protocol"); return; }
            computed = ResultFromWorker(workerDocument);
        }
        else if (UseRegressionWorker || UseSurvivalWorker || offload)
        {
            if (geeBackground is null || UseRegressionWorker && geeSnapshot is null && geeRequest is null && worksheetWorkerRequest is null)
            { Code = WorkerStatus("gee.worker.startup"); return; }
            void Progress() => StartWorkerDeadline(version, token, options is NormalityAnalysisOptions);
            Task<GeeBackgroundResult> RunWorksheet(WorksheetWorkerRequest request,
                Func<string, CancellationToken, Task<GeeBackgroundResult>> standalone) =>
                geeBackground is GeeBackgroundExecution browser ? browser.RunWorksheetAsync(request, token, Progress)
                    : standalone(request.EncodeStandalone(), token);

            Progress();
            var execution = options switch
            {
                NormalityAnalysisOptions normality => RunWorksheet(
                    NormalityWorkerContract.PrepareRequest((GroupedNumericData)preparedInput, normality), geeBackground.RunNormalityAsync),
                RepeatedMeasuresAnovaAnalysisOptions or FriedmanAnalysisOptions => RunWorksheet(
                    BlockedWorkerContract.PrepareRequest(source!, Header, preferenceSession?.UnexpectedCells ?? UnexpectedNumericCellPolicy.Ignore, options),
                    geeBackground.RunBlockedAsync),
                SurvivalAnalysisOptions survivalOptions => RunWorksheet(
                    SurvivalWorkerContract.PrepareRequest(descriptor.Id, survivalSources!, survivalOptions), geeBackground.RunSurvivalAsync),
                CoxAnalysisOptions cox => RunWorksheet(CoxWorkerContract.PrepareRequest(source!, cox, fitId: fitId, prediction: coxPrediction),
                    geeBackground.RunCoxAsync),
                MmrmAnalysisOptions mmrm => RunWorksheet(MmrmWorkerContract.PrepareRequest(source!, mmrm, fitId: fitId), geeBackground.RunMmrmAsync),
                LmmAnalysisOptions lmm => RunWorksheet(LmmWorkerContract.PrepareRequest(source!, lmm, fitId: fitId), geeBackground.RunLmmAsync),
                _ when worksheetWorkerRequest is { } request && geeBackground is GeeBackgroundExecution browser =>
                    browser.RunWorksheetAsync(request, token, Progress),
                _ when IsCategoricalLogit => geeBackground.RunCategoricalLogitAsync(geeSnapshot!, token),
                _ when IsGee && geeRequest is not null => ((GeeBackgroundExecution)geeBackground).RunGeeRequestAsync(geeRequest, token,
                    () => StartWorkerDeadline(version, token)),
                _ when IsGee => geeBackground.RunAsync(geeSnapshot!, token),
                _ => geeBackground.RunBasicRegressionAsync(geeSnapshot!, token)
            };
            var background = await execution;
            if (!Accept(version, token)) return;
            pending?.CancelAfter(TimeSpan.FromSeconds(30));
            workerDocument = background.Document;
            if (workerDocument is null) { Code = WorkerStatus(background.Code); return; }
            if (options is LinearModelAnalysisOptions linear)
            {
                try { (workerDocument, retainedLinearWeights) = LinearModelObservationReceipt.Read(workerDocument, (PreparedLinearModelInput)preparedInput, linear); }
                catch (FormatException) { Code = WorkerStatus("gee.worker.protocol"); return; }
            }
            computed = ResultFromWorker(workerDocument);
        }
        else if (IsCox || IsMmrm || IsLmm || IsGee || IsCategoricalLogit || IsGaussianIdentity || IsNegativeBinomial2 || IsBinomialGlm || IsGammaGlm || IsZeroInflatedPoisson)
        {
            if (options is CoxAnalysisOptions cox && coxPrediction is not null) options = cox.WithPrediction(coxPrediction);
            computed = await Task.Run(() => SharedAnalysisApplicationService.RunDocument(descriptor.Id, preparedInput, options, token), token);
        }
        else
            computed = SharedAnalysisApplicationService.RunDocument(descriptor.Id, preparedInput, options, token);
        if (!Accept(version, token)) return;
        if (IsBlockedInput)
        {
            await ReportAsync("diagnostic.stage.entered", "analysis", computed.Faults.Count == 0 ? "completed" : "failed");
            if (!Accept(version, token)) return;
        }
        if (IsScalarInput && !await ScalarContextCurrentAsync(token, version)) return;
        if (fitId is not null || IsGee || IsNegativeBinomial2 || IsBinomialGlm || IsGammaGlm || IsSurvivalInput || IsMultivariate || kruskalOffload || IsProcessOrMatching || draft.RequiresObservationBinding)
        {
            var after = await host.CheckSourceAsync(sourceToken!, token);
            if (!Accept(version, token)) return;
            if (after?.Code != "workbook.ok") { Invalidate(); Code = Safe(after?.Code); return; }
        }
        var output = workerDocument ?? OutputDocument.FromPreparedAnalysis(computed);
        if (fitId is not null)
        {
            if (workerDocument is null) output = FittedModelReceipt.Attach(output, fitId, descriptor.Id, source!, runAlpha);
            try
            {
                fittedModel = FittedModelReceipt.Read(output, fitId, descriptor.Id, source!, runAlpha);
                if (fittedModel is not null)
                {
                    if (!(preparedInput switch
                    {
                        PreparedCoxInput cox => CoxApplicationService.ValidateArtifactReceipt(cox, coxPrediction, output, token),
                        PreparedMmrmInput mmrm => MmrmApplicationService.ValidateArtifactReceipt(mmrm, output),
                        PreparedLmmInput lmm => LmmApplicationService.ValidateArtifactReceipt(lmm, output),
                        _ => false
                    })) throw new FormatException("Fitted artifact axes do not match the captured input.");
                    if (preparedInput is PreparedLmmInput lmmInput && sourceToken is not null)
                        lmmSummary = LmmApplicationService.CaptureComparisonSummary(lmmInput, output, sourceToken);
                    SelectedFittedArtifact = fittedModel.DefaultChoice;
                    output = fittedModel.Select(SelectedFittedArtifact);
                }
            }
            catch (FormatException)
            {
                fittedModel = null;
                lmmSummary = null;
                SelectedFittedArtifact = null;
                Code = WorkerStatus("gee.worker.protocol");
                return;
            }
        }
        result = computed;
        if (IsScalarInput)
        {
            ScalarIssues = Array.AsReadOnly(computed.Faults.Select(fault =>
                new SpreadsheetValidationIssue(fault.Code, SpreadsheetValidationSeverity.Error, fault.Message, fault.FieldPath)).ToArray());
            if (ScalarIssues.Count > 0)
            {
                Code = ScalarIssues[0].Code;
                ShowPreview = true;
                await ReportAsync("diagnostic.run.failed", "analysis");
                return;
            }
        }
        LinearModelAnalysisResult? linearResult = null;
        if (computed.TypedDetail is { } detail && detail.TryGet(ref linearResult) && linearResult is not null)
            retainedLinearWeights = linearResult.ObservationWeights;
        document = OutputPlanPresentation.LocalizeStepwise(LinearObservationProjection(output), strings);
        if (options is PcoaAnalysisOptions pcoa)
        {
            PcoaAxisX = pcoa.AxisX;
            PcoaAxisY = pcoa.AxisY;
        }
        if (IsZeroInflatedPoisson && strings?.Culture.TwoLetterISOLanguageName == "sk")
            document = OutputPlanPresentation.LocalizeZipWarning(document, strings["ZipConvergenceLimitation"]);
        UpdateTablePreviews();
        var geeFailure = IsGee && AgreementWriteBlockReason is not null ? computed.Warnings.FirstOrDefault(warning =>
            warning.Code.StartsWith("gee.fit.", StringComparison.Ordinal) && warning.Code != "gee.fit.diagnostic" ||
            warning.Code == "gee.output.inference-unavailable") : null;
        var logitFailure = IsCategoricalLogit && AgreementWriteBlockReason is not null ? computed.Warnings.FirstOrDefault(warning =>
            warning.Code is "categorical-logit.nonconverged" or "categorical-logit.inference-unavailable" or
            "categorical-logit.fit-unavailable" or "categorical-logit.output-budget") : null;
        var gaussianFailure = IsGaussianIdentity && AgreementWriteBlockReason is not null ? computed.Warnings.FirstOrDefault(warning =>
            warning.Code is "gaussian-identity.fit-unavailable" or "gaussian-identity.inference-unavailable" or "regression.diagnostics.table-budget") : null;
        var nb2Failure = IsNegativeBinomial2 && AgreementWriteBlockReason is not null ? computed.Warnings.FirstOrDefault(warning =>
            warning.Code is "negative-binomial-2.fit-unavailable" or "negative-binomial-2.poisson-boundary" or
                "negative-binomial-2.inference-unavailable" or "regression.diagnostics.table-budget") : null;
        var binomialFailure = IsBinomialGlm && AgreementWriteBlockReason is not null ? computed.Warnings.FirstOrDefault(warning =>
            warning.Code is "binomial-glm.fit-unavailable" or "binomial-glm.inference-unavailable" or "regression.diagnostics.table-budget") : null;
        var gammaFailure = IsGammaGlm && AgreementWriteBlockReason is not null ? computed.Warnings.FirstOrDefault(warning =>
            warning.Code is "gamma-glm.fit-unavailable" or "gamma-glm.inference-unavailable" or "regression.diagnostics.table-budget") : null;
        Code = computed.Faults.Count == 0
            ? geeFailure?.Code ?? logitFailure?.Code ?? gaussianFailure?.Code ?? nb2Failure?.Code ?? binomialFailure?.Code ?? gammaFailure?.Code ??
                (IsCox && AgreementWriteBlockReason is not null ? CoxAnalysisResult.UnsafeWriteCode :
                    IsMmrm && AgreementWriteBlockReason is not null ? MmrmAnalysisResult.UnsafeWriteCode :
                    IsLmm && AgreementWriteBlockReason is not null ? LmmAnalysisResult.UnsafeWriteCode :
                    IsZeroInflatedPoisson && AgreementWriteBlockReason is not null ? ZeroInflatedPoissonResult.UnsafeWriteCode : "analysis.completed")
            : computed.Faults[0].Code;
        await ReportAsync(computed.Faults.Count == 0 ? "diagnostic.analysis.completed" : "diagnostic.run.failed", "analysis");
    });

    public Task SelectFittedArtifactAsync(string fitId, string? choice) => Operation(async (token, version) =>
    {
        if (!Current || fittedModel is not { } receipt || receipt.Id != fitId ||
            choice is not null && receipt.Choices.All(item => item.Id != choice))
        {
            ClearOutput();
            QueueRetirement(true);
            Code = "analysis.post-fit-stale";
            return;
        }
        var check = await host.CheckSourceAsync(sourceToken!, token);
        if (!Accept(version, token)) return;
        if (check?.Code != "workbook.ok") { Invalidate(); Code = Safe(check?.Code); return; }
        if (SelectedFittedArtifact == choice) return;
        document = WithLmmComparison(receipt.Select(choice));
        SelectedFittedArtifact = choice;
        UpdateTablePreviews();
        DestinationEdited();
    });

    public Task KeepLmmComparatorAsync(string fitId) => Operation(async (token, version) =>
    {
        if (!Current || fittedModel?.Id != fitId || lmmSummary is null || source is null ||
            sourceToken is null || session is null || fitId == lmmComparator?.Id) return;
        if (!await CheckPreparedSourceAsync(token, version)) return;
        lmmComparator = new(fitId, lmmSummary, source, sourceToken, session);
        SetLmmComparison(null);
    });

    public Task CompareLmmAsync(string fitId, string comparatorId) => Operation(async (token, version) =>
    {
        if (!Current || fittedModel?.Id != fitId || lmmSummary is null || lmmComparator is not { } comparator ||
            comparatorId != comparator.Id || comparator.Id == fitId || comparator.SourceToken != sourceToken) return;
        if (!await CheckPreparedSourceAsync(token, version)) return;
        SetLmmComparison(LmmApplicationService.Compare(lmmSummary, comparator.Summary));
    });

    public void ClearLmmComparator(string comparatorId)
    {
        if (!CanStartOperation || lmmComparator?.Id != comparatorId) return;
        lmmComparator = null;
        SetLmmComparison(null);
        if (sourceToken is null) QueueRetirement();
    }

    private void SetLmmComparison(LmmModelComparison? comparison)
    {
        if (LmmComparison is null && comparison is null) { Changed?.Invoke(); return; }
        LmmComparison = comparison;
        if (fittedModel is { } receipt)
        {
            document = WithLmmComparison(receipt.Select(SelectedFittedArtifact));
            UpdateTablePreviews();
        }
        DestinationEdited();
    }

    private OutputDocument WithLmmComparison(OutputDocument fit) => LmmComparison is { Eligible: true, Table: { } table }
        ? new OutputDocument(fit.Artifacts.Append(table)) : fit;

    private void UpdateTablePreviews()
    {
        var tables = document!.Artifacts.OfType<OutputTableArtifact>().ToArray();
        Tables = Array.AsReadOnly(tables.Select(table => new TablePreview(table.Id, table.RowCount, table.ColumnCount)).ToArray());
        CoxCurvePreview = IsCox && !document.Artifacts.OfType<OutputPlotArtifact>().Any(PortableWorksheetCharts.Supports) &&
            tables.FirstOrDefault(table => table.Id == "table-cox-survival-vertices") is { } geometry
            ? SurvivalWorksheetPlots.PreviewCox(geometry, strings) : null;
    }

    private AnalysisResultDocument ResultFromWorker(OutputDocument output, IReadOnlyList<KeyValuePair<string, double>>? metrics = null)
    {
        var diagnostics = output.Artifacts.OfType<OutputDiagnosticArtifact>().ToArray();
        return new AnalysisResultDocument(descriptor.Id, [], metrics ?? [], null,
            diagnostics.Where(i => i.Severity == OutputDiagnosticSeverity.Warning)
                .Select(i => new AnalysisWarning(i.Code, i.Message, i.FieldPath)),
            diagnostics.Where(i => i.Severity == OutputDiagnosticSeverity.Fault && (!IsRegressionModel || !IsRegressionWriteBlock(i.Code)))
                .Select(i => new AnalysisFault(i.Code, i.Message, i.FieldPath)));
    }

    private static SpreadsheetRangeData CopySource(SpreadsheetRangeData s) => new()
    {
        WorksheetId = s.WorksheetId, WorksheetName = s.WorksheetName, Address = s.Address, AddressDialect = s.AddressDialect,
        WorkbookId = s.WorkbookId, WorkbookName = s.WorkbookName, SelectionId = s.SelectionId, SelectionRevision = s.SelectionRevision,
        DateSystem = s.DateSystem, DateSerialOrigin = s.DateSerialOrigin, StartRow = s.StartRow, StartColumn = s.StartColumn,
        RowCount = s.RowCount, ColumnCount = s.ColumnCount, Rows = s.Rows.Select(r => r is null ? null! : r.Select(c => c is null ? null! : new SpreadsheetCellValue
        { Kind = c.Kind, NumberValue = c.NumberValue, TextValue = c.TextValue, BooleanValue = c.BooleanValue, NumberFormat = c.NumberFormat, NativeErrorCode = c.NativeErrorCode }).ToList()).ToList()
    };

    public Task InspectAsync() => Operation(InspectWithinOperationAsync, usesDestination: true);
    private async Task InspectWithinOperationAsync(CancellationToken token, long version)
    {
        if (LmmComparison?.Eligible == false) { ClearOutput(); Code = "lmm.comparison-descriptive"; return; }
        if (AgreementWriteBlockReason is not null) { ClearOutput(); Code = "output.agreement-uncertainty"; return; }
        SetStage(ExecutionStage.Output);
        await ReportAsync("diagnostic.output.attempted", "output");
        if (!Accept(version, token)) return;
        if (AlreadyWroteDestination) { Code = "output.completed"; return; }
        if (Picking || !Current || document is null || Tables.Count == 0 || result?.Faults.Count != 0) { Code = "input.preview-stale"; return; }
        if (!OutputDraftValid) { Code = "output.cell-invalid"; return; }
        ClearOutput();
        if (IsScalarInput && sourceToken is null)
        {
            if (host is not IScalarPlacementHost placementHost) { Code = "office.unsupported-api"; return; }
            var placement = await placementHost.PinScalarPlacementAsync(scalarDocumentIdentity!, token);
            if (!Accept(version, token)) return;
            if (placement?.Code != "workbook.ok")
            {
                if (placement?.Code == "user.document-changed") Invalidate();
                Code = Safe(placement?.Code);
                return;
            }
            if (string.IsNullOrEmpty(placement.SessionIdentity) || string.IsNullOrEmpty(placement.SourceToken) ||
                string.IsNullOrEmpty(placement.WorksheetId) || string.IsNullOrEmpty(placement.WorksheetName))
            { Code = "host.invalid-response"; return; }
            enteredSource = placement; sourceToken = placement.SourceToken; session = placement.SessionIdentity;
        }
        else
        {
            var check = await host.CheckSourceAsync(sourceToken!, token);
            if (!Accept(version, token)) return;
            if (check?.Code != "workbook.ok") { Invalidate(); Code = Safe(check?.Code); return; }
        }
        try
        {
            var cell = SpreadsheetRangeAddress.Parse(StartCell);
            if (cell.RowCount != 1 || cell.ColumnCount != 1 || cell.WorkbookName.Length != 0 || Destination == SpreadsheetOutputDestination.NewWorkbook) throw new ArgumentException();
            var targetName = source?.WorksheetName ?? enteredSource!.WorksheetName!;
            var targetId = source?.WorksheetId ?? enteredSource!.WorksheetId!;
            if (Destination == SpreadsheetOutputDestination.CurrentWorksheet && cell.WorksheetName.Length > 0)
            {
                if (host is IRangeCaptureHost)
                {
                    var destination = await OutputReference.ResolveAsync(token);
                    if (!Accept(version, token)) return;
                    if (destination?.Reference is not { } resolved) { Code = OutputReference.Code; return; }
                    targetName = resolved.WorksheetName; targetId = resolved.WorksheetId;
                }
                else if (cell.WorksheetName != targetName) throw new ArgumentException();
            }
            else if (Destination == SpreadsheetOutputDestination.NewWorksheet && cell.WorksheetName.Length > 0 && cell.WorksheetName != NewSheetName)
                throw new ArgumentException();
            if (Destination == SpreadsheetOutputDestination.NewWorksheet)
            {
                if (host is not IWorksheetNameHost nameHost) { Code = "office.unsupported-api"; return; }
                var allocation = await nameHost.ResolveNewWorksheetNameAsync(NewSheetName, sourceToken!, token);
                if (!Accept(version, token)) return;
                if (allocation?.Code != "workbook.ok")
                {
                    Code = allocation?.Code == "output.target-invalid" ? "output.sheet-name-invalid" : Safe(allocation?.Code);
                    return;
                }
                if (allocation.RequestedName != NewSheetName || string.IsNullOrWhiteSpace(allocation.ResolvedName) ||
                    allocation.ResolvedName.Length > 31 ||
                    (allocation.ResolvedName == NewSheetName ? allocation.WarningCode is not null : allocation.WarningCode != "output.sheet-name-adjusted"))
                { Code = "host.invalid-response"; return; }
                targetName = allocation.ResolvedName;
                ResolvedWorksheetName = targetName;
                if (allocation.WarningCode is { } warning) { SheetNameNotice = new(NewSheetName, targetName, warning); await ReportAsync("output.sheet-name-adjusted", "output"); }
                Changed?.Invoke();
            }
            if (correspondenceOutputTarget is { } continuation &&
                (!string.Equals(continuation.WorksheetIdentity, targetId, StringComparison.Ordinal) ||
                 !string.Equals(continuation.WorksheetName, targetName, StringComparison.Ordinal) ||
                 continuation.Row != cell.StartRow || continuation.Column != cell.StartColumn))
            {
                Code = "output.consent-stale";
                return;
            }
            var target = new SpreadsheetOutputTarget { Destination = Destination, StartRow = cell.StartRow, StartColumn = cell.StartColumn,
                WorksheetName = targetName };
            var capabilities = new HostCapabilitySnapshot { Host = "OfficeJsPilot", IsExcel = true, IsSpreadsheetHost = true,
                Capabilities = [HostCapabilityIds.WriteResultTables, HostCapabilityIds.CurrentWorksheet, HostCapabilityIds.NewWorksheet] };
            var decision = TargetPlanner.Create(target, capabilities);
            decision.EnsureSupported();
            var outputPreferences = preferenceSession?.Effective ?? preferences;
            var wire = OutputPlanPresentation.Prepare(document, decision.ToTarget(), runAlpha, outputPreferences,
                runPortableErrors, out var prefix, strings, correspondenceOutputStart, correspondenceOutputPlot, token);
            var requests = RequestedWorksheetCharts();
            var reviewCharts = requests.Count > 0;
            var tableOnly = TablesOnly || HasBoundedCorrespondenceReport && correspondenceOutputPlot is null;
            var portable = !tableOnly && (HasPortableChart ||
                host is IOfficeChartHost && Plots.Any(PortableWorksheetCharts.IsViolinCapacity));
            var chartAllowance = WorksheetCellPolicy.Office(outputPreferences).Output.Remaining - prefix.Retained;
            IReadOnlyList<WorksheetPlot> PlaceLegacy() => IsCategoricalInput ? CategoricalWorksheetPlots.Place(Plots, wire)
                : (IsAgreementPair || IsTheilSen) ? AgreementWorksheetPlots.Place(Plots, wire)
                : IsBlockedInput ? BlockedWorksheetPlots.Place(Plots, wire)
                : CoxCurvePreview is { } coxCurve && host is IPilotPlotHost ? BlockedWorksheetPlots.PlacePreviews([coxCurve], wire, 1)
                : IsRegressionModel ? BlockedWorksheetPlots.PlacePreviews(
                    Plots.Select(PreviewPlot).OfType<BlockedPlotPreview>().ToArray(), wire, IsLinearModel ? 4 : 3)
                : IsSurvivalInput ? BlockedWorksheetPlots.PlacePreviews(Plots.Select(PreviewPlot).OfType<BlockedPlotPreview>().ToArray(), wire, 1)
                : SupplementaryWorksheetPlots.Place(Plots, wire, PreparedHistogram, strings?.Culture.TwoLetterISOLanguageName == "sk");
            IReadOnlyList<WorksheetPlot> plots = [];
            var unresolvedPlacement = false;
            if (!tableOnly && !portable && prefix.FirstOmittedTable is null)
            {
                try
                {
                    plots = PlaceLegacy().Select(plot =>
                    {
                        var artifact = Plots.FirstOrDefault(item => item.Id == plot.ArtifactId);
                        if (artifact is not null && ChartSize(artifact) is not null && PreviewPlot(artifact) is { } preview)
                            plot = plot with { Width = preview.Width, Height = preview.Height, Svg = preview.Svg, ExactSize = true };
                        return plot with { Placement = ChartPlacement, HelperAllowance = chartAllowance,
                            ExactSize = plot.ExactSize || sizedCoxCurve?.ArtifactId == plot.ArtifactId };
                    }).ToArray();
                }
                catch (ArgumentException) when (reviewCharts) { unresolvedPlacement = true; }
            }
            var planId = Guid.NewGuid().ToString("N");
            OfficeChartProbe? probe = null;
            PortableWorksheetCharts.Plan? chartPlan = null;
            if (!tableOnly && (portable || reviewCharts) && host is IOfficeChartHost chartHost)
            {
                if (prefix.FirstOmittedTable is null || Plots.Any(PortableWorksheetCharts.IsSelfContainedCurve))
                    probe = await chartHost.ProbeChartsAsync(sourceToken!, Destination, targetId, token);
                if (!Accept(version, token)) return;
            }
            WriteIntent MakeIntent(IReadOnlyList<WorksheetPlot> selectedPlots) => new(planId, Guid.NewGuid().ToString("N"), decision.ToTarget(),
                wire.Tables.Select(t => new WriteRegion(t.ArtifactId, t.Bounds))
                    .Concat(selectedPlots.Select(plot => new WriteRegion(plot.ArtifactId, plot.Bounds))),
                guards: selectedPlots.Select(plot => plot.Bounds), workbookIdentity: session,
                worksheetIdentity: Destination == SpreadsheetOutputDestination.CurrentWorksheet ? targetId : null);
            if (prefix.FirstOmittedTable is { } omitted)
            {
                if (UsesColumnRoleReview)
                    omitted = document.Artifacts.OfType<OutputTableArtifact>().FirstOrDefault(table => table.Id == omitted)?.Caption ?? omitted;
                if (HasBoundedCorrespondenceReport && strings is not null)
                {
                    var messageKey = prefix.StagingLimited ? "CorrespondenceStageTruncated" : "CorrespondenceOutputAllowance";
                    var section = CorrespondenceTables.FirstOrDefault(table => table.Id == omitted);
                    OutputTruncationNotice = strings.Format(messageKey, prefix.Retained, prefix.Requested - prefix.StartPosition,
                        section is null ? omitted : strings.MultivariateTableCaption(section),
                        prefix.FirstOmittedRow, prefix.FirstOmittedColumn);
                }
                else
                    OutputTruncationNotice = strings?.Format("OutputTruncated", prefix.Retained, prefix.Requested,
                        prefix.Requested - prefix.Retained, omitted, prefix.FirstOmittedRow, prefix.FirstOmittedColumn)
                        ?? $"Output truncated. This extract contains {prefix.Retained} of {prefix.Requested} cells. First omitted in {omitted}, row {prefix.FirstOmittedRow}, column {prefix.FirstOmittedColumn}.";
            }
            var disclosure = string.Join("\n", new[] { InputTruncationNotice, OutputTruncationNotice }
                .Where(notice => !string.IsNullOrWhiteSpace(notice)));
            void OmitLinearCharts()
            {
                ChartNotice = strings?["PortableChartUnavailable"] ??
                    "Worksheet charts are unavailable at this destination. Result tables are available.";
                plots = [];
            }

            if (IsLinearModel && plots.Count > 0 && host is not IPilotPlotHost) OmitLinearCharts();
            if ((portable || plots.Count > 0) && host is not IPilotPlotHost) { Code = "office.unsupported-api"; return; }
            Task<PilotReply?> Inspect(IReadOnlyList<WorksheetPlot> selectedPlots, WriteIntent selectedIntent) =>
                disclosure.Length > 0 && host is IPilotDisclosureHost durable
                ? durable.PrepareOutputWithDisclosureAsync(wire, selectedIntent, sourceToken!, selectedPlots, disclosure, token)
                : selectedPlots.Count == 0 ? host.PrepareOutputAsync(wire, selectedIntent, sourceToken!, token)
                : ((IPilotPlotHost)host).PreparePlotOutputAsync(wire, selectedIntent, sourceToken!, selectedPlots, token);

            PilotReply? observation;
            WriteIntent writeIntent;
            var imageUnavailable = false;
            if (portable || reviewCharts && !tableOnly)
            {
                var legacyPlots = plots;
                var inspected = await PortableWorksheetCharts.InspectAsync(exclusions => portable
                    ? PortableWorksheetCharts.Prepare(prefix, decision, wire, planId, probe,
                        chartAllowance, AllowChartImage, strings, ChartPlacement, token, exclusions, PreviewPlot, CdfAppearance, ChartSize, manovaReport: IsManova)
                    : ReviewLegacyCharts(requests, legacyPlots, prefix, probe, unresolvedPlacement, exclusions),
                    MakeIntent, Inspect, token);
                if (!Accept(version, token)) return;
                chartPlan = inspected.Charts;
                if (IsPcoa && chartPlan.Outcomes.Any(item => item.Diagnostic is "chart.helper-budget" or "output.chart-helper-budget" ||
                    item.FallbackReason is "chart.helper-budget" or "output.chart-helper-budget"))
                {
                    ClearOutput();
                    await host.InvalidateOutputAsync();
                    if (Accept(version, token)) Code = "pcoa.output-budget";
                    return;
                }
                if (reviewCharts)
                    chartPlan = new(chartPlan.Plots, chartPlan.Outcomes.Where(item => requests.Any(r => r.ArtifactId == item.ArtifactId)).ToArray());
                plots = chartPlan.Plots;
                ChartDiagnostic = chartPlan.Diagnostic;
                if (correspondenceOutputPlot is not null && plots.Count == 0)
                {
                    await host.InvalidateOutputAsync();
                    if (!Accept(version, token)) return;
                    inspectedChartDecisions = DescribeCharts(requests, chartPlan, null);
                    ChartNotice = inspectedChartDecisions.FirstOrDefault()?.Reason;
                    Code = "correspondence.chart-unavailable";
                    return;
                }
                (writeIntent, observation, imageUnavailable) = (inspected.Intent, inspected.Observation, inspected.ImageUnavailable);
            }
            else
            {
                writeIntent = MakeIntent(plots);
                observation = await Inspect(plots, writeIntent);
                if (!Accept(version, token)) return;
                if (IsLinearModel && plots.Count > 0 && observation?.Code is ("output.chart-placement-unavailable" or
                    "output.chart-backing-unavailable" or "output.chart-request-capacity" or "output.chart-image-unavailable" or "output.rejected"))
                {
                    OmitLinearCharts();
                    writeIntent = MakeIntent(plots);
                    observation = await Inspect(plots, writeIntent);
                    if (!Accept(version, token)) return;
                }
            }
            Code = Safe(observation?.Code);
            if (observation?.Code == "host.invalid-response" ||
                observation?.Code == "workbook.ok" &&
                (reviewCharts || observation.ChartInspection is not null || observation.ChartRoutes is not null ||
                    observation.ChartSeriesSources is not null || plots.Count == 0) &&
                (!WorksheetChartBindings.Matches(plots, wire, writeIntent, observation, AllowChartImage) ||
                    plots.Any(plot => requests.All(request => request.ArtifactId != plot.ArtifactId)) ||
                    observation.State is not (OutputOccupancy.Empty or OutputOccupancy.Occupied)))
            {
                await host.InvalidateOutputAsync();
                if (Accept(version, token)) { ClearOutput(); Code = "host.invalid-response"; }
                return;
            }
            if (observation?.Code != "workbook.ok" || observation.State is not (OutputOccupancy.Empty or OutputOccupancy.Occupied)) return;
            if (observation.Facts?.Verified(Destination) != true) { Code = "output.occupancy-unverified"; return; }
            TargetPlanner.Create(target, capabilities, observation.Facts.ToCommon()).EnsureSupported();
            var inspection = new WriteInspection(writeIntent, observation.State, observation.ObservationIdentity!, observation.OccupiedRegionIds,
                observation.HasValues, observation.HasFormulas);
            if (HasBoundedCorrespondenceReport) correspondencePlannedWindow = prefix;
            if (reviewCharts)
            {
                chartPlan ??= new([], requests.Select(request => new PortableWorksheetCharts.ChartOutcome(
                    request.ArtifactId, request.Caption, "ChartReviewTablesChosen", "chart.tables-only")).ToArray());
                inspectedChartDecisions = DescribeCharts(requests, chartPlan, observation);
                chartReviewInspection = inspection;
                if (imageUnavailable) inspectedImageCapability = false;
                else if (probe?.Code == "workbook.ok") inspectedImageCapability = probe.Image;
            }
            plan = wire; intent = writeIntent; Inspection = inspection;
            OccupiedCells = observation.OccupiedCells ?? [];
            Geometry = wire.UsedBounds is { } b ? GeometryLabel("TableOutputGeometry", wire.Tables.Count, b.StartRow, b.EndRow, b.StartColumn, b.EndColumn)
                : strings?["NoOutputCells"] ?? "No cell output";
            if (disclosure.Length > 0 && observation.CanSaveDisclosure != true)
                OutputTruncationNotice = (OutputTruncationNotice + " " +
                    (strings?["DisclosureUnavailable"] ?? "A workbook note cannot be added at this destination. Keep the warning with the result.")).Trim();
            if (prefix.SourceDocument.Artifacts.OfType<OutputDiagnosticArtifact>().FirstOrDefault(
                item => item.Id == WorksheetOutputPrefix.UnrepresentableTailDiagnostic) is { } nonrepresentable)
                OutputTruncationNotice = (OutputTruncationNotice + " " + (strings?["ProbabilityBelowExcelRange"] ?? nonrepresentable.Message)).Trim();
            if (plots.Count > 0)
            {
                var bounds = observation.PlotBounds ?? plots.Select(plot => plot.Bounds).ToArray();
                if (bounds.Count > 0)
                    Geometry += ". " + GeometryLabel("PlotOutputGeometry", plots.Count,
                        bounds.Min(b => b.StartRow), bounds.Max(b => b.EndRow), bounds.Min(b => b.StartColumn), bounds.Max(b => b.EndColumn));
            }
            if (observation.ChartDataBounds is { Count: > 0 } backing)
                Geometry += ". " + GeometryLabel("ChartDataOutputGeometry", backing.Count,
                    backing.Min(b => b.StartRow), backing.Max(b => b.EndRow), backing.Min(b => b.StartColumn), backing.Max(b => b.EndColumn));
            Code = inspection.Code;
            if (inspection.ConfirmationRequired || ShowsEmptyConfirmation) SetStage(ExecutionStage.Confirmation);
        }
        catch (WorkbookTransportException exception) when (exception.Code == "host.invalid-response")
        {
            await host.InvalidateOutputAsync();
            if (Accept(version, token)) { ClearOutput(); Code = exception.Code; }
        }
        catch (ChartContractException exception) when (correspondenceOutputPlot is not null)
        {
            ChartDiagnostic = exception.Code;
            ChartNotice = strings?["CorrespondenceChartWindowUnavailable"];
            Code = "correspondence.chart-unavailable";
        }
        catch (RegressionSelectionOutputLimitException exception)
        {
            ClearOutput();
            OutputTruncationNotice = strings?["StepwiseContinuationLimit"] ?? exception.Message;
            Code = "output.rejected";
        }
        catch (ArgumentException)
        {
            Code = correspondenceOutputPlot is not null ? "correspondence.chart-unavailable" : "output.rejected";
            if (correspondenceOutputPlot is not null)
            {
                ChartDiagnostic = "chart.dependency-window";
                ChartNotice = strings?["CorrespondenceChartWindowUnavailable"];
            }
        }
    }

    private string GeometryLabel(string key, int count, int firstRow, int lastRow, int firstColumn, int lastColumn) =>
        strings?.Format(key, count, firstRow, lastRow, firstColumn, lastColumn)
        ?? $"{count} {(key == "TableOutputGeometry" ? "tables" : key == "PlotOutputGeometry" ? "plots" : "chart data ranges")}; rows {firstRow}–{lastRow}, columns {firstColumn}–{lastColumn}";

    public Task WriteResultsAsync() => Operation(async (token, version) => {
        if (RequiresRecovery) { Code = "output.mutation-uncertain"; return; }
        if (AlreadyWroteDestination || awaitingEmptyConfirmation || Inspection?.State == OutputOccupancy.Occupied) return;
        if (Inspection?.State == OutputOccupancy.Empty)
        {
            if (IsSurvivalInput || IsCox || IsMmrm || IsLmm || IsCompetingRisk || IsProcessOrMatching || HasBoundedCorrespondenceReport || Nca is not null)
            { awaitingEmptyConfirmation = true; SetStage(ExecutionStage.Confirmation); return; }
            await WriteWithinOperationAsync(token, version, null);
            return;
        }
        Code = "output.inspecting"; Changed?.Invoke();
        await InspectWithinOperationAsync(token, version);
        if (Accept(version, token) && Inspection?.State == OutputOccupancy.Empty)
        {
            if (ShowsEmptyConfirmation) { awaitingEmptyConfirmation = true; SetStage(ExecutionStage.Confirmation); }
            else await WriteWithinOperationAsync(token, version, null);
        }
    }, usesDestination: true);

    public void DismissEmptyConfirmation()
    {
        if (!CanWrite || !ShowsEmptyConfirmation) return;
        ClearOutput();
        QueueRetirement(true);
        Code = "output.cancelled";
        Changed?.Invoke();
    }

    public Task WriteAsync(bool? approve = null) => Operation((token, version) => WriteWithinOperationAsync(token, version, approve), usesDestination: true);
    private async Task WriteWithinOperationAsync(CancellationToken token, long version, bool? approve)
    {
        if (LmmComparison?.Eligible == false) { ClearOutput(); Code = "lmm.comparison-descriptive"; return; }
        if (AgreementWriteBlockReason is not null) { ClearOutput(); Code = "output.agreement-uncertainty"; return; }
        if (Picking || !Current || !OutputDraftValid || plan is null || intent is null || Inspection is null ||
            (Inspection.State == OutputOccupancy.Occupied && !approve.HasValue) || (Inspection.State == OutputOccupancy.Empty && approve.HasValue))
        { Code = "output.rejected"; return; }
        if (RequestedWorksheetCharts().Count > 0 && !ReferenceEquals(Inspection, chartReviewInspection))
        { ClearOutput(); QueueRetirement(true); Code = "output.consent-stale"; return; }
        var boundPlan = plan; var boundIntent = intent; var inspection = Inspection;
        var boundCorrespondenceWindow = correspondencePlannedWindow;
        var boundDocument = document;
        var boundDestination = destinationGeneration;
        plan = null; intent = null; Inspection = null; awaitingEmptyConfirmation = false;
        var check = await host.CheckSourceAsync(sourceToken!, token);
        if (!Accept(version, token)) return;
        if (check?.Code != "workbook.ok") { Invalidate(); Code = "output.consent-stale"; return; }
        if ((IsRegressionModel || IsSurvivalInput || IsCompetingRisk || IsDiscriminant || UsesColumnRoleReview || IsProcessOrMatching ||
            boundCorrespondenceWindow is not null || chartReviewInspection is not null || Nca is not null) && approve == false)
        {
            await host.InvalidateOutputAsync();
            if (Accept(version, token)) { ClearOutput(); Code = "output.cancelled"; }
            return;
        }
        var consent = approve.HasValue ? new WriteConsent(inspection, approve.Value) : null;
        if (approve.HasValue) await ReportAsync("diagnostic.output.consent", "output");
        if (!Accept(version, token)) return;
        writing = true;
        if (IsManova && host is WorkbookTransport manovaHost && manovaHost.HasPreparedManovaCharts(boundPlan, boundIntent))
            manovaWritingPlan = boundIntent.PlanIdentity;
        SetStage(ExecutionStage.Output);
        Code = "output.writing"; Changed?.Invoke();
        WriteResult written;
        try { written = await workbook.WriteAsync(boundPlan, boundIntent, consent, token); }
        finally { writing = false; manovaWritingPlan = null; }
        // Keep the pane's latch even if this method's component was retired during native work.
        (host as IPilotSafetyHost)?.RecordWriteOutcome(written);
        // An observed write outcome remains truthful after late Cancel or host invalidation.
        if (disposed) return;
        WriteOutcome = written;
        if (written.State == OutputWriteState.Completed && ReferenceEquals(document, boundDocument))
        {
            writtenDocument = boundDocument;
            writtenDestinationGeneration = boundDestination;
        }
        requiresRecovery |= written.State == OutputWriteState.PartiallyWritten && written.MutationMayHaveOccurred;
        await ReportAsync(written.State == OutputWriteState.Completed ? "diagnostic.output.completed" : "diagnostic.output.incomplete", "output");
        if (!VersionsCurrent(version))
        {
            if (requiresRecovery) Code = "output.mutation-uncertain";
            else if (destinationGeneration == boundDestination) Code = written.Code;
            return;
        }
        Code = written.Code;
        CreatedWorksheetName = written.State == OutputWriteState.Completed && boundIntent.Destination == SpreadsheetOutputDestination.NewWorksheet
            ? boundIntent.WorksheetName : null;
        var notice = SheetNameNotice is { } n ? n with { Created = written.State == OutputWriteState.Completed } : null;
        var resolvedName = ResolvedWorksheetName;
        var chartNotice = ChartNotice;
        var chartDecisions = inspectedChartDecisions;
        var extractNotice = OutputTruncationNotice;
        var inputNotice = InputTruncationNotice;
        if (written.State == OutputWriteState.Completed && host is IPilotDisclosureHost disclosureHost &&
            disclosureHost.DisclosureSavedFor(boundIntent.PlanIdentity) == false)
            extractNotice = (extractNotice + " " +
                (strings?["DisclosureUnavailable"] ?? "A workbook note could not be added. Keep this warning with the result.")).Trim();
        var retainSource = IsManova && manovaFitIdentity is not null && sourceToken is not null &&
            host is WorkbookTransport recoveryHost && recoveryHost.CanReconcileManova(written);
        if (written.State == OutputWriteState.Completed ||
            (!written.MutationMayHaveOccurred && written.State is OutputWriteState.CancelledByUser or OutputWriteState.RejectedBeforeWrite))
        {
            try
            {
                var current = await host.CheckSourceAsync(sourceToken!, token);
                retainSource = VersionsCurrent(version) && !token.IsCancellationRequested && current?.Code == "workbook.ok";
            }
            catch (Exception) { /* Keep the native outcome even if source continuity cannot be established. */ }
        }
        if (!VersionsCurrent(version)) return;
        if (!retainSource)
        {
            Invalidate();
            Code = written.Code;
        }
        else if (written.State == OutputWriteState.Completed && boundCorrespondenceWindow is { } completedWindow)
        {
            await RememberCorrespondenceContinuationAsync(completedWindow, boundIntent, token, version);
            if (!Accept(version, token)) return;
        }
        ClearOutput(); SheetNameNotice = notice; ResolvedWorksheetName = resolvedName;
        ChartNotice = written.State == OutputWriteState.Completed ? chartNotice : null;
        inspectedChartDecisions = written.State == OutputWriteState.Completed && retainSource ? chartDecisions : null;
        OutputTruncationNotice = extractNotice; InputTruncationNotice = inputNotice;
    }

    public async ValueTask DisposeAsync()
    {
        if (disposed) return;
        preferenceParticipation?.Dispose();
        if (draft is PcoaOptionDraft pcoa) pcoa.InputWidth = null;
        if (preferenceSession is not null) preferenceSession.Changed -= PreferencesChanged;
        if (strings is not null) strings.Changed -= PreviewLanguageChanged;
        if (draft is DistributionCurveDraft curves) curves.AppearanceChanged -= CurveAppearanceChanged;
        if (draft is LinearModelOptionDraft linearDraft) linearDraft.ObservationPresentationChanged -= ProjectLinearObservationWeights;
        retainedLinearWeights = null;
        if (Sankey is { } sankey) sankey.AppearanceChanged -= CurveAppearanceChanged;
        if (Polar is { } polar) polar.AppearanceChanged -= CurveAppearanceChanged;
        if (Graphics is { } graphics) graphics.ViewChanged -= GraphicsViewChanged;
        draft.Changed -= OptionsChanged; host.Invalidated -= Invalidate; generation++; disposed = true;
        pending?.Cancel(); lifetime.Cancel(); Changed = null;
        QueueRetirement(); // Retire immediately, before asynchronous picker disposal can yield to a new owner.
        if (diagnosticRun is not null) await diagnosticRun.EndAsync();
        foreach (var reference in References) await reference.DisposeAsync();
        await retirement; source = null; grouped = null; paired = null; blocked = null; categorical = null; agreement = null; enteredSource = null;
        scalarInput = null; scalarDocumentIdentity = null; ScalarIssues = []; regressionModel = null;
        sankeyInput = null;
        polarInput = null; polarConsentWasValidation = false;
        InvalidateGraphics();
        survival = null; survivalSources = null;
        result = null; document = null; geeSnapshot = null; geeRequest = null; worksheetWorkerRequest = null;
        predictionRequest = null; ClearOutput(); lifetime.Dispose();
    }
}
