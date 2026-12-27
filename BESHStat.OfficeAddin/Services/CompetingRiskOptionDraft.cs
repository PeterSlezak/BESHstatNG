using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed record StatusMappingRow(string Code, string Label, bool Censor, bool Selected);
public sealed record CompetingRiskPredictor(int Column, bool IsFactor, string Reference, bool NumericReference);

public sealed class CompetingRiskOptionDraft(CompetingRiskWorksheetOptions options) : AnalysisOptionDraft(0.05)
{
    private const string DefaultTimeUnit = "input units";
    internal const int UnconfirmedGroup = -2;
    private SpreadsheetRangeData? discovered;
    private SpreadsheetHeaderMode capturedHeader;
    private int time = -1, status = -1, subject = -1, group = -1;
    private int comparisonGroup = -1;
    private bool numeric = true, skip = true, gray, observedCif, predictedCif;
    private string unit = DefaultTimeUnit, horizons = "";
    private readonly List<StatusMappingRow> map = [];
    private readonly List<CompetingRiskPredictor> predictors = [];

    public bool IsFineGray { get; } = options.IsFineGray;
    protected override bool AlphaRequired => IsFineGray;
    public IReadOnlyList<SpecificationColumn> Columns { get; private set; } = [];
    public IReadOnlyList<StatusMappingRow> Map => map.AsReadOnly();
    public IReadOnlyList<CompetingRiskPredictor> Predictors => predictors.AsReadOnly();
    public int Time { get => time; set => SetTraining(ref time, value); }
    public int Status
    {
        get => status;
        set
        {
            if (value == status) return;
            InvalidateStatusMap();
            SetTraining(ref status, value);
        }
    }
    public int Subject { get => subject; set => SetTraining(ref subject, value); }
    public int Group { get => group; set => SetTraining(ref group, value); }
    public bool Gray { get => gray; set => SetFlag(ref gray, value); }
    public bool ObservedCif { get => observedCif; set => SetFlag(ref observedCif, value); }
    public bool PredictedCif { get => predictedCif; set => SetFlag(ref predictedCif, value); }
    public int ComparisonGroup { get => comparisonGroup; set => SetChoice(ref comparisonGroup, value); }
    public bool Numeric
    {
        get => numeric;
        set
        {
            if (value == numeric) return;
            InvalidateStatusMap();
            SetTraining(ref numeric, value);
        }
    }
    public bool Skip { get => skip; set => SetTraining(ref skip, value); }
    public string Unit { get => unit; set => SetTraining(ref unit, value); }
    public string Horizons { get => horizons; set => SetChoice(ref horizons, value); }
    public bool CanDiscover => discovered is not null && Status >= 0 && Status < Columns.Count;
    public string? DiscoveryMessage { get; private set; }
    public bool ReviewStatusMap { get; private set; }
    public bool ReviewColumnRoles { get; private set; }
    internal string TrainingOwner { get; private set; } = Guid.NewGuid().ToString("N");
    internal override bool RequiresObservationBinding => true;
    public override SpreadsheetAnalysisOptions Snapshot() => CompetingRiskWorksheetOptions.Defaults(IsFineGray);

    private void SetTraining<T>(ref T field, T value)
    {
        if (EqualityComparer<T>.Default.Equals(field, value)) return;
        TrainingOwner = Guid.NewGuid().ToString("N");
        SetChoice(ref field, value);
    }

    private void TrainingChanged()
    {
        TrainingOwner = Guid.NewGuid().ToString("N");
        NotifyChanged();
    }

    private void InvalidateStatusMap()
    {
        ReviewStatusMap |= map.Count != 0;
        map.Clear();
        DiscoveryMessage = null;
    }

    internal void DiscoverColumns(SpreadsheetRangeData data, SpreadsheetHeaderMode header)
    {
        var metadata = RectangularCategoricalParsers.ParseDataFrame(data, new() { Header = header });
        var columns = metadata.Success ? metadata.Data.Columns.Select((column, i) => new SpecificationColumn(i, column.Name, column.WorksheetColumn)
            { WorksheetId = data.WorksheetId, DocumentIdentity = data.WorkbookId }).ToArray() : [];
        if (discovered is not null && (capturedHeader != header || discovered.Address != data.Address ||
            discovered.WorkbookId != data.WorkbookId || discovered.WorkbookName != data.WorkbookName ||
            discovered.WorksheetId != data.WorksheetId || discovered.WorksheetName != data.WorksheetName ||
            discovered.StartRow != data.StartRow || discovered.StartColumn != data.StartColumn ||
            discovered.RowCount != data.RowCount || discovered.ColumnCount != data.ColumnCount ||
            !Columns.Select(c => (c.Identity, c.Name)).SequenceEqual(columns.Select(c => (c.Identity, c.Name)))))
        {
            ReviewColumnRoles |= time >= 0 || status >= 0 || subject >= 0 || group >= 0 || predictors.Count != 0;
            time = status = subject = -1;
            group = IsFineGray && group != -1 ? UnconfirmedGroup : -1;
            comparisonGroup = comparisonGroup != -1 ? UnconfirmedGroup : -1;
            InvalidateStatusMap();
            predictors.Clear();
            TrainingOwner = Guid.NewGuid().ToString("N");
        }
        else if (status >= 0 && status < data.ColumnCount && map.Count != 0 &&
            data.Rows.Skip(header == SpreadsheetHeaderMode.Required ? 1 : 0).Any(row =>
                row.Count > status && row[status] is { } cell &&
                ((cell.Kind == SpreadsheetCellKind.Number && !numeric) ||
                 (cell.Kind == SpreadsheetCellKind.Text && numeric && !string.IsNullOrWhiteSpace(cell.TextValue)))))
        {
            InvalidateStatusMap();
            TrainingOwner = Guid.NewGuid().ToString("N");
        }
        discovered = data;
        capturedHeader = header;
        Columns = columns;
    }

    public void DiscoverStatuses()
    {
        if (!CanDiscover) return;
        DiscoveryMessage = null;
        try
        {
            var observed = new List<string>();
            bool? encoding = null;
            foreach (var row in discovered!.Rows.Skip(capturedHeader == SpreadsheetHeaderMode.Required ? 1 : 0))
            {
                var cell = row[Status];
                if (cell is null || cell.Kind == SpreadsheetCellKind.Blank ||
                    (cell.Kind == SpreadsheetCellKind.Text && string.IsNullOrWhiteSpace(cell.TextValue))) continue;
                var code = cell.Kind switch
                {
                    SpreadsheetCellKind.Number => cell.NumberValue.ToString("R", CultureInfo.InvariantCulture),
                    SpreadsheetCellKind.Text => cell.TextValue,
                    _ => throw new ArgumentException("The selected status column contains an invalid cell.")
                };
                var isNumeric = cell.Kind == SpreadsheetCellKind.Number;
                if (encoding is not null && encoding != isNumeric) throw new ArgumentException("Status codes mix numbers and text.");
                encoding = isNumeric;
                _ = new CompetingRiskStatusDefinition(CompetingRiskWorksheetWorkflow.StatusCode(code, isNumeric), code);
                if (!observed.Contains(code, StringComparer.Ordinal)) observed.Add(code);
                if (observed.Count > 250) throw new ArgumentException("Too many status codes for the worksheet editor.");
            }
            if (encoding is { } found && found != numeric)
            {
                InvalidateStatusMap();
                numeric = found;
            }
            var extra = observed.Where(code => !map.Any(entry => entry.Code == code)).ToArray();
            if (map.Count + extra.Length > 250) throw new ArgumentException("Too many status codes for the worksheet editor.");
            foreach (var value in extra) map.Add(new(value, value, false, false));
        }
        catch (ArgumentException error)
        {
            InvalidateStatusMap();
            DiscoveryMessage = error.Message;
        }
        TrainingChanged();
    }

    public void SetMap(int index, StatusMappingRow row)
    {
        map[index] = row;
        ReviewStatusMap = false;
        TrainingChanged();
    }
    public void AddCode()
    {
        if (map.Count >= 250) return;
        map.Add(new("", "", false, false));
        TrainingChanged();
    }
    public void RemoveCode(int index)
    {
        map.RemoveAt(index);
        TrainingChanged();
    }
    public void SetPredictor(int column, CompetingRiskPredictor? predictor)
    {
        var i = predictors.FindIndex(p => p.Column == column);
        if (i < 0 && predictor is not null) predictors.Add(predictor);
        else if (i >= 0 && predictor is null) predictors.RemoveAt(i);
        else if (i >= 0) predictors[i] = predictor!;
        TrainingChanged();
    }

    internal CompetingRiskConfiguration Capture(SpreadsheetHeaderMode header)
    {
        if (group == UnconfirmedGroup) throw new ArgumentException("Review the censoring group after reloading the columns.");
        if (IsFineGray && (Gray || ObservedCif) && ComparisonGroup == UnconfirmedGroup)
            throw new ArgumentException("Review the comparison group after reloading the columns.");
        if (IsFineGray && Gray && ComparisonGroup < 0) throw new ArgumentException("Select the comparison group for Gray's test.");
        if (IsFineGray && !IsValid) throw new ArgumentException(AlphaError);
        var times = string.IsNullOrWhiteSpace(Horizons) ? null : Horizons.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
            .Select(t => double.Parse(t, NumberStyles.Float, CultureInfo.InvariantCulture)).ToArray();
        return new(Time, Status, Subject, Group, header, Skip ? SpreadsheetIncompleteObservationPolicy.Skip : SpreadsheetIncompleteObservationPolicy.Reject,
            Unit, map.Select(entry => new CompetingRiskMapEntry(CompetingRiskWorksheetWorkflow.StatusCode(entry.Code, Numeric),
                entry.Label, entry.Censor, entry.Selected)).ToArray(), predictors.Select(p => p.Column).ToArray(),
            predictors.Where(p => p.IsFactor).Select(p => p.Column).ToArray(),
            predictors.Where(p => p.IsFactor && p.Reference.Length != 0).Select(p => new CompetingRiskReference(p.Column, p.NumericReference
                ? SpreadsheetCellValue.NumberCell(double.Parse(p.Reference, NumberStyles.Float, CultureInfo.InvariantCulture))
                : SpreadsheetCellValue.TextCell(p.Reference))).ToArray(), times, Gray,
            IsFineGray && (Gray || ObservedCif) ? ComparisonGroup : -1, IsFineGray ? 1 - ValidatedAlpha : 0.95,
            ObservedCif, IsFineGray && PredictedCif);
    }

    public override void Reset()
    {
        time = status = subject = group = -1;
        comparisonGroup = -1;
        gray = observedCif = predictedCif = false;
        numeric = skip = true;
        unit = DefaultTimeUnit;
        horizons = "";
        Columns = [];
        discovered = null;
        map.Clear();
        predictors.Clear();
        DiscoveryMessage = null;
        ReviewStatusMap = ReviewColumnRoles = false;
        TrainingOwner = Guid.NewGuid().ToString("N");
        RestoreInheritedAlpha();
        NotifyChanged();
    }
}
