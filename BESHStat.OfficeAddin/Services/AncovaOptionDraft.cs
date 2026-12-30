using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class AncovaOptionDraft(AncovaOptions options) : AnalysisOptionDraft(options.Alpha)
{
    private AncovaDesign design;
    private AncovaAdjustment adjustment;
    private LinearModelSumOfSquares ss = LinearModelSumOfSquares.TypeIII;
    private int response = -1, a = -1, b = -1, rowLabel = -1, plotColumn = -1;
    private bool heterogeneous, skip = true;
    private AncovaOutput output;
    private readonly SortedDictionary<int, string> covariates = new();
    private string? sourceIdentity;
    private CultureInfo culture = CultureInfo.GetCultureInfo("en-US");

    public event Action? ColumnsChanged;
    public IReadOnlyList<SpecificationColumn> Columns { get; private set; } = [];
    public AncovaDesign Design { get => design; set => SetChoice(ref design, value); }
    public AncovaAdjustment Adjustment { get => adjustment; set => SetChoice(ref adjustment, value); }
    public LinearModelSumOfSquares SumOfSquares { get => ss; set => SetChoice(ref ss, value); }
    public int Response { get => response; set => SetChoice(ref response, value); }
    public int FactorA { get => a; set => SetChoice(ref a, value); }
    public int FactorB { get => b; set => SetChoice(ref b, value); }
    public int RowLabel { get => rowLabel; set => SetChoice(ref rowLabel, value); }
    public int PlotColumn { get => plotColumn; set => SetChoice(ref plotColumn, value); }
    public bool Heterogeneous { get => heterogeneous; set => SetFlag(ref heterogeneous, value); }
    public bool SkipIncomplete { get => skip; set => SetFlag(ref skip, value); }
    public bool IsCovariate(int column) => covariates.ContainsKey(column);
    public string Reference(int column) => covariates.GetValueOrDefault(column, "");
    public bool OutputEnabled(AncovaOutput flag) => (output & flag) != 0;
    public IEnumerable<SpecificationColumn> PlotChoices => Columns.Where(c => IsCovariate(c.Index));
    internal override bool RequiresObservationBinding => true;
    internal override bool UsePortableErrors => true;
    internal override bool PreviewValues => true;
    internal bool RolesChosen => response >= 0 && a >= 0 && (design == AncovaDesign.OneWay || b >= 0) && covariates.Count > 0;

    internal void Discover(SpreadsheetRangeData source, SpreadsheetHeaderMode headers, CultureInfo numericCulture)
    {
        culture = numericCulture;
        var left = Math.Max(1, source.StartColumn);
        var columns = Enumerable.Range(0, source.ColumnCount).Select(i =>
        {
            var column = SpreadsheetRangeAddress.ColumnLetters(left + i);
            var header = headers == SpreadsheetHeaderMode.Required ? source.Rows[0][i] : null;
            var name = header?.Kind == SpreadsheetCellKind.Text ? header.TextValue
                : header?.Kind == SpreadsheetCellKind.Number ? header.NumberValue.ToString("R", culture) : "";
            return new SpecificationColumn(i, string.IsNullOrWhiteSpace(name) ? column : $"{column} — {name}", left + i);
        }).ToArray();
        var identity = (source.WorkbookId, source.WorksheetId, source.QualifiedAddress, headers,
            string.Join(Environment.NewLine, columns.Select(c => $"{c.Name.Length}:{c.Name}"))).ToString();
        if (identity != sourceIdentity)
        {
            ClearRoles();
            sourceIdentity = identity;
        }
        Columns = columns;
        ColumnsChanged?.Invoke();
    }

    public void SelectCovariate(int column, bool include)
    {
        var changed = include ? covariates.TryAdd(column, "") : covariates.Remove(column);
        if (!changed) return;
        if (!covariates.ContainsKey(plotColumn)) plotColumn = covariates.Count == 0 ? -1 : covariates.Keys.First();
        NotifyChanged();
    }

    public void SetReference(int column, string? value)
    {
        if (!covariates.ContainsKey(column) || Reference(column) == (value ?? "")) return;
        covariates[column] = value ?? "";
        NotifyChanged();
    }

    public void RestoreReferences()
    {
        foreach (var column in covariates.Keys.ToArray()) covariates[column] = "";
        NotifyChanged();
    }

    public void SelectOutput(AncovaOutput flag, bool enabled) =>
        SetChoice(ref output, enabled ? output | flag : output & ~flag);

    private double? Parse(string text) => string.IsNullOrWhiteSpace(text) ? null :
        AncovaOptions.ParseNumber(text, culture.Name) ?? double.NaN;

    public override SpreadsheetAnalysisOptions Snapshot() => Capture(SpreadsheetHeaderMode.Required);
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header) =>
        Capture(header);
    internal AncovaOptions Capture(SpreadsheetHeaderMode header, string reportCulture = "en-US") => new(response, a, covariates.Keys, b, design, heterogeneous,
        header == SpreadsheetHeaderMode.Required, skip, covariates.Values.Select(Parse), rowLabel, ValidAlpha, ss, adjustment,
        output & ~(heterogeneous ? AncovaOutput.None : AncovaOutput.SlopeComparisons) &
        ~(heterogeneous && design == AncovaDesign.OneWay ? AncovaOutput.None : AncovaOutput.JohnsonNeyman),
        culture.Name, Array.IndexOf(covariates.Keys.ToArray(), plotColumn), reportCulture);

    private void ClearRoles()
    {
        response = a = b = rowLabel = plotColumn = -1;
        covariates.Clear();
    }

    internal override void InvalidateInput()
    {
        Columns = [];
        ColumnsChanged?.Invoke();
    }

    public override void Reset()
    {
        ClearRoles();
        sourceIdentity = null;
        InvalidateInput();
        design = AncovaDesign.OneWay;
        adjustment = AncovaAdjustment.Holm;
        ss = LinearModelSumOfSquares.TypeIII;
        heterogeneous = false;
        skip = true;
        output = AncovaOutput.None;
        RestoreInheritedAlpha();
        NotifyChanged();
    }
}
