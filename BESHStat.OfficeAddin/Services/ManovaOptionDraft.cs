using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class ManovaOptionDraft : AnalysisOptionDraft
{
    private readonly List<int> responses = [];
    private ManovaDesign design;
    private ManovaSumsOfSquares ss;
    private ManovaCriterion primary;
    private ManovaAdjustment adjustment;
    private ManovaOutput output;
    private int a = -1, b = -1, label = -1;
    private bool repeated, skip = true;
    private string contrasts = "", plotEffect = "A";
    private int plotX, plotY = 1, diagnosticX, diagnosticY = 1;
    private string? sourceIdentity;

    public ManovaOptionDraft(ManovaOptions options) : base(options.Alpha)
    {
        design = options.Design;
        ss = options.SS;
        primary = options.Primary;
        adjustment = options.Adjustment;
        output = options.Output;
        a = options.FactorA;
        b = options.FactorB;
        label = options.RowLabel;
        repeated = options.Repeated;
        skip = options.SkipIncomplete;
        contrasts = options.ContrastText;
        plotEffect = options.PlotEffect;
        plotX = options.PlotX;
        plotY = options.PlotY;
        diagnosticX = options.DiagnosticX;
        diagnosticY = options.DiagnosticY;
        responses.AddRange(options.Responses);
    }

    public event Action? ColumnsChanged;
    public IReadOnlyList<SpecificationColumn> Columns { get; private set; } = [];
    public IReadOnlyList<int> Responses => responses.AsReadOnly();
    public ManovaDesign Design
    {
        get => design;
        set
        {
            if (design == value) return;
            if (design == ManovaDesign.OneWay || value == ManovaDesign.OneWay) contrasts = "";
            design = value;
            NormalizeModelOptions();
            NotifyChanged();
        }
    }
    public ManovaSumsOfSquares SumOfSquares { get => ss; set => SetChoice(ref ss, value); }
    public ManovaCriterion Primary { get => primary; set => SetChoice(ref primary, value); }
    public ManovaAdjustment Adjustment { get => adjustment; set => SetChoice(ref adjustment, value); }
    public int FactorA { get => a; set => SetChoice(ref a, value); }
    public int FactorB { get => b; set => SetChoice(ref b, value); }
    public int RowLabel { get => label; set => SetChoice(ref label, value); }
    public bool Repeated
    {
        get => repeated;
        set
        {
            if (repeated == value) return;
            repeated = value;
            contrasts = "";
            NormalizeModelOptions();
            NotifyChanged();
        }
    }

    private void NormalizeModelOptions()
    {
        output = ManovaOptions.EffectiveOutput(output, design, repeated);
        plotEffect = ManovaOptions.EffectiveEffect(plotEffect, design, repeated);
        var width = responses.Count - (repeated ? 1 : 0);
        if (plotX >= width || plotY >= width || plotX == plotY) (plotX, plotY) = (0, 1);
    }
    public bool SkipIncomplete { get => skip; set => SetFlag(ref skip, value); }
    public string Contrasts { get => contrasts; set => SetChoice(ref contrasts, value ?? ""); }
    public string PlotEffect { get => ManovaOptions.EffectiveEffect(plotEffect, design, repeated); set => SetChoice(ref plotEffect, value); }
    public int PlotX { get => plotX; set => SetChoice(ref plotX, value); }
    public int PlotY { get => plotY; set => SetChoice(ref plotY, value); }
    public int DiagnosticX { get => diagnosticX; set => SetChoice(ref diagnosticX, value); }
    public int DiagnosticY { get => diagnosticY; set => SetChoice(ref diagnosticY, value); }
    public bool OutputEnabled(ManovaOutput flag) => (ManovaOptions.EffectiveOutput(output, design, repeated) & flag) != 0;
    internal override bool RequiresObservationBinding => true;
    internal override bool UsePortableErrors => true;
    internal override bool PreviewValues => true;
    internal bool RolesChosen => a >= 0 && (design == ManovaDesign.OneWay || b >= 0) && responses.Count >= 2;

    internal string Binding(SpreadsheetHeaderMode mode) =>
        $"{mode}|{design}|{a}|{(design == ManovaDesign.OneWay ? -1 : b)}|{label}|{skip}|{repeated}|{string.Join(",", responses)}";

    internal void Discover(SpreadsheetRangeData source, SpreadsheetHeaderMode headers, CultureInfo culture)
    {
        var physical = source.LinearModelPhysicalColumns;
        var left = Math.Max(1, source.StartColumn);
        var columns = Enumerable.Range(0, source.ColumnCount).Select(i =>
        {
            var position = physical?.Length == source.ColumnCount ? physical[i] : left + i;
            var column = SpreadsheetRangeAddress.ColumnLetters(position);
            var header = headers == SpreadsheetHeaderMode.Required && source.Rows.Count > 0 ? source.Rows[0][i] : null;
            var name = header?.Kind == SpreadsheetCellKind.Text ? header.TextValue
                : header?.Kind == SpreadsheetCellKind.Number ? header.NumberValue.ToString("R", culture) : "";
            return new SpecificationColumn(i, string.IsNullOrWhiteSpace(name) ? column : $"{column} — {name}", position);
        }).ToArray();
        var identity = (source.WorkbookId, source.WorksheetId, source.QualifiedAddress, headers,
            string.Join("|", columns.Select(c => $"{c.WorksheetColumn}:{c.Name.Length}:{c.Name}"))).ToString();
        if (sourceIdentity is not null && identity != sourceIdentity) ClearRoles();
        sourceIdentity = identity;
        Columns = columns;
        ColumnsChanged?.Invoke();
    }

    public void SelectResponse(int column, bool include)
    {
        if (include && !responses.Contains(column)) responses.Add(column);
        else if (!include && responses.Remove(column)) { }
        else return;
        NotifyChanged();
    }

    public void MoveResponse(int column, int direction)
    {
        var index = responses.IndexOf(column);
        var target = index + direction;
        if (index < 0 || target < 0 || target >= responses.Count) return;
        (responses[index], responses[target]) = (responses[target], responses[index]);
        NotifyChanged();
    }

    public void SelectOutput(ManovaOutput flag, bool enabled) =>
        SetChoice(ref output, enabled ? output | flag : output & ~flag);

    public override SpreadsheetAnalysisOptions Snapshot() => Capture(SpreadsheetHeaderMode.Required);
    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header) =>
        Capture(header);
    internal ManovaOptions Capture(SpreadsheetHeaderMode header, string culture = "en-US") =>
        new(a, responses, b, design, repeated, header == SpreadsheetHeaderMode.Required, skip, label, ss, ValidAlpha,
            primary, adjustment, output, repeated ? "" : contrasts, culture, PlotEffect, plotX, plotY, diagnosticX, diagnosticY);

    private void ClearRoles()
    {
        a = b = label = -1;
        responses.Clear();
        contrasts = "";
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
        design = ManovaDesign.OneWay;
        ss = ManovaSumsOfSquares.TypeIII;
        primary = ManovaCriterion.Pillai;
        adjustment = ManovaAdjustment.Holm;
        output = ManovaOutput.DefaultPairs | ManovaOutput.ResponseTests;
        plotEffect = "A";
        plotX = 0;
        plotY = 1;
        diagnosticX = 0;
        diagnosticY = 1;
        repeated = false;
        skip = true;
        RestoreInheritedAlpha();
        InvalidateInput();
        NotifyChanged();
    }
}
