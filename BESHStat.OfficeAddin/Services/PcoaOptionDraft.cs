using System.Globalization;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public enum PcoaRole { Id, Weight, Group }

public sealed class PcoaOptionDraft : AnalysisOptionDraft
{
    private PcoaAnalysisOptions options = new();
    private string dimensions = "";
    private string power = "2";
    private string warning = "0.01";
    private string features = "";
    private readonly Dictionary<PcoaRole, string> roleDrafts = new();
    internal Func<int?>? InputWidth { get; set; }

    public PcoaOptionDraft() : base(0.05) { }
    public PcoaInputMode Mode => options.Mode;
    public PcoaInputLayout Layout => options.Layout;
    public PcoaMetric Metric => options.Metric;
    public PcoaCorrection Correction => options.Correction;
    public bool CanScale => Mode == PcoaInputMode.Raw && Metric is not (PcoaMetric.Binary or PcoaMetric.BrayCurtis);
    public string Features => features;
    internal override bool UsePortableErrors => true;
    internal override bool PreviewValues => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => SpreadsheetHeaderMode.None;
    internal override SpreadsheetHeaderMode ResetInputHeader => SpreadsheetHeaderMode.None;
    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }

    public void Change(Action<PcoaAnalysisOptions> change)
    {
        change(options);
        NotifyChanged();
    }

    public void SetMode(PcoaInputMode value)
    {
        if (value == Mode) return;
        options.Mode = value;
        if (value == PcoaInputMode.Condensed) options.Layout = PcoaInputLayout.None;
        NotifyChanged();
    }

    public string DimensionText(CultureInfo culture) => Display(dimensions, culture);
    public string PowerText(CultureInfo culture) => Display(power, culture);
    public string WarningText(CultureInfo culture) => Display(warning, culture);
    public void SetDimensions(string value, CultureInfo culture) => SetChoice(ref dimensions, MultivariateOptionNumber.Invariant(value, culture));
    public void SetPower(string value, CultureInfo culture) => SetChoice(ref power, MultivariateOptionNumber.Invariant(value, culture));
    public void SetWarning(string value, CultureInfo culture) => SetChoice(ref warning, MultivariateOptionNumber.Invariant(value, culture));
    public void SetFeatures(string value) => SetChoice(ref features, value);
    public PcoaAnalysisOptions DisplayOptions => options;

    public string RoleText(PcoaRole role) => roleDrafts.TryGetValue(role, out var input) ? input
        : (RoleColumn(role) + 1).ToString(CultureInfo.InvariantCulture);

    public void SetRole(PcoaRole role, string input)
    {
        if (roleDrafts.TryGetValue(role, out var old) && old == input) return;
        roleDrafts[role] = input;
        if (TryRole(input, out int column))
        {
            switch (role)
            {
                case PcoaRole.Id: options.LabelColumn = column; break;
                case PcoaRole.Weight: options.WeightColumn = column; break;
                case PcoaRole.Group: options.GroupColumn = column; break;
            }
        }
        NotifyChanged();
    }

    private int RoleColumn(PcoaRole role) => role switch
    {
        PcoaRole.Id => options.LabelColumn,
        PcoaRole.Weight => options.WeightColumn,
        PcoaRole.Group => options.GroupColumn,
        _ => throw new ArgumentOutOfRangeException(nameof(role))
    };

    private static bool TryRole(string input, out int column)
    {
        column = -1;
        if (string.IsNullOrWhiteSpace(input)) return true;
        if (!int.TryParse(input, NumberStyles.Integer, CultureInfo.InvariantCulture, out int position) ||
            position < 0 || position > SpreadsheetRangeAddress.ExcelMaxColumns) return false;
        column = position - 1;
        return true;
    }

    public string? RoleError(PcoaRole role, int? columns = null)
    {
        if (Mode != PcoaInputMode.Raw) return null;
        int available = columns ?? InputWidth?.Invoke() ?? SpreadsheetRangeAddress.ExcelMaxColumns;
        if (!TryRole(RoleText(role), out int column) || column >= available) return "PcoaRoleWholeColumn";
        bool embedded = Layout is PcoaInputLayout.Rows or PcoaInputLayout.Both;
        int Effective(PcoaRole item) => item == PcoaRole.Id && embedded ? 0 : RoleColumn(item);
        if (role == PcoaRole.Id && embedded && column > 0) return "PcoaRoleEmbeddedId";
        column = Effective(role);
        if (column < 0) return null;
        if (Enum.GetValues<PcoaRole>().Any(other => other != role && Effective(other) == column))
            return "PcoaRoleConflict";
        if (MultivariateInputColumnPositions.TryParseList(features, out var selected) && selected?.Contains(column) == true)
            return "PcoaRoleConflict";
        return null;
    }

    public override bool IsValid => base.IsValid && TryRead(out _);

    private bool TryRead(out PcoaAnalysisOptions parsed)
    {
        var raw = Mode == PcoaInputMode.Raw;
        int[]? columns = null;
        parsed = new();
        if (raw && (!MultivariateInputColumnPositions.TryParseList(features, out columns) ||
            Enum.GetValues<PcoaRole>().Any(role => RoleError(role) is not null))) return false;
        double? selected = null;
        if (!string.IsNullOrWhiteSpace(dimensions))
        {
            if (string.Equals(dimensions.Trim(), "all", StringComparison.OrdinalIgnoreCase)) selected = 0;
            else if (Parse(dimensions, out var value) && value >= 0 && (value < 1 || Math.Truncate(value) == value)) selected = value;
            else return false;
        }
        var p = 2.0;
        if (raw && Metric == PcoaMetric.Minkowski && (!Parse(power, out p) || p < 1)) return false;
        double? threshold = null;
        if (!string.IsNullOrWhiteSpace(warning))
        {
            if (!Parse(warning, out var ratio) || ratio < 0 || ratio > 1) return false;
            threshold = ratio;
        }
        if (options.AxisX < 1 || options.AxisY < 1 || options.AxisX == options.AxisY) return false;
        parsed = new()
        {
            Mode = Mode, Layout = Layout, Correction = Correction, Dimensions = selected,
            Metric = raw ? Metric : PcoaMetric.Euclidean,
            MinkowskiPower = p, Standardize = CanScale && options.Standardize,
            OmitMissing = raw && options.OmitMissing, NegativeWarningThreshold = threshold,
            FeatureColumns = columns, LabelColumn = raw ? options.LabelColumn : -1,
            WeightColumn = raw ? options.WeightColumn : -1, GroupColumn = raw ? options.GroupColumn : -1,
            AxisX = options.AxisX, AxisY = options.AxisY, ShowMap = options.ShowMap,
            ShowLabels = options.ShowLabels, ShowScree = options.ShowScree, ShowCumulative = options.ShowCumulative,
            ShowNegativeAxes = options.ShowNegativeAxes, ShowPairs = options.ShowPairs,
            ShowShepard = options.ShowShepard, ShowVectors = options.ShowVectors, ShowMatrix = options.ShowMatrix,
            DescriptorHeaders = options.DescriptorHeaders
        };
        return true;
    }

    public override SpreadsheetAnalysisOptions Snapshot() => TryRead(out var answer)
        ? answer : throw new InvalidOperationException("The PCoA options are invalid.");

    public override void Reset()
    {
        options = new();
        roleDrafts.Clear();
        dimensions = "";
        power = "2";
        warning = "0.01";
        features = "";
        NotifyChanged();
    }

    private static bool Parse(string value, out double result) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out result) && double.IsFinite(result);

    private static string Display(string entry, CultureInfo culture) =>
        Parse(entry, out var number) ? MultivariateOptionNumber.Display(number, culture) : entry;
}
