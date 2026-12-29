using System.Globalization;
using BESHStatNG.Excel.Common;
using BESHStatNG.Core.parametric;

namespace BESHStat.OfficeAddin.Services;

internal static class MultivariateOptionNumber
{
    internal static string Invariant(string entry, CultureInfo culture) =>
        culture.TwoLetterISOLanguageName == "sk" && !entry.Contains('.') ? entry.Replace(',', '.') : entry;

    internal static string Display(double value, CultureInfo culture)
    {
        var text = value.ToString("R", CultureInfo.InvariantCulture);
        return culture.TwoLetterISOLanguageName == "sk" ? text.Replace('.', ',') : text;
    }
}

internal static class MultivariateInputColumnPositions
{
    internal static bool TryParseList(string text, out int[]? columns)
    {
        columns = null;
        if (string.IsNullOrWhiteSpace(text)) return true;

        var selected = new List<int>();
        var seen = new HashSet<int>();
        foreach (var item in text.Split(','))
        {
            if (!int.TryParse(item, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index) ||
                index < 1 || index > SpreadsheetRangeAddress.ExcelMaxColumns || !seen.Add(index)) return false;
            selected.Add(index - 1);
        }
        columns = selected.ToArray();
        return true;
    }
}

public sealed class PcaOptionDraft(PcaAnalysisOptions defaults) : AnalysisOptionDraft(0.05)
{
    private bool correlation = defaults.Correlation;
    private MultivariatePcaRetention retention = defaults.Retention;
    private string threshold = FormatThreshold(defaults);
    private string variables = "";
    private int label = defaults.LabelColumnIndex + 1;
    private int group = defaults.GroupColumnIndex + 1;

    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }
    internal override bool UsePortableErrors => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => defaults.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => defaults.Header;

    public bool Correlation { get => correlation; set => SetFlag(ref correlation, value); }
    public MultivariatePcaRetention Retention => retention;
    public string Threshold => threshold;
    public string Variables { get => variables; set => SetChoice(ref variables, value); }
    public int Label { get => label; set => SetChoice(ref label, value); }
    public int Group { get => group; set => SetChoice(ref group, value); }

    public void SetRetention(MultivariatePcaRetention value)
    {
        if (value == retention || value is not (MultivariatePcaRetention.Eigenvalue or MultivariatePcaRetention.Fixed or MultivariatePcaRetention.Variance)) return;
        retention = value;
        threshold = FormatThreshold(defaults, value);
        NotifyChanged();
    }

    private static string FormatThreshold(PcaAnalysisOptions value, MultivariatePcaRetention? mode = null) =>
        (mode ?? value.Retention) switch
        {
            MultivariatePcaRetention.Fixed => value.FixedCount.ToString(CultureInfo.InvariantCulture),
            MultivariatePcaRetention.Variance => value.VariancePercent.ToString("R", CultureInfo.InvariantCulture),
            _ => value.Eigenvalue.ToString("R", CultureInfo.InvariantCulture)
        };

    public void SetThreshold(string value, CultureInfo culture) =>
        SetChoice(ref threshold, MultivariateOptionNumber.Invariant(value, culture));

    public string LocalThreshold(CultureInfo culture) =>
        double.TryParse(threshold, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? MultivariateOptionNumber.Display(value, culture) : threshold;

    private bool TryThreshold(out double number)
    {
        if (!double.TryParse(threshold, NumberStyles.Float, CultureInfo.InvariantCulture, out number) || !double.IsFinite(number))
            return false;
        return retention switch
        {
            MultivariatePcaRetention.Fixed => number >= 1 && number <= 100,
            MultivariatePcaRetention.Variance => number >= 1 && number <= 99,
            _ => number >= 1 && number <= 100
        };
    }

    private bool TryVariables(out int[]? columns)
    {
        columns = null;
        if (string.IsNullOrWhiteSpace(variables)) return true;
        var parsed = new List<int>();
        foreach (var field in variables.Split(','))
        {
            if (!int.TryParse(field, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index) ||
                index < 1 || index > SpreadsheetRangeAddress.ExcelMaxColumns || parsed.Contains(index - 1)) return false;
            parsed.Add(index - 1);
        }
        columns = parsed.ToArray();
        return true;
    }

    public override bool IsValid => base.IsValid && TryThreshold(out _) && TryVariables(out _) &&
        label is >= 0 and <= SpreadsheetRangeAddress.ExcelMaxColumns && group is >= 0 and <= SpreadsheetRangeAddress.ExcelMaxColumns &&
        (label == 0 || label != group);

    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header)
    {
        if (!IsValid || !TryThreshold(out var number) || !TryVariables(out var columns))
            throw new InvalidOperationException("The PCA options are invalid.");
        return new PcaAnalysisOptions
        {
            Header = header,
            Correlation = correlation,
            Retention = retention,
            Eigenvalue = retention == MultivariatePcaRetention.Eigenvalue ? number : defaults.Eigenvalue,
            FixedCount = retention == MultivariatePcaRetention.Fixed ? (int)Math.Round(number, MidpointRounding.ToEven) : defaults.FixedCount,
            VariancePercent = retention == MultivariatePcaRetention.Variance ? number : defaults.VariancePercent,
            LabelColumnIndex = label - 1,
            GroupColumnIndex = group - 1,
            NumericColumnIndices = columns,
            IncludePlots = true
        };
    }

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns, defaults.Header);

    public override void Reset()
    {
        correlation = defaults.Correlation;
        retention = defaults.Retention;
        threshold = FormatThreshold(defaults);
        variables = "";
        label = defaults.LabelColumnIndex + 1;
        group = defaults.GroupColumnIndex + 1;
        NotifyChanged();
    }
}

public sealed class HotellingOptionDraft(HotellingAnalysisOptions defaults) : AnalysisOptionDraft(defaults.Alpha)
{
    private HotellingMeanTestMode mode = defaults.Mode;
    public HotellingMeanTestMode Mode { get => mode; set => SetChoice(ref mode, value); }
    internal override SpreadsheetHeaderMode InitialInputHeader => defaults.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => defaults.Header;
    internal override bool UsePortableErrors => true;
    public override bool IsValid => base.IsValid && Enum.IsDefined(mode);

    public void SetLocalAlpha(string value, CultureInfo culture) => SetAlpha(MultivariateOptionNumber.Invariant(value, culture));

    public string LocalAlpha(CultureInfo culture) =>
        AlphaError is null ? MultivariateOptionNumber.Display(ParsedAlpha, culture) : AlphaText;

    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation, SpreadsheetHeaderMode header) =>
        new HotellingAnalysisOptions(mode, ValidAlpha, header);

    public override SpreadsheetAnalysisOptions Snapshot() => SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns, defaults.Header);

    public override void Reset()
    {
        Mode = defaults.Mode;
        RestoreInheritedAlpha();
    }
}

public sealed class CorrespondenceOptionDraft(CorrespondenceAnalysisOptions defaults) : AnalysisOptionDraft(0.05)
{
    private bool rowLabels = defaults.RowLabels;
    public bool Multiple => defaults.Multiple;
    public bool RowLabels { get => rowLabels; set => SetFlag(ref rowLabels, value); }

    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }
    internal override bool UsePortableErrors => true;
    internal override bool PreviewValues => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => defaults.Header;
    internal override SpreadsheetHeaderMode ResetInputHeader => defaults.Header;

    internal override SpreadsheetAnalysisOptions SnapshotForInput(SpreadsheetGroupedOrientation orientation,
        SpreadsheetHeaderMode header) => new CorrespondenceAnalysisOptions
        {
            Header = header,
            Multiple = Multiple,
            RowLabels = !Multiple && RowLabels,
            IncludePlots = defaults.IncludePlots
        };

    public override SpreadsheetAnalysisOptions Snapshot() =>
        SnapshotForInput(SpreadsheetGroupedOrientation.GroupsInColumns, defaults.Header);

    public override void Reset() => RowLabels = defaults.RowLabels;
}
