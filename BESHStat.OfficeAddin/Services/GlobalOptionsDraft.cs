using System.Globalization;
using BESHStatNG.Core.AppInfrastructure;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Host UI text parsing only. Common/Core remain the sole normalization policy.</summary>
public sealed class GlobalOptionsDraft
{
    public string Alpha { get; set; } = "";
    public string Seed { get; set; } = "";
    public string Digits { get; set; } = "";
    public bool Trace { get; set; }
    public string Mode { get; set; } = "0";
    public bool UpperBound { get; set; }
    public string InputCells { get; set; } = "";
    public string OutputCells { get; set; } = "";
    public bool ForceEnglish { get; set; } = true;
    public UnexpectedNumericCellPolicy UnexpectedCells { get; set; } = UnexpectedNumericCellPolicy.Ignore;
    public Dictionary<string, string> Errors { get; } = [];
    public void Revert(PreferenceSnapshot snapshot, bool forceEnglish = true,
        UnexpectedNumericCellPolicy unexpectedCells = UnexpectedNumericCellPolicy.Ignore)
    {
        Alpha = snapshot.DefaultAlpha.ToString("G", CultureInfo.InvariantCulture);
        Seed = snapshot.DefaultRandomSeed == int.MinValue ? "" : snapshot.DefaultRandomSeed.ToString(CultureInfo.InvariantCulture);
        Digits = snapshot.DecimalPlaces.ToString(CultureInfo.InvariantCulture);
        Trace = snapshot.TraceEnabled; Mode = ((int)snapshot.SmallValueDisplay).ToString(CultureInfo.InvariantCulture);
        UpperBound = snapshot.UseUpperBound; ForceEnglish = forceEnglish; UnexpectedCells = unexpectedCells; Errors.Clear();
        InputCells = snapshot.WorksheetInputCells?.ToString(CultureInfo.InvariantCulture) ?? "";
        OutputCells = snapshot.WorksheetOutputCells?.ToString(CultureInfo.InvariantCulture) ?? "";
    }
    public PreferenceSnapshot? Validate()
    {
        Errors.Clear();
        // All locales accept only invariant decimal point. No grouping, comma or mixed separators.
        if (!double.TryParse(Alpha, NumberStyles.Float, CultureInfo.InvariantCulture, out var alpha) || !double.IsFinite(alpha) || alpha <= 0 || alpha >= 1)
            Errors["alpha"] = "AlphaInvalid";
        var seed = int.MinValue;
        if (!string.IsNullOrWhiteSpace(Seed) && !int.TryParse(Seed, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out seed)) Errors["seed"] = "SeedInvalid";
        if (!int.TryParse(Digits, NumberStyles.None, CultureInfo.InvariantCulture, out var digits) || digits < PValuePresentationSettings.MinimumDecimalPlaces || digits > PValuePresentationSettings.MaximumDecimalPlaces)
            Errors["digits"] = "DigitsInvalid";
        if (!int.TryParse(Mode, NumberStyles.None, CultureInfo.InvariantCulture, out var mode) || !Enum.IsDefined(typeof(PValueSmallValueDisplay), mode)) Errors["mode"] = "ModeInvalid";
        if (!Enum.IsDefined(UnexpectedCells)) Errors["unexpected-cells"] = "UnexpectedCellsInvalid";
        var input = ValidateLimit(InputCells, "input-cells");
        var output = ValidateLimit(OutputCells, "output-cells");
        return Errors.Count > 0 ? null : PreferenceSnapshot.Normalize(new PreferenceData {
            DefaultAlpha = alpha, DefaultRandomSeed = seed, TraceEnabled = Trace,
            WorksheetInputCells = input, WorksheetOutputCells = output,
            PValues = new() { DecimalPlaces = digits, SmallValueDisplay = (PValueSmallValueDisplay)mode, UseUpperBound = UpperBound }
        }).Snapshot;
    }

    private string? ValidateLimit(string text, string field)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        long count = 0;
        if (PreferenceSnapshot.TryParseCellLimit(text, ref count)) return count.ToString(CultureInfo.InvariantCulture);
        Errors[field] = "CellLimitInvalid";
        return null;
    }
}
