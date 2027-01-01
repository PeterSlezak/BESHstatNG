using System.Globalization;
using BESHStatNG.Core;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class PolarDraft : AnalysisOptionDraft
{
    private bool headings = true, connect = true, showLegend = true;
    private PolarAngleUnit unit = PolarAngleUnit.Degrees;
    private PolarRotation rotation = PolarRotation.Clockwise;
    private PolarZeroAngle zero = PolarZeroAngle.East;
    private string radial = "", angular = "", title = "";

    public PolarDraft() : base(.05) { }
    protected override bool AlphaRequired => false;
    internal override bool UsePortableErrors => true;
    internal override bool RequiresObservationBinding => true;
    public bool Headings { get => headings; set => SetFlag(ref headings, value); }
    public bool ConnectPoints { get => connect; set => SetFlag(ref connect, value); }
    public PolarAngleUnit Unit { get => unit; set => SetChoice(ref unit, value); }
    public PolarRotation Rotation { get => rotation; set => SetChoice(ref rotation, value); }
    public PolarZeroAngle Zero { get => zero; set => SetChoice(ref zero, value); }
    public string Radial { get => radial; set => SetChoice(ref radial, value); }
    public string Angular { get => angular; set => SetChoice(ref angular, value); }
    public string Title { get => title; set { if (title != value) { title = value; AppearanceChanged?.Invoke(); } } }
    public bool ShowLegend { get => showLegend; set { if (showLegend != value) { showLegend = value; AppearanceChanged?.Invoke(); } } }
    public event Action? AppearanceChanged;

    private double Turn => Unit switch { PolarAngleUnit.Radians => 2 * Math.PI, PolarAngleUnit.Percentage => 100, _ => 360 };

    internal bool RadialValid => ValidTick(Radial, double.MaxValue);
    internal bool AngularValid => ValidTick(Angular, Turn);
    public override bool IsValid => base.IsValid && RadialValid && AngularValid;

    private static double ParseTick(string text) => double.TryParse(text.Replace(',', '.'), NumberStyles.Float,
        CultureInfo.InvariantCulture, out var value) ? value : double.NaN;

    private static bool ValidTick(string text, double maximum) =>
        string.IsNullOrWhiteSpace(text) || ParseTick(text) is > 0 and var value && value <= maximum;

    internal PolarWorksheetOptions Capture(string culture) => new()
    {
        Headings = Headings, ConnectPoints = ConnectPoints, AngleUnit = Unit, Rotation = Rotation, ZeroAngle = Zero,
        RadialTickInterval = string.IsNullOrWhiteSpace(Radial) ? null : ParseTick(Radial),
        AngularTickInterval = string.IsNullOrWhiteSpace(Angular) ? null : ParseTick(Angular), Culture = culture
    };

    public override SpreadsheetAnalysisOptions Snapshot() => Capture("en");

    public override void Reset()
    {
        headings = connect = showLegend = true;
        unit = PolarAngleUnit.Degrees;
        rotation = PolarRotation.Clockwise;
        zero = PolarZeroAngle.East;
        radial = angular = title = "";
        NotifyChanged();
    }
}
