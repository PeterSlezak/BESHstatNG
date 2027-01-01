using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class GraphicsDraft : AnalysisOptionDraft
{
    internal string Method { get; }
    internal GraphicsProfile Profile { get; }
    private readonly Dictionary<string, string> values;
    private bool headings = true;

    internal GraphicsDraft(string method) : base(.05)
    {
        Method = method;
        Profile = GraphicsWorkflow.Profile(method);
        values = GraphicsWorkflow.Defaults(method).Values;
    }

    protected override bool AlphaRequired => false;
    internal override bool UsePortableErrors => true;
    internal override bool RequiresObservationBinding => true;
    public bool Headings { get => headings; set => SetFlag(ref headings, value); }
    internal event Action? ViewChanged;
    internal string Get(string key) => values[key];

    internal void Edit(GraphicsSetting setting, string value)
    {
        if (value.Length > 256 || values[setting.Key] == value) return;
        values[setting.Key] = value;
        if (setting.ViewOnly) ViewChanged?.Invoke();
        else NotifyChanged();
    }

    internal bool Valid(GraphicsSetting setting) => setting.Accepts(values[setting.Key]);
    internal bool ViewValid => Profile.Settings.All(setting => !setting.ViewOnly || Valid(setting));

    internal void ResetView()
    {
        foreach (var setting in Profile.Settings.Where(setting => setting.ViewOnly))
            values[setting.Key] = setting.Default;
        ViewChanged?.Invoke();
    }

    public override bool IsValid => base.IsValid && Profile.Settings.All(setting => setting.ViewOnly || Valid(setting));

    internal GraphicsOptions Capture(string culture) => new(Headings, culture,
        Profile.Settings.ToDictionary(setting => setting.Key, setting => Valid(setting) ? values[setting.Key] : setting.Default));

    public override SpreadsheetAnalysisOptions Snapshot() => Capture("en");

    public override void Reset()
    {
        headings = true;
        foreach (var setting in Profile.Settings) values[setting.Key] = setting.Default;
        NotifyChanged();
    }
}
