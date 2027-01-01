using System.Globalization;
using BESHStatNG.Core.Nca;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.Nca;

namespace BESHStat.OfficeAddin.Services;

internal static class NcaPaneMethod
{
    internal const string Id = AnalysisIds.PkNca;

    internal static IAnalysisDescriptor Descriptor { get; } = CreateDescriptor();

    private static IAnalysisDescriptor CreateDescriptor()
    {
        var metadata = GeneratedMethodMetadata.GetByAnalysisId(Id);
        return new AnalysisDescriptor(Id, metadata.DisplayName, metadata.Category, metadata.Description,
            metadata.HelpUrl, 1, "pk-nca.worksheet.v1", "pk-nca.options.v1", [typeof(SpreadsheetRangeData)],
            typeof(NcaOfficeOptions), DefaultOptions, AnalysisOutputKinds.Tables,
            AnalysisAvailability.ImplementedInOffice, AnalysisExecutionCost.Moderate, [], null);
    }

    internal static bool Registered(IAnalysisDescriptor descriptor) =>
        descriptor.Id == Id && ReferenceEquals(descriptor, Descriptor);

    private static SpreadsheetAnalysisOptions DefaultOptions()
    {
        using var draft = new NcaDraft();
        return draft.Snapshot();
    }
}

internal sealed class NcaOfficeOptions(NcaWorksheetOptions analysis, int[] columns, bool headings) : SpreadsheetAnalysisOptions
{
    internal NcaWorksheetOptions Analysis { get; } = analysis;
    internal int[] Columns { get; } = columns;
    internal bool Headings { get; } = headings;
}

public enum NcaColumn
{
    Time, Concentration, Subject, Period, Treatment, Analyte, Sequence, DoseEvent, Dose, DoseTime,
    InfusionDuration, InfusionRate, Terminal
}

public enum NcaNumber
{
    Dose, DoseTime, InfusionDuration, InfusionRate, SuppliedC0, Lloq, Cutoff, PartialStart, PartialEnd
}

public sealed class NcaDraft : AnalysisOptionDraft
{
    private readonly string[] columns = new string[Enum.GetValues<NcaColumn>().Length];
    private readonly string[] numbers = new string[Enum.GetValues<NcaNumber>().Length];
    private bool headings, keyed, manualTerminal;
    private NcaRoute route;
    private NcaIntegration integration;
    private NcaOrigin origin;
    private string timeUnit = "h", concentrationUnit = "mg/L", doseUnit = "mg";

    public NcaDraft() : base(.05) => Reset();
    protected override bool AlphaRequired => false;
    internal override void FollowGlobalAlpha(double value) { }
    public bool Headings { get => headings; set => SetChoice(ref headings, value); }
    public bool Keyed { get => keyed; set => SetChoice(ref keyed, value); }
    public bool ManualTerminal { get => manualTerminal; set => SetChoice(ref manualTerminal, value); }
    public NcaRoute Route { get => route; set => SetChoice(ref route, value); }
    public NcaIntegration Integration { get => integration; set => SetChoice(ref integration, value); }
    public NcaOrigin Origin { get => origin; set => SetChoice(ref origin, value); }
    public string TimeUnit { get => timeUnit; set => SetChoice(ref timeUnit, value); }
    public string ConcentrationUnit { get => concentrationUnit; set => SetChoice(ref concentrationUnit, value); }
    public string DoseUnit { get => doseUnit; set => SetChoice(ref doseUnit, value); }

    public string Column(NcaColumn field) => columns[(int)field];
    public string Number(NcaNumber field) => numbers[(int)field];
    public void SetColumn(NcaColumn field, string value) =>
        SetChoice(ref columns[(int)field], value.Trim());
    public void SetNumber(NcaNumber field, string value) =>
        SetChoice(ref numbers[(int)field], value.Trim());

    private int Position(NcaColumn field) => int.TryParse(Column(field), NumberStyles.None,
        CultureInfo.InvariantCulture, out var index) && index is >= 1 and <= 16384 ? index : 0;

    private double? Quantity(NcaNumber field)
    {
        var typed = Number(field);
        if (typed.Length == 0) return null;
        return double.TryParse(typed.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) &&
            double.IsFinite(value) ? value : null;
    }

    public bool InvalidNumber(NcaNumber field) => Number(field).Length > 0 && Quantity(field) is null;
    public bool InvalidColumn(NcaColumn field) => Column(field).Length > 0 && Position(field) == 0;

    public bool UsesColumn(NcaColumn field) => field switch
    {
        NcaColumn.Subject or NcaColumn.Period or NcaColumn.Treatment or NcaColumn.Analyte or NcaColumn.Sequence or
            NcaColumn.DoseEvent => Keyed,
        NcaColumn.InfusionDuration or NcaColumn.InfusionRate => Route == NcaRoute.Infusion,
        NcaColumn.Terminal => ManualTerminal,
        _ => true
    };

    public bool UsesNumber(NcaNumber field) => field switch
    {
        NcaNumber.InfusionDuration or NcaNumber.InfusionRate => Route == NcaRoute.Infusion,
        NcaNumber.SuppliedC0 => Route == NcaRoute.Bolus && Origin == NcaOrigin.Supplied,
        _ => true
    };

    public override bool IsValid => base.IsValid && Enum.IsDefined(Route) && Enum.IsDefined(Integration) &&
        Enum.IsDefined(Origin) && Enum.GetValues<NcaColumn>().Where(UsesColumn).All(role => !InvalidColumn(role)) &&
        Enum.GetValues<NcaNumber>().Where(UsesNumber).All(quantity => !InvalidNumber(quantity));

    public override SpreadsheetAnalysisOptions Snapshot() => Capture();

    internal NcaOfficeOptions Capture() => new(new()
    {
        Route = Route, Integration = Integration, Origin = Route == NcaRoute.Bolus ? Origin : NcaOrigin.Default,
        TimeUnit = TimeUnit, ConcentrationUnit = ConcentrationUnit, DoseUnit = DoseUnit,
        Keyed = Keyed, ManualTerminal = ManualTerminal,
        Dose = Quantity(NcaNumber.Dose), DoseTime = Quantity(NcaNumber.DoseTime),
        InfusionDuration = UsesNumber(NcaNumber.InfusionDuration) ? Quantity(NcaNumber.InfusionDuration) : null,
        InfusionRate = UsesNumber(NcaNumber.InfusionRate) ? Quantity(NcaNumber.InfusionRate) : null,
        SuppliedC0 = UsesNumber(NcaNumber.SuppliedC0) ? Quantity(NcaNumber.SuppliedC0) : null,
        Lloq = Quantity(NcaNumber.Lloq), Cutoff = Quantity(NcaNumber.Cutoff),
        PartialStart = Quantity(NcaNumber.PartialStart), PartialEnd = Quantity(NcaNumber.PartialEnd)
    }, Enum.GetValues<NcaColumn>().Select(field => UsesColumn(field) ? Position(field) : 0).ToArray(), Headings);

    public override void Reset()
    {
        Array.Fill(columns, "");
        Array.Fill(numbers, "");
        columns[(int)NcaColumn.Time] = "1";
        columns[(int)NcaColumn.Concentration] = "2";
        headings = false;
        keyed = manualTerminal = false;
        route = NcaRoute.EV;
        integration = NcaIntegration.LinearUpLogDown;
        origin = NcaOrigin.Default;
        timeUnit = "h"; concentrationUnit = "mg/L"; doseUnit = "mg";
        NotifyChanged();
    }
}
