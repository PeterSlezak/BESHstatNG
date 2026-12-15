using System.Globalization;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public abstract class CategoricalOptionDraft : AnalysisOptionDraft
{
    protected CategoricalOptionDraft(double alpha) : base(Math.Clamp(alpha, .001, .999)) { }

    public override bool IsValid => base.IsValid && ParsedAlpha is >= .001 and <= .999;
    internal override bool RequiresObservationBinding => true;
    internal override bool PreviewValues => true;
    internal override bool UsePortableErrors => true;
    internal override SpreadsheetHeaderMode InitialInputHeader => SpreadsheetHeaderMode.None;
    internal override SpreadsheetHeaderMode ResetInputHeader => SpreadsheetHeaderMode.None;
    internal override void FollowGlobalAlpha(double value) => base.FollowGlobalAlpha(Math.Clamp(value, .001, .999));
    internal abstract bool EnteredInput { get; }
    internal virtual bool AllowsHeaders => !EnteredInput;
    internal abstract CategoricalAdmission Admit(SpreadsheetRangeData? source, SpreadsheetHeaderMode header, CancellationToken token);

    public string LocalAlpha(CultureInfo culture) =>
        double.TryParse(AlphaText, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            ? value.ToString("R", culture)
            : AlphaText;

    public void SetLocalAlpha(string? text, CultureInfo culture) =>
        SetAlpha(double.TryParse(text, NumberStyles.Float, culture, out var value)
            ? value.ToString("R", CultureInfo.InvariantCulture)
            : "");

    protected static double EnteredCount(string text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var count)
        && count is >= 0 and <= 10000000 ? count : double.NaN;
}

public sealed class TwoByTwoOptionDraft(TwoByTwoAnalysisOptions options) : CategoricalOptionDraft(options.Alpha)
{
    private bool worksheetCounts, rowLabels;
    private string a = "10", b = "10", c = "10", d = "10";
    private bool fisher = options.Fisher, chiSquare = options.ChiSquare, association = options.Association;
    private bool liddell = options.Liddell, oddsRatio = options.OddsRatio, riskRatio = options.RiskRatio;

    public bool WorksheetCounts { get => worksheetCounts; set => SetFlag(ref worksheetCounts, value); }
    public bool RowLabels { get => rowLabels; set => SetFlag(ref rowLabels, value); }
    public string A { get => a; set => SetChoice(ref a, value); }
    public string B { get => b; set => SetChoice(ref b, value); }
    public string C { get => c; set => SetChoice(ref c, value); }
    public string D { get => d; set => SetChoice(ref d, value); }
    public bool Fisher { get => fisher; set => SetFlag(ref fisher, value); }
    public bool ChiSquare { get => chiSquare; set => SetFlag(ref chiSquare, value); }
    public bool Association { get => association; set => SetFlag(ref association, value); }
    public bool Liddell { get => liddell; set => SetFlag(ref liddell, value); }
    public bool OddsRatio { get => oddsRatio; set => SetFlag(ref oddsRatio, value); }
    public bool RiskRatio { get => riskRatio; set => SetFlag(ref riskRatio, value); }
    internal override bool EnteredInput => !WorksheetCounts;

    internal override CategoricalAdmission Admit(SpreadsheetRangeData? source, SpreadsheetHeaderMode header, CancellationToken token) =>
        WorksheetCounts
            ? CategoricalCompilation.CompileCounts(source, header, RowLabels, twoByTwo: true, cancellation: token)
            : CategoricalCompilation.CompileEnteredTable(EnteredCount(A), EnteredCount(B), EnteredCount(C), EnteredCount(D));

    public override SpreadsheetAnalysisOptions Snapshot() =>
        new TwoByTwoAnalysisOptions(ValidAlpha, Fisher, ChiSquare, Association, Liddell, OddsRatio, RiskRatio);

    public override void Reset()
    {
        RestoreInheritedAlpha();
        WorksheetCounts = RowLabels = false;
        A = B = C = D = "10";
        Fisher = ChiSquare = Association = Liddell = OddsRatio = RiskRatio = true;
    }
}

public sealed class ProportionsOptionDraft(ProportionsAnalysisOptions options) : CategoricalOptionDraft(options.Alpha)
{
    private const string DefaultMargin = "0.1";
    private ProportionsMode mode = ProportionsMode.SingleSample;
    private IndependentProportionsHypothesis hypothesis = IndependentProportionsHypothesis.Superiority;
    private string total = "10", responders = "10", third = "10", fourth = "10";
    private string margin = DefaultMargin;

    public ProportionsMode Mode { get => mode; set => SetChoice(ref mode, value); }
    public IndependentProportionsHypothesis Hypothesis { get => hypothesis; set => SetChoice(ref hypothesis, value); }
    public string MarginText { get => margin; set => SetChoice(ref margin, value); }
    public bool Directional => Mode == ProportionsMode.Independent && Hypothesis != IndependentProportionsHypothesis.Superiority;
    private double Margin => double.TryParse(MarginText, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
        ? value : double.NaN;
    public bool MarginValid => Margin is >= .0001 and <= .9999;
    public override bool IsValid => base.IsValid && (!Directional || ParsedAlpha < .5);
    public string Total { get => total; set => SetChoice(ref total, value); }
    public string Responders { get => responders; set => SetChoice(ref responders, value); }
    public string Third { get => third; set => SetChoice(ref third, value); }
    public string Fourth { get => fourth; set => SetChoice(ref fourth, value); }
    internal override bool EnteredInput => true;

    public string LocalMargin(CultureInfo culture) => double.IsNaN(Margin) ? MarginText : Margin.ToString("R", culture);

    public void SetLocalMargin(string? text, CultureInfo culture) =>
        MarginText = double.TryParse(text, NumberStyles.Float, culture, out var value)
            ? value.ToString("R", CultureInfo.InvariantCulture) : text ?? string.Empty;

    internal override CategoricalAdmission Admit(SpreadsheetRangeData? source, SpreadsheetHeaderMode header, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (Directional && !MarginValid)
            return CategoricalAdmission.Fail("proportions.margin", "Enter a margin from 0.0001 to 0.9999.", "options.margin");
        var parsed = CategoricalReportPreparation.PrepareProportions(Mode,
            Mode == ProportionsMode.Independent ? Hypothesis : IndependentProportionsHypothesis.Superiority,
            EnteredCount(Total), EnteredCount(Responders), Mode == ProportionsMode.Independent ? EnteredCount(Third) : 0,
            Mode == ProportionsMode.Independent ? EnteredCount(Fourth) : Mode == ProportionsMode.Paired ? EnteredCount(Third) : 0,
            Mode == ProportionsMode.Paired ? EnteredCount(Fourth) : 0, ValidAlpha, Directional ? Margin : 0);
        return CategoricalAdmission.From(parsed);
    }

    public override SpreadsheetAnalysisOptions Snapshot() => new ProportionsAnalysisOptions(ValidAlpha);

    public override void Reset()
    {
        RestoreInheritedAlpha();
        Mode = ProportionsMode.SingleSample;
        Hypothesis = IndependentProportionsHypothesis.Superiority;
        MarginText = DefaultMargin;
        Total = Responders = Third = Fourth = "10";
    }
}

public sealed class RxCOptionDraft(RxCAnalysisOptions options) : CategoricalOptionDraft(options.Alpha)
{
    private bool categoryPairs, rowLabels, skipIncomplete, ignoreTextCase;
    private string firstColumn = "1", secondColumn = "2";
    private bool nominal = options.Nominal, exact = options.Exact, ordinal = options.Ordinal, trend = options.Trend;

    public bool CategoryPairs { get => categoryPairs; set => SetFlag(ref categoryPairs, value); }
    public bool RowLabels { get => rowLabels; set => SetFlag(ref rowLabels, value); }
    public bool SkipIncomplete { get => skipIncomplete; set => SetFlag(ref skipIncomplete, value); }
    public bool IgnoreTextCase { get => ignoreTextCase; set => SetFlag(ref ignoreTextCase, value); }
    public string FirstColumn { get => firstColumn; set => SetChoice(ref firstColumn, value); }
    public string SecondColumn { get => secondColumn; set => SetChoice(ref secondColumn, value); }
    public bool Nominal { get => nominal; set => SetFlag(ref nominal, value); }
    public bool Exact { get => exact; set => SetFlag(ref exact, value); }
    public bool Ordinal { get => ordinal; set => SetFlag(ref ordinal, value); }
    public bool Trend { get => trend; set => SetFlag(ref trend, value); }
    internal override bool EnteredInput => false;

    internal override CategoricalAdmission Admit(SpreadsheetRangeData? source, SpreadsheetHeaderMode header, CancellationToken token) =>
        CategoryPairs
            ? CategoricalCompilation.CompilePairs(source, header, FirstColumn, SecondColumn, SkipIncomplete, IgnoreTextCase, token)
            : CategoricalCompilation.CompileCounts(source, header, RowLabels, twoByTwo: false, cancellation: token);

    public override SpreadsheetAnalysisOptions Snapshot() => new RxCAnalysisOptions(ValidAlpha, Nominal, Exact, Ordinal, Trend);

    public override void Reset()
    {
        RestoreInheritedAlpha();
        CategoryPairs = RowLabels = SkipIncomplete = IgnoreTextCase = false;
        FirstColumn = "1"; SecondColumn = "2";
        Nominal = Exact = Ordinal = Trend = true;
    }
}

public sealed class MantelHaenszelOptionDraft(MantelHaenszelAnalysisOptions options) : CategoricalOptionDraft(options.Alpha)
{
    internal override bool EnteredInput => false;

    internal override CategoricalAdmission Admit(SpreadsheetRangeData? source, SpreadsheetHeaderMode header, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (header is not (SpreadsheetHeaderMode.None or SpreadsheetHeaderMode.Required))
            return CategoricalAdmission.Fail("contingency.headers", "Explicitly choose whether a header row is included.", "source.headers");
        return CategoricalAdmission.From(MantelHaenszelInput.Prepare(source, header == SpreadsheetHeaderMode.Required));
    }

    public override SpreadsheetAnalysisOptions Snapshot() => new MantelHaenszelAnalysisOptions(ValidAlpha);
    public override void Reset() => RestoreInheritedAlpha();
}
