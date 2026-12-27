using BESHStatNG.Core;
using BESHStatNG.Excel.Common;
using BESHStatNG.Excel.Common.ChartPreparation;

namespace BESHStat.OfficeAddin.Services;

/// <summary>Localizes presentation using prepared identifiers while keeping worksheet labels literal.</summary>
internal static class DistributionCurveText
{
    internal static ChartDescription? Localize(ChartDescription chart, OfficeStrings strings)
    {
        if (strings.Culture.TwoLetterISOLanguageName != "sk" || chart.Availability != ChartAvailability.Available)
            return null;
        return chart.ReferenceKey switch
        {
            "cdf-curve" => Cdf(chart, strings.Culture),
            "roc-curve" => Roc(chart, strings),
            "normal-qq" => Normal(chart, false),
            "detrended-normal-qq" => Normal(chart, true),
            "kolmogorov-smirnov" => Ks(chart),
            _ => null
        };
    }

    private static ChartDescription? Cdf(ChartDescription chart, System.Globalization.CultureInfo culture)
    {
        var label = chart.ArtifactId == "cdf-overlay" ? null : chart.Series.FirstOrDefault()?.GroupLabel;
        var suffix = label is null ? "" : " – " + label;
        var title = chart.Title.EndsWith(suffix, StringComparison.Ordinal) ? chart.Title[..(chart.Title.Length - suffix.Length)] : chart.Title;
        const string empirical = "Empirical cumulative distribution";
        const string fittedSuffix = " cumulative distribution";
        const string combined = "Empirical CDF with ";
        var includesFit = title.StartsWith(combined, StringComparison.Ordinal) && title.EndsWith(" fit", StringComparison.Ordinal) &&
            title.Length > combined.Length + 4;
        var shortName = includesFit ? title[combined.Length..^4]
            : title.EndsWith(fittedSuffix, StringComparison.Ordinal) ? title[..^fittedSuffix.Length] : "";
        var slovakDistribution = DistributionName(shortName);
        title = title == empirical ? "Empirická distribučná funkcia"
            : includesFit ? "Empirická distribučná funkcia a prispôsobené rozdelenie " + slovakDistribution
            : "Distribučná funkcia – " + slovakDistribution;
        if (label is not null) title += " – " + label;
        var names = chart.Series.ToDictionary(s => s.Id, s => s.Id.Contains("-percentile-", StringComparison.Ordinal)
            ? "Pomocná čiara percentilu" : s.Name == s.GroupLabel ? s.Name
            : s.GroupLabel + (s.Role == ChartSeriesRole.Fit ? " – prispôsobené rozdelenie " + slovakDistribution
                : " – empirická distribučná funkcia"), StringComparer.Ordinal);
        return Copy(chart, title, title, "Distribučná funkcia",
            "Plná schodovitá krivka zobrazuje empirickú distribučnú funkciu. Prerušovaná krivka zobrazuje prispôsobené rozdelenie. Pomocné čiary percentilov spájajú príslušné hodnoty a pravdepodobnosti.",
            "Hodnota", chart.YAxis.Title == "Percent" ? "Percentá" : "Kumulatívna pravdepodobnosť", names,
            localizePoint: (series, point) => PercentileLabel(series, point, culture));
    }

    private static ChartDescription? Roc(ChartDescription chart, OfficeStrings strings)
    {
        var observed = chart.Series.FirstOrDefault(s => s.Id == "roc");
        if (observed is null) return null;
        var direction = observed.GroupKey?.StartsWith("lower-positive-", StringComparison.Ordinal) == true
            ? "Skóre na úrovni prahu alebo pod ním sa považuje za pozitívne."
            : "Skóre na úrovni prahu alebo nad ním sa považuje za pozitívne.";
        const string title = "ROC krivka (diagonála zodpovedá náhode)";
        return Copy(chart, title, title, "ROC krivka",
            RocReportPresentation.ChartDescription(chart, strings) ??
                $"Pozitívna trieda: {observed.GroupLabel}. {direction} Priama diagonála zodpovedá náhode.",
            "1 - Špecificita", "Citlivosť",
            new(StringComparer.Ordinal) { ["roc"] = "ROC krivka", ["chance"] = "Diagonála náhody" });
    }

    private static ChartDescription? Normal(ChartDescription chart, bool detrended)
    {
        var observations = chart.Series.FirstOrDefault(s => s.Id == "observations");
        var reference = chart.Series.FirstOrDefault(s => s.Id.StartsWith("reference-", StringComparison.Ordinal));
        if (observations is null || reference is null) return null;
        var label = observations.GroupLabel;
        var method = reference.Id["reference-".Length..].Split('-', 2);
        if (method.Length != 2) return null;
        var heading = detrended ? "Normálny Q-Q graf bez trendu" : "Normálny Q-Q graf";
        var caption = heading + " – " + label;
        var line = method[1] == "R" ? "kvartily v štýle R" : method[1];
        var title = $"{caption} – skóre {method[0]} / referencia {line}";
        var description = detrended
            ? "Pozorované hodnoty a ich odchýlka od referenčnej priamky v jednotkách normálneho skóre. Vodorovná nula slúži ako opisná referencia."
            : "Pozorované hodnoty oproti očakávaným normálnym skóre s opisnou referenčnou priamkou.";
        return Copy(chart, title, caption, heading, description, "Pozorované: " + label,
            detrended ? "Odchýlka od normály (so znamienkom, jednotky normálneho skóre)" : "Očakávané normálne skóre",
            new(StringComparer.Ordinal) { [reference.Id] = detrended ? "Nulová referencia" : "Opisná referencia: " + line });
    }

    private static ChartDescription? Ks(ChartDescription chart)
    {
        var empirical = chart.Series.FirstOrDefault(s => s.Id == "ecdf");
        if (empirical is null) return null;
        var caption = "KS – empirická distribučná funkcia – " + empirical.GroupLabel;
        var details = chart.Title.LastIndexOf(" (N=", StringComparison.Ordinal);
        var title = details >= 0 ? caption + chart.Title[details..] : caption;
        var names = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["ecdf"] = "Empirická distribučná funkcia (sprava spojitá)",
            ["fixed"] = "Zadané normálne rozdelenie",
            ["fitted"] = "Prispôsobené normálne rozdelenie"
        };
        foreach (var series in chart.Series.Where(s => s.Id is "d-plus" or "d-minus"))
        {
            var separator = series.Name.IndexOf(" = ", StringComparison.Ordinal);
            if (separator < 0) continue;
            var detail = series.Name[(separator + 3)..].Replace("global D", "celkové D", StringComparison.Ordinal);
            names[series.Id] = series.Id == "d-plus" ? "D+ (pravá strana) = " + detail : "D− (ľavá strana) = " + detail;
        }
        var description = "Empirická a referenčná distribučná funkcia s uloženými najväčšími rozdielmi D+ a D−. ";
        description += chart.Series.Any(s => s.Id == "fitted")
            ? "Pravdepodobnosť pochádza z uloženého testu Monte Carlo s opakovaným prispôsobením normálneho rozdelenia."
            : "Referenčná krivka používa zadané parametre normálneho rozdelenia.";
        var warnings = chart.Warnings.Select(warning => warning.Key switch
        {
            "ks.ties" => new ChartLabel(warning.Key, "Pri zhodných pozorovaniach je kalibrácia pre spojité rozdelenie približná."),
            "ks.uncertain" => new ChartLabel(warning.Key, "Interval neistoty Monte Carlo obsahuje hladinu alfa."),
            _ => warning
        }).ToArray();
        foreach (var warning in warnings.Where(w => w.Key is "ks.ties" or "ks.uncertain")) description += " " + warning.Text;
        return Copy(chart, title, caption, "Kolmogorovov–Smirnovov test", description, "Pôvodná hodnota",
            "Pravdepodobnosť", names, warnings);
    }

    private static ChartPoint PercentileLabel(ChartSeries series, ChartPoint point, System.Globalization.CultureInfo culture)
    {
        if (point.Label is null || !series.Id.Contains("-percentile-", StringComparison.Ordinal)) return point;
        var label = CdfPercentileLabelFormatter.Localize(point.Label, series.GroupLabel, culture);
        return new(point.X, point.Y, point.CategoryKey, label, point.SourceRow, point.Lower, point.Upper, point.ObservationKey);
    }

    private static ChartDescription Copy(ChartDescription chart, string title, string caption, string purpose,
        string description, string xTitle, string yTitle, Dictionary<string, string> names, IReadOnlyList<ChartLabel>? warnings = null,
        Func<ChartSeries, ChartPoint, ChartPoint>? localizePoint = null)
    {
        static ChartAxis Axis(ChartAxis axis, string label) =>
            new(axis.Scale, label, axis.Units, axis.Minimum, axis.Maximum, axis.MajorUnit, axis.Order, axis.Categories);
        var series = chart.Series.Select(item => new ChartSeries(item.Id, names.GetValueOrDefault(item.Id, item.Name),
            item.Role, item.Connection, item.Marker,
            localizePoint is null ? item.Points : item.Points.Select(p => localizePoint(item, p)), item.GroupKey, item.GroupLabel,
            item.Color, item.Dashed, item.Emphasis, item.ColorKey)).ToArray();
        var legend = chart.Legend.Select(item => new ChartLabel(item.Key, names.GetValueOrDefault(item.Key, item.Text)));
        return new(chart.Id, chart.ArtifactId, chart.ReferenceKey, title, caption, purpose, description, chart.Kind,
            chart.Availability, Axis(chart.XAxis, xTitle), Axis(chart.YAxis, yTitle), series,
            chart.DisplayTitle, chart.ShowLegend, legend, chart.Diagnostic, warnings ?? chart.Warnings, chart.Annotations, chart.Dependencies);
    }

    internal static string? Warning(string code, string message, string field, OfficeStrings strings)
    {
        if (code is not ("cdf.fit-unavailable" or "roc.delong-unavailable" or "roc.cutoff-unavailable" or "distribution.curve-unavailable"))
            return null;
        if (strings.Culture.TwoLetterISOLanguageName != "sk")
            return code == "cdf.fit-unavailable" ? $"{field}: {message}" : message;
        return code switch
        {
            "cdf.fit-unavailable" => $"Prispôsobenie rozdelenia pre skupinu {field} nie je dostupné.",
            "roc.delong-unavailable" => "DeLongova neistota vyžaduje aspoň dve pozorovania v každej triede.",
            "roc.cutoff-unavailable" => "Koncový prah leží mimo rozsahu konečných skóre. Koncový bod bez pozitív zostáva dostupný.",
            _ => Diagnostic(field, message, strings)
        };
    }

    internal static string Diagnostic(string reference, string message, OfficeStrings strings)
    {
        if (message.Length == 0 || strings.Culture.TwoLetterISOLanguageName != "sk") return message;
        return reference switch
        {
            "cdf-curve" => "Vybraná distribučná krivka sa nedá vykresliť. Dostupné tabuľky zostávajú k dispozícii.",
            "roc-curve" => "Pripravená ROC krivka sa nedá vykresliť. Dostupné tabuľky zostávajú k dispozícii.",
            "normal-qq" or "detrended-normal-qq" when message.Contains("distinct", StringComparison.Ordinal) =>
                "Normálny Q-Q graf vyžaduje aspoň dve rôzne pozorovania.",
            "normal-qq" or "detrended-normal-qq" => "Pripravený normálny Q-Q graf sa nedá vykresliť. Dostupné tabuľky zostávajú k dispozícii.",
            "kolmogorov-smirnov" => "Z uloženého výsledku sa nedá vykresliť KS graf. Tabuľky testu zostávajú k dispozícii.",
            _ => message
        };
    }

    internal static string? FallbackCaption(string reference, OfficeStrings strings) =>
        strings.Culture.TwoLetterISOLanguageName != "sk" ? null : reference switch
        {
            "cdf-curve" => "Distribučná funkcia",
            "roc-curve" => "ROC krivka",
            "normal-qq" => "Normálny Q-Q graf",
            "detrended-normal-qq" => "Normálny Q-Q graf bez trendu",
            "kolmogorov-smirnov" => "KS – empirická distribučná funkcia",
            _ => null
        };

    internal static string DistributionName(CumulativeDistributionKind value, bool slovak)
    {
        var name = CdfChartPreparation.DistributionShortName(value);
        return slovak ? DistributionName(name) : name;
    }

    private static string DistributionName(string name) => name switch
    {
        "Normal" => "normálne",
        "Lognormal" => "lognormálne",
        "3-parameter lognormal" => "3-parametrové lognormálne",
        "Gamma" => "gama",
        "3-parameter gamma" => "3-parametrové gama",
        "Exponential" => "exponenciálne",
        "2-parameter exponential" => "2-parametrové exponenciálne",
        "Smallest extreme value" => "minimálnych extrémnych hodnôt",
        "Weibull" => "Weibullovo",
        "3-parameter Weibull" => "3-parametrové Weibullovo",
        "Largest extreme value" => "maximálnych extrémnych hodnôt",
        "Logistic" => "logistické",
        "Loglogistic" => "loglogistické",
        "3-parameter loglogistic" => "3-parametrové loglogistické",
        _ => name
    };
}
