using System.Globalization;
using System.Text.RegularExpressions;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

internal static class PcoaReportPresentation
{
    internal static bool IsPlot(string key) => key is PcoaReport.MapId or PcoaReport.ShepardId or "pcoa-scree" or "pcoa-cumulative";

    internal static string Text(string value, OfficeStrings? strings) =>
        strings?.Culture.TwoLetterISOLanguageName == "sk" ? Translate(value) : value;

    // The portable fault contract carries the stable PCoA code and the English message.
    // Recognize only those diagnostic forms and pass authored names as literal arguments.
    internal static string ValidationText(string code, string message, OfficeStrings strings)
    {
        if (strings.Culture.TwoLetterISOLanguageName != "sk") return message;
        if (code == "pcoa.cell")
        {
            var source = SourceRow.Match(message);
            if (!source.Success) return Translate(message);
            var row = int.Parse(source.Groups[3].Value, CultureInfo.InvariantCulture);
            return Translate(source.Groups[1].Value) + " " +
                strings.Format(source.Groups[2].Value == "Worksheet" ? "PcoaFaultWorksheetRow" : "PcoaFaultSelectedRow", row);
        }

        if (code == "pcoa.fit")
        {
            foreach (var (pattern, resource) in FitFaults)
            {
                var match = pattern.Match(message);
                if (!match.Success) continue;
                var args = match.Groups.Cast<Group>().Skip(1).Select((group, index) =>
                    resource == "PcoaFaultConstantFeature" && index == 0 ? (object)group.Value
                        : int.Parse(group.Value, CultureInfo.InvariantCulture)).ToArray();
                return strings.Format(resource, args);
            }
        }
        return Translate(message);
    }

    private static readonly Regex SourceRow = new(
        @"\A([\s\S]+) (Worksheet|Selected) row ([0-9]{1,7})\.\z", RegexOptions.CultureInvariant);

    private static readonly (Regex Pattern, string Resource)[] FitFaults =
    [
        (new(@"\ADuplicate object ID at object ([0-9]{1,7})\.\z"), "PcoaFaultDuplicateId"),
        (new(@"\AFeature ([\s\S]+) \(selection column ([0-9]{1,7})\) is constant\.\z"), "PcoaFaultConstantFeature"),
        (new(@"\ADistance diagonal \(([0-9]{1,7}), ([0-9]{1,7})\) must be zero\.\z"), "PcoaFaultDiagonal"),
        (new(@"\ADistances \(([0-9]{1,7}), ([0-9]{1,7})\) and \(([0-9]{1,7}), ([0-9]{1,7})\) disagree\.\z"), "PcoaFaultAsymmetry"),
        (new(@"\ADimensions must be an integer from 1 to ([0-9]{1,7}), all, or a fraction between zero and one\.\z"), "PcoaFaultDimensionRange")
    ];

    internal static ChartDescription LocalizeChart(ChartDescription chart, OfficeStrings strings)
    {
        if (strings.Culture.TwoLetterISOLanguageName != "sk") return chart;
        ChartAxis? Axis(ChartAxis? axis) => axis is null ? null : new(axis.Scale, Translate(axis.Title), axis.Units,
            axis.Minimum, axis.Maximum, axis.MajorUnit, axis.Order, axis.Categories);
        bool Generated(ChartSeries series) => chart.ReferenceKey != PcoaReport.MapId ||
            series.Role == ChartSeriesRole.Observation && series.GroupKey is null;
        var generated = chart.Series.Where(Generated).Select(series => series.Id).ToHashSet(StringComparer.Ordinal);
        return new(chart.Id, chart.ArtifactId, chart.ReferenceKey, Translate(chart.Title), Translate(chart.Caption),
            Translate(chart.Purpose), Translate(chart.Description), chart.Kind, chart.Availability, Axis(chart.XAxis), Axis(chart.YAxis),
            chart.Series.Select(series => Generated(series) ? new ChartSeries(series.Id, Translate(series.Name), series.Role,
                series.Connection, series.Marker, series.Points, series.GroupKey, series.GroupLabel,
                series.Color, series.Dashed, series.Emphasis, series.ColorKey) : series),
            chart.DisplayTitle, chart.ShowLegend,
            chart.Legend.Select(item => generated.Contains(item.Key) ? new ChartLabel(item.Key, Translate(item.Text)) : item),
            Translate(chart.Diagnostic), chart.Warnings.Select(item => new ChartLabel(item.Key, Translate(item.Text))),
            chart.Annotations, chart.Dependencies);
    }

    internal static OutputDocument LocalizeDocument(OutputDocument document, OfficeStrings? strings) =>
        strings?.Culture.TwoLetterISOLanguageName != "sk" || !document.Artifacts.Any(a => a.Id == PcoaReport.SummaryId)
        ? document
        : new(document.Artifacts.Select(item => item is OutputTableArtifact table ? LocalizeTable(table, strings) : item));

    internal static OutputTableArtifact LocalizeTable(OutputTableArtifact table, OfficeStrings? strings)
    {
        if (strings?.Culture.TwoLetterISOLanguageName != "sk" || !table.Id.StartsWith("pcoa-", StringComparison.Ordinal))
            return table;

        var model = table.Model;
        var cells = model.Values;
        var title = Translate(table.Caption);
        cells[0, 0] = title;
        if (table.Id is not "pcoa-matrix")
            for (int j = 0; j < table.ColumnCount; j++)
                if (cells[1, j] is string header) cells[1, j] = Translate(header);
        if (table.Id == PcoaReport.SummaryId)
        {
            for (int i = 2; i < table.RowCount; i++)
            {
                if (cells[i, 0] is string field) cells[i, 0] = Translate(field);
                if (cells[i, 1] is string value) cells[i, 1] = Translate(value);
            }
        }
        else if (table.Id is "pcoa-original-spectrum" or "pcoa-effective-spectrum")
        {
            for (int i = 2; i < table.RowCount; i++)
                if (cells[i, 2] is string type) cells[i, 2] = Translate(type);
        }
        else if (table.Id is "pcoa-vectors")
        {
            for (int i = 2; i < table.RowCount; i++)
                if (table.ColumnCount > 1 && cells[i, 1] is string status) cells[i, 1] = Translate(status);
        }
        else if (table.Id is "pcoa-negative-axes" && table.ColumnCount == 1 && cells[1, 0] is string reason)
            cells[1, 0] = Translate(reason);
        return new(table.Id, model, title);
    }

    private static string Translate(string value)
    {
        if (Slovak.TryGetValue(value, out var translated)) return translated;
        if (value.StartsWith(PcoaReport.MapDescription + " ", StringComparison.Ordinal))
            return Translate(PcoaReport.MapDescription) + " " + Translate(value[(PcoaReport.MapDescription.Length + 1)..]);
        foreach (var (prefix, replacement) in NumberedTerms)
            if (value.StartsWith(prefix, StringComparison.Ordinal) &&
                int.TryParse(value.AsSpan(prefix.Length), System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out _))
                return replacement + value[prefix.Length..];
        const string cell = @"\A([A-Za-z ]+), selection row ([0-9]{1,7}), column ([0-9]{1,7})\. ([\s\S]+)\z";
        var location = System.Text.RegularExpressions.Regex.Match(value, cell);
        if (location.Success && Slovak.TryGetValue(location.Groups[1].Value, out var role))
            return $"{role}, riadok výberu {location.Groups[2].Value}, stĺpec {location.Groups[3].Value}. " +
                Translate(location.Groups[4].Value);
        const string omission = @"^Object (\d+) excluded\. Blank features: (\d+)\. First missing selection column: (\d+)\.$";
        if (value.StartsWith("Worksheet error ", StringComparison.Ordinal)) return "Chyba hárka " + value["Worksheet error ".Length..];
        return System.Text.RegularExpressions.Regex.Replace(value, omission,
            "Vynechaný objekt $1. Počet prázdnych znakov: $2. Prvý prázdny stĺpec výberu: $3.");
    }

    private static readonly (string, string)[] NumberedTerms =
    [
        ("Positive axis ", "Kladná os "), ("Negative axis ", "Záporná os "),
        ("Axis ", "Os "), ("Negative ", "Záporná "),
        ("Weighted Pearson correlation, axis ", "Vážená Pearsonova korelácia, os "),
        ("Omitted worksheet row ", "Vynechaný riadok hárka "),
        ("Omitted selection row ", "Vynechaný riadok výberu ")
    ];

    private static readonly IReadOnlyDictionary<string, string> Slovak = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["The distance block must be square after removing the selected headings."] = "Po odstránení vybraných hlavičiek musí byť matica vzdialeností štvorcová.",
        ["The raw block exceeds the feature and role capacity."] = "Blok pozorovaní prekračuje povolený počet znakov a rolí.",
        ["Select a single horizontal or vertical condensed vector without headings."] = "Vyberte jeden vodorovný alebo zvislý kondenzovaný vektor bez hlavičiek.",
        ["The condensed vector length must be n(n-1)/2 for an integer n."] = "Dĺžka kondenzovaného vektora musí byť n(n−1)/2 pre celé n.",
        ["ID, weight and group roles must use distinct valid columns."] = "Identifikátor, váha a skupina musia byť v rôznych platných stĺpcoch.",
        ["Select distinct feature columns separately from ID, weight and group roles."] = "Stĺpce znakov vyberte samostatne a oddeľte ich od identifikátorov, váh a skupín.",
        ["All dissimilarities are zero. PCoA requires a positive distance."] = "Všetky nepodobnosti sú nulové. PCoA vyžaduje kladnú vzdialenosť.",
        ["PCoA has no resolved positive axis."] = "PCoA nemá numericky rozlíšiteľnú kladnú os.",
        ["Minkowski p must be finite and at least 1."] = "Minkowského p musí byť konečné a aspoň 1.",
        ["Z-scores are unavailable for binary and Bray–Curtis distances."] = "Z-skóre nie je dostupné pre binárne a Brayove–Curtisove vzdialenosti.",
        ["feature"] = "znak",
        ["feature heading"] = "hlavička znaku",
        ["condensed distance"] = "kondenzovaná vzdialenosť",
        ["Column and row IDs must match in the same order and type."] =
            "Identifikátory stĺpcov a riadkov sa musia zhodovať poradím aj typom.",
        ["descriptor"] = "opisný znak",
        ["descriptor heading"] = "hlavička opisného znaku",
        ["weight"] = "váha",
        ["group"] = "skupina",
        ["object ID"] = "identifikátor objektu",
        ["distance"] = "vzdialenosť",
        ["row ID"] = "identifikátor riadka",
        ["column ID"] = "identifikátor stĺpca",
        ["A numeric worksheet value is required."] = "Zadajte číselnú hodnotu.",
        ["A weight must be strictly positive."] = "Váha musí byť kladná.",
        ["Enter a nonempty text, number or logical label."] = "Zadajte neprázdny textový, číselný alebo logický identifikátor.",
        ["Descriptor"] = "Opisný znak",
        ["Status"] = "Stav",
        ["Available"] = "Dostupné",
        ["Unavailable: constant descriptor"] = "Nedostupné: konštantný opisný znak",
        ["Unavailable: unresolved descriptor variance"] = "Nedostupné: nerozlíšiteľný rozptyl opisného znaku",
        ["No material negative axes"] = "Žiadne významné záporné osi",
        ["Supply aligned numeric descriptors for this distance fit."] = "Zadajte zarovnané číselné opisné znaky pre túto analýzu vzdialeností.",
        ["Principal coordinates object map"] = "Mapa objektov v hlavných súradniciach",
        ["Objects"] = "Objekty",
        ["Effective signed scree plot"] = "Graf efektívnych vlastných hodnôt so znamienkami",
        ["Cumulative positive inertia"] = "Kumulatívna kladná zotrvačnosť",
        ["Ordered axis"] = "Poradie osi",
        ["Positive inertia fraction"] = "Podiel kladnej zotrvačnosti",
        ["Signed eigenvalue"] = "Vlastná hodnota so znamienkom",
        ["Shepard plot"] = "Shepardov graf",
        ["Effective distance"] = "Efektívna vzdialenosť",
        ["Fitted distance"] = "Odhadnutá vzdialenosť",
        ["Effective versus fitted distance for each unordered pair."] = "Efektívna a odhadnutá vzdialenosť každej neusporiadanej dvojice.",
        ["Object pairs"] = "Dvojice objektov",
        ["Identity line"] = "Priamka identity",
        ["The fit retained one positive axis. Use the object coordinate table."] = "Zachovala sa jedna kladná os. Použite tabuľku súradníc objektov.",
        ["Choose two distinct retained positive axes."] = "Vyberte dve rôzne zachované kladné osi.",
        ["The complete map exceeds the 24 group chart allowance."] = "Úplná mapa presahuje limit 24 skupín v grafe.",
        ["The full pair set exceeds the 5,000 point chart allowance."] = "Úplný súbor dvojíc presahuje limit 5 000 bodov v grafe. Použite tabuľku dvojíc.",
        ["Original unsquared dissimilarities"] = "Pôvodné nepodobnosti bez umocnenia",
        ["Effective unsquared dissimilarities"] = "Efektívne nepodobnosti bez umocnenia",
        ["Weighted-centered Gram matrix B"] = "Vážene centrovaná Gramova matica B",
        ["Weighted eigensolver matrix S"] = "Vážená matica S na výpočet spektra",
        ["Doubly centered squared distances −2B"] = "Dvojito centrované štvorce vzdialeností −2B",
        ["Weighted doubly centered squared distances −2S"] = "Vážené dvojito centrované štvorce vzdialeností −2S",
        ["Fitted distances from the retained positive axes"] = "Vzdialenosti odhadnuté zo zachovaných kladných osí",
        ["Residuals (effective distance − fitted distance)"] = "Rezíduá (efektívna vzdialenosť − odhadnutá vzdialenosť)",
        ["Euclidean"] = "Euklidovská",
        ["Manhattan"] = "Manhattanská",
        ["Maximum"] = "Maximálna",
        ["Binary"] = "Binárna",
        ["BrayCurtis"] = "Brayova–Curtisova",
        [PcoaReport.MapDescription] = "Vzdialenosti na mape využívajú zvolené kladné osi. Efektívne vzdialenosti môžu zahŕňať korekciu.",
        [PcoaReport.OverlayDescription] = "Doplnkové lúče zobrazujú vážené Pearsonove korelácie vynásobené najväčšou absolútnou súradnicou objektov na zobrazených osiach. Tabuľka uvádza nezmenené korelácie.",
        [PcoaReport.OverlayLimitNotice] = "Mapa zobrazuje iba objekty, pretože viac ako 24 opisných znakov má korelácie na oboch osiach. Použite úplnú tabuľku alebo vyberte najviac 24 znakov.",
        [PcoaReport.OverlayNoTipsNotice] = "Mapa zobrazuje iba objekty, pretože žiadny opisný znak nemá vyriešenú koreláciu na oboch zvolených osiach. Stav nájdete v tabuľke.",
        ["Principal Coordinates Analysis"] = "Analýza hlavných súradníc",
        ["Original signed spectrum"] = "Pôvodné spektrum so znamienkami",
        ["Effective signed spectrum"] = "Efektívne spektrum so znamienkami",
        ["Retained positive object coordinates"] = "Zachované kladné súradnice objektov",
        ["Retained objects and source roles"] = "Zachované objekty a vstupné roly",
        ["Material negative-axis coordinates"] = "Súradnice na významných záporných osiach",
        ["Dissimilarity pairs and residuals"] = "Nepodobnosti dvojíc a rezíduá",
        ["Supplementary descriptor correlations"] = "Doplnkové korelácie opisných znakov",
        ["Object ID"] = "Identifikátor objektu",
        ["Input object"] = "Vstupný objekt",
        ["Source row"] = "Zdrojový riadok",
        ["Object order"] = "Poradie objektu",
        ["Case weight"] = "Váha objektu",
        ["Group"] = "Skupina",
        ["Axis"] = "Os",
        ["Eigenvalue"] = "Vlastná hodnota",
        ["Classification"] = "Klasifikácia",
        ["Positive share"] = "Kladný podiel",
        ["Cumulative positive share"] = "Kumulatívny kladný podiel",
        ["Retained"] = "Zachovaná",
        ["Positive"] = "Kladná",
        ["Negative"] = "Záporná",
        ["Zero"] = "Nulová",
        ["Object 1"] = "Objekt 1",
        ["Object 2"] = "Objekt 2",
        ["Original"] = "Pôvodná",
        ["Effective"] = "Efektívna",
        ["Fitted"] = "Odhadnutá",
        ["Residual (effective − fitted)"] = "Rezíduum (efektívna − odhadnutá)",
        ["Field"] = "Položka",
        ["Value"] = "Hodnota",
        ["Input"] = "Vstup",
        ["Input objects"] = "Vstupné objekty",
        ["Retained objects"] = "Zachované objekty",
        ["Excluded objects"] = "Vynechané objekty",
        ["Metric"] = "Metrika",
        ["Raw features"] = "Pôvodné znaky",
        ["Sample z-scores"] = "Výberové z-skóre",
        ["Case weights supplied"] = "Zadané váhy objektov",
        ["Eigenvalue units"] = "Jednotky vlastných hodnôt",
        ["Squared distance × supplied case weight"] = "Štvorec vzdialenosti × zadaná váha",
        ["Dimension option"] = "Voľba rozmeru",
        ["Requested dimensions"] = "Požadované rozmery",
        ["Retained dimensions"] = "Zachované rozmery",
        ["All positive axes"] = "Všetky kladné osi",
        ["Correction"] = "Korekcia",
        ["Correction constant"] = "Korekčná konštanta",
        ["Correction units"] = "Jednotka korekcie",
        ["Lingoes squared-distance addition"] = "Lingoesov prírastok štvorca vzdialenosti",
        ["Original material positive axes"] = "Pôvodné významné kladné osi",
        ["Original material negative axes"] = "Pôvodné významné záporné osi",
        ["Original numerical zero axes"] = "Pôvodné numericky nulové osi",
        ["Original positive inertia"] = "Pôvodná kladná zotrvačnosť",
        ["Original negative inertia magnitude"] = "Veľkosť pôvodnej zápornej zotrvačnosti",
        ["Original largest negative / largest positive"] = "Pomer pôvodnej najväčšej zápornej k najväčšej kladnej",
        ["Effective material positive axes"] = "Efektívne významné kladné osi",
        ["Effective material negative axes"] = "Efektívne významné záporné osi",
        ["Effective numerical zero axes"] = "Efektívne numericky nulové osi",
        ["Effective positive inertia"] = "Efektívna kladná zotrvačnosť",
        ["Effective negative inertia magnitude"] = "Veľkosť efektívnej zápornej zotrvačnosti",
        ["Effective largest negative / largest positive"] = "Pomer efektívnej najväčšej zápornej k najväčšej kladnej",
        ["GOF1 (retained / absolute inertia)"] = "GOF1 (zachovaná / absolútna zotrvačnosť)",
        ["GOF2 (retained / positive inertia)"] = "GOF2 (zachovaná / kladná zotrvačnosť)",
        ["Raw"] = "Pozorovania",
        ["Distance"] = "Vzdialenosť",
        ["Squared distance"] = "Štvorec vzdialenosti",
        ["Condensed"] = "Kondenzované vzdialenosti",
        ["Unavailable"] = "Nedostupné",
        ["Warning"] = "Upozornenie",
        ["None"] = "Žiadna",
        ["Precomputed unsquared dissimilarities"] = "Vopred vypočítané nepodobnosti",
        ["The requested axis count exceeds positive rank. All available positive axes are returned."] =
            "Požadovaný počet osí presahuje kladnú hodnosť. Výsledok obsahuje všetky dostupné kladné osi.",
        ["Axis selection splits a tied eigenspace. The retained orientation can change under equivalent fits."] =
            "Výber osí rozdeľuje vlastný podpriestor pri zhodných vlastných hodnotách. Pri ekvivalentnom výpočte sa môže orientácia zmeniť.",
        ["Small diagonal entries were set to zero and the triangles were averaged within the distance tolerance."] =
            "Malé diagonálne hodnoty sa vynulovali a oba trojuholníky sa spriemerovali v rámci tolerancie vzdialenosti.",
        ["The original distance geometry has material negative inertia. Inspect both spectra when using a correction."] =
            "Pôvodné vzdialenosti majú významnú zápornú zotrvačnosť. Pri použití korekcie preskúmajte obe spektrá."
    };
}
