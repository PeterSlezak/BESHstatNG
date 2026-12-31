Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports BESHStatNG.Core

''' <summary>Localizes generated worksheet report fields and leaves source labels and values intact.</summary>
Friend NotInheritable Class SpcWorksheetReportText
    Private Sub New()
    End Sub

    Private Shared ReadOnly Labels As New Dictionary(Of String, String)(StringComparer.Ordinal) From {
        {"Multivariate SPC analysis - summary", "Viacrozmerná regulácia procesu – súhrn"},
        {"Multivariate SPC analysis - retained chart parameters", "Viacrozmerná regulácia procesu – použité parametre grafu"},
        {"Multivariate in-control model - properties", "Model regulovaného procesu – vlastnosti"},
        {"Multivariate SPC chart data", "Údaje viacrozmerného regulačného diagramu"},
        {"Multivariate SPC signals", "Signály viacrozmerného regulačného diagramu"},
        {"Multivariate point diagnostics and contributions", "Viacrozmerná diagnostika bodov a príspevky"},
        {"Multivariate SPC settings and audit", "Viacrozmerná regulácia procesu – nastavenia a záznam"},
        {"Multivariate SPC warnings", "Upozornenia viacrozmerného regulačného diagramu"},
        {"Process mean vector", "Vektor priemerov procesu"}, {"Analysis scale", "Mierka analýzy"},
        {"Process covariance matrix", "Kovariančná matica procesu"}, {"Analysis covariance matrix", "Kovariančná matica analýzy"},
        {"Analysis covariance inverse", "Inverzná kovariančná matica analýzy"}, {"Eigenvalues", "Vlastné hodnoty"},
        {"Eigenvectors", "Vlastné vektory"}, {"Effective stages", "Použité etapy"}, {"Source-row exclusions", "Vylúčené zdrojové riadky"},
        {"SPC analysis - run summary", "Regulácia procesu – súhrn výpočtu"},
        {"SPC analysis - panel summary", "Regulácia procesu – súhrn panelov"},
        {"SPC analysis - parameter estimates", "Regulácia procesu – odhady parametrov"},
        {"SPC warnings", "Upozornenia regulačného diagramu"}, {"SPC chart data", "Údaje regulačného diagramu"},
        {"SPC special-cause signals", "Signály osobitných príčin"}, {"SPC analysis settings", "Nastavenia regulácie procesu"},
        {"SPC stages and phases", "Etapy a fázy regulácie procesu"}, {"SPC exclusions", "Vylúčenia v regulačnom diagrame"},
        {"SPC historical parameters", "Historické parametre regulácie procesu"},
        {"SPC specification limits", "Špecifikačné medze"}, {"SPC execution audit", "Záznam výpočtu regulačného diagramu"},
        {"Item", "Položka"}, {"Value", "Hodnota"}, {"Analysis", "Analýza"}, {"Chart type", "Typ grafu"},
        {"Observation structure", "Usporiadanie pozorovaní"}, {"Rational subgroups", "Racionálne podskupiny"},
        {"Individual observations", "Jednotlivé pozorovania"}, {"Input rows", "Vstupné riadky"}, {"Variables", "Premenné"},
        {"Chart points", "Body grafu"}, {"Model source", "Zdroj modelu"}, {"Source", "Zdroj"},
        {"Baseline observations", "Základné pozorovania"}, {"Baseline subgroups", "Základné podskupiny"},
        {"Covariance degrees of freedom", "Stupne voľnosti kovariancie"}, {"Effective dimension", "Efektívna dimenzia"},
        {"Retained PCA components", "Zachované komponenty PCA"}, {"Retained components", "Zachované komponenty"},
        {"Pseudoinverse used", "Použitá pseudoinverzná matica"}, {"Signal occurrences", "Výskyty signálov"},
        {"Signalled points", "Body so signálom"}, {"Process status", "Stav procesu"}, {"Warnings", "Upozornenia"},
        {"Execution time (ms)", "Čas výpočtu (ms)"}, {"Stage", "Etapa"}, {"Parameter", "Parameter"}, {"Identifier", "Identifikátor"},
        {"Standard Error", "Štandardná chyba"}, {"Method", "Metóda"}, {"Sample Count", "Počet vzoriek"},
        {"Diagonal ridge factor", "Faktor diagonálnej regularizácie"}, {"Variable", "Premenná"}, {"Mean", "Priemer"}, {"Scale", "Mierka"},
        {"Component", "Komponent"}, {"Eigenvalue", "Vlastná hodnota"}, {"Point", "Bod"}, {"Source Rows", "Zdrojové riadky"},
        {"Label", "Označenie"}, {"Phase", "Fáza"}, {"Statistic", "Štatistika"}, {"Center Line", "Stredová čiara"},
        {"Used to Estimate", "Použité na odhad"}, {"Signal Eligible", "Posudzované pri signáloch"},
        {"Exclusion Scope", "Rozsah vylúčenia"}, {"Exclusion Reason", "Dôvod vylúčenia"}, {"Signal", "Signál"},
        {"Signal Numbers", "Čísla signálov"}, {"Signal Number", "Číslo signálu"}, {"Code", "Kód"},
        {"Terminal Point", "Koncový bod"}, {"Window Start", "Začiatok okna"}, {"Window End", "Koniec okna"},
        {"Side", "Strana"}, {"Contributing Points", "Prispievajúce body"}, {"Marked Points", "Označené body"}, {"Message", "Správa"},
        {"Effective Sample Size", "Efektívna veľkosť vzorky"}, {"Contribution Total", "Súčet príspevkov"}, {"Contribution Basis", "Základ príspevku"},
        {"Request label", "Označenie analýzy"}, {"Missing-value policy", "Pravidlo pre chýbajúce hodnoty"},
        {"Control-limit alpha", "Alfa regulačnej medze"}, {"Use lower Hotelling limit", "Použiť dolnú Hotellingovu medzu"},
        {"Allow pseudoinverse", "Povoliť pseudoinverznú maticu"}, {"PCA matrix", "Matica PCA"},
        {"PCA component count", "Počet komponentov PCA"}, {"PCA cumulative variance", "Kumulatívny rozptyl PCA"},
        {"MEWMA lambda", "Lambda MEWMA"}, {"MEWMA supplied UCL", "Zadaná horná medza MEWMA"},
        {"Generalized-variance sigma multiplier", "Násobok sigma zovšeobecneného rozptylu"},
        {"Reset at stage boundary", "Obnoviť na hranici etapy"}, {"Reset at phase boundary", "Obnoviť na hranici fázy"},
        {"Reset after signal", "Obnoviť po signáli"}, {"Sequence-gap behaviour", "Správanie pri medzere v postupnosti"},
        {"Chart title", "Názov grafu"}, {"Value-axis title", "Názov osi hodnôt"}, {"Horizontal-axis title", "Názov vodorovnej osi"},
        {"Use sequence on horizontal axis", "Použiť poradie na vodorovnej osi"}, {"Chart width", "Šírka grafu"}, {"Chart height", "Výška grafu"},
        {"Setting", "Nastavenie"}, {"First Point", "Prvý bod"}, {"Last Point", "Posledný bod"}, {"Source Row", "Zdrojový riadok"},
        {"Scope", "Rozsah"}, {"Reason", "Dôvod"}, {"Number", "Číslo"}, {"Warning", "Upozornenie"}, {"Panel", "Panel"},
        {"Panel Type", "Typ panelu"}, {"Value Axis", "Os hodnôt"}, {"Points", "Body"}, {"Finite Points", "Konečné body"},
        {"Missing Points", "Chýbajúce body"}, {"Rule-Eligible Points", "Body posudzované pravidlami"}, {"Excluded Points", "Vylúčené body"},
        {"Signal Occurrences", "Výskyty signálov"}, {"Signalled Points", "Body so signálom"}, {"Parameters", "Parametre"},
        {"Parameter Name", "Názov parametra"}, {"Estimate", "Odhad"}, {"Std. Error", "Štandardná chyba"}, {"Limit Mode", "Typ medze"},
        {"Source Stage", "Zdrojová etapa"}, {"Estimation Points", "Body použité na odhad"}, {"Reference Stage", "Referenčná etapa"},
        {"Retained in Result", "Zachované vo výsledku"}, {"Rule-Evaluation Eligible", "Posudzované pravidlami"},
        {"Rule", "Pravidlo"}, {"Rule Code", "Kód pravidla"}, {"Rule Name", "Názov pravidla"}, {"Pattern", "Vzor"},
        {"Specification", "Špecifikácia"}, {"Audit Item", "Položka záznamu"}, {"Yes", "Áno"}, {"No", "Nie"}, {"None", "Žiadny"},
        {"Phase I", "Fáza I"}, {"Phase II", "Fáza II"}, {"Reject", "Odmietnuť"}, {"Omit incomplete observation", "Vynechať neúplné pozorovanie"},
        {"Estimate from Phase I", "Odhad z fázy I"}, {"Use historical parameters", "Použiť historické parametre"},
        {"Correlation", "Korelácia"}, {"Covariance", "Kovariancia"}, {"Break sequence", "Prerušiť postupnosť"},
        {"Skip point and continue", "Vynechať bod a pokračovať"}, {"Parameter estimation", "Odhad parametrov"},
        {"Signal evaluation", "Vyhodnotenie signálov"}, {"Rule evaluation", "Vyhodnotenie pravidiel"},
        {"Parameter estimation and signal evaluation", "Odhad parametrov aj vyhodnotenie signálov"}, {"Estimation and rules", "Odhad aj pravidlá"},
        {"Generalized variance", "Zovšeobecnený rozptyl"}, {"Hotelling T-squared", "Hotellingovo T²"}, {"PCA T-squared", "PCA T²"},
        {"UpperSideOnly", "Horná"}, {"LowerSideOnly", "Dolná"},
        {"Hotelling T-squared control-limit signal", "Signál Hotellingovho T²"},
        {"Subgroup Hotelling T-squared control-limit signal", "Signál Hotellingovho T² pre podskupinu"},
        {"Generalized-variance control-limit signal", "Signál zovšeobecneného rozptylu"},
        {"PCA T-squared control-limit signal", "Signál PCA T²"}, {"PCA Q control-limit signal", "Signál PCA Q"},
        {"MEWMA control-limit signal", "Signál regulačnej medze MEWMA"}, {"MCUSUM decision-interval signal", "Signál rozhodovacieho intervalu MCUSUM"},
        {"Hotelling T-squared is outside its control limits.", "Hotellingovo T² je mimo regulačných medzí."},
        {"Subgroup Hotelling T-squared exceeds its upper control limit.", "Hotellingovo T² podskupiny prekročilo hornú regulačnú medzu."},
        {"The subgroup generalized variance is outside its control limits.", "Zovšeobecnený rozptyl podskupiny je mimo regulačných medzí."},
        {"PCA T-squared is outside its control limits.", "PCA T² je mimo regulačných medzí."},
        {"PCA Q residual statistic exceeds its upper control limit.", "Reziduálna štatistika PCA Q prekročila hornú regulačnú medzu."},
        {"The MEWMA statistic exceeds its upper control limit.", "Štatistika MEWMA prekročila hornú regulačnú medzu."},
        {"The MCUSUM norm exceeds decision interval h.", "Norma MCUSUM prekročila rozhodovací interval h."},
        {"Numerical covariance rank", "Numerická hodnosť kovariancie"}, {"Multivariate control-limit design", "Nastavenie viacrozmernej regulačnej medze"},
        {"Retained principal components", "Zachované hlavné komponenty"}, {"PCA selection", "Výber komponentov PCA"},
        {"Design limit/value", "Nastavená medza alebo hodnota"}, {"Chart design parameter", "Parameter nastavenia grafu"},
        {"Signed variable contributions summing to T-squared", "Súčet príspevkov premenných so znamienkom tvorí T²"},
        {"Signed variable contributions summing to subgroup T-squared", "Súčet príspevkov premenných so znamienkom tvorí T² podskupiny"},
        {"No order-invariant variable decomposition is reported for |S|", "Výstup pre |S| neuvádza rozklad na premenné nezávislý od poradia"},
        {"Squared residual-variable contributions summing to Q", "Súčet štvorcových príspevkov reziduálnych premenných tvorí Q"},
        {"Signed variable contributions summing to the MEWMA T-squared statistic", "Súčet príspevkov premenných so znamienkom tvorí T² MEWMA"},
        {"Signed variable contributions summing to the squared MCUSUM norm", "Súčet príspevkov premenných so znamienkom tvorí štvorcovú normu MCUSUM"},
        {"No intrinsic-limit signals detected", "Zistené neboli žiadne signály prekročenia vlastnej medze"},
        {"Intrinsic-limit signal(s) detected", "Zistené signály prekročenia vlastnej medze"},
        {"No retained chart parameters were reported.", "Výpočet neuvádza žiadne použité parametre grafu."},
        {"No calculation warnings were reported.", "Výpočet neuvádza žiadne upozornenia."}, {"No warnings were generated.", "Výpočet neuvádza žiadne upozornenia."},
        {"No intrinsic-limit signals were detected.", "Zistené neboli žiadne signály prekročenia vlastnej medze."},
        {"No point diagnostics were returned.", "Výpočet nevrátil diagnostiku bodov."},
        {"No signalled points have diagnostics.", "Diagnostika pre body so signálom nie je dostupná."},
        {"Not applicable to this chart.", "Táto položka sa na daný graf nevzťahuje."},
        {"No chart points were returned.", "Výpočet nevrátil body grafu."},
        {"No explicit exclusions were supplied.", "Neboli zadané žiadne výslovné vylúčenia."},
        {"Signal status reflects the selected multivariate chart and its intrinsic control or decision limit.",
         "Stav signálu vychádza z vybraného viacrozmerného grafu a jeho vlastnej regulačnej alebo rozhodovacej medze."}
    }

    ' The current Core warning contract is text. Match its fixed templates separately from worksheet labels.
    Private Shared ReadOnly Warnings As New Dictionary(Of String, String)(StringComparer.Ordinal) From {
        {"The analysis covariance matrix was singular or numerically rank deficient; a Moore-Penrose pseudoinverse was used and control-limit dimension was reduced to the effective rank.",
         "Kovariančná matica analýzy je singulárna alebo numericky hodnostne nedostatočná. Použila sa Mooreova–Penroseova pseudoinverzná matica a dimenzia regulačnej medze sa znížila na efektívnu hodnosť."},
        {"The requested PCA selection retained every nonzero component; one component was left in the residual subspace so that Q can be monitored.",
         "Vybraný počet komponentov PCA zahŕňal všetky nenulové komponenty. Pre sledovanie Q zostal jeden komponent v reziduálnom podpriestore."},
        {"The pooled covariance matrix required a pseudoinverse; exact Hotelling limits use its effective rank.",
         "Spoločná kovariančná matica vyžadovala pseudoinverznú maticu. Presné Hotellingove medze používajú jej efektívnu hodnosť."},
        {"A diagonal ridge was added to the pooled covariance matrix.", "Do spoločnej kovariančnej matice sa pridala diagonálna regularizácia."},
        {"A diagonal ridge was added before calculating generalized variance.", "Pred výpočtom zovšeobecneného rozptylu sa pridala diagonálna regularizácia."},
        {"Generalized-variance limits use the conventional normal moment approximation for |S|; small subgroups can have a false-signal rate different from the nominal alpha.",
         "Medze zovšeobecneného rozptylu používajú bežnú normálnu aproximáciu momentov pre |S|. Miera falošných signálov malých podskupín sa môže líšiť od nominálnej alfy."},
        {"The lower Hotelling limit option does not apply to subgroup-mean charts and was ignored.",
         "Dolná Hotellingova medza sa pri grafoch priemerov podskupín nepoužíva."},
        {"Generalized variance depends on measurement units; rescaling any variable changes |S|.",
         "Zovšeobecnený rozptyl závisí od jednotiek merania. Zmena mierky ktorejkoľvek premennej zmení |S|."},
        {"Jackson-Mudholkar Q-limit moments were numerically degenerate; an empirical Phase-I quantile was used.",
         "Momenty Jacksonovej–Mudholkarovej medze Q boli numericky degenerované. Použil sa empirický kvantil fázy I."},
        {"The MEWMA UCL uses a chi-square pointwise approximation. For production monitoring, supply an ARL-calibrated MEWMA control limit.",
         "Horná medza MEWMA používa bodovú aproximáciu chí-kvadrát. Na sledovanie výroby zadajte medzu MEWMA kalibrovanú podľa priemernej dĺžky behu (ARL)."},
        {"MCUSUM k and h are design parameters whose in-control ARL depends on dimension and covariance estimation; validate the selected design for the intended process.",
         "Priemerná dĺžka behu (ARL) parametrov MCUSUM k a h pre regulovaný proces závisí od dimenzie a odhadu kovariancie. Overte nastavenie pre sledovaný proces."},
        {"The CUSUM reference value is not smaller than the decision interval; this design may be insensitive to practically relevant shifts.",
         "Referenčná hodnota CUSUM nedosahuje hodnotu menšiu než rozhodovací interval. Toto nastavenie môže prehliadnuť prakticky významné posuny."},
        {"Special-cause rule evaluation was disabled because no phase was selected.",
         "Vyhodnotenie pravidiel pre osobitné príčiny sa vyplo, pretože nebola zvolená žiadna fáza."},
        {"No selected special-cause rule applies to the calculated panel types.", "Pre vypočítané typy panelov neplatí žiadne z vybraných pravidiel osobitných príčin."},
        {"Capability indices describe a stable process. Assess statistical control before interpreting capability.",
         "Indexy spôsobilosti opisujú stabilný proces. Pred interpretáciou spôsobilosti posúďte, či je proces štatisticky riadený."},
        {"Fewer than 50 finite measurements were available; capability estimates and confidence intervals may be imprecise.",
         "K dispozícii bolo menej ako 50 konečných meraní. Odhady spôsobilosti a intervaly spoľahlivosti môžu byť nepresné."},
        {"The supplied process mean is not used by percentile capability; the empirical median is the location estimate.",
         "Percentilová spôsobilosť používa ako odhad polohy empirický medián."},
        {"Within-capability confidence intervals were omitted because the within-process sigma has no degrees of freedom.",
         "Intervaly vnútornej spôsobilosti chýbajú, pretože sigma v rámci procesu nemá stupne voľnosti."},
        {"Overall-capability confidence intervals were omitted because the overall standard deviation has no degrees of freedom.",
         "Intervaly celkovej spôsobilosti chýbajú, pretože celková smerodajná odchýlka nemá stupne voľnosti."},
        {"The normal-approximation intervals for Cpk, Ppk, and one-sided indices are unreliable with fewer than 25 observations.",
         "Intervaly založené na normálnej aproximácii pre Cpk, Ppk a jednostranné indexy sú pri menej než 25 pozorovaniach nespoľahlivé."},
        {"The Cpm confidence interval was omitted because the overall process sigma was supplied rather than estimated from these data.",
         "Interval spoľahlivosti Cpm chýba, pretože celková sigma procesu bola zadaná."},
        {"Within-sigma settings do not affect empirical percentile capability indices.",
         "Nastavenia sigma v rámci procesu neovplyvňujú empirické percentilové indexy spôsobilosti."},
        {"Overall-sigma settings are descriptive only and do not affect empirical percentile capability indices.",
         "Nastavenia celkovej sigma slúžia na opis. Empirické percentilové indexy spôsobilosti nemenia."},
        {"Confidence intervals are not reported for empirical percentile capability indices; bootstrap intervals belong in a later resampling layer.",
         "Pre empirické percentilové indexy spôsobilosti nie sú dostupné intervaly spoľahlivosti."},
        {"The requested extreme empirical percentiles extend beyond one expected tail observation and therefore depend strongly on the sample extremes.",
         "Zadané krajné empirické percentily siahajú za jedno očakávané krajné pozorovanie a výrazne závisia od extrémnych hodnôt vzorky."},
        {"Z.Bench is not finite when the estimated yield is exactly zero or one and is therefore reported as missing.",
         "Pri odhadnutej výťažnosti presne 0 alebo 1 nie je Z.Bench konečné, preto zostáva prázdne."}
    }

    Private Shared ReadOnly Faults As New Dictionary(Of String, String)(StringComparer.Ordinal) From {
        {"At least three eligible Phase-I observations are required to estimate a multivariate model.",
         "Na odhad viacrozmerného modelu sú potrebné aspoň tri použiteľné pozorovania z fázy I."},
        {"At least two eligible Phase-I subgroups are required.", "Sú potrebné aspoň dve použiteľné podskupiny z fázy I."},
        {"At least two eligible Phase-I subgroups are required for a generalized-variance chart.",
         "Graf zovšeobecneného rozptylu vyžaduje aspoň dve použiteľné podskupiny z fázy I."},
        {"Correlation-PCA requires every baseline variable to have positive variance.", "Korelačná PCA vyžaduje kladný rozptyl každej premennej v základnej vzorke."},
        {"A PCA Q chart requires at least two positive-eigenvalue dimensions.", "Graf PCA Q vyžaduje aspoň dve dimenzie s kladnou vlastnou hodnotou."},
        {"The implemented exact subgroup Hotelling limits require equal subgroup sizes.", "Presné Hotellingove medze vyžadujú rovnako veľké podskupiny."},
        {"A generalized-variance chart requires a full-rank covariance matrix. Supply more baseline data or a positive covariance regularization value.",
         "Graf zovšeobecneného rozptylu vyžaduje kovariančnú maticu plnej hodnosti. Použite väčšiu základnú vzorku alebo kladnú hodnotu regularizácie kovariancie."},
        {"Each generalized-variance subgroup must contain more observations than variables.",
         "Každá podskupina musí pri grafe zovšeobecneného rozptylu obsahovať viac pozorovaní než premenných."},
        {"Exact Phase-I Hotelling limits require the baseline count to exceed effective dimension plus one.",
         "Presné Hotellingove medze fázy I vyžadujú viac základných pozorovaní než efektívna dimenzia zväčšená o jeden."},
        {"At least two Phase-I subgroups are required for estimated Hotelling limits.", "Na odhad Hotellingových medzí sú potrebné aspoň dve podskupiny z fázy I."},
        {"There are insufficient within-subgroup degrees of freedom for Hotelling limits.", "Hotellingove medze vyžadujú viac stupňov voľnosti v rámci podskupín."},
        {"The subgroup size must exceed the number of variables.", "Počet pozorovaní v podskupine musí prevyšovať počet premenných."},
        {"The fitted covariance matrix is not positive semidefinite.", "Odhadnutá kovariančná matica nemá vlastnosť kladnej semidefinitnosti."},
        {"The fitted covariance matrix has zero numerical rank.", "Odhadnutá kovariančná matica má nulovú numerickú hodnosť."},
        {"The covariance matrix is singular or numerically rank deficient.", "Kovariančná matica je singulárna alebo numericky hodnostne nedostatočná."},
        {"The covariance matrix is singular or not positive definite.", "Kovariančná matica je singulárna alebo nie je kladne definitná."},
        {"Covariance regularization requires positive average variance.", "Regularizácia kovariancie vyžaduje kladný priemerný rozptyl."},
        {"The fitted covariance matrix must have a positive determinant.", "Odhadnutá kovariančná matica musí mať kladný determinant."},
        {"Capability requires eligible Phase I observations.", "Spôsobilosť vyžaduje prípustné pozorovania z fázy I."},
        {"Spôsobilosť vyžaduje prípustné pozorovania z fázy I.", "Spôsobilosť vyžaduje prípustné pozorovania z fázy I."},
        {"No complete observations remain after missing-value handling.", "Po spracovaní chýbajúcich hodnôt nezostali úplné pozorovania."},
        {"No subgroups are available.", "Nie sú dostupné žiadne podskupiny."}
    }

    Friend Shared Sub Localize(model As ResultTableOutputModel)
        Dim title = TryCast(model.Values(0, 0), String)
        If String.IsNullOrEmpty(title) Then Return
        Dim translated = Text(title)
        If translated = title AndAlso Not title.StartsWith("Subgroup covariance - point ", StringComparison.Ordinal) AndAlso
            Not title.StartsWith("SPC selected signal rules - ", StringComparison.Ordinal) Then Return
        model.Values(0, 0) = translated
        Dim bodyStart = model.TitleRows + model.HeaderTopRows
        Dim bodyEnd = model.RowCount - model.FooterRows
        Dim modelMatrix = title.EndsWith(" matrix", StringComparison.Ordinal) OrElse title = "Eigenvectors" OrElse
            title = "Analysis covariance inverse" OrElse title.StartsWith("Subgroup covariance - point ", StringComparison.Ordinal)
        Dim headerWidth = If(modelMatrix, 1, model.ColumnCount)
        For row = model.TitleRows To bodyStart - 1
            For column = 0 To headerWidth - 1
                LocalizeCell(model, row, column)
            Next
        Next
        For row = bodyStart To bodyEnd - 1
            Select Case title
                Case "Multivariate SPC analysis - summary", "Multivariate in-control model - properties", "Multivariate SPC settings and audit"
                    Dim key = TryCast(model.Values(row, 0), String)
                    LocalizeCell(model, row, 0)
                    If key IsNot Nothing AndAlso key <> "Analysis" AndAlso key <> "Request label" AndAlso Not key.EndsWith(" title", StringComparison.Ordinal) Then LocalizeCell(model, row, 1)
                Case "Multivariate SPC warnings"
                    LocalizeCell(model, row, 1, diagnostic:=True)
                Case "Multivariate SPC analysis - retained chart parameters"
                    LocalizeCell(model, row, 1)
                    LocalizeCell(model, row, 5)
                Case "SPC warnings"
                    LocalizeCell(model, row, 2, diagnostic:=True)
                Case "Multivariate SPC chart data"
                    For Each column In {4, 9, 10, 11, 13}
                        LocalizeCell(model, row, column)
                    Next
                Case "Multivariate SPC signals"
                    LocalizeCell(model, row, 2)
                    LocalizeCell(model, row, 7)
                    LocalizeCell(model, row, 10)
                Case "Multivariate point diagnostics and contributions"
                    LocalizeCell(model, row, 4)
                    If Equals(model.Values(model.TitleRows, model.ColumnCount - 1), "Základ príspevku") Then
                        LocalizeCell(model, row, model.ColumnCount - 1)
                    End If
                Case "Effective stages"
                    LocalizeCell(model, row, 3)
                Case "Source-row exclusions"
                    LocalizeCell(model, row, 1)
            End Select
        Next
        For row = bodyEnd To model.RowCount - 1
            LocalizeCell(model, row, 0)
        Next
    End Sub

    Private Shared Sub LocalizeCell(model As ResultTableOutputModel, row As Integer, column As Integer, Optional diagnostic As Boolean = False)
        Dim value = TryCast(model.Values(row, column), String)
        If value IsNot Nothing Then model.Values(row, column) = If(diagnostic, WarningText(value), Text(value))
    End Sub

    Private Shared Function Text(value As String) As String
        Dim translation As String = Nothing
        If Labels.TryGetValue(value, translation) Then Return translation
        For Each prefix In {("Observed: ", "Pozorovanie: "), ("State: ", "Stav: "), ("Residual: ", "Rezíduum: "),
                            ("Contribution: ", "Príspevok: "), ("PC Score ", "Skóre PC "),
                            ("Subgroup covariance - point ", "Kovariancia podskupiny – bod "),
                            ("SPC selected signal rules - ", "Vybrané pravidlá signálov – ")}
            If value.StartsWith(prefix.Item1, StringComparison.Ordinal) Then Return prefix.Item2 & value.Substring(prefix.Item1.Length)
        Next
        Return value
    End Function

    Friend Shared Function WarningText(value As String) As String
        Dim translation As String = Nothing
        If Warnings.TryGetValue(value, translation) Then Return translation
        Const prefix As String = "A diagonal ridge equal to "
        Const suffix As String = " times the average analysis variance was added to the covariance matrix."
        If value.StartsWith(prefix, StringComparison.Ordinal) AndAlso value.EndsWith(suffix, StringComparison.Ordinal) Then
            Dim factor = value.Substring(prefix.Length, value.Length - prefix.Length - suffix.Length)
            Return "Do kovariančnej matice sa pridala diagonálna regularizácia vo výške " & factor & "-násobku priemerného rozptylu analýzy."
        End If
        Dim space = value.IndexOf(" "c)
        Dim count As Integer
        If space > 0 AndAlso Integer.TryParse(value.Substring(0, space), NumberStyles.None, CultureInfo.InvariantCulture, count) Then
            Dim amount = count.ToString(CultureInfo.InvariantCulture)
            If value.Contains("omitted from the capability analysis.") Then
                Return "Počet chýbajúcich meraní vynechaných z analýzy spôsobilosti: " & amount & "."
            End If
            If value.Contains("omitted because required measurements were missing.") OrElse value.Contains("omitted because required values were missing.") Then
                Dim result = "Počet bodov grafu vynechaných pre chýbajúce hodnoty: " & amount & "."
                If value.EndsWith("Each missing point resets the time-weighted recursion or moving window.", StringComparison.Ordinal) Then
                    Return result & " Chýbajúci bod obnoví časovo vážený výpočet alebo pohyblivé okno."
                End If
                If value.EndsWith("Missing points are skipped without updating the time-weighted recursion or moving window.", StringComparison.Ordinal) Then
                    Return result & " Výpočet alebo pohyblivé okno sa pri chýbajúcom bode nemení."
                End If
                Return result
            End If
        End If
        Return Text(value)
    End Function

    Friend Shared Function FaultText(fault As Exception, fitting As Boolean) As String
        Dim translation As String = Nothing
        If Faults.TryGetValue(fault.Message, translation) Then Return translation
        Dim argument = TryCast(fault, ArgumentException)
        If argument?.ParamName = "historicalCovariance" Then
            Return "Zadajte platnú symetrickú historickú kovariančnú maticu v poradí vybraných premenných."
        End If
        Return If(fitting, "Výpočet grafu zlyhal. Skontrolujte údaje a model.",
            "Skontrolujte nastavenia grafu, fázy a počet použiteľných meraní.")
    End Function
End Class
