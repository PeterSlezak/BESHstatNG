# Nekompartmentová analýza (NCA)

[English instructions](pk-nca.md)

Otvorte **PK/PD → Nekompartmentová analýza (NCA)** v doplnku pre Windows alebo na vývojovej pracovnej table Office. Analýza vyhodnotí pozorovanú expozíciu po jednej dávke a pri vhodných údajoch extrapoluje terminálnu fázu.

## Výber a kontrola údajov

1. Vyberte jeden súvislý obdĺžnik. Priraďte stĺpce času a koncentrácie podľa ich poradia vo výbere. Políčko **Prvý riadok obsahuje hlavičky** je predvolene nezačiarknuté. Začiarknite ho, ak prvý riadok obsahuje hlavičky. V audite sa zachová táto voľba aj čísla pôvodných riadkov.
2. Zadajte časy odberov a prípadne čas dávky v rovnakej jednotke. Výpočet používa čas od podania dávky. Zadajte veľkosť dávky a jednotky. Pri konštantnej infúzii zadajte trvanie alebo rýchlosť. Ak zadáte oboje, súčin musí súhlasiť s celkovou dávkou.
3. Pri dlhom formáte vyberte zoskupenie a priraďte stĺpec subjektu. V každom dátovom riadku musí byť identifikátor subjektu aj identifikátor v každom priradenom stĺpci periódy, liečby či analytu. Ak overenie označí prázdny alebo neplatný identifikátor, opravte označenú bunku alebo zrušte priradenie stĺpca, ak podľa neho nechcete zoskupovať. Zachová sa sekvencia i identifikátor dávkovej udalosti. Dávku, čas dávky, trvanie alebo rýchlosť možno priradiť zo stĺpcov. Opakované údaje musia byť v profile zhodné. Číselné a textové identifikátory sa rozlišujú. Jeden profil obsahuje jednu dávkovú udalosť.
4. Zvoľte **Overiť vstupy**. Skontrolujte profily, zdrojové riadky, prevody a vhodnosť na analýzu. Po zmene údajov overenie zopakujte. Neúplný výber spôsobený limitom vstupu blokuje analýzu.

Hodnoty musia byť konečné čísla. Koncentrácia nula zostáva číslom. Prázdne, textové a chybové bunky, záporné koncentrácie a kladné koncentrácie pod hranicou kvantifikácie majú osobitné stavy. Vylúčená koncentrácia so známym časom prerušuje integráciu i terminálny úsek. Neplatný čas vylučuje celý profil. Odbery pred dávkou zostávajú v audite. Časy sa zoradia a duplicity sa odmietnu. Pri rovnakej maximálnej koncentrácii sa pre Tmax vyberá prvý čas, pre terminálnu fázu rozhoduje posledné maximum. Clast a Tlast patria poslednému použiteľnému kladnému meraniu.

## Nastavenia výpočtu

- **Počiatok.** Meranie v čase dávky má vlastný riadok. Pri extravaskulárnom podaní a infúzii možno doplniť nulu. Pri IV boluse bez merania v čase nula možno zadať C0, spätne ju extrapolovať z vhodnej klesajúcej dvojice alebo použiť prvú kladnú vzorku. Doplnená hodnota nemá riadok a nevstupuje do regresie.
- **Integrácia.** Lineárna metóda používa lichobežníky koncentrácie a súčinu času a koncentrácie. Logaritmicko-lineárna integruje exponenciálu medzi kladnými hodnotami. Kombinovaná metóda ju použije pri kladných klesajúcich hodnotách. Pri vhodnom nulovom konci sa v audite zaznamená lineárny postup.
- **Čiastkový interval a hranica.** Hranice zadajte v zvolenej jednotke času od dávky. Výpočet na hranici použije metódu daného úseku. Časová hranica obmedzí pozorované ukazovatele a terminálne body. Expozícia na hranici sa uvedie osobitne, ak je možné ju vypočítať. Pri porovnaní s hranicou sa zohľadní numerické zaokrúhľovanie pri odčítaní a prevode jednotiek. Výstup zachová pôvodné časy a riadky hárka.
- **Terminálna fáza.** Automatika porovná koncové úseky s aspoň tromi rôznymi časmi a kladnými koncentráciami. Záporná smernica logaritmu koncentrácie sa musí dať odlíšiť od nuly aj po zohľadnení zaokrúhľovania časov v hárku, prevodu na čas od dávky a výpočtu regresie. Ak nevyhovuje žiadny úsek, pozorovaná expozícia zostáva dostupná a terminálne odhady sú nedostupné. Pri rozdieloch upraveného R² najviac 10⁻¹² vyhrá najdlhší úsek. Manuálne riadky označte hodnotou TRUE alebo 1. Neplatný výber má stav nedostupného odhadu. Pri EV sa použijú riadky po poslednom maxime. Pri boluse môže posledné maximum vstúpiť do odhadu. Pri infúzii musia byť riadky striktne po konci infúzie aj po poslednom maxime. Vzorky odobraté počas infúzie alebo na jej konci zostávajú v pozorovanej expozícii.

## Výsledky

Zvoľte **Spustiť analýzu**. Každý profil má súhrnný riadok. Nedostupný ukazovateľ má prázdnu hodnotu a vysvetľujúci stav. Samostatné tabuľky obsahujú vzorky, výpočty intervalov, jednotky a kandidátov terminálneho odhadu.

Extrapolácia z pozorovanej koncentrácie používa nameranú Clast. Druhý výpočet používa odhadnutú koncentráciu v rovnakom čase. Každý uvádza vlastný príspevok a podiel extrapolovanej časti. Po EV podaní sa uvádza zdanlivý klírens CL/F a zdanlivý terminálny objem Vz/F. Pri intravenóznom podaní sú veličiny absolútne. Pri infúzii sa z AUMC∞/AUC∞ odčíta polovica trvania infúzie. Objem Vss používa upravený MRT, objem Vz používa λz.

Pred publikovaním vyberte cieľ a skontrolujte prípadné skrátenie výstupu. Po zmene zdroja znovu overte vstup a spustite analýzu.

## Príklady

Importujte CSV od bunky **A1** vrátane hlavičky a začiarknite **Prvý riadok obsahuje hlavičky**. Jednotky sú **h**, **mg/L** a **mg**. Označme k = ln 2/h.

| Príklad | Výber a nastavenia | Očakávané hodnoty |
|---|---|---|
| [EV s oneskorením](../assets/data/pk-nca/ev-lag.csv) | A1:B8, dávka 40, EV, lineárna integrácia, automatika | Cmax 8 mg/L pri 2 h, Clast 0,5 mg/L pri 6 h, AUCt 15,25 mg·h/L, AUMCt 42,5 mg·h²/L. Interval oneskorenia 1–2 h. |
| [IV bolus](../assets/data/pk-nca/iv-bolus.csv) | A1:B6, dávka 160, bolus, logaritmicko-lineárna, automatika, čiastkový interval 1–2 h | Meraná C0 je 16 mg/L. Čiastková AUC = 4/k, AUC∞ = 16/k. Obe extrapolácie sú rovnaké. Vz a Vss sú 10 L. |
| [IV infúzia](../assets/data/pk-nca/iv-infusion.csv) | A1:B7, dávka 80, trvanie 1 h, lineárna pri raste a logaritmická pri poklese, automatika | Cmax 8 mg/L pri 1 h. AUC∞ = 4 + 8/k a AUMC∞ = 4 + 8(1/k + 1/k²). Úprava MRT je −0,5 h. |
| [Preložené profily](../assets/data/pk-nca/interleaved.csv) | A1:F14, EV, lineárna, zoskupenie, čas v stĺpci 5, koncentrácia v stĺpci 6, identifikátory v stĺpcoch 1–4, dávka 40 | Poradie A, B, C. A má AUCt 7,625 mg·h/L (2 + 3 + 1,5 + 0,75 + 0,375) a λz = k. B má AUCt 4,5 mg·h/L a nedostupný terminálny odhad. C má duplicitný čas a nedostupné ukazovatele. |

Príklady znázorňujú softvérové výpočty pre jednotlivé dávky.

## Funkcie hárka {#funkcie-harka}

V [prehľade farmakokinetických funkcií](../udf/pharmacokinetics.md) nájdete všetkých 22 názvov a argumenty. Vzorce fungujú priamo v bunke Excelu s doplnkom pre Windows alebo s vývojovým doplnkom Office. Pracovná tabla môže zostať zatvorená. Používajte vždy jeden doplnok. Názvy funkcií a tokeny možností sa neprekladajú. Príklady používajú čiarky medzi argumentmi. Ak váš Excel používa bodkočiarku, nahraďte ňou aj čiarky pri vynechaných argumentoch.

### Vstupy a predvolené možnosti

- Zadajte rovnako dlhé jednostĺpcové polia času a koncentrácie bez hlavičiek. Časy sú čísla vyjadrené od času dávky nula. Koncentrácie a značky masky priraďte k zodpovedajúcim časom. BESHStatNG zoradí celé dvojice. Opakované časy po dávke sú neplatné.
- Skalárne vzorce používajú `(time, conc, [route], [integration], [term], [Tinf])`. Dávku vyžadujú iba `CL`, `Vd`, `CL_pre` a `Vd_pre` na tretej pozícii pred štyrmi možnosťami. Jednotky skalárnych funkcií sú h, mg/L a mg.
- Spôsob podania je `"EV"` (predvolené), `"BOLUS"` alebo `"INFUSION"`. Predvolená integrácia je `"LINEAR"`. Ďalšie možnosti sú `"LOG-LINEAR"` a `"LINEAR-UP/LOG-DOWN"`. Infúzia vyžaduje kladné trvanie. Pri skalárnej funkcii pre bolus zadajte kladné meranie v čase nula, ak výpočet závisí od počiatku.
- Pri automatickom výbere terminálnych bodov vynechajte argument alebo použite `"AUTO"`. Pri manuálnom výbere použite stĺpec s logickými hodnotami alebo číslami 0 a 1. Každý riadok musí mať značku. Nula alebo FALSE bod vynechá, jednotka alebo TRUE ho vyberie. Pôvodný počet bodov, napríklad `4`, nemožno použiť ako masku.
- Nulová koncentrácia je číslo. Prázdna bunka koncentrácie pri známom čase tvorí medzeru v profile. Integrácia medzeru nepreklenie. Prázdny čas, text namiesto koncentrácie (vrátane číselného či prázdneho textu) a chybná značka sú neplatné, ak ich hostiteľský Excel rozlišuje. Chyba vstupnej bunky sa prenesie, ak ju Excel odovzdá a podporuje jej návrat z funkcie.

### Identifikátor profilu a tabuľka ukazovateľov

```text
BESH.PK.NCA(time, conc, dose, route, [timeUnit], [concUnit], [doseUnit],
            [integration], [terminalMask], [infusionDuration], [ivOrigin],
            [suppliedC0], [lloq], [cutoff], [partialStart], [partialEnd])
BESH.PK.PARAMS(handle)
```

Zadajte dávku a spôsob podania. Predvolené jednotky sú h, mg/L a mg. Podporované jednotky času sú h, min, s a d. Jednotky koncentrácie sú mg/L, ug/mL, ng/mL, g/L a ug/L. Dávka môže byť v mg, g a ug. Výsledok používa normalizované jednotky h, mg/L a mg a ich kombinácie. Trvanie infúzie, časovú hranicu a obe hranice čiastkového intervalu zadajte vo zvolenej jednotke času od dávky. Zadanú C0 a dolnú hranicu kvantifikácie (`lloq`) uveďte v jednotke koncentrácie. Ak použijete čiastkový interval, zadajte obe jeho hranice.

Predvolený počiatok bolusu je `"MEASURED"`. Ak meranie v čase nula chýba, zvoľte `"SUPPLIED"` s kladnou hodnotou C0, `"BACK-EXTRAPOLATE"` alebo `"FIRST-SAMPLE"`. Posledné dve možnosti využívajú vhodné merania. Dopočítaná C0 nemôže nahradiť meranie v čase nula. EV a infúzia používajú bežné pravidlá pre počiatok.

Nameraná nula v čase podania IV bolusu zostáva v audite, ale nemožno ju použiť na výpočet expozície od času dávky. Funkcia `NCA` a skalárne výsledky závislé od tejto expozície vrátia `#NUM!`. Maximum, posledná použiteľná vzorka a terminálny pokles zostávajú dostupné, ak ich možno odhadnúť. V správe možno vyhodnotiť aj čiastkový interval po dávke, ak ho údaje pokrývajú.

`NCA` vráti nepriehľadný identifikátor vyhodnoteného profilu. Odkazom na jeho bunku vo funkcii `PARAMS` zobrazíte tabuľku **Endpoint | Value | Unit | Status | Tail** bez opakovania odhadu. Výsledky si zachovávajú plnú presnosť. Stĺpec **Tail** rozlišuje pozorovanú a odhadnutú poslednú koncentráciu. Nedostupné hodnoty vyzerajú ako prázdne bunky, môžu však obsahovať prázdny text. Stĺpec **Status** uvádza dôvod. Skutočná nula zostáva číslom. Názvy ukazovateľov, jednotky a stavové kódy sa neprekladajú. Vd je terminálny objem Vz. Pri EV sa klírens a objem označujú CL/F a Vz/F, keďže biologická dostupnosť F nie je známa. Vss sa uvádza pri vhodných IV výsledkoch. `MRTt` je pomer pozorovaných momentov. Pri infúzii sa pri extrapolovaných hodnotách MRT odpočíta polovica trvania.

Zmena vstupu prepočíta vzorec aj prepojenú tabuľku. Identifikátor vložený ako hodnota sa nemení a patrí do relácie zošita, ktorý ho vytvoril. Ak chcete overiť skopírovaný identifikátor, znova potvrďte vzorec `PARAMS` odkazujúci na kópiu a počkajte na výsledok. Po vypršaní identifikátora, reštarte doplnku alebo opätovnom otvorení zošita prepočítajte bunku `NCA` a ponechajte na ňu odkaz z `PARAMS`. Vo Windows starý identifikátor prestane platiť aj po zrušení zatvárania zošita. Po návrate do stále otvoreného zošita a dokončení kontroly zatvorenia stlačte v bunke `NCA` klávesy F2 a Enter. Ak vzorec stále vracia `#N/A`, prepnite do iného zošita a späť, aby sa spustila nová kontrola. Potom vzorec `NCA` znova potvrďte. Pri chybe `#SPILL!` odstráňte prekážku alebo presuňte vzorec `PARAMS` na voľné miesto.

| Výsledok | Význam |
|---|---|
| `#VALUE!` | Neplatný tvar alebo typ argumentu, neznáma jednotka či možnosť, chybná maska alebo nekompatibilný identifikátor. |
| `#NUM!` | Neplatný číselný rozsah, dávka, trvanie či hranice, pretečenie alebo prekročený limit. |
| `#N/A` | Nedostupný ukazovateľ alebo cudzí či neplatný identifikátor. Platný pozorovaný profil môže vrátiť identifikátor aj bez preukázaného terminálneho poklesu. |
| `#SPILL!` | Excel nemôže umiestniť celé pole výsledkov. |

### Príklady vzorcov v hárku

Každý súbor CSV importujte samostatne od bunky **A1** vrátane hlavičiek. Vo vzorcoch použite iba dátové riadky. Adresy sú uvedené pri príkladoch.

**Lineárna integrácia po EV a prepočet.** Importujte [EV s oneskorením](../assets/data/pk-nca/ev-lag.csv). Do C2:C4 vložte 0 a do C5:C8 vložte 1. Zvolíte štyri merania po maxime.

```excel
=BESH.PK.AUCt(A2:A8,B2:B8)
=BESH.PK.Lambdaz(A2:A8,B2:B8,"EV","LINEAR",C2:C8)
=BESH.PK.CL(A2:A8,B2:B8,40,"EV","LINEAR",C2:C8)
```

Prvý výsledok je 15,25 mg·h/L. Terminálna rýchlostná konštanta je ln(2) za hodinu. Zmeňte B8 z 0,5 na 0,25. AUCt sa prepočíta na 15,125 mg·h/L. Pred ďalším použitím príkladu obnovte pôvodnú hodnotu B8.

**Bolus a prepojená tabuľka.** Importujte [IV bolus](../assets/data/pk-nca/iv-bolus.csv). Do D2 zadajte 160. Nasledujúce vzorce vložte do E2 a G2. Od bunky G2 ponechajte voľné miesto na rozliatie. Pri manuálnom výbere vložte TRUE alebo 1 do celého C2:C6 a vynechaný argument za `"LOG-LINEAR"` nahraďte odkazom `C2:C6`.

```excel
=BESH.PK.NCA(A2:A6,B2:B6,D2,"BOLUS","h","mg/L","mg","LOG-LINEAR",,,"MEASURED",,,,1,2)
=BESH.PK.PARAMS(E2)
```

Pre k = ln(2) je Tmax číselná 0, AUCt je 15/k, AUMCt je 15/k² − 4/k a AUC∞ je 16/k. Čiastková AUC za 1–2 h je 4/k. Oba odhady chvosta sa zhodujú, MRT∞ = 1/k a Vz = Vss = 10 L. Skalárny vzorec `=BESH.PK.AUCt(A2:A6,B2:B6,"BOLUS")` použije lineárnu integráciu a vráti 22,5 mg·h/L.

**Konštantná infúzia.** Importujte [IV infúziu](../assets/data/pk-nca/iv-infusion.csv). Zadajte `=BESH.PK.MRTi(A2:A7,B2:B7,"INFUSION","LINEAR-UP/LOG-DOWN",,1)`. Pre infúziu trvajúcu 1 h je AUC∞ = 4 + 8/k a AUMC∞ = 4 + 8(1/k + 1/k²) pri pozorovanej Clast. MRTi je ich pomer AUMC∞/AUC∞ znížený o 0,5 h.

**Nedostupný terminálny pokles.** Importujte [EV bez preukázaného terminálneho poklesu](../assets/data/pk-nca/ev-unresolved.csv). Vložte 0 do C2:C3 a 1 do C4:C6. Do E2 zadajte `=BESH.PK.NCA(A2:A6,B2:B6,40,"EV",,,,"LINEAR",C2:C6)` a do G2 `=BESH.PK.PARAMS(E2)`. AUCt je 1,25 mg·h/L a AUMCt je 0,21 mg·h²/L. Stav terminálneho poklesu je `unresolved-terminal-decline`. Tabuľka pre nedostupné hodnoty extrapolácie ukáže vizuálne prázdne bunky. `=BESH.PK.AUCi(A2:A6,B2:B6,"EV","LINEAR",C2:C6)` vráti `#N/A`.

### Prechod z pôvodných príkladov PKSolver

Obrázok 5 na strane 312 ukazuje príklad EV so 14 riadkami a štyrmi terminálnymi bodmi. Používa dva rozsahy (A2:A15 a B2:B15) a počet z B20. Pri klírense a objeme umiestňuje B20 pred dávku v B17. Ak chcete v BESHStatNG označiť tie isté štyri časy, vložte 0 do C2:C11 a 1 do C12:C15. BESHStatNG vzorec má tvar `=BESH.PK.CL(A2:A15,B2:B15,B17,"EV","LINEAR",C2:C15)`. Príklady ukazujú poradie argumentov v článku. Úplné pôvodné signatúry, predvolené možnosti, konverzie a spracovanie chýb nie sú známe. [Zhang a kol., obrázok 5](https://doi.org/10.1016/j.cmpb.2010.01.007)

V tabuľke `T,C` označujú pôvodné rozsahy času a koncentrácie, `n` pôvodný počet terminálnych bodov a `d` dávku. `P` je signatúra BESHStatNG `(time, conc, [route], [integration], [term], [Tinf])`. `D` je `(time, conc, dose, [route], [integration], [term], [Tinf])`. Pri všetkých 20 vzorcoch sú predvolené EV, LINEAR, automatický výber terminálnej fázy a jednotky h, mg/L a mg. Funkčné príklady používajú súbor **IV bolus**, čas a koncentráciu v A2:B6, päť jednotiek v C2:C6 a dávku 160 v D2.

| Pôvodný príklad | Signatúra BESHStatNG | Výpočet alebo zmena argumentov | Funkčný vzorec |
|---|---|---|---|
| `PK_Cmax(T,C)` | `BESH.PK.Cmax` · P | Namerané maximum. | `=BESH.PK.Cmax(A2:A6,B2:B6,"BOLUS")` |
| `PK_Tmax(T,C)` | `BESH.PK.Tmax` · P | Prvý čas nameraného maxima. | `=BESH.PK.Tmax(A2:A6,B2:B6,"BOLUS")` |
| `PK_Clast(T,C)` | `BESH.PK.Clast` · P | Posledná kvantifikovateľná koncentrácia. | `=BESH.PK.Clast(A2:A6,B2:B6,"BOLUS")` |
| `PK_Tlast(T,C)` | `BESH.PK.Tlast` · P | Čas poslednej kvantifikovateľnej vzorky. | `=BESH.PK.Tlast(A2:A6,B2:B6,"BOLUS")` |
| `PK_AUCt(T,C)` | `BESH.PK.AUCt` · P | Pozorovaná expozícia. Predvolené sú lichobežníky. | `=BESH.PK.AUCt(A2:A6,B2:B6,"BOLUS")` |
| `PK_AUMCt(T,C)` | `BESH.PK.AUMCt` · P | Prvý moment pozorovaní. Predvolené sú lichobežníky. | `=BESH.PK.AUMCt(A2:A6,B2:B6,"BOLUS")` |
| `PK_MRTt(T,C)` | `BESH.PK.MRTt` · P | Pomer AUMCt/AUCt z pozorovaní. | `=BESH.PK.MRTt(A2:A6,B2:B6,"BOLUS")` |
| `PK_Lambdaz(T,C,n)` | `BESH.PK.Lambdaz` · P | Namiesto počtu použite masku riadkov. | `=BESH.PK.Lambdaz(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_Thalf(T,C,n)` | `BESH.PK.Thalf` · P | Používa kvalifikovanú λz. | `=BESH.PK.Thalf(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_AUCi(T,C,n)` | `BESH.PK.AUCi` · P | Extrapolácia začína nameranou Clast. | `=BESH.PK.AUCi(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_AUMCi(T,C,n)` | `BESH.PK.AUMCi` · P | Moment extrapolácie používa nameranú Clast. | `=BESH.PK.AUMCi(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_MRTi(T,C,n)` | `BESH.PK.MRTi` · P | Chvost z nameranej Clast. Pri infúzii sa odčíta polovica trvania. | `=BESH.PK.MRTi(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_CL(T,C,n,d)` | `BESH.PK.CL` · D | Tretia je dávka, maska je neskôr. Pri EV sa vráti CL/F. | `=BESH.PK.CL(A2:A6,B2:B6,D2,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_Vd(T,C,n,d)` | `BESH.PK.Vd` · D | Tretia je dávka, maska je neskôr. Terminálny Vz alebo pri EV Vz/F. | `=BESH.PK.Vd(A2:A6,B2:B6,D2,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_Clast_pre(T,C,n)` | `BESH.PK.Clast_pre` · P | Odhadnutá koncentrácia v rovnakom Tlast. | `=BESH.PK.Clast_pre(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_AUCi_pre(T,C,n)` | `BESH.PK.AUCi_pre` · P | Extrapolovaná expozícia z odhadnutej Clast. | `=BESH.PK.AUCi_pre(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_AUMCi_pre(T,C,n)` | `BESH.PK.AUMCi_pre` · P | Prvý moment extrapolácie z odhadnutej Clast. | `=BESH.PK.AUMCi_pre(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_MRTi_pre(T,C,n)` | `BESH.PK.MRTi_pre` · P | Chvost z odhadnutej Clast s korekciou pre infúziu. | `=BESH.PK.MRTi_pre(A2:A6,B2:B6,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_CL_pre(T,C,n,d)` | `BESH.PK.CL_pre` · D | Tretia je dávka, maska je neskôr. Klírens z odhadnutého chvosta. | `=BESH.PK.CL_pre(A2:A6,B2:B6,D2,"BOLUS","LOG-LINEAR",C2:C6)` |
| `PK_Vd_pre(T,C,n,d)` | `BESH.PK.Vd_pre` · D | Tretia je dávka, maska je neskôr. Terminálny objem z odhadnutého chvosta. | `=BESH.PK.Vd_pre(A2:A6,B2:B6,D2,"BOLUS","LOG-LINEAR",C2:C6)` |
