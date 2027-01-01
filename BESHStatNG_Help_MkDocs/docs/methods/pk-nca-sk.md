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
