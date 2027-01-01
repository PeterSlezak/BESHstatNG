# Bodový graf s posunom

[English instructions](jitter-plot.md)

V ponuke **Grafika** vyberte **Bodový graf s posunom**. Graf znázorní jednotlivé merania v jednej alebo viacerých skupinách na spoločnej stupnici. Excel vytvorí upraviteľný **bodový graf XY** s kruhovými značkami.

## Vstup a možnosti

V **Excel-DNA** vyberte vstupné rozsahy a hlavičky na karte **Údaje** v časti **Vstup**. Pri zoskupení podľa stĺpca vyberte celý blok v poli **Merania**. Pri zoskupení podľa ID vyberte aj rozsah v poli **ID skupín** nad poľom **Merania**. V časti **Výstup** môžete vybrať **Nový hárok** (predvolené), **Nový zošit** alebo **Vybraný rozsah**. Pri vybranom rozsahu označte prvú bunku výstupu pomocou poľa vedľa tejto voľby. Karta **Možnosti** obsahuje nastavenia grafu a voľbu **Iba tabuľky**. Tlačidlá **Vypočítať**, **Obnoviť** a **Pomocník** sú pod oboma kartami.

- **Zoskupiť podľa stĺpca**. Vyberte jeden stĺpec alebo obdĺžnikový blok stĺpcov. Skupiny sa zobrazia zľava doprava. Prázdne bunky a nepoužiteľné hodnoty sa vynechajú samostatne v každom stĺpci.
- **Zoskupiť podľa ID**. Vyberte jeden stĺpec meraní a jeden stĺpec ID. Oba musia začínať a končiť v rovnakých riadkoch toho istého hárka. Neúplný alebo neplatný pár sa vynechá celý. Poradie skupín určuje prvý použiteľný pár. Číselné a textové ID sa rozlišujú, rovnako ako veľké a malé písmená.
- **Hlavičky**. Pri automatickom rozpoznávaní je neprázdny text v prvom riadku hlavičkou, aj keď vyzerá ako číslo. Skutočná číselná bunka sa vykreslí. Pri zoskupení podľa ID rozhoduje prvá bunka meraní. Použite **Prvý riadok obsahuje hlavičky** alebo **Bez hlavičiek**, ak chcete pravidlo určiť priamo. Ak hlavička chýba, názov skupiny tvorí písmeno stĺpca.
- **Posun bodov** je predvolené rozloženie a rozloží aj navzájom rôzne hodnoty. **Vycentrované stĺpce bodov** rozložia iba presne rovnaké hodnoty, v poradí vstupu. Rovnaký krok platí pre všetky skupiny, takže menší počet zhodných hodnôt zaberá kratší úsek.
- **Zvislá** orientácia je predvolená. Skupiny sú dole, merania na osi Y. Pri vodorovnej orientácii sú skupiny vľavo a merania na osi X. Rozpätie posunu je 0 až 0,45 a predvolená hodnota je 0,25. Nula umiestni body do stredu skupiny. Posun nemá význam ďalšieho merania. Pri prekrývaní použite menšie značky alebo väčší graf.
- **Vzhľad**. Predvolená je paleta Tableau 10, značky s veľkosťou 5 bodov, mriežka stupnice meraní a názov metódy ako nadpis. Zobrazenie veľkostí vzoriek je voliteľné. Predvolená veľkosť je 720 × 440. Tlačidlo **Obnoviť** vráti predvolené hodnoty.

## Príklady

1. Stiahnite [centered-stacks.csv](../assets/data/jitter-plot/centered-stacks.csv) a vložte ho od bunky **A1**. Vyberte **A1:A8**, zoskupenie podľa stĺpca, vycentrované stĺpce bodov a vodorovnú orientáciu. Zadajte rozpätie **0,30**. Štyri merania 10 majú súradnice skupiny 0,7, 0,9, 1,1 a 1,3. Dve merania 20 majú 0,9 a 1,1 a meranie 30 má 1,0. Pri zvislej orientácii sa osi vymenia. Pri frekvenciách zadajte jeden riadok na každú udalosť.
2. Vložte [grouped-long.csv](../assets/data/jitter-plot/grouped-long.csv) od bunky **A1**. Vyberte ID **A1:A8** a merania **B1:B8**. Zvoľte zoskupenie podľa ID, posun bodov a zvislú orientáciu. Skupiny v poradí Z, A, M obsahujú hodnoty (1, 3), (10, 12, 14) a (−4, 0). Súbor [grouped-wide.csv](../assets/data/jitter-plot/grouped-wide.csv) v **A1:C4** dá ten istý graf pri zoskupení podľa stĺpca.

## Upraviteľné súradnice

Tabuľka skupín uvádza ID, názov a počet zachovaných meraní. Tabuľka bodov obsahuje zdrojovú bunku, pôvodné meranie, posun a upraviteľné stĺpce **X grafu** a **Y grafu**. V Exceli zvoľte **Vybrať údaje → Upraviť** a skontrolujte prepojené rozsahy radu. Úpravou jednej súradnice presuniete príslušný bod. Obnovením bunky vrátite pôvodnú polohu. Pri zmene zdrojových meraní, ID alebo možností spustite výpočet znova.

Excel-DNA používa prepojené názvy skupín, ak sa zmestia a Excel ich podporuje. Pri číselnej legende sú na osi celočíselné ID skupín. Podľa ID nájdete názov v legende alebo v tabuľke skupín. Úspešný výpočet nevyžaduje potvrdenie ani pri číselnej legende či pri voľbe Iba tabuľky. Upraviteľný graf v hárku Office používa tieto ID. Pred zápisom skontrolujte prepojené rozsahy a rozmery. Ak potrebujete len kontrolné tabuľky, zvoľte **Iba tabuľky**.

## Zmena veľkosti, uloženie a export grafu

V Office môžete zmeniť šírku a výšku grafu alebo obnoviť predvolenú veľkosť. Obrázok zobrazuje názvy skupín na osi alebo obsahuje legendu s číselnými ID. Ak sa obrázok nezmestí, zväčšite šírku alebo výšku. Môžete tiež spustiť analýzu s menším počtom skupín. Tabuľky zostanú dostupné a upraviteľný graf môžete zapísať, ak ho Excel podporuje. Po zmene veľkosti znova skontrolujte cieľ zápisu. Vloženie obrázka do hárka vyžaduje samostatný súhlas, ak je táto možnosť dostupná.

V Office môžete stiahnuť obrázok ako SVG, PNG alebo rastrové PDF. V Excel-DNA vyberte graf v hárku a použite [export grafu](../export-chart.md). Ak chcete zachovať upraviteľný graf, uložte zošit spolu s prepojenou tabuľkou bodov. Graf presuniete potiahnutím jeho okraja. Ak chcete odstrániť iba graf, vyberte jeho okraj a stlačte Delete. Tabuľku bodov ponechajte, ak chcete zachovať upraviteľné súradnice a pôvodné hodnoty.

Ďalšie možnosti zobrazenia skupín opisuje [Husľový graf](violin-plot.md).
