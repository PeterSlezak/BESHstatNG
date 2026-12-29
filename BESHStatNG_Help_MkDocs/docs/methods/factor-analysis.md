# Factor Analysis

Factorability output includes the determinant, KMO, Bartlett statistic, degrees of freedom and p-value, and RMSR. Blank cells indicate unavailable statistics. Windows UDFs may format a small p-value as text while the fitted result retains the numeric probability. Factor scores preserve source row order, and communalities preserve variable order.

Open **Factor Analysis** under **Multivariate Analysis** in the Office development pane or on the Excel for Windows ribbon. Both use the shared factor model. The defaults are the correlation matrix, Principal Axis, squared multiple correlations, error on missing values, two fixed factors, Varimax with Kaiser normalization, regression scores, 250 iterations and tolerance `1e-6`.

**Rows, factors and output.** The new Windows workbook contains `Data` followed by `Factor analysis results`. The Office report includes the source data and fitted tables in its chosen worksheet destination. The source data show all imported rows and their physical worksheet numbers under `OriginalRow`. After listwise deletion, the score table's `Observation` column identifies the retained worksheet rows in source order. Loading and score-coefficient rows follow the selected variable order. Factor-correlation and rotation-transform matrices use factors on both axes. Factor-analysis source data have no separate `RowLabel` column.

**Includes:** Exploratory factor analysis on correlation or covariance matrix, extraction methods (principal axis, maximum likelihood, generalized least squares, image, alpha, and principal-components style extraction for comparison), retention by fixed count / eigenvalue cutoff / cumulative variance, rotations (none, varimax, quartimax, equamax, promax), regression or Bartlett scores, factorability diagnostics (KMO, per-variable MSA, Bartlett's test, anti-image matrix, determinant), residual diagnostics, scree plot, and 2D/3D loading plots.  
**Purpose:** Discover lower-dimensional latent structure behind correlated numeric variables and summarize the common variance they share.

---

<a id="review-inputs-in-the-office-development-pane"></a>

## Office development task pane

Enter or pick one worksheet rectangle and indicate whether its first row contains headings. With no range entered, the pane can use the current selection. Choose numeric variables in the order you want them analysed. Number the positions within the rectangle from 1 to distinguish variables whose headings match. An empty list selects all columns in worksheet order. A blank numeric cell follows the missing-value policy. Worksheet errors and invalid text require correction. Numeric zero is a value. Listwise deletion excludes the entire incomplete observation and reports its physical worksheet row. Both matrix choices require at least three complete observations and positive finite sample variance for every selected variable.

Choose **Validate inputs** to inspect the workbook, sheet, range, selected variables, complete observations and requested options. This action leaves worksheet cells, charts and the Output allowance untouched. Choose **Run analysis** to fit the model. The pane checks the inputs again. Review and confirm any truncated prefix of complete worksheet rows, or raise Input and acquire it again. Run again after changing the source or options. **Multivariate results** shows the captured workbook name or **Unavailable**, source worksheet and range, admitted dimensions, excluded rows and fit warnings.

Choose Principal Components, Principal Axis, Maximum Likelihood, Generalized Least Squares, Image Factoring or Alpha Factoring. Principal Components uses the full matrix and disables the initial communalities. Image Factoring obtains its initial communalities from the image calculation. With the other common-factor methods, select squared multiple correlations or the full diagonal. Enter a fixed whole count, an eigenvalue threshold or a cumulative percentage. The inactive fields are ignored. The initial values for the latter two choices are `1` and `70` (70%). The initial spectrum determines the dynamic count. The fitted report gives the retained count and distinguishes it from numerical rank. A requested or resolved count may exceed what the chosen method and data can support. See [the GLS domain and qualification](#3-generalized-least-squares-gls) for its fit-dependent bounds.

The effective rank of the working matrix counts its numerically resolved directions on the selected correlation or covariance scale. It is determined during fitting and stays the same when you only change the score method. A fixed count above the effective rank is refused. Entering exactly 100% for cumulative variance selects all qualified working-matrix directions, which can be fewer than the number of variables. Extraction can have an additional limit when it uses a reduced matrix with fewer resolved positive directions. **Validate inputs** still checks the selection and options. **Run analysis** checks numerical rank, extraction and score availability.

Kaiser normalization applies to Varimax, Quartimax, Equamax and the initial orthogonal step of Promax. Promax alone uses the power, initially 4. None leaves the rotation controls inactive. A fit that retains one factor bypasses any requested rotation, with zero rotation iterations and identity transformation and factor correlation. This applies to fixed and dynamic retention. Read extraction and rotation status separately. An iteration cap can leave valid partial results when the model supplies them. A refused fit has no fitted report. Select **None** to omit the score and coefficient tables. When a requested score model cannot be resolved, the fitted tables remain available and the report gives a separate score availability reason.

### Fitted report and worksheet charts

The report includes the analyzed matrix, the initial spectrum and retention, determinant, KMO, per-variable MSA, Bartlett's statistic, degrees of freedom and p-value, anti-image results, communalities and uniquenesses, unrotated and rotated results, rotation transform, reproduced and residual matrices and RMSR where available. Promax supplies a pattern matrix \(P\), a factor-correlation matrix \(\Phi\) and a structure matrix \(P\Phi\). The fitted common covariance is \(P\Phi P^{\mathsf T}\) on the working scale. With an orthogonal rotation, \(\Phi\) is the identity and pattern and structure coincide.

An overall KMO or per-variable MSA with a zero denominator is unavailable. An independent variable can have an unavailable MSA while the remaining variables and the overall statistic are available. Bartlett’s test of sphericity requires a qualified positive-definite correlation matrix and an eligible effective sample. A singular matrix reports a zero determinant when singularity is established, and leaves both the statistic and p-value blank. Nominal degrees of freedom can still be displayed. Eligible inference uses the log-determinant and the upper tail of the chi-square distribution. Bartlett factor scores are a separate calculation.

The scree chart uses each initial eigenvalue's percentage of total working variance. The Office 2D loading chart uses the first two eligible factor columns of the pattern matrix and labels points by variable. Compare its coordinates to the rotated pattern table, especially for Promax. Use the table or the linked helper range when labels or points overlap. The Office pane has no 3D loading chart. Windows offers its existing 2D and 3D loading plots when the fitted directions support them.

The Office Input and Output allowances each start at 100,000 positions. Windows Excel-DNA starts with unlimited worksheet allowances. The portable fit allows up to 128 selected variables (64 for GLS), 250,000 admitted positions and an estimated 450,000 positions for the full report. Transfer can impose additional limits. In Office, choose **Write results** and review the destination proposal. Tables and complete chart helper ranges share one Output allowance. Review any table prefix and omitted charts before confirming. Editable charts refer to their worksheet helper cells. When a static image is allowed and used, it uses the pane preview's coordinates and layout. If Output is too small, increase it and write the retained result again without refitting. Keep the helper cells with an editable chart, and confirm its dependencies before removing either. [Cell limits](../global-settings.md#cell-limits)

### Worked input and score rows

For a quick check, enter the following in `C12:D17` and leave `D15` blank.

| Worksheet row | Reading | Reading |
| --- | ---: | ---: |
| 13 | 0 | 2 |
| 14 | 1 | 4 |
| 15 | 2 | |
| 16 | 4 | 1 |
| 17 | 5 | 7 |

Treat row 12 as headings, select positions `2,1` and use listwise deletion. The summary has two selected variables in column D, then C order, with four complete observations and row 15 excluded. To fit this small example, choose **Correlation matrix**, **Principal Components**, **Fixed count** 1, **None** for rotation and **Regression** scores. The result retains source rows 13–17 in Data, including the blank at D15 and the zero at C13. The score row identifiers are 13, 14, 16 and 17. Repeat with error on missing to see the D15 input issue, then restore listwise deletion.

### Worked spectrum example

[Download the factor spectrum example](../assets/data/multivariate-controls/factor-spectrum.csv). Import the CSV with a decimal point in the source format. Place it at A1 and select `A1:D9` with headings. Use **Correlation matrix**, **Principal Components**, **None** for rotation and **Regression** scores. Try **Fixed count** 2, **Eigenvalue cutoff** 1 and **Cumulative variance** 70%. All three retain two factors. The correlation matrix has independent blocks with off-diagonal correlations 0.8 and 0.6. The four initial eigenvalues are 1.8, 1.6, 0.4 and 0.2. The scree values are 45%, 40%, 10% and 5%. Two factors explain 85% of total variance.

Up to one sign choice per factor, the first two variables have unrotated loadings \((\sqrt{0.9},0)\), and the last two have \((0,\sqrt{0.8})\). Check the same signs in scores, coefficients and plotted coordinates. The correlation determinant is 0.2304, overall KMO and all four MSAs are 0.5, and Bartlett's test has 6 degrees of freedom. There is 2D loading output for this two-factor fit. For a one-factor comparison select fixed count 1. The scree still uses all four eigenvalues.

For a covariance comparison, keep two components and choose **Promax** with power 4. Fit the original measurements and a copy multiplied by 20. Both fits have unit factor correlations on the diagonal and approximately zero off-diagonal correlation for these independent blocks. After aligning factor signs and order, the pattern loadings grow by 20 and regression scores agree. With fixed count 1 and Promax requested, the report shows zero rotation iterations and the unrotated loadings.

### Worked signed extraction example

[Download the signed principal-axis example](../assets/data/multivariate-controls/factor-signed-axis.csv). Import it with decimal points at A1 and select A1:D9 with headings. Use **Correlation**, **Principal Axis**, **Squared multiple correlations**, fixed one factor, no rotation and tolerance `1e-6`. The initial eigenvalues are 1.12, 1.10, 1.08 and 0.70. The first reduced matrix has a negative eigenvalue near −0.26236. The retained loadings approach `(−0.2, −0.2, +0.2, +0.2)` up to one global sign. The X1/X2 loading product is about +0.04 and X1/X3 is about −0.04. Each limiting communality is about 0.04.

### Worked singular regression-score example

[Download the duplicate-variable example](../assets/data/multivariate-controls/factor-singular-scores.csv). Put the two `Reading` headings and `Third` at C12:E12 as ordinary worksheet cells and select C12:E21 with headings. Keep the two identical measurement columns. Choose **Correlation**, **Principal Components**, fixed one factor, **Regression** and **None** for rotation. Promax requested with this count also bypasses rotation. The working matrix has rank two. In the orientation with positive loadings on both Reading columns, the loadings are (1, 1, 0), the score coefficients are (0.5, 0.5, 0), and the nine scores equal the first Reading column. A global sign change applies to all loadings, coefficients and scores together. Scores have sample variance 1. The zero in the final score at worksheet row 21 is numeric.

The determinant is numeric zero. KMO and Bartlett’s sphericity statistic and p-value are unavailable, and nominal Bartlett degrees of freedom are 3. Regression scores are available because the retained loading is estimable on the working matrix, independently of sphericity diagnostics. For the covariance variant, double the second Reading column first. The loadings are (1, 2, 0) in the positive orientation, the minimum-norm coefficients on that scale are (0.2, 0.4, 0), and the scores are the same.

Insert a row at worksheet row 17, leave its Third cell blank, and select C12:E22 with **Listwise deletion**. Enter variable positions `3,2,1`. For correlation, expect coefficients (0, 0.5, 0.5) up to the common factor sign. The source data include the inserted row, while observation scores keep physical rows 13–16 and 18–22. The final numeric zero now belongs to row 22.

### Worked effective-rank example

[Download the dependent-variable example](../assets/data/multivariate-controls/factor-rank-relation.csv). Import it at C12 and select C12:F20 with headings. The columns use all eight combinations of signs \(a,b,c\). They are \(X_1=a\), \(X_2=b\), \(X_3=a+b\) and \(X_4=a+c\). The working correlation matrix has rank 3. Use **Correlation**, **Principal Axis**, **One**, fixed one factor, no rotation, 250 iterations and tolerance `1e-6`. Compare **Regression**, **Bartlett** and **None**. The fitted rank and loadings agree. Regression scores are unavailable for this principal-axis direction, and the fitted tables remain available. Bartlett scores are available for this example under their separate eligibility rule. With **None**, scores were not requested.

With **Principal Components** inside Factor Analysis and **None** for scores, fixed three is eligible. Fixed four is refused during fitting even if the input review succeeds. Restore fixed three to recover. On a copy, add \(X_1 X_2\) to \(X_3\) in each row. The columns now span \(a,b,c,ab\), so the working rank is 4 and fixed four is eligible with Principal Components.

On the original four columns, keep the correlation matrix and Principal Components. Choose **Cumulative variance** and enter `100`. The selected and fitted counts are both 3. Repeat with the variables ordered X2, X3, X1, X4. Changing the variable order preserves the rank and the retained count. The requested percentage remains 100%. The dependent direction has no additional resolved variance.

<a id="faktorova-analyza-office"></a>

### Slovenský postup v paneli Office

Otvorte **Viacrozmerná analýza → Faktorová analýza**. Vyberte obdĺžnikovú oblasť a uveďte, či prvý riadok obsahuje hlavičky. Stĺpce počítajte od 1 v označenej oblasti. Poradie čísel určuje poradie premenných aj pri rovnakých hlavičkách. Prázdny zoznam použije všetky stĺpce. Nula je platná hodnota. Pri **Vynechaní neúplných riadkov** sa vynechá celé neúplné pozorovanie. Chybnú bunku hárka alebo neplatný text opravte. Každá premenná musí mať kladný konečný výberový rozptyl a výpočet vyžaduje aspoň tri úplné pozorovania.

Tlačidlo **Overiť vstupy** zobrazí zdroj, premenné, úplné pozorovania a vynechané riadky. Tlačidlo **Spustiť analýzu** opäť skontroluje údaje a vypočíta model. Pri skrátenom vstupe skontrolujte a potvrďte prvé úplné riadky alebo zvýšte limit **Vstup** a načítajte údaje znova. Po zmene údajov alebo možností spustite výpočet s aktuálnym výberom. Ak názov zdrojového zošita nemožno získať, výsledok uvádza **Nedostupné**.

Predvolené sú korelačná matica, **Hlavné osi**, štvorce viacnásobných korelácií, chyba pri chýbajúcej hodnote, dva faktory, Varimax s Kaiserovou normalizáciou, regresné skóre, 250 iterácií a tolerancia `1e-6`. Na porovnanie použite **Hlavné komponenty**, maximálnu vierohodnosť, zovšeobecnené najmenšie štvorce (GLS), obrazovú alebo alfa faktorovú analýzu. Počet faktorov vyberte priamo, hranicou vlastnej hodnoty (predvolené 1) alebo kumulatívnym rozptylom (predvolené 70 %). Hlavné komponenty používajú celú maticu a pri obrazovej analýze sa počiatočné komunalitné odhady určujú z obrazovej matice. Kaiserova normalizácia patrí k ortogonálnemu kroku rotácie. Exponent má význam iba pri Promaxe a predvolená hodnota je 4.

Vo **Výsledkoch viacrozmernej analýzy** porovnajte spektrum, hodnosť, ponechané faktory, diagnostiku a stav extrakcie a rotácie. Zastavenie na limite iterácií označuje nedokončenú konvergenciu. GLS používa spoločné kovariančné kritérium s Choleského rozkladom a hranicou jedinečnosti \(10^{-8}S_{ii}\). Vyžaduje 2 až 64 premenných, kladne definitnú pracovnú maticu s odhadom podmienenosti najviac \(10^{12}\), menej faktorov než premenných a nezáporné nominálne stupne voľnosti. Spolu posúďte účelovú funkciu, projektovaný gradient, spektrálny odstup, testovanú krivosť a dôvod zastavenia. Samotné nominálne stupne voľnosti nepreukazujú identifikáciu modelu.

Efektívna hodnosť pracovnej matice je počet jej numericky rozlíšených smerov. Pri rovnakej korelačnej alebo kovariančnej matici sa zmenou metódy skórovania nemení. Pevný počet faktorov väčší ako hodnosť sa pri výpočte odmietne. Pri presnej hodnote 100 % voľba **Kumulatívny rozptyl** použije všetky numericky rozlíšené smery pracovnej matice. Pri cieli pod 100 % ponechá najmenší počet rozlíšených smerov potrebný na dosiahnutie cieľa v medziach numerického zaokrúhľovania. Pri extrakcii z redukovanej matice sa môže osobitne uplatniť nižší počet kladných rozlíšených smerov. **Overiť vstupy** skontroluje údaje a voľby. **Spustiť analýzu** posúdi aj hodnosť, extrakciu a dostupnosť skóre.

Pri Promaxe je matica štruktúry \(P\Phi\), kde \(P\) je vzorová matica záťaží a \(\Phi\) korelačná matica faktorov. Spoločná kovariancia je \(P\Phi P^{\mathsf T}\). Pri voľbe **Bez skóre** sa vynechajú skóre aj ich koeficienty. Nedostupné Bartlettovo skóre sa odlíši od nuly. Stĺpec `OriginalRow` zachová pôvodné riadky a skóre uvádza ponechané riadky v poradí zdroja.

Hlavné osi aj alfa extrakcia používajú vlastné hodnoty redukovanej matice so znamienkom. Záťaže sa odvodia z numericky rozlíšených kladných smerov. Nedostatok takých smerov alebo nerozlíšené spektrum vedie k odmietnutiu výpočtu. Ortogonálne rotácie používajú kritérium Orthomax s parametrom 1 pre Varimax, 0 pre Quartimax a polovicou počtu faktorov pre Equamax. Promax vyžaduje rozlíšenú transformáciu a korelačnú maticu faktorov s jednotkami na diagonále. Ak zostane jeden faktor, rotácia sa vynechá pri pevnom aj dynamickom výbere. Počet iterácií rotácie je nula a transformácia je jednotková.

KMO a MSA s nulovým menovateľom sú nedostupné. Pri nezávislej premennej môže chýbať len jej MSA. Bartlettov test sféricity vyžaduje kladne definitnú korelačnú maticu a vhodnú efektívnu veľkosť vzorky. Pri preukázanej singularite je determinant nula. Testová štatistika aj p-hodnota zostávajú prázdne, pričom nominálne stupne voľnosti možno zobraziť. Bartlettovo faktorové skóre sa počíta samostatne.

Regresné koeficienty sa pri plnej hodnosti riešia priamo. Pri singulárnej matici možno odhadnuteľné regresné skóre vypočítať z koeficientov s najmenšou normou na pôvodnej pracovnej škále. Ak rovnicu koeficientov nemožno spoľahlivo vyriešiť, výsledok uvádza nedostupnosť celého regresného skóre a koeficientov. Ostatné platné časti modelu zostanú dostupné. Číselná nula je platný výsledok. Štvorce viacnásobných korelácií vyjadrujú podiel rozptylu, ktorý vysvetlia ostatné premenné. Pri zhodných premenných môže byť teoretický podiel 1 a pri nezávislej premennej 0. Na počiatočné komunalitné odhady sa uplatnia hranice zvolenej metódy.

V [príklade so zhodnými premennými](../assets/data/multivariate-controls/factor-singular-scores.csv) vložte dve hlavičky `Reading` a hlavičku `Third` do C12:E12 a vyberte C12:E21. Použite korelačnú maticu, hlavné komponenty, jeden faktor, regresné skóre a **Bez rotácie**. Pri kladnej orientácii záťaží očakávajte koeficienty (0,5 / 0,5 / 0) a skóre s rovnakými hodnotami ako v prvom stĺpci Reading. Všetky znamienka sa môžu zmeniť zhodne. Výberový rozptyl skóre je 1 a skóre v riadku 21 je číselná nula. Determinant je nula, KMO a Bartlettova štatistika a p-hodnota sú nedostupné a nominálny počet stupňov voľnosti je 3. V kovariančnej verzii s druhým stĺpcom Reading vynásobeným dvoma sú koeficienty (0,2 / 0,4 / 0) a skóre zostávajú rovnaké. Vložte riadok na pozícii 17, nechajte jeho bunku v stĺpci Third prázdnu, zvoľte vynechanie neúplných riadkov a poradie `3,2,1`. Skóre uvedie fyzické riadky 13–16 a 18–22, s nulou v riadku 22.

V [príklade so závislými premennými](../assets/data/multivariate-controls/factor-rank-relation.csv) vyberte C12:F20 s hlavičkami. Zvoľte koreláciu, **Hlavné osi**, **Jednotky alebo plná diagonála**, jeden faktor bez rotácie, 250 iterácií a toleranciu `1e-6`. Efektívna hodnosť je 3 pri regresnom aj Bartlettovom skóre aj pri voľbe **Bez skóre**. Regresné skóre pre daný extrahovaný smer nie je dostupné, pričom platné tabuľky modelu ostanú. Bartlettovo skóre je v tomto príklade dostupné podľa vlastných podmienok. S hlavnými komponentmi v rámci faktorovej analýzy použite tri faktory. Štyri model pri výpočte odmietne aj po úspešnom overení vstupov. Na kópii pripočítajte k X3 v každom riadku súčin X1 × X2. Hodnosť narastie na 4 a štyri hlavné komponenty možno ponechať.

Na pôvodných štyroch stĺpcoch s korelačnou maticou a hlavnými komponentmi nastavte **Kumulatívny rozptyl** na `100`. Pravidlo vyberie tri faktory a výpočet všetky tri ponechá. Zopakujte v poradí X2, X3, X1, X4. Efektívna hodnosť a počet faktorov sa nezmenia. V správe ostane uvedený pôvodný cieľ 100 %.

V [príklade so znamienkami](../assets/data/multivariate-controls/factor-signed-axis.csv) zvoľte koreláciu, hlavné osi, štvorce viacnásobných korelácií, jeden faktor bez rotácie a toleranciu `1e-6`. Záťaže sa blížia k `(−0,2; −0,2; +0,2; +0,2)` až na spoločné znamienko. Súčin X1/X2 je približne +0,04 a súčin X1/X3 približne −0,04. Pri kovariančnej extrakcii dvoch hlavných komponentov v príklade so spektrom vynásobte všetky merania 20 a použite Promax s exponentom 4. Po zosúladení znamienok a poradia narastú vzorové záťaže 20-násobne, korelačná matica faktorov aj regresné skóre zostanú rovnaké.

V [príklade so spektrom](../assets/data/multivariate-controls/factor-spectrum.csv) načítajte CSV s desatinnou bodkou vo formáte importu. Vyberte `A1:D9`, korelačnú maticu, hlavné komponenty a **Bez rotácie**. Pevný počet 2, hranica vlastnej hodnoty 1 aj kumulatívny rozptyl 70 % ponechajú dva faktory s celkovým podielom 85 %. Sutinový graf zobrazuje 45 %, 40 %, 10 % a 5 %. V príklade `C12:D17` vyššie použite poradie `2,1`, vynechanie neúplných riadkov, jeden hlavný komponent bez rotácie a regresné skóre. Skóre zodpovedá riadkom 13, 14, 16 a 17. V zdrojových údajoch zostane prázdna bunka D15 aj nula v C13.

Graf záťaží v paneli Office používa prvé dva faktory zo vzorovej matice a popisy premenných. Excel-DNA vo Windows ponúka pri vhodnom riešení aj graf 3D. V Office majú **Vstup** a **Výstup** predvolene po 100 000 pozícií. Samotný výpočet v Office má osobitné hranice 128 vybraných premenných (64 pre GLS), 250 000 načítaných pozícií a odhad do 450 000 pozícií pre úplné výsledky. Prenos údajov môže mať ďalšie obmedzenia. Limit výstupu zahŕňa tabuľky aj všetky pomocné bunky grafov. Ak sa úplný pomocný rozsah nezmestí, graf sa vynechá. Zvýšte **Výstup** a použite **Zapísať výsledky** znova. Upraviteľný graf ponechajte s prepojenými bunkami. Povolený statický obrázok použije súradnice a rozloženie náhľadu.

---

## Overview

Exploratory factor analysis (EFA) starts from the idea that the observed variables are driven partly by a smaller number of latent factors and partly by variable-specific noise or uniqueness.

Instead of modeling each variable as fully distinct, factor analysis decomposes the observed covariance or correlation structure into:

- **common variance**, explained by one or more latent factors,
- **unique variance**, specific to each variable,
- and, in oblique solutions, **correlation among the factors themselves**.

In BESHStatNG, the analysis can be run on either:

- the **correlation matrix** (recommended when variables are on different scales), or
- the **covariance matrix** (recommended only when the variables are already on comparable scales and the original units matter).

The output includes:

- a **Factor Analysis Summary**,
- the analyzed **correlation or covariance matrix**,
- **factorability diagnostics**,
- **variance explained**,
- **communalities and uniquenesses**,
- **unrotated loadings**,
- **pattern, structure, factor-correlation and rotation-transformation matrices**, including the existing None-rotation output,
- optional **factor-score coefficients** and **factor scores**,
- a **reproduced matrix** and **residual matrix**,
- and charts such as **scree plot** and **loading plots**.

---

## Example dataset

This page uses the classic **protein consumption by country** example also used elsewhere in the help.

Download the data:

- [011xyzscatterplot_gif.csv](../assets/data/011xyzscatterplot/011xyzscatterplot_gif.csv)

For the factor-analysis screenshots, the following 9 numeric variables were selected:

- RedMeat
- WhiteMeat
- Eggs
- Milk
- Fish
- Cereals
- Starch
- Nuts
- Fr&Veg

The **Country** column is useful as an identifier, but it is not included in the factor model.
The **Group** column is also not used in the fitting.

---

## Screenshots

### Select Variables tab
![Factor Analysis – Select Variables](../assets/images/203factoranalysis/203factoranalysis_input.png)

### Options tab
![Factor Analysis – Options](../assets/images/203factoranalysis/203factoranalysis_options.png)

### Summary and analyzed matrix
![Factor Analysis – Results 1](../assets/images/203factoranalysis/203factoranalysis_results1.png)

### Diagnostics and anti-image matrix
![Factor Analysis – Results 2](../assets/images/203factoranalysis/203factoranalysis_results2.png)

### Variance explained, communalities, unrotated loadings
![Factor Analysis – Results 3](../assets/images/203factoranalysis/203factoranalysis_results3.png)

### Rotated pattern, structure, and factor-correlation matrices
![Factor Analysis – Results 4](../assets/images/203factoranalysis/203factoranalysis_results4.png)

### Score coefficients and factor scores
![Factor Analysis – Results 5](../assets/images/203factoranalysis/203factoranalysis_results5.png)

### Reproduced and residual matrices
![Factor Analysis – Results 6](../assets/images/203factoranalysis/203factoranalysis_results6.png)

### Scree plot
![Factor Analysis – Scree Plot](../assets/images/203factoranalysis/203factoranalysis_screeplot.png)

### 2D loading plot
![Factor Analysis – Loadings Plot](../assets/images/203factoranalysis/203factoranalysis_loadingsplot.png)

---

## Brief interpretation of the example

The screenshot example uses:

- **Correlation matrix**
- **Principal Axis** extraction
- **2 retained factors**
- **Varimax** rotation
- **Regression** scores

### What the diagnostics say

From the screenshot output:

- **Overall KMO ≈ 0.65** suggests the data are usable for factor analysis, but not exceptionally strong.
- **Bartlett's test is highly significant** (
  \(p \ll 0.001\)), so the correlation matrix is clearly not close to the identity matrix.
- Some variables have noticeably weaker individual MSA values, especially **Fish** and **Fr&Veg**, so the factor structure is informative but not perfectly clean.

### What the two factors appear to represent

The rotated loading plot and rotated pattern matrix suggest a broad two-factor structure:

1. **Factor 1: animal-protein / staple contrast**  
   Fish, Eggs, Starch, Milk, and RedMeat load positively, while Cereals and Nuts load negatively.  
   This factor separates diets that lean more toward animal-protein and mixed staple consumption from diets dominated more strongly by cereals.

2. **Factor 2: dairy / white-meat / egg pattern**  
   WhiteMeat, Eggs, Milk, and RedMeat load positively, while Fish, Nuts, and Fr&Veg are negative.  
   This factor looks like a second dietary gradient that contrasts dairy / poultry / egg consumption with a more fish- and plant-oriented pattern.

### Communalities and model fit

- The first two factors explain about **55.5%** of the total standardized variance in the screenshot.
- **Fish** and **Cereals** show high extracted communalities in the example, meaning the retained factors capture much of their variance.
- **Fr&Veg** has a low communality, so it is not especially well represented by the two-factor solution.
- The residual matrix is not negligible, which is another sign that the two-factor solution is helpful but not exhaustive.

### Interpretation caution

Factor labels are always substantive interpretations, not mathematical truths.
A different rotation, a different extraction family, or a different retained factor count can change the emphasis of the solution.

---

## When to use it

Use factor analysis when you want to:

- identify a smaller number of latent dimensions behind a set of correlated variables,
- separate **shared** variance from **unique** variance,
- build or refine scales and subscales,
- summarize multicollinear variables before later modeling,
- inspect pattern, structure, and residual correlation matrices.

Factor analysis is especially useful when:

- the variables are conceptually related,
- the correlation matrix contains real structure,
- you care about latent constructs rather than only dimension reduction.

### When PCA may be more appropriate

Choose PCA instead when your main goal is **variance summarization or compression**, not a latent-variable model of common and unique variance.
A principal-components style extraction is available here mainly for compatibility and comparison, but common-factor methods are usually preferable when the interpretation is explicitly about latent constructs.

### When factor analysis is a poor fit

Be cautious when:

- variables are almost uncorrelated,
- the sample is too small for a stable correlation structure,
- most variables are extremely skewed, zero-inflated, or ordinal with few categories,
- a few variables dominate because of gross scale differences and a covariance solution is used,
- the problem is confirmatory rather than exploratory.

---

## Inputs in Excel

### Selecting variables

On the **Select Variables** tab:

- move the numeric columns of interest from **Worksheet Columns** to **Selected Variable(s)**,
- exclude identifiers and group labels from the analysis matrix,
- use **Reload Sheet Data** if you switch to another worksheet.

> Tip: Put variable names in row 1. They are used as output labels and in loading plots.

### Missing values

The procedure supports two missing-data policies:

- **Error on missing**
- **Listwise deletion**

Rows removed by listwise deletion are counted and reported in the summary.

---

## Options in BESHStatNG

## 1) Analysis matrix

### Correlation matrix

This standardizes variables to variance 1 before fitting the model.

Use it when:

- variables are in different units,
- the scales are not directly comparable,
- you want each variable to contribute equally to the analysis scale.

This is the **usual default and the recommended choice in most applied EFA work**.

### Covariance matrix

This keeps the original measurement units.

Use it when:

- all variables are already on a common scale,
- absolute variance carries substantive meaning,
- you explicitly want high-variance variables to have more influence.

Be careful: if one variable has much larger variance than the others, it can dominate the solution.

---

## 2) Extraction method

### Principal Axis

Iteratively estimates communalities and re-factors a reduced matrix.

Use it when:

- you want a strong general-purpose common-factor method,
- multivariate normality is uncertain,
- you want a robust exploratory solution.

**Practical recommendation:** this is the best general default for many real datasets.

### Maximum Likelihood

Fits the common-factor model by optimizing a normal-theory likelihood criterion.

Use it when:

- the data are reasonably close to multivariate normal,
- you want a classical likelihood-based factor solution,
- you want results comparable to standard ML implementations such as R's `factanal()`.

**Preferred when:** the model assumptions are plausible and inferential comparability matters.

**Be cautious when:** the data are strongly non-normal or the model is close to a Heywood case.

### Generalized Least Squares

Fits loadings and uniquenesses together by minimizing the [joint covariance half-trace criterion](#3-generalized-least-squares-gls), with the working covariance or correlation matrix supplying the weights.

Use it when:

- you want a common-factor solution that emphasizes weighted residual fit,
- you want an alternative to ML that is still model-based,
- you want to compare a likelihood solution with a residual-weighted solution.

**Typical role:** useful as a comparison method rather than the default first fit.

### Image

Builds the solution from the image-correlation structure implied by the inverse correlation matrix.

Use it when:

- you specifically want an image-factor style exploratory solution,
- you are comparing classical psychometric extraction families,
- you are interested in partial-correlation-driven structure.

**Typical role:** a specialized exploratory method, not usually the first practical choice.

### Alpha

Finds factors that maximize generalizability in the reliability / coefficient-alpha sense.

Use it when:

- the problem is psychometric and reliability-oriented,
- you want to compare an alpha-factor solution with PAF or ML,
- you are studying item pools and broad common domains.

**Typical role:** a niche psychometric method rather than the default method for general multivariate science.

### Principal Components

This extracts component-style loadings from the full matrix.

Use it when:

- you want direct comparability with PCA-like workflows,
- you want a quick dimension-reduction benchmark,
- you want to compare component and common-factor solutions side by side.

**Important:** this is not a pure common-factor model, because it does not separate common and unique variance in the same way as the other extraction families.

---

## 3) Starting communalities

### Squared multiple correlations

Each variable starts from the fraction of variance explained by a qualified linear projection onto all the other variables. A redundant variable can have an exact squared multiple correlation of 1, and an independent one can have a true 0. The start uses the method's existing bounds and the working variance of each variable. An unresolved projection can make SMC initialization unavailable. The full-diagonal start and the inverse-based Image extraction have their own rules.

Use it when:

- you want the usual starting point for principal-axis style methods,
- you want a conservative start based on shared variance,
- you want the most common default.

**Recommended default.**

### One

Each variable starts from full variance on the working analysis scale.

Use it when:

- you want a more aggressive start,
- you are comparing with software that uses unit diagonals initially,
- the SMC start appears too small for your data.

This option can change the iteration path and occasionally the final solution.

---

## 4) Retention rule

### Fixed number of factors

Use this when:

- theory or prior work suggests a known dimensionality,
- you are reproducing a published analysis,
- you want direct comparability across extraction methods.

### Eigenvalue cutoff

Retain all factors whose **initial** eigenvalue meets the threshold.
For correlation-matrix analyses, the common quick rule is cutoff = 1.

Use it when:

- you want a fast, simple heuristic,
- you need a first pass before deeper inspection.

**Caution:** the eigenvalue-greater-than-one rule is easy to use but often over- or under-retains factors. It is best treated as a heuristic, not a final decision rule.

### Cumulative variance (%)

For a target below 100%, retain the smallest eligible prefix of resolved directions whose cumulative **initial** variance reaches the target within numerical rounding precision. An exact 100% target retains all qualified working-matrix directions. The original target is kept in the report. Extraction and score eligibility are checked separately.

Use it when:

- the goal is pragmatic data reduction,
- you need a compact summary that captures a chosen share of total variance,
- downstream modeling needs a rough variance threshold.

**Caution:** variance percentage alone is not usually a sufficient criterion for latent-structure interpretation.

### Practical recommendation for retention

A good workflow is:

1. inspect the **scree plot**,
2. compare a few nearby factor counts,
3. prefer the smallest interpretable solution with acceptable residuals,
4. when possible, supplement the built-in rules with **parallel analysis** outside the software.

---

## 5) Rotation

Rotation does not change the overall model fit of the common part; it redistributes loadings to make the solution easier to interpret.

### None

Use this when:

- you want the raw extraction output,
- only one factor is retained,
- you are comparing extraction families before interpretation.

### Varimax

Orthogonal rotation that simplifies the **columns** of the loading matrix.

Use it when:

- you want interpretable factors that are kept uncorrelated,
- the factors are expected to be roughly independent,
- you want the most common orthogonal rotation.

**Recommended default orthogonal rotation.**

### Quartimax

Orthogonal rotation that simplifies the **rows** of the loading matrix.

Use it when:

- you want each variable to load mainly on one factor,
- you are open to a stronger general-factor tendency.

### Equamax

Orthogonal compromise between varimax and quartimax.

Use it when:

- you want balance between variable simplicity and factor simplicity,
- varimax and quartimax give different but similarly plausible structures.

It is less common than varimax.

### Promax

Oblique rotation that starts from an orthogonal solution and then allows the factors to correlate.

Use it when:

- factors are plausibly correlated,
- you want simple structure but do not want to force orthogonality,
- substantive interpretation suggests related latent domains.

**Recommended when latent factors are expected to correlate.**

### Use Kaiser normalization

Kaiser normalization rescales rows during rotation so that variables with very different communality magnitudes do not dominate the rotation criterion.

Use it when:

- you want a standard rotation setup,
- communalities differ noticeably across variables.

**Usually leave this on.**

### Promax power

This controls how strongly the promax target emphasizes large loadings.

- lower values keep the target closer to the initial orthogonal solution,
- higher values force stronger simple structure but may be less stable.

A value around **4** is a common default.

---

## 6) Factor scores

### None

Choose this when you only need the loading structure and not observation-level factor values.

### Regression

Computes Thomson regression scores.

For a full-rank working matrix, solve the score-coefficient equation directly. For a qualified singular matrix, estimable retained loadings use the minimum-norm coefficients on the original working scale. If numerical resolution or estimability fails, the whole regression scoring result is unavailable and the fitted loadings and diagnostics remain available. A reported coefficient or score of zero is numeric.

Use it when:

- you want scores for plots, clustering, or later regression,
- you want the most common prediction-oriented score estimate,
- you want the default practical choice.

**Recommended default for downstream use.**

### Bartlett

Computes Bartlett weighted least-squares scores.

Use it when:

- you want scores that minimize contamination from unique variance,
- you prefer score estimates more tightly tied to the common-factor model.

These scores are often a little more conservative than regression scores.

Check score availability in the fitted report. The coefficient calculation depends on a resolved, estimable set of factor directions. In a valid score column, zero is a calculated value.

---

## 7) Missing values

### Error on missing

Use this when:

- you want full auditability,
- any missing value should block the fit,
- you want to clean the data first.

### Listwise deletion

Use this when:

- only a small number of rows contain missing values,
- a simple complete-case analysis is acceptable,
- you want the matrix calculations based on a single consistent sample.

This is simple and transparent, but it can reduce effective sample size.

---

## 8) Iteration controls

### Maximum iterations

Relevant mainly for iterative extraction and rotation procedures.
Increase it when:

- ML / GLS / image / alpha / PAF converges slowly,
- communalities are changing by tiny amounts near convergence,
- the solution is nearly stable but stops too early.

### Convergence tolerance

Smaller values are stricter.

Use a smaller tolerance when:

- you want a more stable final solution,
- you are comparing methods closely.

Use a larger tolerance when:

- you want a faster approximate solution,
- the current tolerance is unnecessarily strict for the task.

---

## Mathematical details

## 1) Common-factor model

Let \(x \in \mathbb{R}^p\) be the vector of observed variables.
The exploratory common-factor model writes:

$$
x = \mu + \Lambda f + \varepsilon
$$

where:

- \(\mu\) is the mean vector,
- \(\Lambda\) is the \(p \times m\) loading matrix,
- \(f\) is the \(m\)-vector of common factors,
- \(\varepsilon\) is the \(p\)-vector of unique components,
- \(m < p\) is the retained number of factors.

Assume:

$$
E(f)=0, \qquad E(\varepsilon)=0, \qquad \operatorname{Cov}(f,\varepsilon)=0.
$$

Then the reproduced covariance structure is:

$$
\Sigma = \Lambda \Phi \Lambda^\mathsf{T} + \Psi
$$

where:

- \(\Phi = \operatorname{Cov}(f)\) is the factor-correlation matrix,
- \(\Psi\) is diagonal and contains the uniquenesses.

For orthogonal rotations:

$$
\Phi = I_m
$$

and the model simplifies to:

$$
\Sigma = \Lambda \Lambda^\mathsf{T} + \Psi.
$$

---

## 2) Correlation vs covariance fitting

Let \(X\) be the \(n \times p\) data matrix.

### Covariance-matrix analysis

Center each variable and compute:

$$
S = \frac{1}{n-1} X_c^\mathsf{T} X_c.
$$

### Correlation-matrix analysis

Standardize each variable to sample variance 1 and compute:

$$
R = \frac{1}{n-1} Z^\mathsf{T} Z.
$$

In correlation-matrix analysis the diagonal of the working matrix equals 1, so the total variance is \(p\).

---

## 3) Communalities and uniquenesses

For variable \(i\), the extracted communality is the part of variance explained by the common factors.

### Orthogonal solution

$$
h_i^2 = \sum_{j=1}^{m} \lambda_{ij}^2
$$

and the uniqueness is:

$$
u_i = s_{ii} - h_i^2
$$

where \(s_{ii}\) is the diagonal element of the working covariance/correlation matrix.

### Oblique solution

With pattern matrix \(P\), structure matrix \(S\), and factor-correlation matrix \(\Phi\):

$$
S = P\Phi
$$

and the communality is:

$$
h_i^2 = p_i \Phi p_i^\mathsf{T} = \sum_{j=1}^{m} p_{ij} s_{ij}
$$

where \(p_i\) is row \(i\) of the pattern matrix.

This is why the communalities table can be shown by extracted factor:

$$
\text{Contribution of factor } j \text{ to variable } i = p_{ij} s_{ij}
$$

- for orthogonal rotations this reduces to squared loading,
- for oblique rotations the contributions still sum exactly to the extracted communality.

---

## 4) Reproduced and residual matrices

The fitted common-factor model reproduces the analyzed matrix as:

$$
\widehat{\Sigma} = \Lambda \Phi \Lambda^\mathsf{T} + \Psi
$$

or \(\widehat{R}\) on the correlation scale.

The residual matrix is:

$$
E = \Sigma - \widehat{\Sigma}
$$

and the **RMSR** reported in the output is the root mean square of the off-diagonal residuals:

$$
\operatorname{RMSR} = \sqrt{\frac{2}{p(p-1)}\sum_{i<j} e_{ij}^2 }.
$$

Smaller RMSR means the reproduced matrix follows the observed matrix more closely.

---

## 5) Factorability diagnostics

### Determinant of the correlation matrix

A very small determinant means the variables are strongly linearly related.
That may support factorability, but an extremely tiny determinant can also indicate near-singularity and unstable estimation.

### Bartlett's test of sphericity

This tests:

$$
H_0: R = I
$$

against the alternative that the variables are correlated.

The common large-sample statistic is:

$$
\chi^2 = -\left(n-1-\frac{2p+5}{6}\right) \ln |R|
$$

with degrees of freedom:

$$
\text{df} = \frac{p(p-1)}{2}.
$$

A small p-value supports the idea that the matrix contains factorable correlation structure.

### KMO and per-variable MSA

Let \(r_{ij}\) be the ordinary correlations and \(a_{ij}\) the partial correlations.
Then the overall KMO is:

$$
\operatorname{KMO} = \frac{\sum_{i<j} r_{ij}^2}{\sum_{i<j} r_{ij}^2 + \sum_{i<j} a_{ij}^2 }.
$$

The variable-specific MSA for variable \(i\) is:

$$
\operatorname{MSA}_i = \frac{\sum_{j\ne i} r_{ij}^2}{\sum_{j\ne i} r_{ij}^2 + \sum_{j\ne i} a_{ij}^2 }.
$$

Interpretation is gradual rather than rigid, but as a rough guide:

- below about 0.50: usually problematic,
- around 0.60: modest,
- around 0.70: acceptable,
- around 0.80 or more: strong.

### Anti-image correlation matrix

The anti-image matrix is derived from the inverse correlation matrix and reflects the partial-correlation structure after the linear effects of the other variables have been removed.
Large off-diagonal absolute values in the anti-image matrix are a warning sign for simple common-factor structure.

---

## Extraction methods in more detail

## 1) Principal Axis Factoring (PAF)

PAF repeatedly replaces the diagonal of the working matrix by current communality estimates and re-extracts the leading eigenvectors.

Starting from \(R^{(0)}\) with diagonal \(h_i^{2(0)}\), the algorithm iterates:

1. eigen-decompose the reduced symmetric matrix and sort signed eigenvalues algebraically,
2. retain \(m\) numerically resolved positive directions or report that the requested rank is unavailable,
3. update communalities from the retained loadings,
4. stop when the changes are below tolerance.

This is one of the standard robust exploratory methods because it does not rely as heavily on multivariate normality as ML.

---

## 2) Maximum Likelihood (ML)

ML estimates \(\Lambda\) and \(\Psi\) by minimizing the normal-theory discrepancy between the observed matrix and the common-factor model.
A standard form is:

$$
F_{ML}(\Sigma) = \log |\widehat{\Sigma}| + \operatorname{tr}(S\widehat{\Sigma}^{-1}) - \log |S| - p.
$$

ML is attractive because it is tied to the Gaussian likelihood and supports formal model comparisons in classical factor-analysis theory.

It is usually preferred when:

- the variables are approximately multivariate normal,
- the model is well behaved,
- inferential comparability is important.

It is more vulnerable than PAF to improper or borderline solutions when the data are weakly factorable.

---

## 3) Generalized Least Squares (GLS)

For the fixed working covariance or correlation matrix $S$, the implemented joint common-factor criterion is

$$
F_{GLS}=\tfrac12\operatorname{tr}\left[S^{-1}(S-\Sigma)S^{-1}(S-\Sigma)\right],
\qquad \Sigma=LL^{\mathsf T}+\operatorname{diag}(\psi).
$$

The implementation uses equivalent Cholesky whitening and fits both loadings and uniquenesses. Each uniqueness is at least $10^{-8}S_{ii}$, without an artificial upper bound. This is a joint covariance criterion, rather than a loading-only residual fit.

The supported domain requires a finite, symmetric positive-definite working matrix, 2–64 variables, fewer retained factors than variables, nonnegative nominal model degrees of freedom, and a condition estimate no greater than $10^{12}$. Required arithmetic must remain representable. Ill-conditioned fits can remain nonconverged, and very large units can make the calculation unavailable. Nominal degrees of freedom alone do not prove local identification or justify model-fit inference.

Read the objective, projected gradient, selected spectral gap, tested free curvature and explicit termination reason together. The finite curvature allowance of at least $-10^{-5}$ is a numerical allowance; it is not exact positive semidefiniteness, a local-minimum proof or a global-optimum certificate. An iteration-cap or failed-backtracking result retains its nonconvergence status.

Reference packages must use the same criterion and bounds. The archived lavaan covariance-GLS comparison uses this half-trace criterion with matched settings. The archived psych `fa(..., fm="gls")` path has a different weighted-residual/profile convention and is not an identical fitted-result oracle. See the [FA fit numerical notes](../udf/multivariate-analysis.md#beshmultifa_fit) for the full documented domain and convergence conditions. R is a reference tool, not a production dependency.

---

## 4) Image factoring

Image factoring works with the **image covariance/correlation structure** implied by the inverse correlation matrix.
The method is tied to the distinction between each variable's predictable part (its image) and its unique residual part.

In practice, it is best viewed as a specialized exploratory option for classical psychometric comparison rather than the first default method in general applied work.

---

## 5) Alpha factoring

Alpha factoring is designed so that extracted factors maximize a generalizability / reliability criterion related to coefficient alpha.
It is historically important in psychometrics and can be informative when comparing scale-oriented solutions.

As a practical default for general-purpose EFA it is usually secondary to PAF or ML, but it is valuable when reliability-oriented interpretation is central.

---

## Rotations in more detail

## Orthogonal rotations

Orthogonal rotations keep the factors uncorrelated. The Orthomax criterion rewards the sum of fourth powers of each loading column and subtracts \(\gamma/p\) times the squared sum of squared loadings in that column. Here \(p\) is the number of variables. Varimax sets \(\gamma=1\), Quartimax sets \(\gamma=0\), and Equamax sets \(\gamma=m/2\) for \(m\) retained factors. With Kaiser normalization the criterion is evaluated on normalized rows, and the original row scales are restored afterward.
If \(T\) is an orthogonal transformation, then:

$$
\Lambda^* = \Lambda T, \qquad T^\mathsf{T}T = I.
$$

The communalities remain unchanged because the common variance stays the same after rotation.

- **Varimax** simplifies columns and is the usual default.
- **Quartimax** simplifies rows and may produce a stronger general factor.
- **Equamax** balances the two goals.

## Oblique rotation (Promax)

Promax begins from Varimax, constructs a powered target with stable scaling, and qualifies an oblique transformation. Its factor-correlation matrix has unit diagonal on a resolved fit. A rank-deficient or numerically unresolved transformation is reported as a refusal.
The output should be interpreted using:

- the **pattern matrix** for direct regression-style loadings,
- the **structure matrix** for variable–factor correlations,
- the **factor-correlation matrix** \(\Phi\) for inter-factor dependence.

When factors are substantively related, oblique rotation is usually more realistic than forcing orthogonality.

---

## Factor scores

Let \(z\) denote standardized observations in a correlation-matrix analysis.
Factor-score estimates take the form:

$$
\hat f = zW
$$

for a weight matrix \(W\).

### Regression scores

A standard regression form is:

$$
W_{reg} = R^{-1}\Lambda\Phi
$$

These scores are widely used for prediction and graphics.

### Bartlett scores

Bartlett scores weight variables by their uniquenesses:

$$
W_{Bartlett} = \Psi^{-1}\Lambda (\Lambda^\mathsf{T}\Psi^{-1}\Lambda)^{-1}
$$

They are often preferred when you want the score estimator to emphasize the common-factor part and downweight variables with large uniqueness.

Because factor scores are estimates, not directly observed quantities, different scoring methods will usually produce similar but not identical subject rankings.

---

## Output tables

## 1) Factor Analysis Summary

Includes the core run settings and fit summary, such as:

- analysis matrix,
- extraction method,
- rotation method,
- score method,
- rows analyzed / removed,
- retained factors,
- extraction and rotation convergence,
- KMO,
- Bartlett statistic and p-value,
- RMSR.

## 2) Correlation or Covariance Matrix

Shows the matrix actually analyzed.
This is the matrix to compare with the reproduced matrix later.

## 3) Factorability Diagnostics

Includes:

- determinant,
- overall KMO,
- Bartlett chi-square / df / p-value,
- MSA by variable,
- anti-image correlation matrix.

## 4) Variance Explained

Shows, by factor number:

- initial eigenvalue,
- initial percent,
- initial cumulative percent,
- extraction SS loadings,
- extraction percent and cumulative percent,
- rotated SS loadings and percentages when applicable.

### Interpreting the scree plot

The scree plot is built from the **initial** eigenvalue profile.
Look for the elbow where the curve flattens.
The steep early drop represents substantial factors; the tail represents smaller residual dimensions.

## 5) Communalities

This table reports:

- **Initial** communality,
- one column per retained factor showing that factor's contribution,
- **Extracted** communality,
- **Uniqueness**.

For orthogonal solutions, each factor-specific contribution equals the squared loading.
For oblique solutions, each contribution is computed from pattern × structure, so the column contributions still sum to the extracted communality.

## 6) Unrotated Loadings

Useful for:

- comparing extraction families,
- checking the raw factor structure before interpretation,
- seeing whether rotation materially improves simple structure.

## 7) Rotated Pattern / Structure / Phi / Transformation matrices

### Pattern matrix

Use this first when interpreting an oblique solution.
The entries reflect direct loading relationships conditional on the other factors.

### Structure matrix

Shows the variable–factor correlations.
In orthogonal rotations, pattern and structure are the same.
In oblique rotations, they differ.

### Factor-correlation matrix

Shows the correlations among factors after oblique rotation.

### Rotation transformation matrix

Useful mainly for technical inspection or validation.

## 8) Factor Score Coefficients and Factor Scores

Generated only when a score method is requested.
These are useful for:

- score plots,
- clustering observations in factor space,
- later regression using estimated factor scores.

## 9) Reproduced and Residual Matrices

These help judge how well the retained factors reconstruct the original analyzed matrix.
Large structured residuals suggest that the chosen factor count or rotation may be incomplete.

---

## Practical workflow and recommendations

## If you want a good general default

A strong general-purpose setup is:

- **Correlation matrix**
- **Principal Axis** extraction
- **Varimax** rotation if factors are expected to be nearly independent
- **Promax** rotation if correlated factors are plausible
- **SMC starting communalities**
- **Regression scores** if scores are needed

## If you want the most classical latent-variable solution

Use:

- **Correlation matrix**
- **Maximum Likelihood** extraction
- **Varimax** or **Promax** depending on whether factor correlations are plausible

This is especially useful when the data are reasonably well behaved and you want a solution close to standard textbook ML EFA.

## If you want psychometric comparison across extraction families

Fit the same retained factor count with:

- Principal Axis
- Maximum Likelihood
- GLS
- Alpha
- Image

Then compare:

- communalities,
- residuals,
- interpretability of the rotated solution,
- factor correlations under oblique rotation,
- stability of factor scores.

## If the solution is hard to interpret

Try:

- changing the factor count,
- switching from orthogonal to oblique rotation,
- inspecting low-MSA variables,
- removing variables with very low communality or poor conceptual fit,
- comparing PAF and ML.

---

## R code (reference)

The code below reproduces the main screenshot analysis approximately:

- protein consumption dataset,
- 9 analysis variables,
- correlation-matrix analysis,
- 2 retained factors,
- principal-axis extraction,
- varimax rotation,
- regression scores.

```r
# install.packages(c("psych", "GPArotation"))

library(psych)

# Use the R-friendly example file from this help page.
dat <- read.csv("protein-consumption-by-country.csv", check.names = FALSE)

x <- dat[, c("RedMeat", "WhiteMeat", "Eggs", "Milk", "Fish",
             "Cereals", "Starch", "Nuts", "FrVeg")]

# Correlation matrix and factorability diagnostics
R <- cor(x, use = "complete.obs")
R

a <- KMO(R)
a

b <- cortest.bartlett(R, n = nrow(x))
b

# Scree-style eigenvalue profile
initial_eigs <- eigen(R)$values
initial_eigs
plot(initial_eigs, type = "b", pch = 19,
     xlab = "Factor", ylab = "Initial eigenvalue",
     main = "Scree plot")

# Principal axis factoring, varimax rotation, regression scores
fa_pa <- fa(x,
            nfactors = 2,
            fm = "pa",
            rotate = "varimax",
            scores = "regression")

fa_pa
print(fa_pa$loadings, cutoff = 0.20)

# Main outputs comparable to the BESHStatNG results sheet
fa_pa$communality
fa_pa$uniquenesses
fa_pa$Vaccounted
fa_pa$rms
head(fa_pa$scores)
fa_pa$model     # reproduced matrix
fa_pa$residual  # residual matrix
```

### Maximum-likelihood comparison

```r
# Base R ML factor analysis (approximately comparable to ML extraction)
fa_ml <- factanal(x,
                  factors = 2,
                  rotation = "varimax",
                  scores = "regression")

fa_ml
print(fa_ml, digits = 3, cutoff = 0.20)
fa_ml$uniquenesses
head(fa_ml$scores)
```

### Alternative extraction-family comparisons with `psych`

```r
fa_gls   <- fa(x, nfactors = 2, fm = "gls",   rotate = "varimax")
fa_alpha <- fa(x, nfactors = 2, fm = "alpha", rotate = "varimax")

print(fa_gls$loadings, cutoff = 0.20)
print(fa_alpha$loadings, cutoff = 0.20)
```

### Expected differences vs R

- **Signs may flip.** A factor and all its loadings can change sign without changing the solution.
- **Factor order may swap.** Factor 1 and Factor 2 can be interchanged across packages.
- **Exact rotated values may differ slightly.** Rotation algorithms and normalization details vary across implementations.
- **Variance tables may use different conventions.** This is especially true for oblique solutions.
- **Image factoring is not a base-R standard workflow.** The reference code above focuses on the principal-axis / ML workflows that are most comparable across common R packages.

The examples help interpret diagnostics, retained factor count, loading patterns, communalities and residual size. Numerical validation also requires a matched objective, parameter conventions, options and convergence status; visual or structural similarity alone does not establish scientific acceptance.

---

## References

### Books

1. Brown, T. A. (2015). *Confirmatory Factor Analysis for Applied Research* (2nd ed.). Guilford Press.
2. Gorsuch, R. L. (1983). *Factor Analysis* (2nd ed.). Lawrence Erlbaum.
3. Harman, H. H. (1976). *Modern Factor Analysis* (3rd ed.). University of Chicago Press.
4. Lawley, D. N., & Maxwell, A. E. (1971). *Factor Analysis as a Statistical Method* (2nd ed.). Butterworths.
5. Thurstone, L. L. (1947). *Multiple-Factor Analysis*. University of Chicago Press.

### Foundational and influential articles

6. Bartlett, M. S. (1951). The effect of standardization on a \(\chi^2\) approximation in factor analysis. *Biometrika*, 38(3/4), 337-344.
7. Cattell, R. B. (1966). The scree test for the number of factors. *Multivariate Behavioral Research*, 1(2), 245-276.
8. Fabrigar, L. R., Wegener, D. T., MacCallum, R. C., & Strahan, E. J. (1999). Evaluating the use of exploratory factor analysis in psychological research. *Psychological Methods*, 4(3), 272-299.
9. Hendrickson, A. E., & White, P. O. (1964). PROMAX: A quick method for rotation to oblique simple structure. *British Journal of Statistical Psychology*, 17(1), 65-70.
10. Horn, J. L. (1965). A rationale and test for the number of factors in factor analysis. *Psychometrika*, 30(2), 179-185.
11. Jöreskog, K. G. (1967). Some contributions to maximum likelihood factor analysis. *Psychometrika*, 32(4), 443-482.
12. Kaiser, H. F. (1958). The varimax criterion for analytic rotation in factor analysis. *Psychometrika*, 23(3), 187-200.
13. Kaiser, H. F. (1965). A second generation little jiffy. In *Psychometrika Monograph Supplement*.
14. Kaiser, H. F., & Caffrey, J. (1965). Alpha factor analysis. *Psychometrika*, 30(1), 1-14.
15. Kaiser, H. F., & Cerny, B. A. (1979). Factor analysis of the image correlation matrix. *Educational and Psychological Measurement*, 39(4), 711-714.
16. Kaiser, H. F. (1974). An index of factorial simplicity. *Psychometrika*, 39(1), 31-36.
17. Costello, A. B., & Osborne, J. W. (2005). Best practices in exploratory factor analysis: Four recommendations for getting the most from your analysis. *Practical Assessment, Research & Evaluation*, 10(7), 1-9.

### Software references used for the R comparison

18. R Core Team. *stats::factanal* documentation.
19. Revelle, W. *psych* package documentation and factor-analysis vignette.

---

## See also

- [Principal Component Analysis](principal-component-analysis.md)
- [K-Means Clustering](k-means-clustering.md)
- [Hierarchical Clustering](hierarchical-clustering.md)
- [Home](../index.md)

## Chart meaning and access

Scree and loading charts use the stored factor-analysis values and existing dimensional guards. Scree expresses the initial eigenvalue profile as percent variance. Loading axes use the pattern coordinates and identify their factors. The Windows percentage captions are based on the factor's summed pattern times structure contributions on the working scale. Pattern and structure matrices retain their distinct meanings. Loading vectors and zero guides are descriptive and add no confidence region or significance decision.

Find **Data**, **Factor analysis results** and the chart sheets in the new report workbook. Read the variable names on the loading plots and use the pattern, structure and factor-correlation tables for exact values. If chart labels overlap, use the accompanying tables to identify the variables. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
