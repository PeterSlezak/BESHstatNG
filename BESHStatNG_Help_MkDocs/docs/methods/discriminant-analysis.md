# Discriminant Analysis

Open **Multivariate Analysis → Discriminant Analysis** in the Office development pane or on the Excel for Windows ribbon. Both hosts fit linear and quadratic classifiers and check retained class identities, active prior entries and validation feasibility. In Excel for Windows, enter custom priors as `label=weight` or `label:weight`, with entries on separate lines or separated by semicolons. The Windows dialog writes `Data` and `Discriminant results` to a new workbook.

**Row identity and validation output.** The Windows Data sheet contains an optional leading `Row label`, followed by the imported group and raw predictor columns in selected order. Training and validation casewise `Row` values use 1-based analysis input ordinals. The Office report also maps these ordinals to physical worksheet rows. Labels can repeat. Confusion matrices use observed classes for rows and predicted classes for columns. Training accuracy describes the fitted observations. The separate leave-one-out, K-fold or holdout report describes the held-out observations.

**Includes:** Linear discriminant analysis (LDA), quadratic discriminant analysis (QDA), classification of training and new observations, posterior probabilities, squared Mahalanobis distances, proportional / equal / user-specified priors, optional preprocessing, missing-value handling, leave-one-out validation, k-fold validation, holdout validation, linear classification functions, and canonical discriminant functions for LDA.  
**Purpose:** Classify observations into known groups and understand which linear combinations of variables best separate those groups.

---

<a id="review-inputs-in-the-office-development-pane"></a>

## Office development task pane

Enter or pick one worksheet rectangle and indicate whether its first row contains headings. With no range entered, the pane can use the current selection. Choose one group column, one or more numeric predictors and an optional observation-label column. Positions are counted from the left of the selection. Use positions to preserve predictor order and distinguish duplicate headings. A group position of `0` can identify a unique text-only group column outside the selected predictors and labels. Choose a position explicitly for numeric groups or if more than one candidate remains. An observation-label position of `0` omits labels. A blank predictor list selects the remaining columns in source order.

Class keys and counts are based on the rows retained by the missing-value policy and any confirmed Input truncation. Observation labels can repeat and stay linked to physical worksheet rows in the input review. Choose predictors, the grouping variable and the observation label from separate columns. The class identity and prior rules below apply to both graphical interfaces.

The initial settings are linear discrimination, no scaling, error on missing, proportional priors, no resampling and covariance regularization `1e-8`. Both models require at least two retained classes with two or more complete observations each. Choose equal priors to give each class the same prior probability. Custom priors require one finite positive weight per retained class key. The summary shows the normalized probabilities. Choose Z-scores or range 0–1 to express predictors in a common working scale. The positive ridge adds to the working covariance diagonal. A zero request tries the original covariance first and can still use a numerical ridge if needed. Read the fitted report for the ridge actually used.

Choose **Validate inputs** to review the captured source, predictor order, row exclusions, class counts, prior mapping and active options. This action leaves worksheet cells and the Output allowance untouched. Choose **Run analysis** to check current inputs and fit the classifier, with validation if requested. Run again after changing the source or options. Review any Input truncation and confirm the complete-row prefix or raise Input and acquire the range again. The Office Input and Output allowances each start at 100,000 positions. Windows Excel-DNA starts with unlimited worksheet allowances.

K-fold activates the fold count (initially 5, allowed whole values 2–1000). Holdout activates the test fraction (initially `0.3`). Both activate stratification and seed. Each fitted training partition needs at least two observations per class. An unstratified draw can violate this requirement even when the counts passed input review. If the run reports such a failure, check the class counts and choose a feasible configuration or enter a different seed. Input review leaves the draw to the run. A fixed seed of `0` is valid. For randomized runs, use the effective seed in the fitted report to replay the same split with the same retained observations in the same order and the same split options. Leave-one-out and fits with no validation have no random split.

The fitted report includes source identity, retained and excluded rows, priors, means, covariance, and constants when scaling is active. LDA adds its linear classification functions and any resolved canonical axes. Casewise output identifies the assigned class, assigned and per-class posterior, and squared distances. The Office report provides raw scores in separate tables. Raw scores, posterior probabilities, distances and canonical coordinates describe different quantities. The held-out section uses a separate confusion matrix and has blank rates where a denominator is zero. Windows offers external scoring via `BESH.MULTI.DA_PREDICT`. The Office pane classifies the captured training and validation observations.

Choose **Write results**, check the proposed destination and confirm the write. When the Output allowance admits only a prefix, the fitted result remains available. Raise the allowance and write it again to recover the complete report with the same predictions and split. The pane also bounds the admitted source and full report at 250,000 and an estimated 450,000 positions respectively. The estimated working storage and repeated fitting can limit the run before those bounds are reached. [Cell limits](../global-settings.md#cell-limits)

For a quick check, enter the following in `B12:E18`, with `001` stored as text and `C15` truly blank.

| Worksheet row | Class | Reading | Reading | Label |
| --- | --- | ---: | ---: | --- |
| 13 | `001` | 0 | 2 | North |
| 14 | `Ž` | 1 | 4 | South |
| 15 | `001` | | 5 | North |
| 16 | `Ž` | 4 | 1 | North |
| 17 | `001` | 5 | 7 | South |
| 18 | `Ž` | 8 | 3 | South |

Treat row 12 as headings, select position `1` for the group, positions `3,2` for the predictors and position `4` for observation labels. With listwise deletion the five retained worksheet rows are 13, 14, 16, 17 and 18. The class counts are `001` with 2 and `Ž` with 3. The proportional priors in first-occurrence order are `0.4` and `0.6`. Equal priors give `0.5` each. For custom priors enter `Ž` with weight `9`, then `001` with weight `3`. Expect priors `0.75` for `Ž` and `0.25` for `001`, even if you reorder the entries. Switching to error on missing identifies row 15. Correct the blank cell or restore listwise deletion and validate again. Review any Input truncation notice because fewer captured rows can change the class map and sample counts. Input review leaves worksheet cells, charts and Output allowance untouched.

### Downloadable classification check

Import [the six-observation example](../assets/data/multivariate-controls/discriminant-six-observations.csv) with headings. Choose `Class` as group and either `LinearX` or `QuadraticX` as the sole predictor. Use no scaling and request zero ridge. With `LinearX`, LDA and equal priors, both values of zero give posterior probabilities A = 0.5 and B = 0.5 and predict A by the first-class tie rule. The confusion rows for observed A and B are (3, 0) and (1, 2). Enter custom priors B = 3 and A = 1. Both zeros now predict B with posterior 0.75, and the rows become (2, 1) and (0, 3). Accuracy stays 5/6 in both runs. With `QuadraticX`, QDA and equal priors, the value zero has squared distance 1 to both classes and posteriors A = 2/3 and B = 1/3 because the fitted variances are 1 and 4.

To check the effect of origin, add the same offset to every `LinearX` value and refit with the same options. The original, +100,000,000, +1,000,000,000 and −1,000,000,000 controls give the same posteriors, labels and confusion counts. Compare both prior settings. LDA computes posteriors from centered linear decision scores using the fitted pooled covariance and priors. The expanded raw scores and linear functions can have large absolute values on translated data. Use the reported posteriors and assigned class when the displayed scores lose precision.

Squared distances can also round together for observations far from all classes. For an LDA fit with pooled covariance equal to the identity, means A = (−1, 0) and B = (1, 0), and equal priors, the log odds for B versus A are twice the first predictor. The second predictor can be 0, 100,000,000, 200,000,000 or 1,000,000,000. At first predictor 1 the fit predicts B with probability about 0.880797078. At first predictor 0 the true posterior is 0.5 for each class. Windows can score such new rows with `DA_PREDICT`. Office shows this classification rule for its training and validation rows.

A fitted class far from an observation can also obscure small score differences between its nearby classes. BESHStatNG uses a fitted class mean local to the observation as the numerical reference for LDA. As a check, use one predictor, equal priors, no scaling and zero ridge. Use means 1,000,000,000 for A, −1 for B and 1 for C. Give each class its mean and one value on either side at distance 1. At predictor 1, C has probability about 0.880797078 in every class order. At 0, B and C tie and the earlier fitted class among them wins. Each order gives training accuracy 8/9.

<a id="diskriminacna-analyza-office"></a>

## Diskriminačná analýza v paneli Office

Otvorte **Viacrozmerná analýza → Diskriminačná analýza**. Zadajte alebo vyberte súvislý rozsah a označte, či prvý riadok obsahuje názvy stĺpcov. Prázdne pole rozsahu použije aktuálny výber. Stĺpce v rozsahu číslujte od 1. Pre skupinu zadajte číslo stĺpca, alebo použite 0, ak ju možno jednoznačne určiť z textových údajov. Číselnú skupinu vyberte výslovne. Prediktory zadajte v požadovanom poradí. Čísla stĺpcov odlíšia aj rovnaké hlavičky. Stĺpec označení pozorovaní je voliteľný. Označenia sa môžu opakovať, preto správa uvádza aj poradové číslo vstupu a fyzický riadok hárka.

Použite **Overiť vstupy** na kontrolu rozsahu, ponechaných tried, prediktorov, apriórnych váh a uskutočniteľnosti validácie. Overenie nezapisuje do hárka a neprideľuje validačné časti. Tlačidlom **Spustiť analýzu** skontrolujete aktuálne vstupy a vypočítate klasifikáciu. Po zmene údajov, výberu alebo nastavení spustite analýzu znova. Pri skrátení vstupu potvrďte zobrazený súvislý začiatok rozsahu z celých riadkov alebo zvýšte limit Vstup a údaje znova načítajte.

Predvolené sú lineárna metóda, bez škálovania, chyba pri chýbajúcej hodnote, apriórne pravdepodobnosti úmerné veľkostiam tried, bez validácie a regularizácia `1e-8`. LDA používa spoločnú združenú kovarianciu. QDA odhaduje kovarianciu osobitne pre každú triedu a vyžaduje dostatok úplných pozorovaní. Z-skóre škáluje podľa výberovej smerodajnej odchýlky, rozsah 0–1 podľa minima a rozpätia. Kladná regularizácia pridá hodnotu na diagonálu pracovnej kovariancie. Pri nule sa najprv skúsi pôvodná matica, potom je možná numerická regularizácia. Použitú hodnotu prečítajte zo správy. Pri nevyriešiteľnom výpočte pozrite diagnostiku.

Pri neúplných údajoch možno namiesto chyby vynechať celé neúplné riadky. Triedy sa usporiadajú podľa prvého ponechaného výskytu. Porovnáva sa presný kľúč po odstránení okrajových medzier. Záleží na veľkosti písmen. Číslo `1` a text `1` v tej istej skupinovej premennej spôsobia odmietnutie, text `001` tvorí odlišný kľúč. Pri vlastných apriórnych pravdepodobnostiach zadajte jednu konečnú kladnú váhu pre každú ponechanú triedu. Váhy sa priraďujú podľa kľúča, takže poradie zadania nehrá úlohu. Pravdepodobnosti budú mať súčet 1. Pri rovnakých apriórnych pravdepodobnostiach majú triedy rovnakú počiatočnú váhu.

Vynechanie jedného pozorovania a K-násobná validácia predikujú každé ponechané pozorovanie raz mimo príslušnej trénovacej množiny. Vyčlenená validačná vzorka hodnotí len svoje testovacie riadky. K musí byť celé číslo od 2 do 1000 a spĺňať obmedzenia ponechanej vzorky. Pre každý odhad musia ostať aspoň dve trénovacie pozorovania z každej triedy. Stratifikácia pomáha rozložiť triedy medzi časti. Pri uskutočniteľnej nestratifikovanej konfigurácii môže byť konkrétne rozdelenie odmietnuté. Skontrolujte počty a zmeňte nastavenie alebo explicitne zadajte iný seed. Na zopakovanie náhodného rozdelenia použite seed zo správy pri rovnakých údajoch, poradí a voľbách. Hodnota `0` je platný explicitný seed.

Trénovacia a validačná matica klasifikácie majú skutočné triedy v riadkoch a predikované triedy v stĺpcoch. Miera chybnej klasifikácie je počet chybných predikcií delený počtom hodnotených riadkov. Pri nulovom menovateli ostane príslušná miera triedy prázdna. Podrobné výsledky uvádzajú predikciu, aposteriórne pravdepodobnosti a štvorce Mahalanobisových vzdialeností. Surové skóre má samostatné tabuľky. Lineárne klasifikačné funkcie a určené kanonické osi patria k LDA. Nové externé pozorovania možno klasifikovať funkciou `BESH.MULTI.DA_PREDICT` v Exceli pre Windows. Panel pracuje s trénovacími a validačnými pozorovaniami z načítaného rozsahu.

Limity **Vstup** a **Výstup** v paneli Office začínajú každý na 100 000 pozíciách. Pri zápise skontrolujte cieľ a potvrďte ho. Po zvýšení limitu Výstup môžete zapísať uložený výsledok vrátane predikcií z rovnakého rozdelenia. Panel obmedzuje načítané údaje na 250 000 pozícií a odhad úplnej správy na 450 000 pozícií. Odhad pamäte a rozsahu opakovaných výpočtov môže obmedziť výpočet aj pri menšom vstupe.

V [príklade so šiestimi pozorovaniami](../assets/data/multivariate-controls/discriminant-six-observations.csv) vyberte `Class` a prediktor `LinearX`. Pri LDA, bez škálovania, požadovanej nule pre regularizáciu a rovnakých apriórnych pravdepodobnostiach majú oba nulové vstupy pravdepodobnosti 0,5 a 0,5. Vyhrá prvá trieda A. Matica má riadky A (3, 0) a B (1, 2). Pri vlastných váhach B = 3 a A = 1 predikuje obe nuly ako B s pravdepodobnosťou 0,75. Riadky sú (2, 1) a (0, 3). V oboch prípadoch je presnosť 5/6. Pre QDA zvoľte `QuadraticX` a rovnaké apriórne pravdepodobnosti. Pri nule sú obe štvorcové vzdialenosti 1. Pravdepodobnosti A a B sú 2/3 a 1/3, lebo triedy majú rozptyly 1 a 4.

Pre kontrolu posunu pripočítajte ku všetkým hodnotám `LinearX` rovnaké číslo. Pri posunoch 0, +100 000 000, +1 000 000 000 a −1 000 000 000 očakávajte rovnaké aposteriórne pravdepodobnosti, predikované triedy a počty v matici. Zopakujte skúšku s rovnakými aj vlastnými apriórnymi pravdepodobnosťami. LDA počíta pravdepodobnosti z centrovaného lineárneho skóre s použitím združenej kovariancie a apriórnych pravdepodobností. Rozvinutý vzorec surového skóre a lineárnej funkcie môže pri veľkom posune stratiť rozlíšenie. V takom prípade sa riaďte uvedenými aposteriórnymi pravdepodobnosťami a priradenou triedou.

Pri pozorovaniach ďaleko od všetkých tried sa štvorce vzdialeností môžu zaokrúhliť na rovnakú hodnotu. Pri jednotkovej združenej kovariancii, priemeroch A = (−1, 0) a B = (1, 0) a rovnakých apriórnych pravdepodobnostiach je logaritmus pomeru pravdepodobností B a A dvojnásobkom prvého prediktora. Ak je prvý prediktor 1, model predikuje B s pravdepodobnosťou približne 0,880797078 aj pri druhom prediktore 1 000 000 000. Ak je prvý prediktor 0, obe pravdepodobnosti sú 0,5. Nové riadky môže vyhodnotiť funkcia `DA_PREDICT` vo Windows. Panel Office zobrazuje klasifikáciu trénovacích a validačných riadkov.

Vzdialená trieda môže pri výpočte zastierať malé rozdiely skóre medzi dvoma triedami, ktoré sú blízko pozorovania. LDA preto ako numerickú referenciu používa odhadnutý priemer triedy v blízkosti daného pozorovania. Pre kontrolu použite jeden prediktor, rovnaké apriórne pravdepodobnosti, bez škálovania a nulovú regularizáciu. Pre každú triedu zadajte jej priemer a hodnoty o 1 menšiu a o 1 väčšiu. Priemer A je 1 000 000 000, priemer B je −1 a priemer C je 1. Pri prediktore 1 má C pravdepodobnosť približne 0,880797078 pri každom poradí tried. Pri nule majú B a C rovnakú pravdepodobnosť a zvíťazí tá z nich, ktorá je v modeli prvá. Presnosť trénovacej klasifikácie je 8/9 pri každom poradí.

Kanonická LDA používa rovnaký deliteľ `n − G` pre vnútrotriednu aj medzitriednu maticu, kde `n` je počet pozorovaní a `G` počet tried. Na normalizáciu osí sa pri kladnej použitej regularizácii používa tá istá regularizovaná združená kovariancia ako pri klasifikácii. Znamienko osi sa môže zmeniť v koeficientoch, centroidoch aj skóre spoločne. Pri rovnakých koreňoch porovnávajte celý príslušný podpriestor.

---

## Overview

Discriminant analysis is a **supervised multivariate classification method**.
Unlike clustering, the groups are already known in the training data. The goal is to learn decision rules that assign each observation to one of those groups using a set of numeric predictor variables.

In BESHStatNG, the grouping variable can be text or numeric, while the predictors must be numeric.
The procedure supports two classical model families:

- **Linear discriminant analysis (LDA)**: all groups share one common within-group covariance matrix,
- **Quadratic discriminant analysis (QDA)**: each group has its own covariance matrix.

The output is designed for both **prediction** and **interpretation**. Depending on the selected method and options, it can include:

- a **Data** sheet with the imported analysis data,
- a **Discriminant results** sheet with settings and group summaries,
- **group means** on the original scale,
- **preprocessing constants** and working-scale means when standardization is used,
- a **pooled covariance matrix** for LDA or **group-specific covariance matrices** for QDA,
- **linear classification functions** for LDA,
- **canonical discriminant functions** for LDA,
- a **training classification matrix**,
- **casewise classifications** with posterior probabilities and squared distances,
- and optional **validation classification matrices** and **validation casewise output**.

---

## Example dataset

This page uses the same **protein consumption by country** example used elsewhere in the multivariate help.

Download the data:

- [011xyzscatterplot_gif.csv](../assets/data/011xyzscatterplot/011xyzscatterplot_gif.csv)

For the screenshot example:

- **Predictors:** `RedMeat`, `WhiteMeat`, `Eggs`, `Milk`, `Fish`, `Cereals`, `Starch`, `Nuts`, `Fr&Veg`
- **Grouping variable:** `Group`
- **Optional row label variable:** `Country`

The `Group` column contains four known classes: **A**, **B**, **C**, and **D**.
The `Country` column is used only as a label in the casewise output and is not part of the discriminant model itself.

---

## Screenshots

### Select Variables tab

![Discriminant Analysis – Select Variables](../assets/images/204discriminant/204discriminant_input.png)

### Options tab

![Discriminant Analysis – Options](../assets/images/204discriminant/204discriminant_options.png)

### Results sheet: settings, group summary, means, pooled covariance

![Discriminant Analysis – Results 1](../assets/images/204discriminant/204discriminant_results1.png)

### Results sheet: linear classification functions and canonical summary

![Discriminant Analysis – Results 2](../assets/images/204discriminant/204discriminant_results2.png)

### Results sheet: canonical group centroids and training classification matrix

![Discriminant Analysis – Results 3](../assets/images/204discriminant/204discriminant_results3.png)

### Results sheet: casewise training classification

![Discriminant Analysis – Results 4](../assets/images/204discriminant/204discriminant_results4.png)

---

## Brief interpretation of the example

The screenshot example uses:

- **Method:** Linear discriminant analysis
- **Standardization:** None
- **Missing values:** Error on missing
- **Priors:** Proportional to group sizes
- **Validation:** None
- **Covariance regularization:** \(10^{-8}\)

### What the group summary says

The example contains 25 active observations in 4 groups:

- **A:** 10
- **B:** 10
- **C:** 3
- **D:** 2

Because the priors are proportional to group sizes, the fitted prior probabilities are:

- \(\pi_A = 0.40\)
- \(\pi_B = 0.40\)
- \(\pi_C = 0.12\)
- \(\pi_D = 0.08\)

This means the classifier gives more prior weight to the larger groups A and B than to the much smaller groups C and D.

### What the canonical summary says

For 4 groups, LDA can produce at most

$$
\min(p, G-1)=\min(9,3)=3
$$

canonical discriminant functions.
In the screenshot, the first function explains about **67.1%** of the canonical discrimination, the second about **24.1%**, and the third about **8.8%**.
So most of the between-group separation is already captured by the first one or two functions.

The figures show the historical report. With the common within- and between-group divisor and effective ridge `1e-8`, the current canonical roots are approximately 0.754433483209, 0.271516431553 and 0.098825281457. The explained proportions and 68% training accuracy are unchanged at the precision shown.

### What the training classification says

The resubstitution confusion matrix shows an **overall training accuracy of 68%**.
Groups **A** and **B** are recovered moderately well, **C** is only partly recovered, and **D** is not recovered at all in the training classification shown.

That is not surprising, because:

- groups **C** and especially **D** are very small,
- the model is trying to separate 4 groups using 9 predictors,
- and the fitted priors favor the larger groups.

So the example is useful for illustrating the output, but it also shows an important practical lesson: **small classes are hard to estimate and hard to predict reliably**.

---

## When to use it

Use discriminant analysis when you want to:

- classify observations into **known groups**,
- understand which variables best separate those groups,
- compute **posterior class probabilities** and **classification tables**,
- compare a pooled-covariance classifier (LDA) with a group-specific-covariance classifier (QDA),
- reduce group separation to a small number of **canonical discriminant functions**.

It is especially useful when:

- the outcome is a small set of known classes,
- the predictors are continuous numeric variables,
- the sample is not so large that a more flexible machine-learning method is required,
- interpretability matters as much as predictive performance.

### When LDA is often preferred

LDA is often the first method to try when:

- group covariance patterns look broadly similar,
- the sample size is modest,
- some groups are small,
- you want stable estimates and interpretable canonical functions.

### When QDA is often preferred

QDA is often worth trying when:

- different groups clearly have different covariance structures,
- the class boundaries appear curved rather than roughly linear,
- every group has enough observations to estimate its own covariance matrix reliably.

### When discriminant analysis is a poor fit

Be cautious when:

- some groups have very few observations,
- the predictors are strongly non-Gaussian with many outliers,
- the number of predictors is large relative to the group sample sizes,
- the classes overlap heavily,
- the grouping variable is not a real supervised label but an exploratory construct.

In such cases, strong regularization, variable reduction, or another classifier may be more appropriate.

---

## Inputs in Excel

### Selecting variables

On the **Select Variables** tab:

- move the numeric predictor columns to **Selected Variable(s)**,
- choose the **Grouping Variable**,
- optionally choose a **Row Label Variable** for casewise output,
- use **Reload Sheet Data** if you switch worksheets.

The grouping variable must **not** also appear among the selected predictors.

### Grouping variable

The grouping variable can be text or numeric. Classes appear in first-retained-occurrence order. The class key uses invariant conversion for numbers, trims outer whitespace and compares keys with case and accents intact. Numeric `1` and text `001` identify different classes. Exact repeats belong to the same class, while `A` and `a` or `Ž` and `ž` remain distinct.

Both graphical interfaces check the original cell types and spelling in retained rows. If numeric `1` and text `1`, or text `A` and text ` A `, would reach the same key, the input is refused. Check the indicated group cells and re-enter a single representation for a shared class or give different classes distinct labels. An excluded row cannot create a collision. Enter a numeric class's canonical label with its invariant decimal spelling when assigning a custom prior, for example `1.5` in English and Slovak settings. The weight uses the input locale.

### Optional row labels

The optional row label variable is never used in the classification formulas.
It is only used to label rows in the casewise output.

### First row contains variable names

The standard workflow assumes that row 1 contains variable names.
Those names are used in the results tables.

### Missing values

The procedure supports two missing-data policies:

- **Error on missing**
- **Listwise deletion**

If listwise deletion is selected, incomplete rows are removed before fitting and are reported separately in the output.

---

## Options in BESHStatNG

## 1) Method

### Linear discriminant analysis

LDA assumes that all groups share one common within-group covariance matrix.
The group means may differ, but the covariance matrix is pooled across groups.

Use it when:

- you want the classical Fisher / pooled-covariance classifier,
- groups are small or moderately sized,
- covariance matrices do not appear radically different,
- you want canonical discriminant functions.

Why: pooling covariance information usually stabilizes estimation, especially when some groups are small.

### Quadratic discriminant analysis

QDA estimates a separate covariance matrix for every group.
This allows the class boundaries to curve.

Use it when:

- the within-group covariance structures are meaningfully different,
- you have enough data in each group,
- you care more about flexibility than about the simplest decision rule.

Why: when covariance matrices truly differ, QDA is the correct Gaussian discriminant rule and can fit more realistic boundaries.

Trade-off: it estimates many more parameters than LDA, so it is more sensitive to small sample sizes and near-singular covariance matrices.

---

## 2) Standardization

### None

Use **None** to keep the fitted covariance on the original input scale. With zero effective ridge and resolved matrices, invertible rescaling leaves LDA and QDA posterior probabilities and decisions unchanged. A diagonal ridge is applied in working units and can change that comparison.

### Z-scores

Each variable is centered by its sample mean and divided by its sample standard deviation.

Use z-scores when:

- predictors are measured in different units,
- scale differences are not substantively meaningful,
- you want each variable to contribute on a more comparable footing.

This is often the safest first choice when variables have very different magnitudes.

### Range 0 to 1

Each variable is transformed to the interval \([0,1]\) using its observed minimum and maximum.

Use this when:

- variables are naturally bounded,
- you want a common min–max scale,
- you want easy interpretability in terms of observed minima and maxima.

Trade-off: min–max scaling can be strongly affected by extreme values.

---

## 3) Missing values

### Error on missing

Choose this when:

- missingness indicates a likely data problem,
- you want to inspect the sheet before fitting,
- you do not want the active analysis sample to change silently.

### Listwise deletion

Choose this when:

- only a small fraction of rows are incomplete,
- complete-case analysis is acceptable,
- you want the model to proceed automatically after removing incomplete observations.

Be cautious when many rows would be removed or when missingness is related to group membership, because the fitted class summaries may then be biased.

---

## 4) Covariance regularization

The regularization setting adds a small ridge value to the diagonal of covariance matrices when needed:

$$
\Sigma_{\text{reg}} = \Sigma + \lambda I.
$$

In BESHStatNG, a positive value is a **base diagonal ridge**. If needed, the solver tries larger values. A request of zero starts with the unmodified matrix. The reported effective ridge distinguishes a qualified zero from a positive fallback. A fit without a numerically serviceable covariance is refused.

Use a very small positive value such as \(10^{-8}\) when:

- you want numerical protection against nearly singular covariance matrices,
- the sample size is only slightly larger than the number of predictors,
- some predictors are highly collinear.

Increase it when:

- inversions are unstable,
- QDA covariance matrices become ill-conditioned,
- tiny groups make covariance estimation fragile.

Trade-off: larger regularization improves numerical stability but slightly shrinks the covariance structure toward a spherical form.

---

## 5) Group prior probabilities

### Proportional to group sizes

The priors are estimated from the active training sample:

$$
\pi_g = \frac{n_g}{n}.
$$

Use this when:

- the observed class frequencies are representative of the real population,
- you want the fitted classifier to reflect the empirical prevalence of the groups.

Why: this is often a reasonable default for descriptive classification.

### Equal

Every group gets the same prior:

$$
\pi_g = \frac{1}{G}.
$$

Use this when:

- class sizes are imbalanced but you do not want the majority class to dominate,
- the scientific question treats the groups symmetrically,
- the training sample frequencies are not representative of deployment frequencies.

Why: equal priors make the classifier more neutral across classes.

### User-specified

You can manually enter priors such as:

```text
A=0.25; B=0.25; C=0.25; D=0.25
```

or one definition per line.

Use this when:

- you know the target population prevalences,
- misclassification costs or deployment conditions imply a specific prior structure,
- you need to reproduce another software workflow exactly.

Why: the prior probabilities shift the decision rule by \(\log \pi_g\), so they can materially change the final class assignments.

Enter exactly one positive finite weight for each retained class in either graphical interface. The entries are matched by canonical class key. Reordering source rows or entries leaves the weight assigned to each class unchanged. Correct blank, duplicate, unknown or missing labels before fitting. Weights can use any positive scale with a finite sum and must yield finite positive normalized probabilities. For example, `Ž=9;001=3` assigns 0.75 to `Ž` and 0.25 to `001`. The public Core and worksheet function entry points keep their historical input contracts.

---

## 6) Validation / resampling

### None

No extra validation pass is run.
The output still contains the **training (resubstitution) classification matrix**, which evaluates the fitted model on the same data used to train it.

Use this when:

- you are mainly interested in the fitted discriminant functions,
- the analysis is descriptive rather than predictive,
- you plan to validate externally elsewhere.

### Leave-one-out

Each observation is left out once, the model is refit on the remaining observations, and the held-out case is classified.

Use this when:

- the sample is small,
- you want a deterministic nearly full-sample validation,
- you want something less optimistic than resubstitution accuracy.

Why: every case is tested out of sample while using almost all remaining data for training.

Trade-off: it can be computationally slower and somewhat high-variance in unstable problems.

### K-fold

The active data are split into \(K\) folds. Each fold is predicted by a model fitted on the other \(K-1\) folds.

Use this when:

- you want a more standard predictive-validation workflow,
- the sample is large enough to support several test folds,
- you want a compromise between computational cost and validation realism.

Practical defaults:

- **5-fold** is a good general default,
- **10-fold** is common when the sample is moderately large.

### Holdout

A single train/test split is created. The model is trained on the training subset and evaluated on the holdout subset.

Use this when:

- the dataset is large enough to sacrifice a test set,
- you want a simple one-shot external-style validation,
- speed matters more than repeated re-fitting.

Trade-off: one split can be noisy, especially in small samples.

---

## 7) Stratified validation

For **k-fold** and **holdout**, the split can be either stratified or unstratified.

### Stratified

Each group is split approximately in proportion to its own size.

Use this when:

- the classes are imbalanced,
- you want every fold or test split to contain representation from each class,
- you want more stable validation summaries.

This is usually the preferred setting.

### Unstratified

Rows are shuffled globally without preserving group proportions.

Use this only when:

- you explicitly want a purely random split,
- the classes are large enough that accidental imbalance is not a concern.

Be cautious when classes are rare, because some folds may then contain too few observations from a group.

---

## 8) Validation folds

This option is active for K-fold validation. Enter an integer from 2 to 1,000. The default is 5, and the number of folds cannot exceed the number of retained observations.

Each training fold needs at least two observations from every retained class. For a class with \(n_g\) retained observations, at least one test fold must contain \(\lceil n_g/K\rceil\) or more from that class. Both modes require \(n_g-\lceil n_g/K\rceil\ge2\) in every class and enough rows outside the largest test fold to train all classes. Stratification also requires at least \(K\) retained observations in every class.

With class counts 3 and 5, two folds are impossible. One test fold must take at least two from the smaller class and leave at most one for training. Increasing to three folds can resolve this limit. With four folds, the smaller class fails the minimum size for stratification, while the unstratified configuration is feasible. Adding complete observations can also resolve a refusal.

A feasible unstratified configuration can still produce too few training observations in a class for a particular seed. The input check uses counts. The fit checks the realized partition and can identify the class by its ordinal. Change the split settings or supply a different seed to request another draw.

---

## 9) Holdout fraction

This option is used only when **Validation Mode = Holdout**.
It controls the fraction placed into the test set.

A value of **0.30** means roughly 30% test and 70% training.

Use smaller fractions when:

- some classes are small,
- training stability matters more than test size.

Use larger fractions when:

- the dataset is comfortably large,
- you want a more substantial test set.

The value must lie strictly between 0 and 1.

---

## 10) Random seed

The random seed controls the reproducibility of **k-fold** and **holdout** splits.

Use a fixed seed when:

- you want exact reproducibility,
- you need to compare methods on the same split,
- you are writing a report and want stable output.

The Windows form prefills the configured seed when one is available. If the Windows seed field is cleared, Core chooses a seed for the run. In the Office pane, a blank field uses the configured default when available. Entering `0` explicitly selects seed zero in either interface. Use the reported effective seed and the same retained row order and split options to replay a randomized run.

---

## Choosing options: when to use which and why

### A practical default recipe

For many ordinary multivariate classification problems, a good first run is:

- **Method:** Linear discriminant analysis
- **Standardization:** Z-scores when predictors use different units
- **Missing values:** Error on missing for the first pass
- **Regularization:** \(10^{-8}\) or another very small positive value
- **Priors:** Proportional to group sizes unless there is a strong reason otherwise
- **Validation:** Leave-one-out for small samples, 5-fold stratified for moderate samples

This is a strong starting point because LDA is stable, interpretable, and usually adequate unless there is clear evidence that within-group covariance structures differ strongly.

### 1) LDA or QDA?

#### Prefer LDA when

- group sample sizes are small or uneven,
- predictors are numerous relative to group size,
- you need stable estimates,
- you want canonical discriminant functions.

Why: LDA estimates one pooled covariance matrix rather than one per group, so it uses the data more efficiently.

#### Prefer QDA when

- every group has a healthy sample size,
- covariance patterns differ materially between groups,
- classification boundaries are unlikely to be linear.

Why: QDA allows group-specific covariance geometry and therefore curved decision boundaries.

**General practical rule:** start with LDA, then move to QDA only if there is a substantive or empirical reason.

### 2) Priors: what do they change?

Priors do not change the group means or covariance estimates, but they **do change the classification rule**.
A larger prior raises the score of that group by \(\log \pi_g\).

So:

- choose **proportional priors** when prevalence matters,
- choose **equal priors** when fairness or balanced treatment matters,
- choose **user-specified priors** when the deployment population differs from the training sample.

### 3) Standardization: when does it matter most?

Standardization matters most when predictors are on different scales.
Without it, large-scale variables can dominate the covariance structure and therefore the classifier.

A good rule is:

- **same units, same scale, scale meaning matters** → None
- **different units or wildly different variances** → Z-scores
- **bounded indicators with natural minima/maxima** → Range 0 to 1

### 4) Validation mode: which one is best?

#### Small datasets

Prefer **Leave-one-out**.

Why: it uses nearly all available data for training on every refit.

#### Moderate datasets

Prefer **5-fold stratified** or **10-fold stratified**.

Why: it gives a more typical predictive assessment without the full cost of leave-one-out.

#### Large datasets

A **holdout** split can be perfectly reasonable.

Why: with enough data, a single train/test split is simple and easy to explain.

### 5) Regularization: when should you increase it?

Increase the ridge when:

- QDA is unstable,
- groups are very small,
- predictors are nearly collinear,
- covariance matrices are close to singular.

Keep it tiny when:

- the data are well behaved,
- the main goal is classical estimation with only minimal numerical protection.

---

## Output tables

### 1) Discriminant Analysis Settings

Includes:

- Method
- Validation
- ValidationParameter
- StratifiedValidation
- Standardization
- MissingValuePolicy
- PriorMode
- ActiveObservations
- RemovedObservations
- Variables
- Groups
- CovarianceRegularization
- RandomSeed

### 2) Group Summary

One row per group, including:

- Group
- Count
- Prior
- LogDet(Cov)
- RegularizationUsed
- PctOfActive

### 3) Group Means (Original Scale)

One row per group with the predictor means on the original input scale.

### 4) Group Means (Working Analysis Scale)

Reported only when standardization is used.
These are the group means after the selected preprocessing transformation.

### 5) Preprocessing Constants

Reported only when standardization is used.
Includes, per variable:

- Location
- Scale

For z-scores, these are the sample mean and sample standard deviation.
For range 0 to 1, they are the minimum and the observed range.

### 6) Pooled Covariance Matrix (Working Scale)

Reported for **LDA** only.
This is the pooled within-group covariance matrix used in the common-covariance discriminant rule.

### 7) Linear Classification Functions (Original Input Scale)

Reported for **LDA** only.
Gives one constant and one coefficient per predictor for each group.
These expanded functions have the same ordering as the centered decision scores in exact arithmetic. For reported predictions, use the casewise classification table.

### 8) Canonical Discriminant Functions Summary

Reported for **LDA** only when at least one positive canonical root is found.
Includes:

- Function
- Eigenvalue
- CanonicalCorrelation
- Proportion
- WilksLambda(step-down)

### 9) Canonical Coefficients (Working Scale)

Reported for **LDA** only.
These coefficients define the canonical discriminant variables on the working analysis scale.

### 10) Group Centroids in Canonical Space

Reported for **LDA** only.
These are the group means after projection into the canonical discriminant space.

### 11) Training Classification Matrix (Resubstitution)

Observed-versus-predicted table for the training sample, including:

- class counts,
- row totals,
- recall percentages,
- column totals,
- precision percentages,
- overall accuracy.

### 12) Training Casewise Classification

One row per active training observation, including:

- Analysis input ordinal (`Row`). Office also provides the physical worksheet row.
- Optional row label
- Actual group
- Predicted group
- Assigned posterior probability
- Posterior probability for each group
- Squared distance to each group

The Office raw score tables use the same observation and class identities. The basic Windows `DA_CASEWISE` spill contains posteriors and distances.

### 13) Validation Classification Matrix

Reported when leave-one-out, k-fold, or holdout validation is requested.
The title reflects the chosen validation mode.

### 14) Validation Casewise Classification

Reported when validation is requested.
Contains the casewise held-out predictions and related diagnostics. Output class columns follow the retained sample's class order even when a fitted validation model encounters the classes in a different order. The assigned posterior corresponds to the predicted class column. Ties follow the training order in the model that scored the observation.

### 15) Rows Removed by Missing-Value Policy

Reported when listwise deletion removed one or more rows.
Includes the original row number and row label.

---

## Mathematical details

Let the active original predictor matrix be

$$
X = [x_i]_{i=1}^{n}, \qquad x_i \in \mathbb{R}^{p},
$$

with group labels

$$
g_i \in \{1,\dots,G\}.
$$

Let \(n_g\) be the number of active observations in group \(g\), so that

$$
\sum_{g=1}^{G} n_g = n.
$$

All formulas below are written on the **working analysis scale**, meaning after the selected standardization has been applied.

### A) Preprocessing

#### None

$$
x_i^{*} = x_i.
$$

#### Z-scores

For variable \(j\), let

$$
a_j = \bar{x}_{\cdot j}, \qquad s_j = \text{sd}(x_{\cdot j}).
$$

Then

$$
x_{ij}^{*} = \frac{x_{ij} - a_j}{s_j}.
$$

#### Range 0 to 1

For variable \(j\), let

$$
a_j = \min_i x_{ij}, \qquad r_j = \max_i x_{ij} - \min_i x_{ij}.
$$

Then

$$
x_{ij}^{*} = \frac{x_{ij} - a_j}{r_j}.
$$

The values \(a_j\) and \(s_j\) or \(r_j\) are reported in **Preprocessing Constants**.

### B) Group means and covariance matrices

For each group, the mean vector is

$$
\mu_g = \frac{1}{n_g}\sum_{i:g_i=g} x_i^{*}.
$$

The within-group covariance matrix for group \(g\) is

$$
S_g = \frac{1}{n_g-1}\sum_{i:g_i=g}(x_i^{*}-\mu_g)(x_i^{*}-\mu_g)^{\mathsf T}.
$$

With covariance regularization, the effective covariance becomes

$$
S_{g,\text{reg}} = S_g + \lambda I,
$$

possibly with additional diagonal inflation if needed to obtain a numerically positive-definite matrix.

### C) Prior probabilities

The prior for group \(g\) is denoted by \(\pi_g\), where

$$
\pi_g > 0, \qquad \sum_{g=1}^{G} \pi_g = 1.
$$

Available choices are:

- proportional priors: \(\pi_g = n_g / n\),
- equal priors: \(\pi_g = 1/G\),
- user-specified priors.

### D) Linear discriminant analysis (LDA)

LDA uses the pooled within-group covariance matrix

$$
S_p = \frac{1}{n-G}\sum_{g=1}^{G}(n_g-1)S_g.
$$

Write \(W\) for the fitted pooled covariance after any effective regularization. BESHStatNG uses it for the linear functions, squared distances and classification.

The classical discriminant score for group \(g\) is

$$
\delta_g(x) = x^{\mathsf T} W^{-1} \mu_g - \frac{1}{2}\mu_g^{\mathsf T}W^{-1}\mu_g + \log \pi_g.
$$

For the decision calculation, BESHStatNG selects a fitted class mean near each observation as a common numerical reference \(c\) on the working scale. It forms the group mean differences before solving with the fitted pooled covariance. With \(v_g=W^{-1}(\mu_g-c)\), it evaluates:

$$
\ell_g(x) = (x-c)^{\mathsf T}v_g - \tfrac12(\mu_g-c)^{\mathsf T}v_g + \log\pi_g,
\qquad \hat g(x)=\arg\max_g \ell_g(x).
$$

In exact arithmetic, these logits differ from \(\log\pi_g-\tfrac12 d_g^2(x)\) by a term common to all groups. Using a local reference helps preserve class differences when large squared distances or scores relative to a distant class round together. When needed, the implementation checks competing classes with centered pairwise comparisons. The winner and posterior normalization use the resulting decision logits with the fitted priors. Exact ties follow the fitted model's class order.

The expanded score \(\delta_g(x)\) is reported as the LDA raw score. It can also be written as a linear function in the original variables:

$$
\delta_g(x) = c_g + \sum_{j=1}^{p} b_{jg}x_j,
$$

The **Linear Classification Functions** table reports these coefficients and intercepts. When the original variables have a large common origin, evaluating the expanded expression can round neighboring scores together. The casewise decision and posterior use the centered linear expression above.

### E) Quadratic discriminant analysis (QDA)

QDA uses a separate covariance matrix for each group.
The discriminant score is

$$
\delta_g(x) = -\frac{1}{2}\log |S_{g,\text{reg}}| - \frac{1}{2}(x-\mu_g)^{\mathsf T}S_{g,\text{reg}}^{-1}(x-\mu_g) + \log \pi_g.
$$

Again, classification is by the largest score:

$$
\hat g(x)=\arg\max_g \delta_g(x).
$$

Because the quadratic form depends on \(g\), the resulting decision boundaries are generally curved.

### F) Squared distances

For interpretation, BESHStatNG also reports a squared Mahalanobis-type distance from each case to each group.

For LDA:

$$
d_g^2(x) = (x-\mu_g)^{\mathsf T} W^{-1}(x-\mu_g).
$$

For QDA:

$$
d_g^2(x) = (x-\mu_g)^{\mathsf T} S_{g,\text{reg}}^{-1}(x-\mu_g).
$$

These are not themselves the final classification rule when priors differ, but they are useful descriptive diagnostics.

### G) Posterior probabilities

Let \(\ell_g(x)\) be the LDA decision score or the QDA score above. BESHStatNG subtracts the largest score before normalizing the exponentials:

$$
P(g\mid x)=\frac{\exp\{\ell_g(x)-\max_h\ell_h(x)\}}{\sum_{j=1}^{G} \exp\{\ell_j(x)-\max_h\ell_h(x)\}}.
$$

Exact score ties select the first class in the model that scores the case. Validation reports realign the class columns to the full retained class order.

The assigned posterior probability reported in the casewise table is

$$
\max_g P(g\mid x).
$$

### H) Canonical discriminant functions (LDA only)

Canonical discriminant analysis summarizes between-group separation in a smaller number of linear combinations.
It is available only for LDA, because it is built from the pooled within-group covariance structure.

Let

$$
\bar\mu = \frac{1}{n}\sum_{g=1}^{G} n_g\mu_g
$$

be the overall mean on the working scale. If \(E\) is the within-group scatter and \(H\) is the between-group scatter, the covariance matrices use the common divisor \(n-G\):

$$
W = \frac{E}{n-G} + \lambda_{\mathrm{ridge}} I, \qquad
B = \frac{H}{n-G} = \frac{\sum_{g=1}^{G}n_g(\mu_g-\bar\mu)(\mu_g-\bar\mu)^{\mathsf T}}{n-G}.
$$

The ridge in \(W\) is the effective ridge used by the classifier. At zero ridge, this gives the classical generalized eigenproblem for \(H\) and \(E\). With positive ridge, the roots and quantities derived from them describe the regularized within-group covariance. Historical BESHStatNG output that used \(n-1\) for \(H\) alone has smaller roots. Compare the ridge and divisor conventions when comparing roots, correlations and Wilks quantities.

BESHStatNG solves the eigenproblem for the whitened matrix

$$
A = W^{-1/2}BW^{-1/2}.
$$

If \(\lambda_1,\dots,\lambda_m\) are the positive eigenvalues, where

$$
m \le \min(p,G-1),
$$

then the canonical correlations are

$$
\rho_k = \sqrt{\frac{\lambda_k}{1+\lambda_k}}, \qquad k=1,\dots,m.
$$

The reported **Proportion** values are

$$
\frac{\lambda_k}{\sum_{h=1}^{m}\lambda_h}.
$$

The reported step-down Wilks' lambda values are

$$
\Lambda_k = \prod_{h=k}^{m}\frac{1}{1+\lambda_h}.
$$

The canonical coefficient matrix defines transformed variables

$$
Z = X^{*}C,
$$

where the columns of \(C\) are the canonical coefficient vectors. Their pooled within-group covariance normalization is \(C^{\mathsf T}WC=I\) on resolved directions.
The **Group Centroids in Canonical Space** are simply the group means of these canonical scores.

!!! note
    Align a canonical axis's sign in its coefficients, centroids and scores before comparing it with another implementation. Equal roots determine a common subspace and can give different axes within that subspace.

### I) Validation procedures

Each refit learns scaling, covariance, group means and proportional priors from that split's training rows. Equal and custom priors keep the requested intent by class key. The held-out rows are transformed using the training constants. The overall fitted result keeps the resubstitution statistics separately.

#### Leave-one-out

For each \(i=1,\dots,n\):

1. remove observation \(i\),
2. refit the model on the remaining \(n-1\) observations,
3. classify the held-out observation.

This produces an out-of-sample prediction for every active case.

#### K-fold validation

The active observations are partitioned into \(K\) folds.
For each fold \(k\):

1. fit the model on all rows not in fold \(k\),
2. predict the rows in fold \(k\).

If stratification is requested, the fold assignment is balanced within each group as far as possible.

#### Holdout validation

A single test set of size approximately

$$
\text{round}(n\times f)
$$

is created, where \(f\) is the holdout fraction.
The model is fitted on the remaining rows and used to predict the test set.
If stratified holdout is selected, the split is performed within each group.

### J) Classification matrix metrics

For a confusion matrix with counts \(N_{gh}\), where observed group \(g\) is predicted as \(h\):

- **row total:** \(R_g = \sum_h N_{gh}\)
- **column total:** \(C_h = \sum_g N_{gh}\)
- **overall accuracy:**

$$
\text{Accuracy} = \frac{\sum_g N_{gg}}{\sum_{g,h} N_{gh}}
$$

- **recall for group \(g\):**

$$
\text{Recall}_g = \frac{N_{gg}}{R_g}
$$

- **precision for group \(g\):**

$$
\text{Precision}_g = \frac{N_{gg}}{C_g}.
$$

BESHStatNG reports recall and precision as percentages. A rate with a zero denominator is unavailable. Misclassification is the off-diagonal count divided by the total case count in the corresponding confusion matrix. In holdout validation that total includes only the test observations.

---

## R code (reference)

The following script reproduces the main fitted workflow from the screenshots using classical LDA with proportional priors. It is intended as a **reference comparison**, not as a promise of byte-for-byte identity.

```r
# Discriminant analysis reference for the protein-consumption example

library(MASS)

dat <- read.csv("011xyzscatterplot_gif.csv", check.names = FALSE)
dat$Group <- factor(dat$Group)

xvars <- c("RedMeat", "WhiteMeat", "Eggs", "Milk", "Fish",
           "Cereals", "Starch", "Nuts", "Fr&Veg")

# LDA comparable to the screenshot settings
fit_lda <- lda(Group ~ RedMeat + WhiteMeat + Eggs + Milk + Fish +
                     Cereals + Starch + Nuts + `Fr&Veg`,
               data = dat,
               prior = prop.table(table(dat$Group)))

pred_lda <- predict(fit_lda, dat)
table(Observed = dat$Group, Predicted = pred_lda$class)
pred_lda$posterior
pred_lda$x   # canonical discriminant scores

# QDA analogue
fit_qda <- qda(Group ~ RedMeat + WhiteMeat + Eggs + Milk + Fish +
                     Cereals + Starch + Nuts + `Fr&Veg`,
               data = dat,
               prior = prop.table(table(dat$Group)))

pred_qda <- predict(fit_qda, dat)
table(Observed = dat$Group, Predicted = pred_qda$class)
```

### Expected differences vs R, SPSS, SAS, or other software

- **Canonical axes can differ by sign.** Multiplying a canonical function by \(-1\) does not change the solution.
- **Regularization can change results slightly.** BESHStatNG adds a small covariance ridge for numerical stability.
- **Posterior probabilities depend on priors.** Matching another package requires matching the prior setting exactly.
- **Validation results depend on the split.** For k-fold and holdout validation, match both the random seed and the stratification rule.
- **QDA is especially sensitive to covariance handling.** Small numerical differences can become visible when group covariance matrices are nearly singular.

---

## References

1. Anderson, T. W. (2003). *An Introduction to Multivariate Statistical Analysis* (3rd ed.). Wiley.
2. Fisher, R. A. (1936). The Use of Multiple Measurements in Taxonomic Problems. *Annals of Eugenics*, 7(2), 179–188.
3. Hastie, T., Tibshirani, R., & Friedman, J. (2009). *The Elements of Statistical Learning* (2nd ed.). Springer.
4. Johnson, R. A., & Wichern, D. W. (2007). *Applied Multivariate Statistical Analysis* (6th ed.). Pearson.
5. Venables, W. N., & Ripley, B. D. (2002). *Modern Applied Statistics with S* (4th ed.). Springer.

## See also

- [Principal Component Analysis](principal-component-analysis.md)
- [Factor Analysis](factor-analysis.md)
- [K-Means Clustering](k-means-clustering.md)
- [Hierarchical Clustering](hierarchical-clustering.md)
- [Home](../index.md)
