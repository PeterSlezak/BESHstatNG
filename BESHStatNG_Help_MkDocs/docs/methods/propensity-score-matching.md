# Propensity Score Matching

**Includes:** Propensity-score estimation by logistic regression or supplied scores; nearest-neighbor matching; optimal pair matching; propensity-score weighting; subclassification; coarsened exact matching; exact matching restrictions; calipers; common-support and propensity-score trimming; ATT, ATC, ATE, and ATO estimands; balance diagnostics; Love plot; overlap and weight diagnostics; AIPW doubly robust estimates; and Rosenbaum-style sensitivity analysis.  
**Purpose:** Estimate treatment effects in observational data by improving balance in measured pre-treatment covariates between treated and control groups.

---

## Office development pane

Open **Propensity Score Matching** and select a complete rectangular range. Specify whether the range has headers, and assign roles by column position within that range. The private development editor supports binary logistic estimation or supplied probabilities, an optional subject label and a numeric outcome for effect estimation. For nearest-neighbor ATT or ATC, choose the matching distance, focal order, ratio and replacement settings. Provide a seed for randomized order to replay the same selection on the same captured rows. Selecting an exact-match field restricts eligible partners to the same group.

Use consistent numeric 0/1, Boolean or two-level text treatment data. For text, enter the exact treated label. Use supplied probabilities strictly between 0 and 1, and check which arm the score column describes. Choose the final treated arm if the input is already oriented to the selected analysis. Choose the original treated arm if the input retains pre-reversal coding. The pane complements the latter probabilities once when treatment is reversed. Assign at least one covariate even when using supplied probabilities. The pane refuses incomplete selections before fitting. Review the retained cohort and the source rows for each partner before choosing where to publish the report.

The design options also include optimal pair matching, weighting, subclassification and coarsened exact matching. Optimal pairing uses 1:1 pairs without replacement. Calipers limit pair designs, and the editor exposes the available support, trimming and exact-group controls for the selected method. Inspect the paired source rows or retained weights and strata before interpreting effects for the adjusted population.

Balance, overlap and weight diagnostics use the selected design's final weights. The pane previews absolute SMD by covariate in the same order as the Love plot data table. Each covariate row has one caption, including rows with repeated names or long names that wrap. An undefined SMD has no marker or leader. A finite zero appears at the origin of the SMD axis. The threshold is a descriptive guideline and defaults to 0.10. Worksheet publication can use a static image with permission. When images are disabled, the data table remains available and the pane explains the omission. The score distribution can be an editable XY chart with the two arm counts at the midpoints of the bins in the overlap table. With an outcome, the report can include a difference for the selected estimand. Normal intervals are conditional on the fixed design and are available for eligible disjoint matched sets or supplied-score weighting. The pane withholds the matched-set interval when the same subject contributes to multiple sets. It offers AIPW for untrimmed weighting and the Rosenbaum sign sensitivity grid for 1:1 pairs without replacement.

### Review worksheet plots

Choose the output destination and select **Inspect output destination** or **Write results**. For a report with plots, the pane shows the checked outcome for each plot before writing. Expand a plot to see its source worksheet and the exact X and Y ranges for each editable series. The review also names any linked result table and identifies a helper block when the chart uses one. A picture or an omitted plot has no worksheet series ranges. An occupied destination also requires overwrite approval.

- The **pane preview** is available independently of worksheet output. Excel controls editable chart axes and layout, so tick labels and spacing may differ.
- An **editable Excel chart** has editable series and formatting. Keep the linked result or helper cells. Editing the chart does not repeat the statistical fit.
- A **static worksheet picture** can be moved and resized. It has no editable series and does not update when cells change. It is offered only for eligible fallbacks and requires permission.
- An **omitted plot** has a reason in the review. Available tables and other eligible charts can still be written. A picture cannot supply missing required data or make a scientifically unavailable result valid.

For example, select **Editable charts only** to keep an eligible score distribution and omit the Love picture. The Love data table and pane preview remain available. The review explains that the Love plot needs a picture to preserve its appearance. Select **Editable charts, with pictures when needed** to include it when the destination can create pictures. If the editable distribution lacks usable helper cells, inspect another location. Increase the output limit if the review identifies a cell allowance shortfall. The distribution still uses an editable chart. Select **Tables only** to omit both plots. Changing the choice clears the earlier inspection. Check the destination again and confirm the revised output using the same fitted results.

Open the retained Love plot and select **Prepare chart file** to download SVG, PNG or raster PDF. Export keeps the covariate captions and their order. A finite zero still has a marker, and an undefined SMD keeps its caption. Worksheet picture permission and overwrite approval remain separate from download. For example, try **900 × 520 CSS px** for the Love plot. If you request a size that exceeds the measured worksheet lane, the review can omit the Love picture and retain the linked score distribution and the result tables. Use a smaller size or change the destination, then inspect the revised plan. See [Export Chart](../export-chart.md#office-development-pane).

### Logistic coding and terms

In the estimated-score editor, mark categorical covariates and enter a reference level when the intercept is active. Text references must match a level in the captured data. Numeric references use the selected display culture. When available, use typed polynomial or interaction terms that refer to covariate columns in the same selection. A polynomial uses a continuous column and a degree from 2 through 6. An interaction uses at least two distinct covariates. The design expands terms and category indicators first and then, if selected, standardizes the expanded columns for the logistic fit. Check the coding, expanded column names, coefficient map and design-matrix output before interpreting predictions. The outcome is a separate effect-analysis role.

For a no-ridge check, enter two levels of X with four rows per level. At X=0 use treatment `1,0,0,0`, and at X=1 use `1,1,1,0`. Keep the intercept and turn off standardization. The probabilities are .25 and .75, with coefficients \(-\ln(3)\) and \(2\ln(3)\). When X is represented as a factor, switch the reference between 0 and 1. This changes coefficient signs and the intercept, while retaining the same probabilities. In an independent full-rank design with continuous X and Y, the raw X² and X×Y columns at `(2,3)` have values 4 and 6. Verify that changing the outcome alone leaves the fitted scores and partners unchanged when the same rows remain eligible.

!!! note "Slovensky · súkromný vývojový panel Office"
    Vyberte jeden súvislý rozsah a priraďte stĺpce podľa ich pozície v rozsahu. Zvoľte logistický odhad alebo zadané pravdepodobnosti. Pri texte uveďte presné označenie liečenej skupiny. Pri zadanom skóre skontrolujte, ktorej skupine pravdepodobnosť patrí. Pred zápisom skontrolujte použité pozorovania a zdrojové riadky partnerov.

    Pre párové metódy možno zadať maximálnu vzdialenosť. Pri podtriedach skontrolujte počet pozorovaní z každej skupiny a výsledné váhy. ATO váži spoločnú oblasť prekrytia ramien, ATM používa počet menšieho ramena v bunke. Loveov graf vychádza z rovnakého návrhu ako tabuľka vyváženosti. Každý riadok má jeden popis vrátane riadkov s rovnakým názvom. Nedefinované SMD nemá značku ani spojnicu k popisu. Nulové SMD sa zobrazí pri nule. Pri povolenom vložení obrázka má graf rovnaké popisy ako náhľad. Pri opakovanom použití subjektov panel nezobrazuje interval pre nezávislé páry.

    Loveov graf môžete stiahnuť ako SVG, PNG alebo rastrové PDF aj pri výstupe iba tabuliek. Povolenie vložiť obrázok a súhlas s prepísaním buniek sa udeľujú samostatne. Ak sa Loveov graf nezmestí, zmenšite ho alebo zmeňte cieľ a znova skontrolujte výstup. Vhodný upraviteľný graf rozdelenia skóre môže zostať vo výstupe.

    Po kontrole cieľa panel pre každý graf uvedie, či sa vloží upraviteľný graf Excelu alebo statický obrázok, alebo či sa graf vynechá. Pri voľbe **Iba upraviteľné grafy** môže rozdelenie skóre zostať upraviteľné a Loveov graf zostane dostupný v náhľade a tabuľke. Voľba **Upraviteľné grafy, podľa potreby obrázky** dovolí vložiť aj jeho obrázok, ak ho Excel dokáže vytvoriť. Obrázok nemá upraviteľné rady a pri zmene buniek sa neaktualizuje. Po zmene voľby znova skontrolujte cieľ a potvrďte zápis. Analýzu nemusíte spúšťať znova.

## Overview

Propensity-score methods are used when treatment assignment was not randomized and the treated and control groups differ in measured baseline covariates. The **propensity score** is the conditional probability of receiving treatment given the observed covariates:

$$
e(x) = P(T = 1 \mid X = x),
$$

where \(T\) is the binary treatment indicator and \(X\) is the vector of measured pre-treatment covariates.

BESH Stat NG can use the propensity score in several ways:

- match treated and control subjects with similar scores or similar covariate profiles;
- weight observations so the weighted treated and control groups represent a target population;
- divide observations into score strata and combine stratum-specific effects;
- coarsen covariates into matching strata and compare treated/control observations inside those strata.

The main goal is not to make the propensity-score model itself predictive. The main goal is to produce a comparison where measured pre-treatment covariates are balanced between the treatment groups before estimating the treatment effect.

!!! warning "Measured confounding only"
    Propensity-score methods adjust for measured covariates only. They do not remove bias from unmeasured confounding, post-treatment variables, incorrect treatment timing, poor overlap, or a poorly specified scientific question. Always inspect overlap and balance diagnostics before interpreting treatment-effect estimates.

---

## When to use it

Use Propensity Score Matching when:

- the treatment is binary, such as `0 = control` and `1 = treated`;
- the data are observational rather than randomized;
- you have pre-treatment covariates that may affect both treatment assignment and outcome;
- you want an adjusted treatment effect such as ATT, ATC, ATE, or ATO;
- you need an auditable Excel output showing scores, weights, matched pairs, excluded observations, and balance diagnostics.

Do not use it when:

- treatment has more than two levels;
- treatment is continuous;
- key confounders are unmeasured;
- covariates were measured after treatment started;
- there is no overlap between treated and control subjects;
- treatment timing or outcome timing is ambiguous.

Multi-category and continuous-treatment propensity-score methods are not currently implemented in this dialog.

---

## Data layout

A typical worksheet has one row per subject and one column per variable.

| Column type | Example | Required? | Notes |
|---|---|---:|---|
| ID | `id` | Optional | Used for output labels and audit tables. If omitted, source row identifiers are used. |
| Treatment | `treatment` | Yes | Binary treatment indicator. Usually `0 = control`, `1 = treated`. |
| Outcome | `outcome_mdvis` | Yes | Numeric outcome used for treatment-effect summaries. |
| Covariates | `age`, `baseline`, `site`, `health` | Yes | Pre-treatment variables used for score estimation and balance diagnostics. |
| Supplied score | `pscore` | Conditional | Required only when using an existing propensity-score column. Values must be in `(0, 1)`. |
| Exact groups | `sex`, `site` | Optional | Matching can be restricted to subjects in the same exact-group combination. |

Rows with missing or invalid treatment, outcome, covariate, or supplied-score values cannot be analyzed. **Input Data** lists the rows retained after import and alignment. **Source Row** identifies the original worksheet row; an optional ID is a display label and can repeat. Match-set IDs identify matching sets and are separate from worksheet rows and display IDs.

The data import summary counts rows dropped during alignment. Those dropped rows are absent from Input Data and Row Audit; these sheets are not a complete record of every rejected source row. Row Audit reports the backend's support/trimming flags and weights for retained input rows. A retained input row can have zero effective weight.

---

## User interface workflow

In Excel ribbon:

**BESH Stat NG → Analyse → Causal Inference → Propensity Score Matching**

A typical workflow is:

1. Select the worksheet containing the data.
2. Select treatment, outcome, ID, covariate, supplied-score, and exact-group columns as needed.
3. Choose whether the propensity score should be estimated or supplied from an existing column.
4. Select the adjustment method and estimand.
5. Configure matching, weighting, subclassification, or coarsened exact matching options.
6. Select diagnostics and output options.
7. Run the analysis. BESH Stat NG writes a new formatted workbook.

### Data tab

![Propensity Score Matching data tab](../assets/images/205propensityscorematching/205propensityscorematching_data.png)

Use the data tab to define the analysis roles. Treatment and covariates are required. Select an outcome to estimate effects, or leave it empty to inspect design and balance. ID, supplied propensity score, and exact-group variables are optional depending on the selected method.

### Propensity model tab

![Propensity Score Matching propensity model tab](../assets/images/205propensityscorematching/205propensityscorematching_propensitymodel.png)

Use this tab to decide whether the score is estimated from the selected covariates or read from an existing score column.

### Adjustment-method options

![Propensity Score Matching adjustment options](../assets/images/205propensityscorematching/205propensityscorematching_options.png)

The available controls change depending on the selected adjustment method. Unsupported combinations are rejected rather than silently redirected to another analysis.

### Diagnostics and output

![Propensity Score Matching diagnostics and output tab](../assets/images/205propensityscorematching/205propensityscorematching_diagnosticsandoutput.png)

Use this tab to set balance thresholds, overlap diagnostics, weight diagnostics, and the Love plot output.

---

## Statistical details

### Propensity-score model

When logistic regression is selected, the treatment model is

$$
\operatorname{logit}\{e(x_i)\}
  = \log\left(\frac{e(x_i)}{1-e(x_i)}\right)
  = \beta_0 + x_i^T\beta.
$$

The fitted score is

$$
\hat e_i = \frac{1}{1 + \exp(-\hat\eta_i)},
\qquad
\hat\eta_i = \hat\beta_0 + x_i^T\hat\beta.
$$

The logistic score model supports the same regression-design style used by other BESH Stat NG regression dialogs. Ridge stabilization can be used when the treatment model is difficult to fit because of near-separation or high collinearity. With a ridge penalty \(\lambda\), the fitted coefficients are estimated by maximizing a penalized log-likelihood, equivalently adding a penalty term such as

$$
\lambda \sum_{j=1}^{p} \beta_j^2,
$$

usually excluding the intercept from the penalty.

!!! tip "Do not judge the score model by prediction alone"
    A high predictive score model is not automatically a good adjustment model. The important question is whether the selected adjustment method improves covariate balance and preserves sufficient overlap.

### Treatment-effect estimands

Let \(Y(1)\) and \(Y(0)\) be the potential outcomes under treatment and control. BESH Stat NG supports the following estimands where the selected method allows them.

| Estimand | Target population | Definition | Recommended use |
|---|---|---|---|
| ATT | Treated subjects | \(E[Y(1)-Y(0)\mid T=1]\) | Use when the question is “what was the effect among those who received treatment?” This is common for matching. |
| ATC | Control subjects | \(E[Y(1)-Y(0)\mid T=0]\) | Use when the question is “what would happen if controls had received treatment?” |
| ATE | Whole eligible sample | \(E[Y(1)-Y(0)]\) | Use when the goal is an effect for the full study population and overlap is adequate. |
| ATO | Overlap population | Weighted effect in subjects with clinical equipoise | Use when overlap is limited and the most reliable target is the region where treated and control subjects both occur. |
| ATM | Matching-weight population | Effect weighted by the smaller treatment arm in each contributing cell | Use when the design weights strata by the number of potential cross-arm matches. |

Nearest-neighbor and optimal pair matching expose ATT and ATC. Weighting, subclassification, and coarsened exact matching expose ATT, ATC, ATE, and ATO. ATM is offered for subclassification and coarsened exact matching.

### Nearest-neighbor matching

Nearest-neighbor matching selects comparison subjects with the smallest distance from each focal subject. For ATT, treated subjects are focal; for ATC, control subjects are focal.

For propensity-score distance,

$$
d_{ij} = |\hat e_i - \hat e_j|.
$$

For logit-propensity distance,

$$
d_{ij} = |\operatorname{logit}(\hat e_i) - \operatorname{logit}(\hat e_j)|.
$$

A 1:k match selects up to \(k\) closest eligible comparison subjects per focal subject. With replacement, the same comparison subject may be reused. Without replacement, a comparison subject can be used only once.

Recommended starting choice:

- use ATT if the treated subjects are the main scientific target;
- start with 1:1 or 1:2 matching;
- start without replacement for simple auditability;
- inspect balance and unmatched rows;
- add calipers or exact matching only when justified by the design question.

### Calipers

A caliper limits the maximum allowed matching distance. A candidate match is accepted only when

$$
d_{ij} \le c.
$$

BESH Stat NG supports several caliper scales.

| Caliper scale | Meaning | When to use |
|---|---|---|
| None | No maximum distance | Use for initial exploration and examples. |
| Raw propensity score | Maximum absolute difference in \(\hat e\) | Easy to explain, but scale may be uneven near 0 or 1. |
| Standardized propensity score | Raw score distance divided by score standard deviation | Useful when you want a scale-free threshold. |
| Logit propensity score | Maximum absolute difference in logit scores | Often more stable across the score range. |
| Standardized logit propensity score | Logit-score distance divided by logit-score standard deviation | Common practical choice for caliper matching. |

A caliper may improve balance and reduce poor matches, but it can also leave observations unmatched and change the target population.

For nearest-neighbor matching, the standardized scales use a sample standard deviation from all scored rows, including rows later excluded by trimming or common support. Optimal pair matching uses the rows remaining after those restrictions. The engine uses a denominator of 1 when that standard deviation is zero or unavailable. For raw-score boundary checks, an anchor at 0.5 and candidate at 0.25 are exactly 0.25 apart. A raw-score caliper of 0.25 accepts that candidate.

### Mahalanobis distance

Mahalanobis distance compares multivariate covariate profiles:

$$
d_{ij}^{M} = \sqrt{(x_i-x_j)^T S^{-1}(x_i-x_j)},
$$

where \(S\) is a covariance matrix for the matching covariates. This distance accounts for the scale and correlation of covariates.

Use Mahalanobis distance when matching should be based directly on covariate profiles. Use **Mahalanobis within a propensity-score caliper** when you want to restrict matches to similar propensity scores but choose the best covariate-profile match inside that caliper.

### Exact matching restrictions

Exact matching restricts eligible pairs to the same exact-group combination. For example, exact matching on `sex` and `site` prevents a treated subject in one sex/site combination from being matched to a control subject in another combination.

When you select several exact columns, matching compares each cell value in the selected column order. Text is case-sensitive and spaces are significant in retained values. A number and text that looks like that number form separate groups. Reports quote text in multi-column group labels so that entries containing `|` remain readable. Nearest-neighbor matching, optimal matching, subclassification, and coarsened exact matching use these same group identities. Ordinary weighting does not accept exact groups.

Enter this example at worksheet row 12, with the column headings above it. Use supplied scores, `X` as a covariate, and both exact columns, in order. Leave the outcome empty.

| Row | Treatment | Score | X | Exact1 | Exact2 |
|---:|---:|---:|---:|---|---|
| 12 | 1 | .20 | 1 | A \| B | C |
| 13 | 0 | .80 | 2 | A \| B | C |
| 14 | 1 | .80 | 3 | A | B \| C |
| 15 | 0 | .20 | 4 | A | B \| C |

Use ATT with raw probability distance, 1:1 matching without replacement, and leave trimming and support restrictions off. A caliper of .10 leaves no eligible pairs. A caliper of .70 pairs 12 with 13 and 14 with 15, with distance .60 for each pair. With exact matching off, a caliper of .10 permits 12 with 15 and 14 with 13 at distance zero.

Use exact matching for variables that should not be crossed in the study design, such as site, country, sex, risk stratum, or calendar period. Be careful: too many exact restrictions can make matching impossible in small datasets.

### Optimal pair matching

Optimal pair matching first finds the largest number of eligible 1:1 pairs without replacement in each exact group. It then minimizes total distance among solutions of that size. Forbidden pairs are excluded from both steps. True distance ties use a deterministic choice for the same input order.

For a check, enter treated scores .250 and .375 in rows 12 and 13, and control scores .375 and .875 in rows 14 and 15. Add a varying covariate, keep all four rows in one group and choose optimal ATT, raw probability distance and a .25 caliper. The only possible control is row 14. The optimum is row 13 to row 14 at distance 0. Reorder the treated records and check the same subject IDs. With treated scores `.25, .375, .875` and control scores `.375, .875, .75`, the same settings yield two zero-distance pairs.

Use optimal pair matching when:

- 1:1 matching is desired;
- replacement should not be used;
- the global distance solution matters more than the sequential order of greedy matching.

### Propensity-score weighting

Weighting keeps all eligible observations but gives them different weights. Let \(e_i=\hat e(x_i)\). Common unstabilized weights are:

| Estimand | Treated weight | Control weight |
|---|---:|---:|
| ATE | \(1/e_i\) | \(1/(1-e_i)\) |
| ATT | \(1\) | \(e_i/(1-e_i)\) |
| ATC | \((1-e_i)/e_i\) | \(1\) |
| ATO | \(1-e_i\) | \(e_i\) |

Weights can be normalized to the sample size for easier interpretation. Large weights indicate that some subjects are standing in for many others and can make estimates unstable. Always check effective sample size and extreme weight diagnostics.

The effective sample size is commonly summarized as

$$
ESS = \frac{\left(\sum_i w_i\right)^2}{\sum_i w_i^2}.
$$

### Subclassification

Subclassification divides subjects into propensity-score strata, often quintiles. Effects are estimated within strata and then combined across strata. Each contributing stratum must have both treated and control observations. The same retained strata can be inspected without an outcome.

For a stratum or coarsened exact cell with treated count (T) and control count (C), the effect and balance use the same final weights. The mass in **each** arm is proportional to the quantity below. An arm without a counterpart contributes zero to the contrast.

| Target | Mass per arm | Weight per treated observation | Weight per control observation |
|---|---:|---:|---:|
| ATT | (T) | (1) | (T/C) |
| ATC | (C) | (C/T) | (1) |
| ATE | (T+C) | ((T+C)/T) | ((T+C)/C) |
| ATO | (TC/(T+C)) | (C/(T+C)) | (T/(T+C)) |
| ATM | (min(T,C)) | (min(T,C)/T) | (min(T,C)/C) |

ATO is overlap weighting and uses empirical cell propensity (T/(T+C)). ATM is matching weighting and gives the smaller arm's count as each arm's mass. The reviewed subclassification example used smaller-arm mass under the ATO label. Select ATM where available to reproduce that weighting. Ordinary continuous-score ATO still uses (1-e) for treated and (e) for controls. See [PSweight, Table 2](https://journal.r-project.org/articles/RJ-2022-011/).

For the two-stratum example, enter supplied scores `.10,.15,.20,.25,.30,.70,.75,.80,.85,.90`, treatment `1,1,1,1,0,1,1,0,0,0` and outcomes `4,4,6,6,2,13,15,5,6,7`. Use two quantile strata with a cut of .50. Check for counts `(4,1)` and `(2,3)` and contrasts 3 and 8. This gives ATT (14/3), ATC (27/4), ATE (11/2), ATO (6) and ATM (19/3). ATO masses are .8 and 1.2. ATM masses are 1 and 2. To reproduce the cell control with coarsened exact matching, use a categorical covariate with separate labels for the first and last five records and verify the same arm counts in the cell output.

Use subclassification when:

- you want a simple stratified design;
- you want to retain most observations;
- matching is too restrictive but weighting feels too sensitive to extreme weights.

### Coarsened exact matching

Coarsened exact matching groups subjects by coarsened versions of selected covariates. For example, a continuous baseline measure may be divided into bins. Treated and control subjects are then compared only within the same coarsened stratum.

Use coarsened exact matching when:

- exact balance on coarse categories is preferred;
- covariates have meaningful categories or cut points;
- you want a transparent, design-based adjustment.

### Common support and trimming

Common support means the score range where treated and control groups overlap. Observations outside overlap may be poor candidates for causal comparison.

BESH Stat NG can exclude observations based on common support or user-defined score trimming. If trimming is used, the estimand is interpreted for the remaining eligible population, not the original full dataset.

Trimming keeps scores equal to either trimming bound. Check the original score, each eligibility step and the final design weights. A scientific trimming bound is an explicit choice, separate from numerical protection used to evaluate a logit or weight. Within exact groups, a group that loses an arm can no longer provide a contrast. Restricting to the intersection of disjoint arm ranges leaves no eligible overlap.

| Adjustment | Trimming and common support | Effect of exact groups |
|---|---|---|
| Nearest neighbor | Apply both before pair selection. | Pair candidates must share a group. Support is calculated within each group. |
| Optimal pairs | Apply both before constructing feasible pair edges. | Solve each group separately on its eligible rows. |
| Subclassification | Retain eligible rows before forming quantile strata. | Form separate quantile strata within each exact group. |
| Weighting | Apply both before constructing weights and normalizing the retained design. | Exact groups are unavailable for ordinary score weighting. |
| Coarsened exact matching | Retain eligible rows before constructing coarsened cells. | Exact group labels separate cells, alongside their coarsened values. |

Within an exact group, a one-arm group is ineligible for a contrast. The worksheet audit distinguishes exclusions from retained observations with no partner or zero weight.

### Refitting after trimming

Where the editor offers **Refit propensity model after trimming**, the default is off. First fit the model on the complete case cohort. Apply the requested trimming and support restrictions to the initial probabilities. The optional second logistic fit uses the retained rows and provides updated scores for final adjustment. Cohort membership and support from the first pass remain fixed. Review the input counts and both score columns. A supplied score cannot be re-estimated from this option. If the retained data lose an arm or no longer support the requested model, check the fit diagnostic and revise the restrictions.

For an estimated-score check, enter 8 observations each at `X=0`, `X=1` and `X=2`, with 3, 2 and 7 treated observations respectively. Fit a logistic model with intercept, X, zero ridge and no standardization. The original fitted probabilities are `.25, .50, .75`. Trim below `.30`, keep the full upper bound and leave support unrestricted. X=0 is removed. With refitting enabled, the remaining groups receive `.25` and `.875` from their fractions 2/8 and 7/8. The X=1 rows remain in the design even though the updated probability is below the original bound.

---

## Diagnostics

### Standardized mean difference

For a continuous covariate, the standardized mean difference is

$$
SMD = \frac{\bar x_1 - \bar x_0}{s_p},
$$

where

$$
s_p = \sqrt{\frac{s_1^2+s_0^2}{2}}.
$$

For binary indicators, the means are proportions. BESH Stat NG reports SMD before and after adjustment. Each reported sample uses its own weights to calculate the two sample variances. Zero or unavailable pooled variation makes the SMD undefined.

Common review rules:

- \(|SMD| < 0.10\): often considered good balance;
- \(0.10 \le |SMD| < 0.20\): may be acceptable depending on context;
- \(|SMD| \ge 0.20\): usually deserves review.

These are practical conventions, not formal proof of unbiasedness.

### Variance ratio

For continuous covariates, the variance ratio is

$$
VR = \frac{s_1^2}{s_0^2}.
$$

Values far below 1 or far above 1 indicate unequal spread between groups. A common practical review range is approximately 0.5 to 2.

### eCDF diagnostics

The empirical cumulative distribution function (eCDF) diagnostics compare the full covariate distributions rather than only means or variances. The maximum eCDF difference is closely related to the Kolmogorov-Smirnov distance:

$$
\max_x |F_1(x)-F_0(x)|.
$$

Large eCDF differences indicate distributional imbalance that may not be visible from the SMD alone.

### Love plot

The Love plot displays absolute SMD values before and after adjustment. Points to the right of the vertical threshold line indicate variables that remain imbalanced.

The Love Plot sheet contains a source table and, when Excel chart creation succeeds, a native chart. Variables are ordered by the largest finite absolute SMD across the before, after-matching and after-weighting series, then by name. A covariate with an undefined SMD keeps its label. An undefined SMD contributes no marker. A chart creation failure leaves the source table and adds a chart warning. Diagnostic and matched-output sheets depend on the selected outputs and available results; weighting, subclassification and CEM do not imply pair links.

This Love-plot workflow describes the Windows Excel-DNA dialog. See the Office development pane section for the worksheet roles and design settings in that editor.

![Propensity Score Matching Love plot](../assets/images/205propensityscorematching/205propensityscorematching_loveplot.png)

### Weight diagnostics

For weighting methods, review:

- effective sample size;
- maximum weight;
- coefficient of variation of weights;
- number of extreme weights;
- treated/control weight summaries.

Low ESS or extreme weights can indicate poor overlap or an unstable target estimand.

### Augmented weighting and analytic uncertainty

Ordinary weighting computes a contrast from weighted observed outcomes. Augmented inverse-probability weighting (AIPW) also fits an outcome regression in each treatment arm and adds residual corrections. Select a weighting design with an outcome and leave trimming, support restrictions, and exact groups off to request AIPW. In Windows, the Diagnostics sheet includes the AIPW table when diagnostic output is enabled. For an existing worksheet handle, request `aipw` through `BESH.PS.TABLE`.

For eligible supplied probabilities, the approximate 95% normal interval treats the probabilities as fixed and assumes independent observations. It uses the centered contribution for the chosen estimand. The centering mass is one for ATE, the treated indicator for ATT, the control indicator for ATC, and each row's own overlap mass for ATO. The standard error divides the sample variance of those normalized contributions by the complete cohort size before taking the square root. With fitted propensity scores, the report can retain a valid AIPW point estimate and leaves the analytic standard error and limits blank. An invalid required contribution makes the estimate unavailable for the cohort. An invalid variance or interval leaves only the valid point estimate.

To check ATT, use eight rows with treatment `1,1,1,1,0,0,0,0`, X `-1,-1,1,1,-1,-1,1,1`, and supplied scores .50. Enter outcomes `4,6,6,4,4,6,4,6`. The AIPW estimate is 0 and its standard error is \(\sqrt{4/7}\), about .755929. Add 3 to the four treated outcomes. The estimate becomes 3 and both limits rise by 3. The standard error stays the same. In the reviewed version, the shifted standard error was 1.362770.

For ATO on the same shifted outcomes, use scores `.50,.25,.25,.50` in each arm. The overlap mass sums to 7/4, the estimate is 23/7 and the squared standard error is 14200/16807. If the last two control outcomes are swapped, the estimate is 25/7 and the squared standard error is 13568/16807. Each variant keeps its interval width when the treated outcomes are shifted.

**Slovensky.** Pri presnom párovaní musia súhlasiť hodnoty vo všetkých vybraných stĺpcoch v danom poradí. Číslo 1 a text „1“ sa rozlišujú. Rozšírené váženie AIPW používa aj modely výsledku v oboch skupinách. V uvedenom príklade ATT sa po pridaní 3 k výsledkom liečených zmení odhad z 0 na 3 a štandardná chyba zostane približne 0,755929. Pri odhadnutom skóre náchylnosti zostávajú analytická štandardná chyba a obe hranice prázdne.

### Resampling and intervals

For a weighting design with an outcome, enter a bootstrap count and seed in the private Office pane or on the Excel-DNA **Diagnostics & Outputs** tab. Leave the draw count at `0` to keep bootstrap off. The bootstrap samples complete preweighting rows with replacement using the requested seed. It refits estimated logistic scores and carries supplied scores with their sampled rows. Each draw rebuilds the eligible design and recomputes weights for the selected estimand. The report shows the seed, original estimate, requested, attempted, successful and failed counts, and the reasons for failed draws. In Excel-DNA, the existing `BESH.PS.FIT` diagnostic options accept `bootstrapReplicates=5;bootstrapSeed=12345`. Retrieve `bootstrap` or `bootstrapDraws` through `BESH.PS.TABLE` with that fitted handle.

A 95% percentile interval requires at least **100 successful draws**, **80% success**, and different 2.5th and 97.5th percentile endpoints. The count and proportion guard against very sparse or failure-dominated empirical tails within the product's resampling budget. These thresholds do not guarantee adequate precision or valid inference for a particular observational design. The main effect and diagnostic summaries remain available when the interval is unavailable.

For the five-draw diagnostic, use supplied probabilities `.5,.5`, one treated outcome 8, one control outcome 5, a varying covariate and seed 12345. Two draws estimate 3 and three lack an arm. Diagnostic SD is 0 and both interval endpoints are unavailable. The reviewed implementation showed `[3,3]` for this example. That value is historical and is no longer an inferential result.

A row bootstrap can be used as a diagnostic only where the effect estimator and design justify that resampling unit. Pairing, partner reuse and sparse support may invalidate inference from ordinary row resampling. A simple interval calculated from paired differences requires eligible independent sets. When a subject contributes to multiple sets, review the reported availability of uncertainty before using the point estimate in inference.

### Rosenbaum matched-pair sign sensitivity

The Windows GUI diagnostics report can include the **sign-test** matched-pair sensitivity
summary for sets with exactly one treated and one control observation. It is not a
signed-rank sensitivity analysis. The existing report uses Gamma=1 through 3 in steps
of 0.1 and the conservative two-sided choice. No new menu or worksheet option is added.
There is no dedicated exported Rosenbaum UDF or Rosenbaum table key in `BESH.PS.TABLE`.

For d=treated outcome minus control outcome, differences with `abs(d)<=1e-12` are
counted as ties and excluded. This threshold is **unit dependent**: rescaling outcomes
can change the informative-pair count. Let n be informative pairs and k positive signs.
For a finite sensitivity parameter \(\Gamma\ge1\), the biased-coin probabilities are
\(p_-=1/(1+\Gamma)\) and \(p_+=\Gamma/(1+\Gamma)\).

Under the sign model, for \(B_p\sim\mathrm{Binomial}(n,p)\):

- Greater (treated larger): \([P(B_{p_-}\ge k),P(B_{p_+}\ge k)]\).
- Less (treated smaller): the same upper-tail calculation on the negative-sign count n-k.
- Two-sided: twice the smaller of separately optimized one-sided tails, capped at 1.
  This is a conservative twice-min envelope, not a simultaneously sharp two-sided bound.

Gamma=1 is the no-hidden-bias benchmark. Increasing Gamma allows larger within-pair
assignment-odds imbalance. This diagnostic does not establish absence of unmeasured
confounding or whole-PSM causal identification. For all tied pairs no informative
sign sensitivity result is available.

**Retained numerical limits:** 16 recorded representable extreme-tail comparisons still
fail their relative precision budget. These are known bounded-source limitations, not
scientific PASS results or a claim that all ordinary-domain p-values are wrong. Tiny
positive tails can round to zero through the existing CDF subtraction. The low-level
helper normalizes some invalid settings but has no comprehensive finite/advancing-grid
safety gate; infinite or stagnating arbitrary Gamma grids must not be assumed supported.
No extra tail/grid repair is included in the approved source.


---

## Output workbook

The analysis writes a new workbook. Depending on the selected method and options, output sheets can include:

| Sheet | Contents |
|---|---|
| Input Data | Analyzed rows, source worksheet row numbers, treatment, outcome, covariates, score, and inclusion flags. |
| Results | Run settings, sample-size summary, propensity model information, effect estimates, and warnings. |
| Diagnostics | Balance diagnostics, overlap diagnostics, weight diagnostics, and Love-plot source table. |
| Love Plot | Excel chart showing absolute standardized mean differences before and after adjustment. |
| Row Audit | Row-level score, weight, support, trimming, subclassification, and matching status. |
| Matched Pairs | Matched treated-control links for matching methods. |
| Matched Data | Analysis-ready matched dataset with outcomes and covariates. |
| CEM | Coarsened exact matching strata and weights, when CEM is selected. |

---

## Small examples for checking scores, balance and outcomes

For an explicit range with headers, enter these columns in `A11:E18` with headers `Treatment`, `Score`, `Outcome`, `X` and `Subject`. For the Windows ribbon dialog, put the headers in `A1:E1` and keep the data in the rows shown. Rows 14 and 17 are blank. Use `1` as the treated value, supply `Score`, assign `Outcome` and `X`, and use `Subject` as the display identifier.

| Worksheet row | Treatment | Score | Outcome | X | Subject |
|---|---:|---:|---:|---:|---|
| 12 | 1 | 0.20 | 8 | 2 | A |
| 13 | 0 | 0.18 | 5 | 1 | A |
| 15 | 1 | 0.80 | 13 | 4 | B |
| 16 | 0 | 0.77 | 9 | 3 | B |
| 18 | 0 | 0.46 | 6 | 2 | C |

Select nearest-neighbor ATT, 1:1, raw propensity distance, without replacement, caliper, trimming or support restriction. Rows 12 and 15 should match rows 13 and 16, respectively, at distances 0.02 and 0.03. Row 18 is unused. Duplicate subject labels remain separate records identified by worksheet row. The matched outcome differences are 3 and 4, for a paired ATT of 3.5. The SMD for `X` is 0.816497 before adjustment and 0.707107 after matching. On the single X row in the Love plot, compare the before and after markers with those values in the data table. Both exceed a 0.10 Love-plot threshold. The two positive outcome differences give a conservative two-sided sign sensitivity p-value of 0.5 at Gamma = 1.

For a fitted-score example, put four rows at `X = 0` with treatment values 1, 0, 0, 0 and four rows at `X = 1` with treatment values 1, 1, 1, 0. Choose logistic estimation with an intercept and `X` as the sole numeric covariate. To include effects, also supply an outcome column, such as the numbers 1 through 8 in row order. The two fitted probabilities are the observed arm rates within each level of `X`, 0.25 and 0.75. With covariate standardization off and ridge set to zero, the coefficients are −1.098612 for the intercept and 2.197225 for `X`. The outcome is used only after the design is formed. A supplied score uses the same design options and bypasses this model fit.

These examples are small enough to inspect row by row. Use adequate overlap and effective sample size for substantive inference. Balance measures describe measured covariates and cannot establish the absence of unmeasured confounding.

!!! note "Slovensky · zadané a odhadnuté skóre"
    Pri zadanom skóre, párovaní ATT v pomere 1:1 a bez ďalších obmedzení očakávajte páry riadkov 12–13 a 15–16. Riadok 18 zostane nepoužitý a priemerný rozdiel v pároch je 3,5. Loveov graf zobrazuje absolútne hodnoty štandardizovaných rozdielov. Pri logistickom odhade v druhom príklade očakávajte pravdepodobnosti 0,25 a 0,75. Vyváženosť pozorovaných premenných sama osebe nedokazuje neprítomnosť nemeraných rušivých premenných.

## Example dataset: RAND HIE benchmark

Download the input workbook: [RAND HIE PSM example workbook](../assets/data/205propensityscorematching/205propensityscorematching.xlsx)  
Download the example result workbook: [RAND HIE PSM result workbook](../assets/data/205propensityscorematching/205propensityscorematching_results.xlsx)

The example uses a deterministic subset of RAND Health Insurance Experiment data prepared for GUI and UDF testing. The example worksheet `BESH_GUI_Logistic_Input` has 320 rows, 160 treated subjects, and 160 control subjects.

Use these columns:

| Role | Column |
|---|---|
| ID | `id` |
| Treatment | `treatment` |
| Outcome | `outcome_mdvis` |
| Covariates | `lpi`, `idp`, `physlm`, `disea`, `hlthg`, `hlthf`, `hlthp` |

The saved result workbook was produced with the default GUI settings for the example:

| Option | Value |
|---|---|
| Run method | Standard nearest-neighbor matching |
| Score method | Logistic regression |
| Estimand | ATT |
| Distance metric | Propensity score |
| Matching ratio | 1 |
| Replacement | No |
| Caliper | None |
| Matching order | Propensity descending |
| Common support | None |
| Ridge penalty | \(10^{-7}\) |
| SMD threshold | 0.10 |
| Doubly robust estimate | Enabled |
| Overlap, weight diagnostics, and Love plot | Enabled |

### Main result summary

The Results sheet from the saved example workbook reports:

| Quantity | Value |
|---|---:|
| Total rows | 320 |
| Treated rows | 160 |
| Control rows | 160 |
| Eligible treated rows | 160 |
| Eligible control rows | 160 |
| Matched treated rows | 160 |
| Matched control rows | 160 |
| Matched sets | 160 |
| Unmatched treated rows | 0 |
| Unmatched control rows | 0 |
| Dropped by common support | 0 |
| Dropped by trimming | 0 |

### Historical effect summaries from the downloaded workbook

The preserved workbook uses the previous reporting conventions. In the current workflow, request weighting or augmented weighting as its own design. The report withholds analytic uncertainty for fitted-score and reused-subject designs as described above.

| Method | Estimand | Estimate | Std. Error | Lower 95% | Upper 95% | Treated mean | Control mean |
|---|---|---:|---:|---:|---:|---:|---:|
| Matched mean difference | ATT | -0.5875 | 0.5358 | -1.6376 | 0.4626 | 2.9375 | 3.5250 |
| Propensity-score weighting | ATT | -2.3569 | 0.9893 | -4.2959 | -0.4178 | 2.9375 | 5.2944 |
| Doubly robust AIPW | ATT | -2.0425 | 1.0089 | -4.0199 | -0.0651 | 2.9375 | 3.5250 |

The historical matched mean difference was negative and its interval included zero. The historical weighting and AIPW point estimates were more negative. Compare balance, overlap and the available uncertainty before interpreting differences between adjustment designs.

### Balance diagnostics from the example

The table below summarizes the absolute SMDs shown in the Love Plot sheet.

| Variable | \(SMD\) before | \(SMD\) after matching | \(SMD\) after weighting | Flag |
|---|---:|---:|---:|---|
| `lpi` | 0.7908 | 0.7908 | 0.2418 | Review |
| `idp` | 0.6011 | 0.6011 | 0.0140 | Review |
| `disea` | 0.1639 | 0.1639 | 0.1331 | Review |
| `hlthg` | 0.0784 | 0.0784 | 0.1013 | Review |
| `hlthp` | 0.0000 | 0.0000 | 0.0965 | OK |
| `physlm` | 0.0789 | 0.0789 | 0.0833 | OK |
| `hlthf` | 0.0724 | 0.0724 | 0.0533 | OK |

Because the default nearest-neighbor run matched every treated subject and every control subject exactly once, the marginal SMDs after matching are the same as before matching. The matched-pair table is still meaningful, but this example shows why users should not assume that matching automatically improves marginal balance. Consider a caliper, replacement, exact matching, Mahalanobis-with-caliper matching, weighting, or subclassification when balance remains poor.

### Weight and overlap diagnostics from the example

The Diagnostics sheet reports a control-group effective sample size of about 65.71 under ATT weighting, compared with 160 control observations. The overlap summary also flags subjects outside support and extreme propensity scores in both groups. This suggests that the treatment groups are not perfectly comparable across the full score range.

---

## R code to replicate the main analysis

The R script below reproduces the main design choices from the example: logistic propensity scores, nearest-neighbor ATT matching, 1:1 matching without replacement, and descending score order. Exact pair identities and a few numeric details may differ because tie handling and matching-order conventions can vary across software. The script is intended for validation of the main workflow, not byte-for-byte reproduction of every Excel table.

```r
# Required packages
# install.packages(c("readxl", "dplyr", "MatchIt", "cobalt", "ggplot2"))

library(readxl)
library(dplyr)
library(MatchIt)
library(cobalt)
library(ggplot2)

# Use the workbook distributed with the documentation.
# Adjust the path if running from another working directory.
dat <- read_excel(
  "docs/assets/data/205propensityscorematching/205propensityscorematching.xlsx",
  sheet = "BESH_GUI_Logistic_Input"
)

# MatchIt will estimate a logistic propensity-score model by default when
# distance = "glm" and link = "logit".
m <- matchit(
  treatment ~ lpi + idp + physlm + disea + hlthg + hlthf + hlthp,
  data = dat,
  method = "nearest",
  distance = "glm",
  link = "logit",
  estimand = "ATT",
  ratio = 1,
  replace = FALSE,
  m.order = "largest"
)

summary(m, standardize = TRUE)

matched <- match.data(m)

# Main matched mean-difference estimate. For ATT nearest-neighbor matching,
# MatchIt returns weights that can be used to form the matched comparison.
matched_effect <- with(
  matched,
  weighted.mean(outcome_mdvis[treatment == 1], weights[treatment == 1]) -
    weighted.mean(outcome_mdvis[treatment == 0], weights[treatment == 0])
)
matched_effect

# Balance table and Love plot.
bal <- bal.tab(m, un = TRUE, m.threshold = 0.10)
bal

love.plot(
  m,
  stats = "mean.diffs",
  abs = TRUE,
  thresholds = c(m = 0.10),
  var.order = "unadjusted"
)

# Optional: estimate ATT propensity-score weights using the same fitted scores.
# This is a simple manual analogue of ATT weights:
ps <- m$distance
dat$att_weight <- ifelse(dat$treatment == 1, 1, ps / (1 - ps))

weighted_att <- with(
  dat,
  weighted.mean(outcome_mdvis[treatment == 1], att_weight[treatment == 1]) -
    weighted.mean(outcome_mdvis[treatment == 0], att_weight[treatment == 0])
)
weighted_att
```

Expected comparison points:

- the fitted score model should use the same treatment and covariates;
- the matched dataset should contain 160 treated and 160 controls if no subjects are discarded;
- the matched ATT should be in the same direction as the BESH Stat NG matched estimate;
- balance diagnostics should identify `lpi` and `idp` as major pre-adjustment imbalances.

---

## Worksheet functions

Propensity-score analyses can also be run with worksheet functions. The typical formula workflow is:

1. Fit once with `BESH.PS.FIT(...)` and return a handle.
2. Use the handle with `BESH.PS.SUMMARY`, `BESH.PS.SCORES`, `BESH.PSM.MATCHES`, `BESH.PS.WEIGHTS`, `BESH.PS.BALANCE`, `BESH.PS.EFFECT`, and `BESH.PS.LOVEPLOT_DATA`.
3. Use `BESH.PS.CLEANUP` to remove cached fits when they are no longer needed.

See [Causal Inference worksheet functions](../udf/causal-inference.md) for the generated UDF reference.

Example:

```excel
=BESH.PS.FIT(A2:A321,B2:B321,C2:C321,D2:J321,D1:J1,
             "matching","ATT","logit",,,
             "lpi + idp + physlm + disea + hlthg + hlthf + hlthp",
             "ratio=1; replacement=false; order=descending; support=none",
             "smd=0.1; lovePlot=true")
```

Then:

```excel
=BESH.PS.SUMMARY(A1)
=BESH.PSM.MATCHES(A1)
=BESH.PS.BALANCE(A1)
=BESH.PS.EFFECT(A1)
=BESH.PS.LOVEPLOT_DATA(A1)
```

---

## Choosing options: practical guidance

| Goal or problem | Recommended option |
|---|---|
| First analysis of a binary treatment dataset | Logistic score + ATT nearest-neighbor matching + Love plot. |
| Need transparent matched pairs | 1:1 nearest-neighbor or optimal pair matching. |
| Too many poor matches | Add a standardized logit-propensity caliper. |
| Important design variable should never be crossed | Add exact matching for that variable. |
| Matching discards too much information | Try weighting or subclassification. |
| Extreme weights appear | Consider ATO overlap weighting, score trimming, or a more focused target population. |
| Covariate profiles matter more than score alone | Use Mahalanobis distance or Mahalanobis within a propensity-score caliper. |
| Balance remains poor after nearest-neighbor matching | Try calipers, replacement, exact matching, Mahalanobis-with-caliper, weighting, or subclassification. |
| Need a robust audit trail | Review Input Data, Row Audit, Matched Pairs, and Diagnostics sheets. |

---

## Limitations

- Only binary treatment is currently supported.
- Propensity-score adjustment addresses measured pre-treatment confounders only.
- Matching and weighting can increase variance or change the target population.
- A small SMD does not prove that the causal effect is unbiased.
- Poor overlap may make some causal questions unsupported by the data.
- The default standard errors are practical summaries; they are not a substitute for a study-specific inferential plan in high-stakes confirmatory analyses.

---

## References

1. Rosenbaum, P. R., & Rubin, D. B. (1983). The central role of the propensity score in observational studies for causal effects. *Biometrika*, 70(1), 41–55.
2. Austin, P. C. (2011). An introduction to propensity score methods for reducing the effects of confounding in observational studies. *Multivariate Behavioral Research*, 46(3), 399–424.
3. Stuart, E. A. (2010). Matching methods for causal inference: A review and a look forward. *Statistical Science*, 25(1), 1–21.
4. Imbens, G. W., & Rubin, D. B. (2015). *Causal Inference for Statistics, Social, and Biomedical Sciences: An Introduction*. Cambridge University Press.

## See also

- [Generalized Linear Models (GLM)](generalized-linear-models-glm.md)
- [Resampling in BESH Stat NG](resampling.md)
- [Causal Inference worksheet functions](../udf/causal-inference.md)

## Windows column selection — Model, outcome, supplied score, ID and exact groups

The model, outcome and all enabled score/ID/exact-group roles are planned before the first read. Each role keeps its source-row identity and established final row intersection. A disabled supplied-score field is ignored outside supplied-score mode. A longer selected role is considered without allowing an unrelated worksheet column to set the extent.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs).

## Chart meaning and access

The Love plot names the stored standardized-difference threshold as an imbalance guideline, not a confidence limit or p-value decision. Existing channel markers and source identities remain distinct. Labels wrap within bounded native dimensions; an unsupported label/count produces a chart warning while retaining the source table. The chart starts after the source table, and a chart warning is appended below it. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
