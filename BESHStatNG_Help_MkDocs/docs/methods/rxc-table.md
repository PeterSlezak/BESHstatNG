# RxC Table

**Includes:** Pearson chi-square test of independence, Nominal association (Cramer's V, Phi, contingency coefficient), Fisher–Freeman–Halton exact test (optional), Ordinal association (tau-b/tau-c, gamma, Somers’ D), Cochran–Armitage trend test (when applicable).  
**Purpose:** Analyze general contingency tables and report association measures and exact/trend tests where applicable.

---

## Overview

This tool analyzes a contingency table where each cell contains a **count** (frequency). It can:

- test **independence** of rows and columns (Pearson chi-squared),
- report **nominal association** effect sizes (Cramér’s V, Phi, contingency coefficient),
- optionally compute the **Fisher–Freeman–Halton exact test** (an \(r\times c\) generalization of Fisher’s exact test),
- when categories are **ordered**, report **ordinal association** measures (tau-b, tau-c, gamma, Somers’ D),
- for **2×K** tables with ordered columns, optionally run the **Cochran–Armitage** test for linear trend and a test for **departure from linear trend**.

## Office review candidate

Choose **Worksheet counts** for a rectangular frequency table. State whether the first row contains column labels or the first column contains row labels. Keep precomputed totals outside the range. Choose **Categorical pairs** when each worksheet row contributes one observation. Select distinct column positions for table rows and columns. The first admitted appearance of each typed level determines its order. Validation previews that order and the actual contributing rows. Select the incomplete-pair skip policy explicitly when both fields cannot be observed. A skipped row contributes neither half of the pair.

The candidate starts in count mode with no header row, no row labels and inherited alpha. Pearson uses effective nonempty margins. The optional Fisher–Freeman–Halton test includes probability ties and reports the observed mass separately from the ordering tolerance. If the exact network cannot evaluate the table, its output is marked unavailable. An estimable ordinal coefficient remains visible when its standard error is zero or undefined. Its test and interval require a positive, finite standard error.

Inspect the planned output before confirming Write. Selecting ordinal association requests up to four images for tau-b, tau-c, gamma and Somers' D, in report order. They share a linear scale that spans at least −1 to 1 and includes the untruncated eligible endpoints. Each image marks zero as the null. If an interval is unavailable, its table row remains available for inspection. Changing the selected source, options or destination invalidates earlier consent.

## Worked download

Save the [worked counts](../assets/data/categorical-workflows/worked-counts.csv), [Python script](../assets/data/categorical-workflows/reproduce.py) and [base R script](../assets/data/categorical-workflows/reproduce.R) together. The worked table has rows Event and No event, columns Low, Medium and High, and counts `[[1,2,0],[2,0,3]]`. Pearson chi-square is 5.155556 on 2 degrees of freedom, with p=.075943. Cramér's V and Phi are .802773. With the worksheet column order, Cochran–Armitage linear trend gives chi-square .711111 and p=.399075. Departure gives chi-square 4.444444 and p=.035015.

At alpha .05 the largest upper ordinal interval endpoint is 1.257239 (gamma), so the common plot axis extends from −1 to approximately 1.257239. The scripts also enumerate the fixed margins to obtain observed mass 3/56 and the probability-ordered reference p of 1/7. For the tied boundary table `[[0,0,1],[2,2,0]]`, both the observed mass and probability-ordered p are 1/5.

For `[[0,1,1],[6000,3000,5996]]`, the worked scripts strictly enumerate all six fixed-margin tables and give p = 13,492,501 / 37,487,501 (about 0.359920). BESHStatNG returns about 0.519947 because its network treats a slightly more probable table as tied with the observed table. The reported observed-table probability is about 0.160027 and excludes the ordering tolerance.

---

## Example dataset

The example used in the screenshots is a 2×8 table of counts.

Download:

- [028rxc2.csv](../assets/data/028rxc/028rxc2.csv)

CSV (counts only, no labels):

```
22,13,5,4,5,3,2,1
7,1,4,3,1,2,3,4
```

---

## Screenshots (BESHStatNG)

### Input tab
![RxC Table – Input](../assets/images/027rxc/027rxc_input.png)

### Options tab
![RxC Table – Options](../assets/images/027rxc/027rxc_options.png)

### Results (chi-squared, nominal association, exact test)
![RxC Table – Results 1](../assets/images/027rxc/027rxc_results1.png)

### Results (ordinal association, trend test)
![RxC Table – Results 2](../assets/images/027rxc/027rxc_results2.png)

---

## When to use it

Use RxC Table when you have **categorical** data summarized as a frequency table:

- rows = levels of a categorical variable \(R\),
- columns = levels of a categorical variable \(C\),
- each cell \(n_{ij}\) is the number of observations in row \(i\), column \(j\).

Typical uses:

- treatment group × outcome category tables
- survey response tables
- cross-tabulations of two categorical variables

Requirements / notes:

- In count mode the selected range should contain nonnegative whole numbers.
- Pearson’s chi-squared test uses a large-sample approximation; if expected counts are small, the exact test may be preferred (when feasible).
- Ordinal measures assume the **row and/or column categories are ordered** in the way they appear in the table.
- Cochran–Armitage requires a **2×K** table and ordered columns.

---

## Inputs in Excel

### Data range

- **Data:** an \(r\times c\) block of **counts** (no row/column totals).
- The example selects cells `A1:H2` (2 rows, 8 columns).

### Missing / non-numeric cells

Cells that are missing or non-numeric are not valid for this analysis. Ensure the range contains only numeric counts.

### Output destination

- Output range (current sheet)
- New worksheet
- New workbook

---

## Options

The **Options** tab lets you include additional analyses:

- **Ordinal Association**  
  Adds Kendall’s tau-b / tau-c, Goodman–Kruskal’s Gamma, Somers’ D (columns as dependent variable). Automatically requests four separate confidence-interval plots in that report order, using the existing selected alpha and stored intervals; there is no additional plot checkbox.
- **Cramer's V, Phi, Pearson**  
  Adds nominal association measures derived from Pearson’s chi-squared statistic.
- **Cochran–Armitage Test (2×K Table)**  
  Adds the Cochran–Armitage linear trend test (only meaningful for 2×K tables with ordered columns).
- **Try Fisher–Freeman–Halton Exact Test**  
  Attempts an exact test for general \(r\times c\) tables (can be slow for large margins).
- **Alpha**  
  Two-sided significance level used for the ordinal-association confidence intervals.  
  Default: **0.05** (95% confidence interval).

---

## Steps in the add-in

1. Ribbon: **BESH Stat NG → Analyse → Contingency Table Analysis → RxC Table**
2. On the **Input** tab, select the **Data** range (counts).
3. On the **Options** tab, choose the additional analyses you want.
4. Choose output destination and click **Compute**.

---

## Output (how to read it)

### Analyzed table
The output repeats the selected table of counts.

### Pearson’s Chi-squared Test
- **Chi-Square:** Pearson’s \(\chi^2\) statistic for testing independence.
- **two-sided P-value:** upper-tail p-value from the \(\chi^2\) distribution with \((r-1)(c-1)\) degrees of freedom.

### Measures of Nominal Association
- **Cramer’s V:** effect size in \([0,1]\) (0 = no association).
- **Pearson’s contingency coefficient:** effect size in \([0,1)\) (upper bound depends on table size).
- **Phi:** \(\sqrt{\chi^2/n}\). For \(r\times c\) with \(r>2\) or \(c>2\), Phi can exceed 1, so prefer Cramer’s V.

### Fisher–Freeman–Halton Exact Test (optional)
- **two-sided P-value:** an exact p-value conditional on the observed margins (when the computation is feasible).

### Measures of Ordinal Association (optional)
For ordered categories, the output reports:
- Kendall’s tau-b and tau-c
- Goodman–Kruskal’s Gamma
- Somers’ D (columns as dependent variable)

Each includes:

- estimate
- standard error (asymptotic)
- confidence interval at the selected \(1-\alpha\) level (normal approximation)
- two-sided p-value

### Cochran–Armitage Test for Linear Trend (optional, 2×K only)
Reports:

- **Chi2 for Linear Trend** (df = 1)
- **two-sided p-value for Linear Trend**
- **Chi2 for Departure from Linear Trend** (df = \(K-2\))
- corresponding p-value for departure

The departure degrees of freedom equal the number of positive-size groups minus two. Empty groups keep their original score positions and contribute no expected count. For ordered rows `[[1,2],[0,0],[2,0],[0,3]]`, trend gives χ²=.235435435435 and p=.627522498598. Departure gives χ²=4.920120120120 and p=.026545671407 at one degree of freedom.

---

## What it does (math and implementation details)

Let \(n_{ij}\) be the observed count in row \(i\), column \(j\), with:

- row totals: \(n_{i+}=\sum_{j=1}^{c} n_{ij}\)
- column totals: \(n_{+j}=\sum_{i=1}^{r} n_{ij}\)
- grand total: \(n=\sum_{i=1}^{r}\sum_{j=1}^{c} n_{ij}\)

### 1) Pearson chi-squared test of independence

Expected counts under independence:

$$
e_{ij} = \frac{n_{i+}\,n_{+j}}{n}
$$

Pearson statistic:

$$
\chi^2 = \sum_{i=1}^{r}\sum_{j=1}^{c}\frac{(n_{ij}-e_{ij})^2}{e_{ij}}
$$

Degrees of freedom:

$$
\mathrm{df}=(r-1)(c-1)
$$

p-value:

$$
p = \Pr\!\left(\chi^2_{\mathrm{df}} \ge \chi^2_{\mathrm{obs}}\right)
$$

### 2) Nominal association measures (from \(\chi^2\))

- **Phi:**

$$
\phi = \sqrt{\frac{\chi^2}{n}}
$$

- **Cramér’s V:**

$$
V = \sqrt{\frac{\chi^2}{n\,\min(r-1,\;c-1)}}
$$

- **Pearson’s contingency coefficient:**

$$
C = \sqrt{\frac{\chi^2}{\chi^2+n}}
$$

### 3) Fisher–Freeman–Halton exact test (optional)

This is the exact test of independence for an \(r\times c\) table, conditional on the observed margins.
Under \(H_0\), the probability of a particular table \(\{n_{ij}\}\) given the margins is:

$$
\Pr(\{n_{ij}\}\mid \{n_{i+}\},\{n_{+j}\}) =
\frac{\prod_{i=1}^{r} n_{i+}!\;\prod_{j=1}^{c} n_{+j}!}{n!\;\prod_{i=1}^{r}\prod_{j=1}^{c} n_{ij}!}
$$

Under strict probability ordering, the FFH p-value sums the probabilities of feasible tables with \(P(\text{table}) \le P(\text{observed})\). BESHStatNG uses a Mehta–Patel-style exact network for the fixed-margin distribution, without a large-sample \(\chi^2\) approximation. In finite precision, the network's ordering tolerance can treat very close unequal probabilities as tied, so its p-value can differ from strict enumeration. The reported observed-table probability is calculated separately from the tolerance.

> Practical note: Exact enumeration can be expensive when margins are large. The add-in option says “Try … Exact Test” because the computation may not finish quickly for large problems.

### 4) Ordinal association measures (optional)

Assume the categories are ordered as they appear.

Define the number of **concordant** and **discordant** pairs:

$$
P = \sum_{i<k}\sum_{j<\ell} n_{ij}\,n_{k\ell},
\qquad
Q = \sum_{i<k}\sum_{j>\ell} n_{ij}\,n_{k\ell}.
$$

Define tie counts:

- ties on rows (same row, different columns):

$$
T_r = \sum_{i=1}^{r}\sum_{j<\ell} n_{ij}\,n_{i\ell}
$$

- ties on columns (same column, different rows):

$$
T_c = \sum_{j=1}^{c}\sum_{i<k} n_{ij}\,n_{kj}
$$

Then:

- **Kendall’s tau-b:**

$$
\tau_b = \frac{P-Q}{\sqrt{(P+Q+T_r)(P+Q+T_c)}}
$$

- **Kendall’s tau-c** (Stuart’s tau-c), with \(m=\min(r,c)\):

$$
\tau_c = \frac{2m\,(P-Q)}{n^2\,(m-1)}
$$

- **Goodman–Kruskal’s Gamma:**

$$
\gamma = \frac{P-Q}{P+Q}
$$

- **Somers’ D (columns as dependent variable):**

$$
D_{C\mid R} = \frac{P-Q}{P+Q+T_c}
$$

BESHStatNG reports asymptotic standard errors and uses a normal approximation for tests and confidence intervals:

### Asymptotic standard errors (normal approximation)

For the ordinal association measures (Kendall’s \(\tau_b\), Kendall’s \(\tau_c\), Goodman–Kruskal’s \(\gamma\), and Somers’ \(D\)), BESHStatNG reports **asymptotic standard errors** and uses a **normal approximation** for two-sided tests and confidence intervals:

- Test statistic: \(Z = \dfrac{\widehat{\theta}}{\mathrm{SE}(\widehat{\theta})}\)
- Two-sided p-value: \(p = 2\{1-\Phi(|Z|)\}\)
- \(100(1-\alpha)\%\) CI: \(\widehat{\theta} \pm z_{1-\alpha/2}\,\mathrm{SE}(\widehat{\theta})\)

where \(\Phi(\cdot)\) is the standard normal CDF and \(z_{1-\alpha/2}\) is the standard normal quantile.

#### Definitions used by the add-in

Let \(n_{ij}\) be the observed count in row \(i\) and column \(j\), for an \(r \times c\) table. Let

\[
N = \sum_{i=1}^{r}\sum_{j=1}^{c} n_{ij}, \qquad m=\min(r,c).
\]

Define the total number of **concordant** and **discordant** pairs (computed by summing over all pairs of cells, weighted by products of their counts):

- A pair of cells \((i,j)\) and \((k,\ell)\) is **concordant** if \((i-k)(j-\ell) > 0\)
- **discordant** if \((i-k)(j-\ell) < 0\)

Let \(P\) = total concordant pairs and \(Q\) = total discordant pairs.

For Kendall’s \(\tau_b\), the add-in also computes tie-adjusted pair totals:
- \(E_1\): number of pairs **not tied on rows**
- \(E_2\): number of pairs **not tied on columns**

(These are accumulated during the same cell-pair loop; pairs tied on rows contribute to \(E_2\) only, pairs tied on columns contribute to \(E_1\) only.)

#### Quadrant sums \(C_{ij}\) and \(D_{ij}\)

For each cell \((i,j)\), define:

\[
C_{ij} = \sum_{k<i}\sum_{\ell<j} n_{k\ell} \;+\; \sum_{k>i}\sum_{\ell>j} n_{k\ell},
\qquad
D_{ij} = \sum_{k<i}\sum_{\ell>j} n_{k\ell} \;+\; \sum_{k>i}\sum_{\ell<j} n_{k\ell}.
\]

That is, \(C_{ij}\) is the total count in the **NW + SE** quadrants relative to \((i,j)\) (concordant directions), and \(D_{ij}\) is the total count in the **NE + SW** quadrants (discordant directions).

The add-in then computes the key quantity:

\[
S_0 \;=\; \sum_{i=1}^{r}\sum_{j=1}^{c} n_{ij}\,\big(C_{ij}-D_{ij}\big)^2.
\]

#### Standard errors used by the add-in

**Goodman–Kruskal’s \(\gamma\)**

\[
\widehat{\gamma} = \frac{P-Q}{P+Q},
\qquad
\mathrm{SE}(\widehat{\gamma}) \;=\;
\frac{2}{2P+2Q}\,
\sqrt{\,S_0 - \frac{(2P-2Q)^2}{N}\,}.
\]

**Kendall’s \(\tau_b\)**

\[
\widehat{\tau}_b = \frac{P-Q}{\sqrt{E_1E_2}},
\qquad
\mathrm{SE}(\widehat{\tau}_b) \;=\;
\sqrt{\frac{\,S_0 - \dfrac{(2P-2Q)^2}{N}\,}{E_1E_2}}.
\]

**Kendall’s \(\tau_c\)**

\[
\widehat{\tau}_c = \frac{m\,(2P-2Q)}{N^2\,(m-1)},
\qquad
\mathrm{SE}(\widehat{\tau}_c) \;=\;
\frac{2m}{(m-1)\,N^2}\,
\sqrt{\,S_0 - \frac{(2P-2Q)^2}{N}\,}.
\]

**Somers’ \(D\)** (columns treated as dependent, rows as independent)

Let row totals be \(n_{i\cdot}=\sum_{j=1}^{c} n_{ij}\). Define

\[
D_m = \sum_{i=1}^{r} n_{i\cdot}^2,
\qquad
W = N^2 - D_m.
\]

Then

\[
\widehat{D} = \frac{2(P-Q)}{W}.
\]

The add-in computes

\[
V = \sum_{i=1}^{r}\sum_{j=1}^{c}
n_{ij}\,\Big(W(C_{ij}-D_{ij}) - 2(P-Q)(N-n_{i\cdot})\Big)^2,
\]

and reports

\[
\mathrm{SE}(\widehat{D}) \;=\; \frac{2}{W^2}\,\sqrt{V}.
\]

> Note: Different software may report slightly different standard errors for ordinal association measures because multiple asymptotic variance formulas exist (and some packages use alternative tie-handling or variance estimators).

### 5) Cochran–Armitage test for linear trend (2×K only)

For a \(2\times K\) table with ordered columns, assign column scores \(w_j\) (BESHStatNG uses \(w_j=j\)).

Let \(n_{1j}\) be the count in row 1, column \(j\),
\(n_{+j}\) the column total, \(n_{1+}\) and \(n_{2+}\) the row totals, and \(n\) the grand total.

Define:

$$
S = \sum_{j=1}^{K} w_j\left(n_{1j} - \frac{n_{1+}\,n_{+j}}{n}\right)
$$

BESHStatNG uses the variance:

$$
\mathrm{Var}(S) =
\frac{n_{1+}\,n_{2+}}{n^2}
\left[
\sum_{j=1}^{K} w_j^2\,n_{+j} -
\frac{\left(\sum_{j=1}^{K} w_j\,n_{+j}\right)^2}{n}
\right]
$$

Then:

$$
Z = \frac{S}{\sqrt{\mathrm{Var}(S)}},
\qquad
\chi^2_{\mathrm{trend}} = Z^2 \sim \chi^2_{1}
$$

The add-in also reports a **departure from linear trend** test by decomposing the Pearson chi-squared statistic:

$$
\chi^2_{\mathrm{departure}} = \chi^2_{\mathrm{Pearson}} - \chi^2_{\mathrm{trend}}
\sim \chi^2_{K-2}
$$

---

## Example results (from the included dataset)

For the example 2×8 table (total \(n=80\)) the output should match the screenshots approximately:

- Pearson chi-squared: \(\chi^2=13.86469224\), df \(=7\), p \(=0.053640936\)
- Cramér’s V: \(0.416303559\)
- Pearson’s contingency coefficient: \(0.384329735\)
- Phi: \(0.416303559\)
- Fisher–Freeman–Halton exact test (two-sided): p \(=0.035953659\)
- Ordinal measures (selected):
  - \(\tau_b=0.232876303\) (p \(=0.023410556\))
  - \(\gamma=0.378354978\) (p \(=0.023410556\))
  - Somers’ \(D_{C\mid R}=0.317818182\) (p \(=0.020565629\))
- Cochran–Armitage trend: \(\chi^2=7.556893291\), p \(=0.005978096\)
- Departure from trend: \(\chi^2=6.307798952\), df \(=6\), p \(=0.389608002\)

---

## R code (to reproduce the analysis)

### Read the table

```r
tbl <- as.matrix(read.csv("028rxc2.csv", header = FALSE))
n <- sum(tbl)
tbl
```

### Pearson chi-squared test

```r
chisq <- chisq.test(tbl, correct = FALSE)
chisq$statistic
chisq$parameter  # df
chisq$p.value
```

### Nominal association measures

```r
chi2 <- as.numeric(chisq$statistic)

phi <- sqrt(chi2 / n)
cramers_v <- sqrt(chi2 / (n * min(nrow(tbl) - 1, ncol(tbl) - 1)))
cont_coeff <- sqrt(chi2 / (chi2 + n))

c(phi = phi, cramers_v = cramers_v, contingency = cont_coeff)
```

> You can also use packages such as **DescTools** or **vcd** (e.g., `DescTools::CramerV(tbl)` or `vcd::assocstats(tbl)`) for convenience.

### Fisher–Freeman–Halton exact test (RxC Fisher exact)

```r
fisher.test(tbl)$p.value
```

Notes:
- For larger tables, exact computation may be slow. In R you can use Monte Carlo simulation with `fisher.test(tbl, simulate.p.value = TRUE, B = 1e5)`.

### Ordinal association measures

Many R packages provide these measures for ordered tables. One convenient option is **DescTools**:

```r
# install.packages("DescTools")
library(DescTools)

KendallTauB(tbl)
KendallTauC(tbl)
GoodmanKruskalGamma(tbl)
SomersDelta(tbl, direction = "column")  # columns as dependent variable
```

If your R setup uses different function names or returns slightly different standard errors/CI,
it is usually due to different large-sample variance formulas or CI methods.

### Cochran–Armitage trend test (match the add-in)

To match BESHStatNG’s trend chi-square exactly, compute it from the same formulas used above:

```r
w <- seq_len(ncol(tbl))        # column scores 1..K
n1j <- tbl[1, ]
nj  <- colSums(tbl)
n1  <- sum(n1j)
n2  <- sum(tbl[2, ])
n   <- sum(tbl)

S <- sum(w * (n1j - n1 * nj / n))
A <- sum(w^2 * nj) - (sum(w * nj)^2) / n
VarS <- (n1 * n2 / n^2) * A

Z <- S / sqrt(VarS)
chi2_trend <- Z^2
p_trend <- pchisq(chi2_trend, df = 1, lower.tail = FALSE)

c(chi2_trend = chi2_trend, p_trend = p_trend)
```

Departure from linear trend (decomposition):

```r
chi2_pearson <- as.numeric(chisq$statistic)
chi2_depart <- chi2_pearson - chi2_trend
df_depart <- ncol(tbl) - 2
p_depart <- pchisq(chi2_depart, df = df_depart, lower.tail = FALSE)

c(chi2_depart = chi2_depart, df_depart = df_depart, p_depart = p_depart)
```

Expected differences vs. R:

- Some R functions for trend testing use an alternative variance with an \((n-1)\) factor; that yields a slightly different \(\chi^2\) value. The manual code above matches the add-in’s output.
- Exact-test p-values can differ across implementations because “two-sided” exact p-values are not uniquely defined for \(r\times c\) tables; `fisher.test()` uses a common probability-ordering definition that typically matches spreadsheet outputs.

---

## Automatic ordinal-association CI plots (development source)

When **Ordinal Association** is selected, four separate horizontal confidence-interval
plots are automatically requested in the existing report order: **Kendall's tau-b**,
**Kendall's tau-c**, **Goodman–Kruskal's Gamma**, then **Somers' D (columns as dependent
variable)**. No extra plot checkbox, method selection, Ribbon command, or worksheet
function is added. Other selected analyses and their reports are unchanged. The existing
**Alpha** applies to each original two-sided normal/Wald interval; these are not
simultaneous intervals or an added multiple-comparison procedure.

The horizontal axis is the signed **association coefficient**, not its standard error.
A dashed vertical line marks **null=0**. Each plot shows the stored estimate as a marker
and its original lower/upper endpoints as a horizontal capped bar, labelled with its
actual method and confidence level. Ordered categories remain in their admitted row
and column order; they are not sorted or rearranged for a preferred sign. Somers' D
retains the existing **columns-as-dependent** orientation. Transposing an asymmetric
table changes that orientation; reversing one category order reverses the sign.

The four parameters have theoretical range **[-1,1]**. The plots use a common linear
[-1,1] scale when it encloses every eligible stored interval. An original normal/Wald
interval may extend outside that parameter domain: the common finite scale is then
expanded to display its **full untruncated interval**, with theoretical boundary
references at -1 and +1. Such endpoints are output from the original approximation,
not possible parameter values. Neither the numeric table nor plot is clipped,
transformed, recomputed, or substituted with a different variance/CI method. No new
significance shading or rejection rule is inferred from the drawing.

The original calculation captures numeric estimates, standard errors, p-values,
alpha, and raw endpoints at the existing expression
\(\widehat\theta \pm z_{1-\alpha/2}SE\). The same stored endpoints retain the legacy
current-culture `0.#########` CI text and feed the plot before formatting. The chart
does not parse that text, call the statistic again, or calculate a replacement interval.
This graphical enhancement does not correct or revalidate historical ordinal inference.

A measure is graphically unavailable if the original status is unavailable, the
estimate is nonfinite or outside [-1,1], the SE/CI is missing or nonfinite, the SE is
negative, the interval is reversed or inconsistent with its stored point/SE, or a
finite enclosing axis cannot be represented. A zero SE with exactly coincident valid
stored point/endpoints may remain a point and coincident caps, without an added precision
claim. A positive-SE interval collapsed at stored precision is unavailable. The named
chart-only diagnostic preserves the original table and any other eligible plots; no
finite endpoint or replacement coefficient is manufactured. All-unavailable results
produce diagnostics rather than empty or fabricated plots.

Constant row or column margins have no varying ordinal comparison. A finite coefficient, if defined, remains visible in its table. Inference and plots require an eligible coefficient and positive standard error.

For each existing output destination (range, new worksheet, or new workbook), after
input/results and overwrite consent are checked, eligible provisional charts are
created **before report writes/AutoFit and any existing optional outputs**. Those same
owned charts are then moved below actual completed output in report order with 24-point
spacing and their original dimensions. Decline creates nothing; report/lifecycle faults
clean only provisional owned charts, preserving user charts. Chart-only creation or
placement failure preserves valid tables and other plots. No chart activation, Select
Data interaction, redraw retry, or extra refresh is introduced.

These software contracts and managed command recordings do not prove native pixels.
Native Excel rendering is **NOT_RUN by Codex**, pending owner manual retest; no Mac,
Online, or other Office capability is promoted. The screenshots above predate these
automatic interval plots.

![Portable illustration from the tested stored Gamma spec; not an Excel screenshot](../assets/plots/ordinal-gamma-untruncated.svg)

### Synthetic ordered examples

Download the synthetic [ordered 3x4 counts](../assets/data/ordinal-association/ordered-three-by-four.csv)
and [ordered 3x3 counts](../assets/data/ordinal-association/ordered-three-by-three.csv).
Rows and columns appear in their intended increasing category order; no source workbook
or private observations are used.

For `[[12,4,1,0],[3,10,4,1],[0,2,8,14]]`, N=59 and alpha=0.05, the preserved actual Core capture is:

| Measure | Estimate | SE | Original lower limit | Original upper limit |
| --- | ---: | ---: | ---: | ---: |
| Kendall's tau-b | 0.7315988297622367 | 0.05269589219904361 | 0.628316778918906 | 0.8348808806055673 |
| Kendall's tau-c | 0.7704682562482046 | 0.055495594747240515 | 0.6616988892429829 | 0.8792376232534262 |
| Goodman–Kruskal's Gamma | 0.9085365853658537 | 0.06544043540485917 | 0.7802756888397099 | 1.0367974818919974 |
| Somers' D, columns dependent | 0.7801047120418848 | 0.05757088017212084 | 0.6672678603462568 | 0.8929415637375128 |

Gamma's upper endpoint exceeds 1. Every eligible plot therefore uses the same expanded
scale that includes this full endpoint and [-1,1], and marks the theoretical bounds.
This preserves the original untruncated approximation, not a proposed parameter value
above 1. Independent executed pair-count arithmetic gives P=939, Q=45, row-only ties=319,
and column-only ties=162, and agrees with these coefficient estimates. It is not an
independent validation of all legacy SEs, p-values, or Wald coverage.

For `[[10,2,1],[3,12,2],[1,4,15]]`, N=50, the independent coefficients are tau-b
0.6682898296869517, tau-c 0.6612, Gamma 0.8463901689708141, and columns-dependent
Somers' D 0.6711327649208283. Transposing the 3x4 table leaves the first three estimates
unchanged but gives columns-dependent Somers' D 0.6861089792785878, demonstrating why
orientation is retained rather than inferred from a plot label.

## See also

- [2x2 Table](2x2-table.md)
- [Mantel-Haenszel Test](mantel-haenszel-test.md)
- [Home](../index.md)

## Chart meaning and access

Ordinal-association intervals use the stored Kendall tau-b/tau-c, Gamma and columns-dependent Somers D direction on a linear axis with no-effect reference 0. Wald endpoints outside [−1,1] remain visible. Missing intervals remain unavailable rather than becoming zero. New Worksheet/New Workbook ignore the disabled output range and retain the captured owner. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
