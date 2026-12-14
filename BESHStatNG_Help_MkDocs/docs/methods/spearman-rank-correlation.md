# Spearman Rank Correlation

**Includes:** Spearman’s \(\rho\) (rank correlation), p-value / CI where applicable.  
**Purpose:** Measure monotonic association between two variables using average ranks.

---

## Overview

Spearman’s rank correlation (\(\rho\)) measures the strength and direction of a **monotonic** relationship between two variables. It is the Pearson correlation of their ranks. The ranks reduce the influence of the numerical magnitude of extreme values.

Typical questions it answers:

- “Do larger values of \(X\) tend to come with larger (or smaller) values of \(Y\), even if the relationship is not linear?”
- “Is there evidence of a monotonic trend between two variables?”

---

## Example dataset

In the screenshots, the full dataset below was used (two columns):

- **Age**
- **%Fat**

Download:

- [001Normality.csv](../assets/data/001normality/001Normality.csv)
- [Worked tied and untied pairs](../assets/data/spearman-correlation/worked-pairs.csv)
- [Python reference for both t and exact probabilities](../assets/data/spearman-correlation/reproduce.py)
- [R reference for the t approximation and Fisher calculation](../assets/data/spearman-correlation/reproduce.R)

Run the scripts alongside the worked-pair CSV. The untied example gives rho .771428571429, approximate two-sided p .072396501458 and exact two-sided p 74/720. The tied example gives rho .851851851852, approximate two-sided p .007252399085 and exact two-sided p 496/40320.

---

## Screenshots

### Input tab
![Spearman – Input tab](../assets/images/024spearman/024spearman_input.png)

### Options tab
![Spearman – Options tab](../assets/images/024spearman/024spearman_options.png)

### Results
![Spearman – Results](../assets/images/024spearman/024spearman_results.png)

---

## When to use it

Use Spearman rank correlation when:

- you want a measure based on the order of the observations,
- the relationship may be **non-linear but monotonic**,
- data are ordinal, or continuous but not well-approximated by a normal distribution.

Notes:

- Spearman tests monotonic association, not strictly linear association.
- Missing values are handled by **pairwise deletion** (rows with missing \(X\) or \(Y\) are excluded).

---

## Inputs in Excel

- **Data: Group 1** – first variable (single column).
- **Data: Group 2** – second variable (single column).

Output destination:

- Output range (current sheet)
- New worksheet
- New workbook

Options:

- **Full Descriptive Statistics** – adds a descriptive table for each variable (mean, median, SD, quartiles, Shapiro–Wilk, etc.).
- **Alpha** – two-sided significance level used for the approximate confidence interval.  
  Initial value: **Global Settings → Default Alpha** (factory value **0.05**, giving a 95% confidence interval)

---

## Steps in the add-in

1. Ribbon: **BESH Stat NG → Analyse → Nonparametric → Spearman Rank Correlation**
2. In **Input**:
   - Select **Group 1** and **Group 2** data ranges.
   - Choose output destination.
3. In **Options** (optional):
   - Enable **Full Descriptive Statistics**
   - Set **Alpha** for the approximate confidence interval
4. Click **Compute**.

### Office development add-in

Select **Spearman Rank Correlation** and capture the two measurement columns, **X** and **Y**, on the same worksheet. The columns may be nonadjacent. When the ranges start or end at different rows, only their common physical worksheet rows can contribute. Both measurements on a row must be admitted. Set the header mode before validating the inputs.

Set **Alpha** from .001 to .999. It inherits the global preference within the editor bounds until overridden. Reset restores the inherited value. With Header mode set to None, Office labels the measurements Series 1 and Series 2. The Windows report retains its existing labels from the native input reader. **Full Descriptive Statistics** is on by default and summarizes only the two original measurement vectors of the admitted pairs. Run the analysis, inspect the table destination and consent before writing the report. The workflow offers current-sheet and new-sheet table destinations.

For example, place the two columns from [missing pairs](../assets/data/paired-differences/missing-pairs.csv) at A20 and K20. After the headers, rows 21, 24, 25 and 26 are used. The result is rho 1, exact two-sided p 2/24 and a limiting t-based p of zero. The Fisher interval is unavailable.

---

## Output

The results sheet reports:

- **Number of valid data pairs** (\(n\))
- **Rho** (Spearman’s \(\rho\))
- **Approximate CI at the selected level** (for example \(\alpha=0.05\), i.e. 95%)
- **Approximate p-values** (two-sided, lower-side, upper-side)
- **Exact p-values** (two-sided, lower-side, upper-side) when available

Interpretation:

- \(\rho\) close to **+1**: strong increasing monotonic association
- \(\rho\) close to **−1**: strong decreasing monotonic association
- p-value assesses evidence against \(H_0: \rho = 0\)

---

## What it does (math and implementation details)

### A) Rank transformation

BESHStatNG computes **average ranks** (midranks) when ties occur.

Let \(R(X_i)\) be the rank of \(X_i\) among \(X\) values, and \(R(Y_i)\) the rank of \(Y_i\) among \(Y\) values.

### B) Spearman’s \(\rho\)

Spearman’s \(\rho\) is the Pearson correlation of the ranked values:

$$
\rho = \mathrm{cor}\big(R(X),\, R(Y)\big)
$$

When there are **no ties**, the classical shortcut formula is:

$$
\rho = 1 - \frac{6\sum_{i=1}^n d_i^2}{n(n^2-1)}
\quad\text{where}\quad d_i = R(X_i)-R(Y_i)
$$

### C) Approximate p-values (t approximation)

BESHStatNG reports approximate p-values using a t approximation:

$$
t = \rho\,\sqrt{\frac{n-2}{1-\rho^2}}
$$

Two-sided p-value:

$$
p = 2\,\big(1 - F_t(|t|;\, n-2)\big)
$$

### D) Exact p-value (permutation exact; when available)

For 2 to 10 pairs with nonconstant ranks, the exact conditional test counts labelled permutations of one variable against the other. The directional tails include equality. The two-sided tail includes every permutation with an absolute statistic at least as large as observed. Tied observations keep their multiplicities.

For 11 or more pairs, the exact result is unavailable. The older AS 89 result has been retired from these rows. The primary t-based p-values are available from three pairs with nonconstant ranks. At exact rho ±1, they use the signed t limit, including a two-sided p of zero. With two nonconstant pairs, the coefficient and exact test are available while the t results are unavailable.

### E) Approximate confidence interval at level \(1-\alpha\) (Fisher z transform)

BESHStatNG reports an approximate CI using a Fisher z transform:

$$
z = \operatorname{atanh}(\rho),\qquad \mathrm{SE}(z)=\sqrt{\frac{1}{n-3}}
$$

$$
\rho_{L,U} = \tanh\big(z \pm z_{1-\alpha/2}\,\mathrm{SE}(z)\big)
$$

The approximate Fisher interval requires at least four pairs and a defined coefficient strictly between −1 and +1. **Alpha** starts from **Global Settings → Default Alpha**. An alpha of 0.05 gives an approximate 95% interval, and 0.10 gives an approximate 90% interval. Changing alpha does not change rho or either p-value method.

---

## Relation to Kendall’s \(\tau\) and Theil–Sen regression

Spearman’s \(\rho\) and Kendall’s \(\tau\) are both **rank-based** association measures:

- **Spearman (\(\rho\))** is the Pearson correlation of ranks and is often slightly more sensitive to strong monotonic trends.
- **Kendall (\(\tau\))** is based on concordant/discordant pairs and has a natural probabilistic interpretation (difference between probabilities of concordance and discordance).

If you also want a **robust slope estimate** (effect size in original units), consider **Theil–Sen simple regression**, which estimates the slope as the median of pairwise slopes.

Links:

- [Kendall's Rank Correlation](kendalls-rank-correlation.md)
- [Theil-Sen Simple Regression](theil-sen-simple-regression.md)

---

## R reference code

```r
# Spearman rank correlation (R)

d <- read.csv("001Normality.csv")

x <- d$Age
y <- d$`%Fat`

# Spearman rho with p-value
# NOTE: with ties, R may not compute an exact p-value even if exact=TRUE.
cor.test(x, y, method = "spearman", exact = TRUE)

# If R warns about ties, use the asymptotic test explicitly:
cor.test(x, y, method = "spearman", exact = FALSE)

# Approximate CI similar to BESHStatNG (Fisher z transform)
alpha <- 0.05   # example selected value; use 0.10 for a 90% CI
rho <- suppressWarnings(cor(x, y, method = "spearman"))
n <- sum(complete.cases(x, y))
se <- sqrt(1/(n - 3))
zcrit <- qnorm(1 - alpha/2)
ci <- tanh(atanh(rho) + c(-1, 1) * zcrit * se)
ci
```

### Why R may differ slightly from BESHStatNG

- R’s exact p-values for Spearman are limited by the presence of ties; it may fall back to an asymptotic p-value.
- BESHStatNG reports the conditional permutation tails separately when its exact test is available.
- Confidence intervals may differ if you use a different CI method in R (many packages use alternative approaches, especially for tied data).

---

## Notes

- If either rank vector is constant or fewer than two pairs are available, the coefficient and all inference are unavailable. Windows uses **NE**, and Office uses blank result cells and an explanation.
- The [worksheet functions](../udf/nonparametric.md) admit positional pairs and require at least three. They return **#NUM!** for constant ranks. `BESH.NP.SPEARMAN_P` returns the primary two-sided t-approximate probability.
- The descriptive statistics table follows the same conventions as [Descriptive Statistics](descriptive-statistics.md) (quartiles follow the project’s standard percentile definition).

---

## See also

- [Kendall's Rank Correlation](kendalls-rank-correlation.md)
- [Theil-Sen Simple Regression](theil-sen-simple-regression.md)
- [Home](../index.md)

