# 2x2 Table

**Includes:** Pearson chi-square, Fisher's exact (two-sided, one-sided, mid-p), measures of nominal association (Cramer's V, Phi, Pearson's contingency coefficient), odds ratio (OR) with Woolf and conditional mid-p (Cornfield) confidence intervals, risk ratio (RR) with confidence interval at the selected level, and Liddell's exact test for paired (matched) 2x2 tables with exact odds-ratio confidence interval at the selected level.
**Purpose:** Analyze a 2x2 contingency table with both significance tests and effect-size estimates.

## Overview

A 2x2 contingency table summarizes the joint counts of two binary variables (e.g., exposure yes/no by outcome yes/no). BESHStatNG can run both **asymptotic tests** (Pearson chi-square) and **exact tests** (Fisher), and reports common association measures and effect sizes (OR and RR).
If your data are **matched pairs** (paired binary outcomes on the same subjects), enable **Paired Data** to run **Liddell's exact test** (an exact McNemar-type test based on discordant pairs).
Depending on the options you select, BESHStatNG reports tests of association (Fisher’s exact and/or Pearson chi-square), effect sizes (OR, RR, Phi/Cramér’s V), and confidence intervals.

## Office review candidate

Enter the four counts in order, with **a, b** in the first row and **c, d** in the second row, or select the equivalent worksheet range. For a worksheet source, explicitly indicate whether it includes column headers or a leading row-label column. Counts must be nonnegative whole numbers. Keep totals outside the selected data. Optional input validation shows the admitted row and column order.

The candidate starts with entered counts of 10 in all four cells and inherits the default alpha. Set alpha to change the confidence level. Pearson uses the uncorrected independence statistic, and selecting either Pearson or nominal association produces both tables. Use **Paired Data** to interpret (b) and (c) as discordant pairs. For risk ratio, the first row is the event and the first column is the numerator group. Row or column exchanges can change the effect and its interpretation.

Fisher exact and mid-p results are available through a total count of 1,000. The two-sided test includes mathematical probability ties using exact integer weights. The one-sided row uses the smaller probability-filtered tail. Pearson evaluates the upper tail directly. A zero shown for a computed tail may reflect floating-point underflow. Unavailable results carry no numeric p-value formatting.

**Run analysis** validates the counts, then calculates the results. **Write results** checks the planned tables and plots before making changes and asks for approval if it would replace occupied cells. Odds Ratio and Risk Ratio request their own forest images when the endpoints are finite, positive and ordered. Each eligible plot uses original ratio coordinates on a base-10 axis with a reference line at 1. Ineligible plots leave any valid tables available. You can move a completed result to a new destination while the inputs are current. The new target needs a fresh check and its own consent.

## Worked download

Save the [worked counts](../assets/data/categorical-workflows/worked-counts.csv), [Python script](../assets/data/categorical-workflows/reproduce.py) and [base R script](../assets/data/categorical-workflows/reproduce.R) together. The scripts use the `2x2,ordinary` counts `[[12,8],[5,15]]`. At alpha .05 the sample odds ratio is 4.5, the Woolf interval is [1.165634, 17.372515] and the conditional mid-p (Cornfield) interval is [1.132555, 18.284424]. The column risk ratio is 2.029412 with a Wald interval of [1.072007, 3.841869]. The uncorrected Pearson statistic is 5.012788 with p≈.02516076.

The same scripts enumerate the fixed margins of `[[1,9],[11,3]]`. The observed mass is 10/7429, the inclusive displayed lower tail is 41/29716, and the probability-ordered two-sided p is 41/14858. The tie example `[[0,5],[2,9]]` gives two-sided p=1. The filtered one-sided result on `[[1,1],[1,5]]` is 12/28; its inclusive directional tails are 13/28 and 27/28.

## Example table used in screenshots
The screenshots use the following counts:

\[
\begin{array}{c|cc}
 & C1 & C2 \\\hline
R1 & 99 & 32 \\
R2 & 60 & 42
\end{array}
\]

## Screenshots (historical captures)

### Input tab
![2×2 Table – Input](../assets/images/0262x2/0262x2_input.png)

### Results (tests and association measures)
![2×2 Table – Results 1](../assets/images/0262x2/0262x2_results1.png)

### Results (odds ratio and risk ratio)
![2×2 Table – Results 2](../assets/images/0262x2/0262x2_results2.png)

---

## When to use it

Use this tool when you have a **2x2 table of counts** and want to test whether the row and column variables are associated.

- Use **Pearson chi-square** when expected counts are reasonably large (rule of thumb: most expected counts >= 5).
- Use **Fisher's exact test** when counts are small or the table is sparse.
- Use **Odds ratio (OR)** and/or **Risk ratio (RR)** to report effect size.
- Use **Paired Data** when the 2x2 table summarizes **matched pairs** (e.g., before/after, paired diagnostic test outcomes). In that case the relevant information is in the **discordant cells**.

Typical examples:

- treatment (yes/no) × outcome (success/failure)
- exposure (yes/no) × disease (present/absent)
- before/after (paired) responses classified as yes/no

## Data entry (Screen data vs Worksheet data)

The 2x2 Table dialog supports two data entry modes:

### Screen Data (manual entry)

Enter the four cell counts directly into the dialog:

- \(a\) = R1–C1
- \(b\) = R1–C2
- \(c\) = R2–C1
- \(d\) = R2–C2

This is convenient for quick analyses.

### Worksheet Data

Select a 2×2 range in the worksheet that contains the four **counts** (no totals). The order in the selected range must match the displayed R1/R2 and C1/C2 layout.

### Output destination

- Output range (current sheet)
- New worksheet
- New workbook

---

## Options

- **Fisher Exact Test**  
  Adds the historical one-sided and two-sided outputs and both mid-p values in the Windows dialog.
- **Chi2 Test**  
  Adds Pearson’s chi-squared test of independence (no continuity correction).
- **Cramer's V, Phi, Pearson**  
  Adds nominal association measures derived from Pearson’s chi-squared statistic.
- **Odds Ratio**  
  Adds \(OR\) with Woolf (log Wald) and Conditional mid-p (Cornfield) confidence intervals at the selected level, and automatically requests their eligible forest plot.
- **Risk Ratio**  
  Adds the column-based \(RR\) with its existing log-normal/Wald confidence interval at the selected level, and automatically requests its eligible forest plot.
- **Paired Data**  
  Treats the 2×2 table as matched-pairs data and reports **Liddell’s exact test** (exact McNemar), a matched-pairs odds-ratio estimate based on discordant pairs, and an exact confidence interval at the selected level.
- **Alpha**  
  Two-sided significance level used for the OR, RR, and Liddell confidence intervals.  
  Initial value: **Global Settings → Default Alpha** (factory value **0.05**, giving a 95% confidence interval).

---

## Steps in the add-in
1. In Excel ribbon: **BESH Stat NG -> Analyse -> Contingency Table Analysis -> 2x2 Table**
2. Choose **Screen Data** (manual entry) or **Worksheet Data** (select a 2x2 range).
3. Select the desired options (tests and effect sizes).
4. Set **Alpha** for confidence intervals.  
   Initial value: **Global Settings → Default Alpha** (factory value **0.05**, giving a 95% confidence interval).
5. Choose an output location (new worksheet / workbook / range).
6. Click **Compute**.

---

## Output (how to read it)

### Analyzed 2×2 table
The four counts \(a,b,c,d\) are echoed in the output to confirm the analyzed data.

### Fisher’s Exact Test
Reports:

- **one-sided p-value** (the smaller probability-filtered tail)
- **two-sided p-value** (probability ordering)
- **one-sided mid-p** and **two-sided mid-p**

### Pearson’s Chi-squared Test
Reports the Pearson chi-squared statistic (df = 1) and its two-sided p-value.

### Measures of Nominal Association
Reports effect sizes derived from \(\chi^2\): Phi, Cramér’s V, and Pearson’s contingency coefficient.

### Liddell’s Test (paired data)
If **Paired Data** is checked, BESHStatNG reports Liddell’s exact test p-value (exact McNemar), a matched-pairs odds-ratio estimate based on discordant pairs, and an exact confidence interval at the selected level.

### Odds Ratio / Risk Ratio
If selected, BESHStatNG reports:

- **OR** with confidence intervals at the selected level (Woolf and Cornfield)
- **RR** with confidence interval at the selected level (log-scale Wald CI, reported on the RR scale)

---

## Notation

Let the 2×2 table be:

\[
\begin{array}{c|cc}
 & C1 & C2\\\hline
R1 & a & b\\
R2 & c & d
\end{array}
\qquad N=a+b+c+d
\]

Row totals: \(n_{1\cdot}=a+b\), \(n_{2\cdot}=c+d\)  
Column totals: \(n_{\cdot1}=a+c\), \(n_{\cdot2}=b+d\)

---

## Methods and formulas

### 1) Pearson’s chi-squared test (independence)

Expected counts under independence:

\[
E_{ij}=\frac{n_{i\cdot}n_{\cdot j}}{N}
\]

Pearson statistic:

\[
\chi^2 = \sum_{i=1}^{2}\sum_{j=1}^{2}\frac{(O_{ij}-E_{ij})^2}{E_{ij}}
\]

Degrees of freedom: \(df=(2-1)(2-1)=1\).  
Two-sided p-value: \(p = 1 - F_{\chi^2_1}(\chi^2)\).

> Note: BESHStatNG reports the **uncorrected** Pearson chi-square (equivalent to `chisq.test(tab, correct=FALSE)` in R).

---

### 2) Nominal association measures

Using \(N\) and \(\chi^2\) from Pearson’s test:

**Phi**

$$
\phi = \sqrt{\frac{\chi^2}{N}}
$$

**Cramér’s V** (general \(r\times c\))

$$
V = \sqrt{\frac{\chi^2}{N\,\min(r-1,\,c-1)}}
$$

For a 2×2 table, \(\min(r-1,c-1)=1\), so \(V=\phi\).

**Pearson’s contingency coefficient**

$$
C = \sqrt{\frac{\chi^2}{\chi^2 + N}}
$$

---

### 3) Fisher’s exact test (independence)

Conditioning on fixed margins \((n_{1\cdot},n_{2\cdot},n_{\cdot1},n_{\cdot2})\), the random table is determined by \(A=a\). Under \(H_0\) (independence), \(A\) has a hypergeometric distribution:

\[
P(A=a)=\frac{\binom{n_{\cdot1}}{a}\binom{n_{\cdot2}}{n_{1\cdot}-a}}{\binom{N}{n_{1\cdot}}}
\]

BESHStatNG reports:

**One-sided p-value (legacy)** selects the smaller of two filtered tails. Each tail counts the observed table and includes only tables whose probability is at most the observed probability.

$$
p_{\mathrm{one}}=\min\left\{
\sum_{a\le a_{\mathrm{obs}},\,p(a)\le p(a_{\mathrm{obs}})}p(a),\;
\sum_{a\ge a_{\mathrm{obs}},\,p(a)\le p(a_{\mathrm{obs}})}p(a)\right\}.
$$

**Two-sided p-value (probability ordering)** (sum probabilities of all tables with probability less than or equal to the observed table)

$$
p_{\mathrm{two}}=\sum_{a:\,\Pr(A=a)\le \Pr\!\left(A=a_{\mathrm{obs}}\right)} \Pr(A=a).
$$

**Mid-p** subtracts half the observed-table probability from the smaller filtered tail and doubles that result for the historical two-sided mid-p.

$$
p_{\mathrm{mid,one}} = p_{\mathrm{one}} - \frac{1}{2}\Pr\!\left(A=a_{\mathrm{obs}}\right),\qquad
p_{\mathrm{mid,two}} = 2\,p_{\mathrm{mid,one}}.
$$

R's directional `fisher.test(alternative=...)` uses inclusive left or right tails. The legacy filtered tail can differ from either inclusive tail. The two-sided result includes equally probable tables by comparing exact integer weights.

---

### 4) Odds ratio (OR) and confidence intervals

**Estimate**

\[
\widehat{OR}=\frac{ad}{bc}
\]

#### Woolf confidence interval at level \(1-\alpha\) (log Wald)

\[
SE\big(\log(\widehat{OR})\big)=\sqrt{\frac{1}{a}+\frac{1}{b}+\frac{1}{c}+\frac{1}{d}}
\]

\[
\log(\widehat{OR}) \pm z_{1-\alpha/2}\,SE\big(\log(\widehat{OR})\big)
\quad\Rightarrow\quad
\left[\exp(L),\exp(U)\right]
\]

#### Conditional mid-p (Cornfield) confidence interval at level \(1-\alpha\)

The checked-out development calculation supplies the interval labelled **Conditional
mid-p (Cornfield)**. It inverts the conditional noncentral-hypergeometric mid-p tails
under fixed margins, using the existing method's availability and numerical policies.
The point shown for both OR methods remains the sample cross-product ratio
\(ad/(bc)\), not a conditional maximum-likelihood estimate. This is distinct from
the Fisher equal-tail interval returned by `fisher.test(tab)$conf.int`; a close
example is neither an accuracy certificate nor a coverage guarantee.

The automatic plot uses the numeric endpoints already returned by that calculation;
it adds no solver correction, continuity correction, or new inferential method.
Historical Cornfield characterization and endpoint nonpasses below remain retained;
this graphical enhancement does not reclassify or rerun that scientific history.

**Development-source arithmetic (22 November 2026):** supported integer a,b,c,d are
promoted to Double before products and sums. This avoids early Int32-product overflow;
`[[50000,100000],[150000,200000]]` has OR=2/3. It does not raise the existing input-count
domain or certify all large-count interval calculations.

The supplemental correction resolves each finite endpoint to the representable odds
bracket in log-odds space, avoiding the earlier coarse-width stop. That stop could
collapse distinct endpoints when alpha was near one. Positive scaled conditional
weights and the established deterministic support/work/domain bounds are retained.
For `[[99,32],[60,42]]`, alpha `0.05`, independent same-method limits are approximately
`[1.232093077165249, 3.807037762040269]`.

For observed cell a and fixed margins, weights are proportional to
`choose(a+c,x) * choose(b+d,a+b-x) * theta^x` over the feasible support. The lower
limit solves `P_theta(X>a)+0.5*P_theta(X=a)=alpha/2`; the upper solves
`P_theta(X<a)+0.5*P_theta(X=a)=alpha/2`. Structural limits can be zero or infinity.
This is conditional **mid-p**, without guaranteed exact nominal coverage.

Historical failures remain preserved. The old Core lower endpoint `0.9742110725263585`
and upper `22.15937807578533` are not verified same-method mid-p references; their
exact original reference provenance remains unestablished. Independent mid-p limits
for `[[12,8],[5,15]]` are approximately `[1.132554665354169,18.284424322570073]`.
Four known highly unequal endpoint comparisons remain historical evidence: four
distinct score endpoints (eight culture-specific
observations) concern `[[2147483647,1000000],[50000,17]]` and
`[[2147483647,1],[1,2147483647]]`. Both exceed the current conditional support limit
and remain unavailable, rather than being claimed repaired numerical comparisons.
The large-count `[[50000,100000],[150000,200000]]` likewise retains OR=2/3 but an
unavailable conditional interval. Support remains limited to4096 values, work to
2,000,000 units, and conditional alpha to `1e-12..1-1e-12`. No hidden endpoint cap,
continuity correction, general count-domain extension or Fisher-interval substitution
is introduced. Historical zero-cell report/oracle mismatches concern the old
`OR`/`Cornfield` labels and numeric infinity display. The current report names
`OR (sample cross-product)` and `Conditional mid-p (Cornfield)` explicitly.
An infinite point estimate is displayed as `Infinity`, while a degenerate-margin
estimate is labelled `Undefined (degenerate margins)`. The typed interval and
metric values retain their actual zero, finite, infinity or undefined values.
These are presentation successors; the original captures remain immutable.

For `[[12,5],[7,19]]`, alpha `0.05`, the sample OR is `6.514285714285714` and
independent conditional mid-p limits are approximately
`[1.6283392757903494,26.47153538803337]`. For the zero-cell table
`[[0,5],[7,19]]`, the sample OR is zero and the interval is approximately
`[0,2.7980200406378124]`; its Woolf interval is unavailable. Neither result
acquires a finite logarithmic forest bar by parsing or clipping its display text.
Interval text is rounded for presentation and may use a decimal comma under
Slovak culture; plotting uses stored numeric endpoints directly.

Small differences can occur due to tail definitions and rounding.

---

### 5) Risk ratio (RR) and confidence interval

Define the first-row event risk within each column as \(p_1=a/(a+c)\) and \(p_2=b/(b+d)\). The existing risk ratio compares column C1 with column C2, rather than row risks. Then

\[
\widehat{RR}=\frac{p_1}{p_2}=\frac{a/(a+c)}{b/(b+d)}
\]

Log-scale (Wald) standard error:

\[
SE\big(\log(\widehat{RR})\big)=\sqrt{\left(\frac{1}{a}-\frac{1}{a+c}\right)+\left(\frac{1}{b}-\frac{1}{b+d}\right)}
\]

Confidence interval on the RR scale at level \(1-\alpha\):

\[
\log(\widehat{RR}) \pm z_{1-\alpha/2}\,SE\big(\log(\widehat{RR})\big)
\quad\Rightarrow\quad
\left[\exp(L),\exp(U)\right]
\]

---

### 6) Paired data: Liddell’s exact test (exact McNemar)

When the 2×2 table represents matched pairs, the test uses only the **discordant** cells \(b\) and \(c\). Under \(H_0\) (no marginal difference), the number of discordant pairs in one direction follows:

\[
X \sim \mathrm{Binomial}(b+c,\;0.5)
\]

Two-sided exact p-value (Liddell / exact McNemar):

\[
p = 2\min\{P(X\le \min(b,c)),\;P(X\ge \max(b,c))\}
\]

BESHStatNG also reports a **paired ratio estimate** based on discordant pairs:

\[
\widehat{\theta}=\frac{b}{c}
\]

BESHStatNG computes an exact confidence interval for the matched-pairs odds ratio using
F-distribution quantiles with \(\alpha/2\), following the Liddell-style exact matched-pairs formulation.

The default is \(\alpha=0.05\), which gives a 95% exact confidence interval.

---

## R reference code

The code below reproduces the results shown in the screenshots for the example table \(a=99,b=32,c=60,d=42\). (Install packages once with `install.packages(...)`.)

```r
# Example table (rows R1/R2, columns C1/C2)
a <- 99; b <- 32; c <- 60; d <- 42
tab <- matrix(c(a, b, c, d), nrow = 2, byrow = TRUE,
              dimnames = list(R = c("R1","R2"), C = c("C1","C2")))
tab

# --- Pearson chi-square (no Yates) ---
chisq.test(tab, correct = FALSE)

# --- Fisher exact test ---
ft_two <- fisher.test(tab, alternative = "two.sided")  # probability ordering
ft_less <- fisher.test(tab, alternative = "less")
ft_greater <- fisher.test(tab, alternative = "greater")

p_two <- ft_two$p.value

# mid-p (computed by enumeration under fixed margins)
# This matches the definition used in the help text:
#   mid-one = one-sided - 0.5 * P(observed table); mid-two = 2 * mid-one
n1  <- sum(tab[1,]); n2 <- sum(tab[2,])
m1  <- sum(tab[,1]); m2 <- sum(tab[,2])
N   <- sum(tab)

# feasible range for A (= a)
amin <- max(0, n1 - m2)
amax <- min(n1, m1)
avec <- amin:amax

# hypergeometric probabilities for each feasible a
pA <- dhyper(avec, m1, m2, n1)
p_obs <- dhyper(a, m1, m2, n1)

# Independent legacy definition with an equality allowance for floating-point evaluation
eligible <- pA <= p_obs * (1 + 1e-12)
p_less_enum <- sum(pA[avec <= a & eligible])
p_great_enum <- sum(pA[avec >= a & eligible])
p_one_enum <- min(p_less_enum, p_great_enum)

p_mid_one <- p_one_enum - 0.5 * p_obs
p_mid_two <- 2 * p_mid_one

c(inclusive_less = ft_less$p.value, inclusive_greater = ft_greater$p.value,
  filtered_one = p_one_enum, p_two = p_two, mid_one = p_mid_one, mid_two = p_mid_two)

# --- Odds ratio + CIs ---
OR <- (a*d)/(b*c)

# Woolf CI
alpha <- 0.05
z <- qnorm(1 - alpha/2)
se_or <- sqrt(1/a + 1/b + 1/c + 1/d)
ci_or_woolf <- exp(log(OR) + c(-1,1) * z * se_or)

# Distinct Fisher exact equal-tail reference; not the BESHStatNG conditional mid-p interval
ci_fisher_reference <- fisher.test(tab)$conf.int

list(OR = OR, woolf = ci_or_woolf, fisher_reference = ci_fisher_reference)

# --- Risk ratio + CI (RR scale) ---
RR <- (a/(a+c)) / (b/(b+d))
se_rr <- sqrt((1/a - 1/(a+c)) + (1/b - 1/(b+d)))
ci_rr <- exp(log(RR) + c(-1,1) * z * se_rr)

list(RR = RR, CI = ci_rr)

# --- Paired data: exact McNemar / Liddell p-value (uses discordants b and c) ---
# If tab is a matched-pairs table, use:
# b = off-diagonal (R1,C2), c = off-diagonal (R2,C1)
binom.test(x = min(b, c), n = b + c, p = 0.5, alternative = "two.sided")$p.value

# Paired ratio estimate and CI via Clopper–Pearson on p=b/(b+c)
p_hat <- b/(b+c)
ci_p <- binom.test(b, b+c)$conf.int
ci_ratio <- ci_p / (1 - ci_p)  # transform p -> p/(1-p)
list(ratio = b/c, CI = ci_ratio)
```

### Expected differences vs. R

- **One-sided Fisher p-value:** the legacy table uses the smaller probability-filtered tail. Use R's `alternative` to obtain a specific inclusive directional tail.
- **Mid-p:** Base R does not report mid-p by default; the code above computes it by enumeration.
- **Conditional mid-p (Cornfield) CI:** the checked-out development interval differs from the Fisher exact equal-tail interval. Existing solver availability, limits, and historical nonpasses remain; accuracy or coverage is not established by a close example.

## Automatic OR/RR forest plots (development source)

Selecting **Odds Ratio** automatically requests one single-table forest chart, with
**Woolf** followed by **Conditional mid-p (Cornfield)** rows. Selecting **Risk Ratio**
requests one chart for the existing **log-normal/Wald** method. When both are selected,
OR precedes RR. There is no extra plot checkbox, Ribbon command, or worksheet function.
Other selected tests, table cells, CI labels, and defaults retain their existing behavior.
The same rule applies to Worksheet Data and Screen Data (four manual counts), and to
the three existing output destinations. These historical screenshots predate the new plots.

The horizontal value axis is genuinely logarithmic, base 10, with **raw positive
ratios in original units**, not logarithms of ratios. A dashed vertical line marks
**null=1**. Horizontal capped bars use the exact numeric endpoints captured from the
same calculation before legacy display conversion; independent markers show the stored
estimates. Each row identifies its method and actual confidence level/alpha. The OR
point is the same sample cross-product estimate for both methods. These are separate
method-specific intervals for one table, not meta-analysis, pooling, weighting, or a
simultaneous multiple-comparison family. No new p-value or significance shading is added.

For a table `[[a,b],[c,d]]`, OR is `a*d/(b*c)`, while the existing column-based RR is
`(a/(a+c))/(b/(b+d))`: first-row event risk in C1 divided by that in C2. Swapping
columns inverts a finite RR; transposing the table changes the risks being compared.
Reversing rows changes the event definition and does not generally invert RR.

The plot never repairs the statistical result. A method marked unavailable, or with
a nonfinite/nonpositive estimate or endpoint, reversed or degenerate interval, or
unrepresentable log scale, has no graphical row. The title names omitted methods and
the chart-only diagnostic gives the reason; other eligible rows and the numeric
reports remain. `[0,+infinity]` is not a finite confidence bar. No epsilon, finite
infinity cap, arrow, endpoint reordering, or zero-cell continuity correction is added.
If a positive finite point lies outside its valid interval, its independent marker
and original endpoint segment remain, with an explicit note rather than negative
error lengths. If no row is eligible, no chart is created and a diagnostic is given
after successful report output.

After destination checks and overwrite consent, eligible provisional charts are
created before report writes and AutoFit, then the **same owned charts** are moved
below actual completed output with 24-point spacing and original dimensions. Decline
creates nothing; a report/write or lifecycle fault removes only owned provisional
charts, preserving pre-existing charts. Chart-only creation or placement failures
preserve valid tables. No chart activation, Select Data interaction, extra refresh,
or redraw workaround is used. Managed command recordings establish software order,
not Excel pixels: native Excel rendering remains **NOT_RUN by Codex**, pending owner
manual retest. No Mac, Online, or other Office availability is promoted.

### Synthetic positive-count example

Download [the synthetic 2x2 counts](../assets/data/contingency-forest/positive-two-by-two.csv):
`[[12,8],[6,14]]`, alpha `0.05`. The existing Core capture is:

| Method | Estimate | Lower limit | Upper limit |
| --- | ---: | ---: | ---: |
| Woolf OR | 3.5 | 0.9447895704716417 | 12.965850156331387 |
| Conditional mid-p (Cornfield) OR | 3.5 | 0.9166940208906370 | 13.498577828685967 |
| Column-risk RR (log-normal/Wald) | 1.8333333333333333 | 0.9646858235973779 | 3.4841510353881877 |

Independent executed Python/base-R arithmetic verifies the ordinary Woolf and RR
formulas within the predeclared numerical budgets. The conditional endpoints above
now use independent exact-combination Decimal80/120 inversion, cross-checked with
base R log-weight enumeration. The old Core capture `[0.9166940208899492,
13.498577828615455]` remains historical evidence. Numerical validation is not
an exact-coverage guarantee, and not an independent coverage validation. At alpha
`0.01`, the independent Woolf interval is approximately `[0.6260748301426851,
19.56635119352774]` and RR is `[0.7884299906862855, 4.263043200811586]`.

## See also

- [R×C Table](rxc-table.md)
- [Mantel-Haenszel Test](mantel-haenszel-test.md)
- [Home](../index.md)

## Chart meaning and access

Odds-ratio and risk-ratio charts keep their method-specific stored interval endpoints on a logarithmic ratio axis with no-effect reference 1. Conditional mid-p coverage qualifications remain part of the description. Unavailable, zero, infinite or unrepresentable endpoints are not replaced with invented finite values. New Worksheet uses the selected data workbook; New Workbook ignores the disabled output field. Explicit Output Range retains strict bounded-address validation. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
