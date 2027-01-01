# Scatter Plot Matrix

Managed scatter geometry retains the caller-supplied margin after the existing normalization rules. Repeating a calculation does not force the margin back to0.1. Point order, source identities and feature switches remain part of the existing chart contract.

**Includes:** Scatter plot matrix, Optional correlation coefficients, Optional regression lines.  
**Purpose:** Quickly explore pairwise relationships among many variables.

---

## Overview

A **scatter plot matrix** (also called *SPLOM*) shows all pairwise scatter plots between selected variables in a single grid.

In BESHStatNG:

- each off-diagonal cell shows a scatter plot for one variable pair,
- the diagonal shows variable names,
- optional labels show **Pearson r** (upper triangle) and **p-values** (lower triangle),
- optional **least-squares regression lines** are drawn in each scatter panel.

---

## Example dataset (reproduce the screenshots)

Download the dataset used in the screenshots:

- [012scatterplotmatrix.csv](../assets/data/012scatterplotmatrix/012scatterplotmatrix.csv)

In the screenshots, only the first **five** variables were selected:

- Expect
- Entertain
- Comm
- Expert
- Motivate

---

## Office development pane

Choose **Graphics → Scatter Plot Matrix**. Import the bundled CSV, then select **A1:E121** as the variable range and leave **Headings** on. This takes 120 observations for Expect, Entertain, Comm, Expert and Motivate in worksheet-column order. Validate to inspect the selection without writing to Excel, then run the analysis. The initial result has 25 panels and 2,400 plotted observations across the 20 oriented pairs.

Both correlation labels and regression lines are on by default and can be turned off independently. The row audit keeps physical worksheet rows, source values and exclusion reasons. Any missing, nonnumeric or erroneous cell in a selected variable excludes the whole row. Repeated captions stay visible with column references where needed. Each variable uses the same scale whenever it appears on either axis. A constant variable stays centered in its panel. A constant horizontal variable has no regression fit, and a constant paired variable has no correlation. Undefined coefficients and p-values are blank in the table or shown as dashes in the chart. The pair table gives the effective sample size, both fit coefficients and predictions at the horizontal extrema in original units.

The Office worksheet writer can insert a static picture of the complete panel layout, captions and fits after image consent. The picture preserves the current geometry. Its points and captions are not linked to worksheet edits. You can also keep only the tables and export the retained preview to SVG, PNG or PDF. The pane accepts up to nine variables and 6,000 selected data rows. Past 10,000 plotted points, the tables remain available and the preview reports its capacity limit. If compact sizing makes captions unreadable, restore the default size. These Office limits do not change the Windows dialog.

## Dialog screenshots

### Select Variables tab
![Scatter Plot Matrix – Select Variables tab](../assets/images/012scatterplotmatrix/012scatterplotmatrix_input.png)

### Options tab
![Scatter Plot Matrix – Options tab](../assets/images/012scatterplotmatrix/012scatterplotmatrix_options.png)

### Example output
![Scatter Plot Matrix – output](../assets/images/012scatterplotmatrix/012scatterplotmatrix_results.png)

---

## When to use it

Use Scatter Plot Matrix when you want to:

- spot linear/nonlinear relationships quickly,
- identify clusters, outliers, or strong collinearity before regression/PCA,
- compare the strength and direction of associations across many variables.

Requirements / assumptions:

- Variables must be **numeric**.
- Rows with missing/non-numeric values are removed as **complete cases** (see Notes).

---

## Inputs in Excel

### Selecting variables
This tool uses the “multivariate selection” UI (listboxes):

- **Worksheet Columns** lists numeric columns from the selected worksheet (based on the header row).
- Move columns to **Selected Variable(s)** using `>>` and `<<`.
- Use **Active Worksheet** and **Reload Sheet Data** if you want to switch sheets.

> Tip: Put variable names in row 1. The add-in uses row 1 as labels.

---

## Options

- **Display Correlation Coefficients**  
  Shows:
  - upper triangle: `r = ...` (Pearson correlation coefficient)
  - lower triangle: `p = ...` (two-sided p-value for correlation)

- **Show Regression Lines**  
  Adds a least-squares regression line in each off-diagonal scatter panel.

---

## What it does (math and implementation details)

### A) Panel layout and scaling (important!)

BESHStatNG draws a single Excel XY chart and maps every scatterplot panel into the unit square \([0,1]\times[0,1]\) divided into a \(p\times p\) grid (where \(p\) is the number of selected variables).

Each variable is min–max scaled into the horizontal/vertical interval of its panel, with the caller's margin after the existing normalization rules.

Let:

- \(x_{ij}\) be the raw value for observation \(i\) and variable \(j\)
- \(\min_j = \min_i(x_{ij})\), \(\max_j = \max_i(x_{ij})\)
- \(p\) be the number of selected variables
- margin \(m\), defaulting to \(0.1\) when no different margin is supplied

Define the panel bounds:

$$
\mathrm{panelMin} = \frac{m}{p},
\qquad
\mathrm{panelMax} = \frac{1-m}{p},
\qquad
\mathrm{panelRange} = \mathrm{panelMax} - \mathrm{panelMin}
= \frac{1-2m}{p}.
$$

Then the scaled coordinate used for plotting variable \(j\) is:

$$
x'_{ij}
=
\frac{j}{p}
+
\mathrm{panelMin}
+
(x_{ij}-\min_j)\cdot
\frac{\mathrm{panelRange}}{\max_j-\min_j}.
$$

**Consequence:** axes are not shared across panels; each variable uses its own min/max scaling so panels are comparable in shape, not original measurement units.

---

### B) Pearson correlation coefficient (upper triangle)

For each variable pair \((X,Y)\), Pearson correlation is computed (equivalent to Excel `CORREL`):

$$
r = \frac{\sum_{i=1}^{n}(x_i-\bar{x})(y_i-\bar{y})}
{\sqrt{\sum_{i=1}^{n}(x_i-\bar{x})^2}\sqrt{\sum_{i=1}^{n}(y_i-\bar{y})^2}}.
$$

In the matrix:
- if column index \(i < j\) (upper triangle), the label is shown as `r = 0.xx`.

---

### C) Correlation p-value (lower triangle)

The lower triangle shows the **two-sided Pearson test** of zero population correlation, \(H_0: \rho=0\). With \(n\) complete rows and two nonconstant variables, the test uses

$$
\nu = n - 2, \qquad |t| = |r| \sqrt{\frac{\nu}{(1-|r|)(1+|r|)}}.
$$

The probability is twice the upper-tail Student t probability at \(|t|\). For at least three admitted rows, exact \(|r|=1\) gives \(p=0\). Fewer than three complete rows or a constant variable give no p-value. Where estimable, the coefficient and fitted line remain available.

Office and Windows display positive probabilities at or below 0.00005 in scientific notation and use the local decimal separator. A dash indicates an unavailable result. The Office pair table keeps the calculated numeric precision and leaves an unavailable probability blank.

For example, with \(X=[1,2,3,4]\) and \(Y=[2,4,4,6]\), \(r=3/\sqrt{10}\), \(|t|=\sqrt{18}\) and \(\nu=2\). The two-sided probability is \(1-3/\sqrt{10}\), approximately 0.0513167. The chart displays 0.0513 in English and 0,0513 in Slovak. At the 5% level this example does not reject zero correlation. Older screenshots illustrate the panel layout. Recalculate the chart to see current probabilities.

---

### D) Regression lines (optional)

If **Show Regression Lines** is enabled, the add-in fits a simple least-squares line for each variable pair \((X,Y)\):

$$
y = a + b x
$$

where the slope and intercept are:

$$
b =
\frac{\sum_{i=1}^{n}(x_i-\bar{x})(y_i-\bar{y})}
{\sum_{i=1}^{n}(x_i-\bar{x})^2},
\qquad
a = \bar{y} - b\bar{x}.
$$

**Important:** the regression is computed on the **panel-scaled coordinates** (the \(x'_{ij}\) / \(y'_{ij}\) values used for plotting), so the line indicates **direction and linear trend**, not an original-units slope.

---

## Steps in the add-in (match screenshots)

1. In Excel ribbon: **BESH Stat NG → Analyse → Graphics → Scatter Plot Matrix**
2. In **Select Variables**:
   - choose the worksheet (if needed),
   - select columns in **Worksheet Columns**,
   - move them to **Selected Variable(s)** using `>>`
3. In **Options**:
   - (optional) enable **Display Correlation Coefficients**
   - (optional) enable **Show Regression Lines**
4. Click **Calculate**

---

## Output

The output is an Excel **chart sheet** containing the \(p\times p\) scatter plot matrix:

- diagonal panels show variable names
- off-diagonal panels show red scatter points
- optional blue regression lines show linear trends
- optional text labels show:
  - upper triangle: `r = ...`
  - lower triangle: `p = ...`

---

## How to interpret (mini-example)

In the example (first five variables selected), you can quickly see which pairs move together (upward trend with positive slope) versus move oppositely (downward trend). The **upper-triangle r labels** summarize strength/direction (e.g., small \(|r|\) ≈ weak linear relationship; larger \(|r|\) ≈ stronger). The **lower-triangle p labels** help flag which correlations are unlikely under \(H_0: r=0\) for the current sample size—useful as a quick screen before deeper modeling. Always confirm visually: a near-zero r can still hide nonlinear structure, and discrete/ordinal data may show banding.

---

## Notes and limitations

- **Complete-case filtering:** rows containing missing/non-numeric values in *any selected variable* are removed before plotting.
- **Scaling:** each variable is min–max scaled per panel (not z-scored), so slopes are not in original units.
- **Many variables:** large \(p\) can make the matrix hard to read; consider selecting a subset or using PCA as a next step.
- **Overplotting:** jitter is not applied; discrete scales may create stacked points.

---

## References

- https://simplexct.com/how-to-create-a-scatterplot-matrix-in-excel

## See also
- [Principal Component Analysis](principal-component-analysis.md)
- [Normal Plot (Q–Q plot)](normal-plot.md)
- [Descriptive Statistics](descriptive-statistics.md)
- [Home](../index.md)

## Chart meaning and access

The chart uses the prepared pairwise points and optional fitted lines on a normalized panel grid. The outer 0–1 axes describe that layout, not the original measurement units; variable names identify the diagonal panels. The lower-triangle labels use the two-sided Pearson test with $n-2$ degrees of freedom and the number of complete rows shown in the Office pair table. Regression lines are descriptive fits, without confidence bands.

Use the variable labels and axis scales to identify each panel. If points or labels overlap, enlarge the chart or find the corresponding observations in the source worksheet. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).