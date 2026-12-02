# Correspondence Analysis

**Windows workflow and availability.** Simple CA uses the separate contingency-table dialog, rather than the PCA/MCA dialog. Its first-column-label option and output destination remain distinct. Both numerical-only and labelled selections use the same count preparation, CA calculation and chart-availability checks. Portable CA report/plot contracts do not establish native execution parity. These dialog/chart workflows are not yet available in an Office.js/Excel Online add-in; portable contract tests do not provide a task-pane command.

**Includes:** Correspondence analysis (CA), Row/column contribution plots, Biplot.  
**Purpose:** Explore association patterns in a contingency table by mapping **rows** and **columns** into a low-dimensional space using the **chi-square** metric.

---

## Overview

Correspondence Analysis (CA) is a multivariate technique for an \(R \times C\) table of **non-negative counts**. CA summarizes how the observed counts depart from what would be expected under **independence**, and represents the row and column categories as points in a low-dimensional map (typically 2D).

Key ideas:

- Each row is represented by its **row profile** (row proportions across columns).
- Each column is represented by its **column profile** (column proportions across rows).
- Distances are measured using the **chi-square distance**.
- The first few axes (often 1–2) usually capture most of the association, although the full solution may contain additional axes.

BESHStatNG reports:

- Eigenvalues (inertia) and percent explained
- Principal coordinates for rows and columns (with mass, distance, inertia, quality)
- Axis-by-axis tables for all available axes with factor scores, cos², contributions, angles, and axis inertia contributions
- Contribution plots for the leading axes (typically Axis 1 and Axis 2)
- A correspondence plot (rows and columns together)

---

## Example dataset

This page uses the dataset shown in the screenshots:

- [028rxc.csv](../assets/data/028rxc/028rxc.csv) (contingency table with row/column labels)

In the example:

- **Rows** are job groups (Senior Managers, Junior Managers, Senior Employees, Junior Employees, Secretaries)
- **Columns** are coffee consumption (None, Light, Medium, Heavy)

From the example output, the first two eigenvalues are:

- Axis 1: \(\lambda_1 = 0.074759106\)
- Axis 2: \(\lambda_2 = 0.010017181\)

These explain about 87.76% and 11.76% of the total inertia, respectively.

---

### Numerical-only worked example

Enter these counts in **B2:E6**, select exactly that range, and leave **Rows and Columns Labels Selected** unchecked:

```text
4   2   3   2
4   3   7   4
25  10  12  4
18  24  33  13
10  6   7   2
```

Choose **New Worksheet**. All 20 cells are counts, including the first row and first column; no heading row or label column is removed. The report and plots use automatic identities **Row 1** through **Row 5** and **Col 1** through **Col 4**. The total is 193 and the first two eigenvalues and individual inertia percentages match the labelled example above.

For the equivalent labelled selection, put the five job-group names in **A2:A6**, put the four coffee-consumption headings in **B1:E1**, and select **A1:E6** with **Rows and Columns Labels Selected** checked. The corner cell A1 is not a count. Explicit row and column labels are retained; the numerical CA solution and chart coordinates are unchanged. Axis signs may be mirrored by independent software.

The owner confirmed the original numerical-only worked example in native Windows Excel after the input correction. That observation does not establish every destination, labelled input, visual theme or accessibility behavior; those remain separate checks.

The same selection interpretation applies to **Output Range** and **New Workbook**. Whole-column selections use the existing bounded acquisition rules; use a clean table with no unrelated data farther down the selected columns. A numerical zero is a valid frequency cell; empty or nonnumeric observations follow the existing input-validation rules. Each row and column must have positive total mass for CA.

## Screenshots

### Input

![Correspondence Analysis - Input](../assets/images/043correspondenceanalysis/043correspondenceanalysis_input.png)

### Output (eigenvalues and row principal coordinates)

![Correspondence Analysis - Results 1](../assets/images/043correspondenceanalysis/043correspondenceanalysis_results1.png)

### Output (row axis tables and column principal coordinates)

![Correspondence Analysis - Results 2](../assets/images/043correspondenceanalysis/043correspondenceanalysis_results2.png)

### Output (contribution plots)

![Correspondence Analysis - Results 3](../assets/images/043correspondenceanalysis/043correspondenceanalysis_results3.png)

### Output (correspondence plot)

![Correspondence Analysis - Results 4](../assets/images/043correspondenceanalysis/043correspondenceanalysis_results4.png)

---

## Inputs in Excel

### Data range

Select a rectangular block containing the contingency table.

- If **Rows and Columns Labels Selected** is checked, the selection must include:
  - the row labels in the first column, and
  - the column labels in the first row.
- Otherwise, select only the numeric counts.

Counts must be non-negative. Remove empty rows/columns (all zeros) before running CA.

### Output

Choose one of:

- **Output Range** (write to a specific worksheet location)
- **New Worksheet** (recommended)
- **New Workbook**

---

## Output and interpretation

**Contingency axes and conversion.** With first-column row labels enabled, that column supplies row names and is excluded from the integer count matrix. Remaining columns preserve their source order and headings. The Windows host retains its existing numeric conversion, including rounding/coercion and error behavior. Output begins with `Analyzed contingency table`, followed by the existing Core tables; row contributions for axes 1 and 2, column contributions for axes 1 and 2, then the correspondence plot retain their existing order and destination.


### 1) Eigenvalues table

The eigenvalues (principal inertias) summarize how much association is captured by each axis.

- **Eigenvalue**: inertia of the axis
- **Percent**: eigenvalue divided by total inertia
- **Percent Cumulative**: cumulative percent across axes

Typically, interpret the first 1–2 axes if they explain most of the inertia.

### 2) Principal coordinates for rows and columns

For each row and each column, BESHStatNG reports:

- **Mass**: marginal proportion (row/column weight)
- **Distance**: squared distance from the origin in factor space
- **Inertia**: share of total inertia attributable to that row/column
- **Quality**: how well the available axes represent the point

Interpretation tips:

- **High Quality** means the point is well represented in the 2D map.
- **High Inertia** points contribute more to the overall association.

### 3) Axis tables (Axis 1, Axis 2, ...)

For each axis and each point (row/column), BESHStatNG reports:

- **Factor**: principal coordinate on that axis
- **Cos²**: squared cosine, proportion of the point’s distance explained by that axis
- **Contribution**: contribution of the point to that axis inertia
- **Angle**: angle (degrees) between the point vector and the axis
- **Axis Inertia Contribution**: point inertia on that axis (`mass × factor²`)

Interpretation tips:

- Large absolute **Factor** values indicate points far from the origin on that axis.
- Large **Contribution** values indicate points that strongly define the axis.
- High **Cos²** indicates the axis explains most of the point’s position.

!!! note "GUI tables vs UDF tables"
    In the worksheet UDFs, the same diagnostics are split across separate outputs such as row/column coordinates, cos² tables, and contribution tables.  
    The dialog output presents them together in axis-by-axis tables for easier reading.

### 4) Charts

- **Contribution plots** usually focus on the leading axes, especially Axis 1 and Axis 2.
- **Correspondence plot** shows rows and columns in the same 2D plane, typically Factor 1 vs Factor 2.

In the correspondence plot:

- Points far from the origin are more distinctive.
- A row point near a column point suggests a relative association (compared with independence).
- Axis signs can be flipped without changing the CA solution; some software may mirror the plot.

---

## Mathematical details

Let the count table be an \(R \times C\) matrix \(\mathbf{N} = (n_{ij})\), with total count

$$
N = \sum_{i=1}^{R} \sum_{j=1}^{C} n_{ij}.
$$

Define the matrix of relative frequencies

$$
\mathbf{P} = \frac{1}{N} \mathbf{N}.
$$

Row and column masses (marginal proportions) are

$$
\mathbf{r} = \mathbf{P} \mathbf{1},
\qquad
\mathbf{c} = \mathbf{P}^{T} \mathbf{1},
$$

where \(\mathbf{1}\) is a vector of ones. Let \(\mathbf{D}_r = \mathrm{diag}(\mathbf{r})\) and \(\mathbf{D}_c = \mathrm{diag}(\mathbf{c})\).

### Independence model and standardized residual matrix

Under independence, the expected relative frequencies are \(\mathbf{r}\mathbf{c}^{T}\).

CA is based on the standardized residual matrix

$$
\mathbf{S} = \mathbf{D}_r^{-1/2} (\mathbf{P} - \mathbf{r}\mathbf{c}^{T}) \mathbf{D}_c^{-1/2}.
$$

Compute the singular value decomposition (SVD)

$$
\mathbf{S} = \mathbf{U} \mathbf{\Delta} \mathbf{V}^{T},
$$

where \(\mathbf{\Delta} = \mathrm{diag}(\sigma_1, \sigma_2, ...)\) contains singular values. The CA eigenvalues (principal inertias) are

$$
\lambda_k = \sigma_k^{2}.
$$

Total inertia is

$$
I = \sum_k \lambda_k.
$$

Percent explained by axis \(k\) is \(100 \times \lambda_k / I\).

### Chi-square distances

Row profiles are \(p_{j|i} = p_{ij}/r_i\) and column profiles are \(p_{i|j} = p_{ij}/c_j\).

The chi-square distance between two row profiles \(i\) and \(i'\) is

$$
d^{2}(i,i') = \sum_{j=1}^{C} \frac{1}{c_j} (p_{j|i} - p_{j|i'})^{2}.
$$

The squared distance of row \(i\) from the average profile is

$$
d_i^{2} = \sum_{j=1}^{C} \frac{1}{c_j} (p_{j|i} - c_j)^{2}.
$$

(Analogous formulas hold for columns.)

### Principal coordinates

BESHStatNG reports **principal coordinates** (factor scores).

Row principal coordinates:

$$
\mathbf{F} = \mathbf{D}_r^{-1/2} \mathbf{U} \mathbf{\Delta},
$$

Column principal coordinates:

$$
\mathbf{G} = \mathbf{D}_c^{-1/2} \mathbf{V} \mathbf{\Delta}.
$$

The coordinate (factor score) for row \(i\) on axis \(k\) is \(f_{ik}\), and for column \(j\) on axis \(k\) is \(g_{jk}\).

A useful identity:

$$
d_i^{2} = \sum_k f_{ik}^{2},
\qquad
d_j^{2} = \sum_k g_{jk}^{2}.
$$

### Contributions, cos², inertia, quality, angles

**Contribution** of row \(i\) to axis \(k\) inertia:

$$
ctr_{ik} = \frac{r_i f_{ik}^{2}}{\lambda_k}.
$$

(For columns: \(ctr_{jk} = c_j g_{jk}^{2} / \lambda_k\).)

**Correlation (cos2)** of row \(i\) with axis \(k\):

$$
cos^{2}_{ik} = \frac{f_{ik}^{2}}{d_i^{2}}.
$$

**Quality** is the sum of cos² across the available axes included in the solution:

$$
\mathrm{Quality}_i = \sum_{k\in\mathcal{K}} \cos^2_{ik}.
$$

When interpreting a 2D map, Axis 1 + Axis 2 still provide the most important low-dimensional visual summary, but the stored quality measure itself is not restricted to only two axes.

**Point inertia share** (as shown in the principal coordinates table) is:

$$
inertia_i = \frac{r_i d_i^{2}}{I}.
$$

In the axis tables, the per-point **Axis Inertia Contribution** column corresponds to:

$$
eig_{ik} = r_i f_{ik}^{2}
$$

(and similarly \(c_j g_{jk}^{2}\) for columns).

**Angle** (degrees) used in the output tables is derived from cos2:

$$
angle_{ik} = \arccos(\sqrt{cos^{2}_{ik}}) \times \frac{180}{\pi}.
$$

---

## R code (reference)

The CA solution can be reproduced in R using common packages such as `FactoMineR` or `ca`. Axis signs may differ (mirrored plots) because CA is invariant to multiplying an axis by \(-1\).

### Using FactoMineR

```r
library(FactoMineR)
library(factoextra)

raw <- read.csv("028rxc.csv", header = FALSE, stringsAsFactors = FALSE)
X <- as.matrix(raw[2:6, 2:5])
rownames(X) <- raw[2:6, 1]
colnames(X) <- c("None","Light","Medium","Heavy")

res <- CA(X, graph = FALSE)

# Eigenvalues (inertia)
res$eig

# Principal coordinates
res$row$coord
res$col$coord

# Masses, distances, cos2, contributions
res$row$mass
res$row$dist
res$row$cos2
res$row$contrib / 100   # FactoMineR reports contributions in percent

res$col$mass
res$col$dist
res$col$cos2
res$col$contrib / 100

# Angles in degrees (to match BESHStatNG 'Angle' column)
row_angle1 <- acos(sqrt(res$row$cos2[,1])) * 180/pi
col_angle1 <- acos(sqrt(res$col$cos2[,1])) * 180/pi

# Plots similar to BESHStatNG
fviz_ca_biplot(res, repel = TRUE)

fviz_contrib(res, choice = "row", axes = 1)
fviz_contrib(res, choice = "row", axes = 2)

fviz_contrib(res, choice = "col", axes = 1)
fviz_contrib(res, choice = "col", axes = 2)
```

### Using the ca package

```r
library(ca)
raw <- read.csv("028rxc.csv", header = FALSE, stringsAsFactors = FALSE)
X <- as.matrix(raw[2:6, 2:5])
rownames(X) <- raw[2:6, 1]
colnames(X) <- c("None","Light","Medium","Heavy")

fit <- ca(X)

# Singular values (sv) and inertias (sv^2)
fit$sv
fit$sv^2

# Principal coordinates (rows/cols)
fit$rowcoord
fit$colcoord
```

### Expected differences vs BESHStatNG

- **Axis sign:** coordinates can be multiplied by \(-1\) without changing the solution. This mirrors plots.
- **Contribution scale:** some R functions report contributions as percent; BESHStatNG reports proportions (0–1).
- **Rounding:** small differences may occur from rounding and display formatting.

---

## Related methods

- For hypothesis testing of independence in an \(R \times C\) table, see **RxC Table** (chi-square, exact tests, ordinal measures).
- For a 2x2 table and exact/mid-p p-values, see **2x2 Table**.

## See also

- [R×C Table](rxc-table.md)
- [2×2 Table](2x2-table.md)
- [Home](../index.md)

## Chart meaning and access

Row and column points retain their stored coordinates and identities and now use distinct triangle/circle roles, including duplicate display labels. Contribution charts identify whether the rows or columns are being displayed. These descriptive axes are not significance thresholds. Chart sheets retain supported names/titles; the interop Chart sheet type has no alternative-text property. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).

Axis captions show each plotted axis's **individual percent inertia** from the owning Axis Inertia Contribution table, rather than cumulative percent or another axis's percentage. Only views supported by the stored dimensional and point-shape availability, finite coordinates/contributions and finite caption values are drawn. An unavailable view adds an explicit report warning while valid statistical tables and other available charts remain. Missing axes or undefined values are not replaced with zero.
