# Correspondence Analysis

Simple correspondence analysis uses a contingency table in Excel for Windows and the Office development pane. Enter counts and indicate where the heading row and row labels are, if present.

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

Paste these counts at **B2** and select **B2:E6**. In the Office development pane choose **None** for **Header mode** and leave **Row labels in the first column** cleared. In Windows leave **Rows and Columns Labels Selected** unchecked. [Download the count-only example](../assets/data/multivariate-controls/ca-owner-193-counts.csv)

```text
4   2   3   2
4   3   7   4
25  10  12  4
18  24  33  13
10  6   7   2
```

Choose a new worksheet for the output. All 20 cells are counts, including the first row and first column. The report and plots use automatic identities **Row 1** through **Row 5** and **Col 1** through **Col 4**. The total is 193, Pearson χ² is about 16.44164307 and total inertia is about 0.08518986048.

| Axis | Principal inertia | Individual percent | Cumulative percent |
|---:|---:|---:|---:|
| 1 | 0.07475910589 | 87.75587314 | 87.75587314 |
| 2 | 0.01001718051 | 11.75865350 | 99.51452664 |
| 3 | 0.00041357408 | 0.48547336 | 100 |

For the equivalent labelled selection, put the five job-group names in **A2:A6**, put the four coffee-consumption headings in **B1:E1**, and select **A1:E6**. In Office select **Required** headings and **Row labels in the first column**. In Windows select **Rows and Columns Labels Selected**. A1 is the corner of the table. The numerical fit and chart coordinates are the same up to a common sign on each axis. Transposing the counts exchanges row and column roles. Multiplying all counts by the same positive integer preserves inertia and the coordinates when the scaled counts are within the supported range.

Use the numerical-only selection to check the automatically generated row and column labels. With the labelled range, the coordinates are the same and the supplied labels appear. Both examples support five charts before destination and size limits apply.

To check the map scale, measure a horizontal tick interval and a vertical tick interval inside the plot. Divide each length by its axis's displayed tick step. The two quotients should agree in the Office preview, even if the numeric tick steps differ. With an editable Excel chart, make this check using the current host layout after resizing. For an exact coordinate control, enter three count rows `6, 3, 3`, `3, 9, 0` and `3, 0, 9`. Both margins are `12, 12, 12`. The two inertias are 9/16 and 1/16. Corresponding row and column points coincide, with Axis 1 contributions of 0%, 50%, 50% in both populations.

For an independence check, paste the following counts without headings. All margins are positive. The total is 36 and both Pearson χ² and total inertia are exactly zero. Expect the count and coordinate tables, unavailable inertia percentages and no charts.

```text
3  6  9
2  4  6
1  2  3
```

For a one-direction check, use rows `(2, 3, 4)`, `(3, 4, 5)` and `(4, 5, 6)`. Expect the two Axis 1 contribution charts and a warning that the map and Axis 2 contributions are unavailable.

The same selection interpretation applies to the Windows **Output Range** and **New Workbook** choices. Whole-column selections use bounded acquisition rules. Use a clean table with no unrelated data farther down the selected columns.

## Office development task pane

Open **Correspondence Analysis** under **Multivariate Analysis**. Select the **Contingency table** or enter a worksheet-qualified A1 range. CA defaults to **None** for headings and no row-label column. The two options are independent. Treat a first-row heading and a first-column row label as part of the selection. Duplicate names remain separate and stay linked to their physical worksheet rows or columns.

Use numeric cells with whole non-negative counts. Zero cells are valid when every row and column has a positive total. Include at least two count rows and two count columns. Office accepts counts up to 2,147,483,647 and at most 256 count columns. A blank, text, worksheet error, fraction or negative value makes the count table invalid. Windows uses its existing Excel acquisition and integer conversion rules. Enter integer counts in both hosts for comparable results.

Run the analysis and inspect the tables and range in the report. **Source workbook** shows the captured workbook name when the host supplies it, or **Unavailable** when only other source details are available. The captured sheet and range still identify the cells used. Rerun after changing data or source. The Office pane offers existing-sheet and new-sheet destinations. Windows also offers **New Workbook**.

In Office, a count table must fit the current Input allowance, the 500,000 source-position ceiling and the 256 fitted-count-column limit. Increase Input only if the message gives an Input allowance. The separate 64 MiB snapshot protection covers capture and independent source verification. Numeric General-format tiles use a compact transfer. Labels, other formats and formulas can cost more to retain. If either memory check fails, select a smaller complete rectangle. If verification reports a changed source, select the current range and run again.

The pane receives the full report after the background fit. A worker inactivity message means that the pane saw no measurable progress for 30 seconds. A report transfer deadline can also expire while data is still arriving. An invalid result message means the pane could not verify the returned data. No worksheet output is prepared from an incomplete result. After a deadline, retry when other calculations finish or select a smaller complete count table. If an invalid result recurs, report its technical code.

Use **Report section** and the row and column controls to inspect the retained report. **Write results** checks the source and destination and asks for confirmation. A short Output allowance gives the first omitted table position and keeps the fit. After writing, keep the same destination and start cell, and use **Prepare the next part of this fitted report** to continue. You can raise Output for subsequent parts. Each write still has its own worksheet staging limit.

To write an editable chart, select a chart under **Content for this new worksheet** and check its linked worksheet ranges. The chart needs complete helper ranges, and their positions count toward Output. If chart preparation fails, check the stated reason. You can still select **Report tables** from the retained fit. Excel-DNA retains unlimited Input and Output by default. [Cell limits](../global-settings.md#cell-limits)

**Slovensky.** Tabuľka početností musí vyhovovať limitu vstupu, hranici 500 000 pozícií zdroja a limitu 256 stĺpcov početností. Limit vstupu zvýšte, keď hlásenie uvádza jeho hodnotu. Načítanie a samostatné overenie majú pamäťový limit 64 MiB. Čísla vo formáte Všeobecné sa prenášajú úspornejšie. Pri prekročení pamäťového limitu vyberte menšiu úplnú tabuľku. Ak sa zdroj zmenil, vyberte aktuálny rozsah a spustite analýzu znova.

Po výpočte tabla prijíma celú správu. Pri nečinnosti výpočtu alebo prenosu 30 sekúnd nebol zaznamenaný žiadny merateľný pokrok. Čas na prenos celej správy môže vypršať aj počas prijímania údajov. Hlásenie o neplatnom výsledku znamená, že prijaté údaje neprešli kontrolou. Z neúplného výsledku sa zápis do hárka nepripraví. Po vypršaní času počkajte na dokončenie ostatných výpočtov alebo vyberte menšiu úplnú tabuľku početností. Ak sa neplatný výsledok zopakuje, uveďte technický kód hlásenia.

Vypočítanú správu prezerajte cez **Časť správy** a ovládacie prvky riadkov a stĺpcov. Príkaz **Zapísať výsledky** overí zdroj aj cieľ a vyžiada potvrdenie. Pri nízkom limite výstupu tabla označí prvú vynechanú pozíciu. Po zápise môžete pokračovať ďalšou časťou z rovnakého výpočtu pri pôvodnej začiatočnej bunke. Každý zápis má vlastnú kapacitu.

Pre upraviteľný graf vyberte graf ako obsah nového hárka a skontrolujte jeho prepojené oblasti. Graf potrebuje úplné pomocné oblasti, ktoré sa započítavajú do limitu výstupu. Ak príprava grafu zlyhá, skontrolujte uvedený dôvod. Tabuľky z toho istého výpočtu môžete naďalej zapísať.

V slovenskom paneli otvorte **Korešpondenčná analýza**. Pri tabuľke **B2:E6** vyberte údaje bez hlavičiek aj bez popisov riadkov. Prvé dve osi vysvetľujú približne 87,76 % a 11,76 % celkovej zotrvačnosti.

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

**Contingency axes and conversion.** With first-column row labels enabled, that column supplies row names and is excluded from the integer count matrix. Remaining columns preserve their source order and headings. The Windows host retains its existing numeric conversion, including rounding/coercion and error behavior. Output begins with `Analyzed contingency table`, followed by the analysis tables. Eligible charts appear in this order: row contributions for axes 1 and 2, column contributions for axes 1 and 2, then the correspondence map.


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
- **Quality**: sum of cos² on the first two axes when present, for points with defined distance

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
- Distances between two row points approximate chi-square distances between their row profiles. The same applies to distances between two column points and their column profiles. The map uses the principal coordinates for both sets. Direct distances between a row point and a column point have no chi-square interpretation. Use the original count profiles and the displayed contributions to investigate associations.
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

**Quality** is the sum of cos² across the displayed leading axes:

$$
\mathrm{Quality}_i = \sum_{k\in\mathcal{K}} \cos^2_{ik}.
$$

Use Axis 1 and Axis 2 for the two-dimensional map, or Axis 1 for a one-axis result. If the point lies at the average profile, its cos² and quality are undefined.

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
sweep(fit$rowcoord, 2, fit$sv, `*`)
sweep(fit$colcoord, 2, fit$sv, `*`)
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

Row and column points retain their stored coordinates and identities and use distinct markers, including when display labels repeat. Contribution charts identify the displayed population. Chart sheets retain supported names and titles. Consult the report for the chart description and analytical values. [Chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits)

Axis captions show the **individual percent inertia** of each plotted axis. Both hosts use the numerical rank of the standardized residual matrix to decide which directions can be interpreted. The following charts are eligible when their data and destination are available.

| Resolved directions | Eligible CA charts |
|---:|---|
| 0 | Report tables and an availability warning |
| 1 | Two charts for Axis 1, covering rows and columns |
| 2 or more | Four contribution charts for axes 1 and 2, plus the map |

At exact independence, the counts, margins, masses, squared distances and total inertia remain available. Axis percentages, cumulative percentages and normalized point inertia shares require positive total inertia. A centered point has undefined quality, cos² and angle. Its contribution to a resolved axis is a defined numeric zero. A contribution to an unresolved axis is undefined. Windows writes undefined fields as literal `N/A` and Office displays `Unavailable`.

Category names appear on the contribution chart's horizontal axis. Read the report for the full text and exact values. Map point names and the legend identify the plotted populations. In the preview a unit on either axis has the same physical length. The native charts are editable. At creation the add-in measures and fits the inner plotting rectangle when the host permits custom plot-area sizing. The host can constrain this sizing. Check both axis scales in that case, and after resizing or changing labels or the legend in Excel. The Office map uses separate linked X and Y ranges and uses point-label formulas when supported. Changing a linked coordinate moves that point. Restore any edited helper before comparing with the fit. Rerun after changing source counts.

The Office map preview positions labels with leaders where there is room. At high density or in a small view, the preview can display fewer captions and still includes all eligible points. Long captions in Office chart helper cells can be shortened with an ellipsis and a source key where available. Use the row and column coordinate tables to read complete identities. Two points can share a coordinate and have separate rows in the report. In the editable chart, Excel handles the label positions and can place them differently from the preview.
