# Multiple Correspondence Analysis

Use categorical columns in Excel for Windows or the Office development pane. Choose the first-row option according to the selected range. The report includes the design data, results, correspondence map and contributions for the eligible category axes.

**Includes:** Multiple correspondence analysis (MCA) via indicator/Burt matrix, Contribution plots, Biplot.  
**Purpose:** Extend correspondence analysis to **multiple categorical variables** (survey-style data) by mapping category levels into a low-dimensional space using the **chi-square** metric.

---

## Overview

Multiple Correspondence Analysis (MCA) generalizes **Correspondence Analysis (CA)** from a single `R x C` contingency table to a dataset with **several categorical variables** measured on the same individuals.

BESHStatNG implements MCA by:

1. Building an **indicator (design) matrix** `Z` (one-hot encoding of all category levels),
2. Building the **Burt table** `B = Z' Z` for reporting, and
3. Running **standard CA** on `Z` (chi-square metric + SVD) to obtain factor coordinates and diagnostics for the **category levels**.

The main outputs are:

- The **Burt table** (all pairwise cross-tabulations in one matrix),
- Eigenvalues (inertia) and percent explained,
- **Principal coordinates** (factor scores) and diagnostics for each category level,
- Axis-by-axis tables for all available axes (cos², contribution, angle, axis inertia contribution, etc.),
- Contribution plots for the leading axes (typically Axis 1 and Axis 2),
- A 2D correspondence plot of category levels (typically Factor 1 vs Factor 2).

!!! note "Relation to simple correspondence analysis"
    MCA reuses the same core CA mathematics (standardized residual matrix, SVD, principal coordinates, contributions, cos2, etc.).  
    For CA definitions and formulas, see **[Correspondence Analysis](correspondence-analysis.md)**, especially:

    - **[Mathematical details](correspondence-analysis.md#mathematical-details)**
    - **[Principal coordinates and diagnostics](correspondence-analysis.md#principal-coordinates)**

---

## Example dataset

This page uses the dataset shown in the screenshots:

- [044multipleca.csv](../assets/data/044multipleca/044multipleca.csv) (raw categorical data; first row contains variable names)
- [044multipleca_designmatrix.csv](../assets/data/044multipleca/044multipleca_designmatrix.csv) (design matrix output produced by the add-in)

In the example:

- **Smoking**: Heavy / Light / Medium / None  
- **Employee**: Junior Employees / Junior Managers / Secretaries / Senior Employees / Senior Managers  
- **Gender**: Female / Male

### Worked examples

Paste this two-variable example into a blank sheet with the headings at **A1**. In Office select **A1:B7** and **Required** headings. On Windows select both variables with **1st Row Contains Variable Names** checked. With headers omitted, select **A2:B7** and turn headings off. Both selections fit the same six observations. [Download the shared-level example](../assets/data/multivariate-controls/mca-shared-levels.csv)

```csv
A,B
No,No
No,No
No,Yes
Yes,No
Yes,Yes
Yes,Yes
```

The design has six rows and four category columns. Each row has two ones. In the order A:No, A:Yes, B:No, B:Yes, the Burt table is:

| | A:No | A:Yes | B:No | B:Yes |
|---|---:|---:|---:|---:|
| A:No | 3 | 0 | 2 | 1 |
| A:Yes | 0 | 3 | 1 | 2 |
| B:No | 2 | 1 | 3 | 0 |
| B:Yes | 1 | 2 | 0 | 3 |

The two positive indicator inertias are 2/3 and 1/3, and the total is 1. The map shows four category points. The captions are approximately 66.67% and 33.33%. Expect both category contribution charts and the map. The six indicator rows and four category identities are distinct parts of the result.

Choose signs so that **A:No** lies in the positive quadrant. Its coordinates are `(√(2/3), √(1/3))`. **A:Yes** is opposite it. **B:No** has the same first coordinate and the opposite second coordinate, and **B:Yes** is opposite **B:No**. Each category contributes 25% to each axis. A fit may reverse all signs on an axis together. Compare points with the category coordinates and contributions in the report using the variable name as well as the level.

The three-variable example has nine observations, three levels per variable, and total indicator inertia 2. To retain the distinct levels **001** and **01**, set the **Code** column to Text during import. The other columns include accented city names and a singleton outcome. [Download the asymmetric example](../assets/data/multivariate-controls/mca-asymmetric.csv)

---

## Screenshots

### Input

![Multiple Correspondence Analysis - Input](../assets/images/044multipleca/044multipleca_input.png)

### Output (Burt table and eigenvalues)

![Multiple Correspondence Analysis - Results 1](../assets/images/044multipleca/044multipleca_results1.png)

### Output (principal coordinates + axis tables)

![Multiple Correspondence Analysis - Results 2](../assets/images/044multipleca/044multipleca_results2.png)

### Output (contribution plots)

![Multiple Correspondence Analysis - Results 3](../assets/images/044multipleca/044multipleca_results3.png)

![Multiple Correspondence Analysis - Results 4](../assets/images/044multipleca/044multipleca_results4.png)

### Output (correspondence plot)

![Multiple Correspondence Analysis - Results 5](../assets/images/044multipleca/044multipleca_results5.png)

---

## Inputs in Excel

### Data range

Select **categorical** columns containing the variables to include in the MCA. Each column represents one variable and each data row one observation.

- If **1st Row Contains Variable Names** is checked, the first row of the selected range is used as variable names and excluded from the analysis.
- Otherwise, generic names are used.

!!! note "Category ordering"
    Core trims values, groups by exact category text and orders the levels within each variable using the current culture. Case and accented text can distinguish levels. The original variable order determines the outer block order. The same text in two variables defines two separate levels, even if those variables have duplicate headings.

### Missing values

Office removes observations with a missing, whitespace-only or error cell after handling the selected heading row. Windows skips the selected heading row before applying its native complete-case read. Check the original rows in the result, particularly with whitespace-only text or errors. Core on its own trims strings and accepts empty strings as category levels. To analyze missingness as a level through the worksheet, enter a nonempty label such as `(Missing)` before the run.

Office accepts text and numeric category values. Keep labels such as **001** in text cells to preserve their leading zeros. Numeric **1** and text **1** can share the level `1`. A level can occur once and keep its place in the design. A variable with a single level contributes a constant indicator column. At least one nonconstant category design is needed for a resolved direction in the map.

---

## Steps in the add-in

1. In the Excel ribbon: **BESH Stat NG → Analyse → Multivariate Analysis → Multiple Correspondence Analysis**
2. Select the categorical columns to analyze.
3. (Optional) Check **1st Row Contains Variable Names**.
4. Click **Calculate**.

### Office development task pane

Open **Multiple Correspondence Analysis** under **Multivariate Analysis**. Select **Categorical observations** or enter a worksheet-qualified A1 range. **Header mode** defaults to **Required**. Choose **None** to include the first selected observation in the fit. Run the analysis and check the source rows, levels and exclusions.

The report shows the captured **Source workbook** name or **Unavailable**, alongside the worksheet and range. A retained report keeps the captured source details when republished. For new source data, run again.

When an indicator fit has repeated axes with equal inertia, individual coordinates depend on the orthogonal basis. Compare the subspace and reconstructed relationships across implementations. Large indicator reports can be inspected by section, row and column. The indicator and Burt information remain in the report. An independently fitted Burt report still uses the ordinary 524,288-cell prepared-report limit. If preparation fails, reduce observations or levels and run again.

The Office Input and Output defaults are 100,000 positions each. Review any eligible prefix before running. Only a complete observation across all selected variables can contribute. Office accepts up to 500,000 source positions, 256 fitted category columns, 500,000 indicator positions and 65,536 Burt positions. If computation or report transfer makes no measurable progress for 30 seconds, retry when other calculations finish or select a smaller input. If the pane reports an incomplete or invalid transfer, use the technical code in the message to identify the failed stage.

**Write results** checks the source and destination and asks for confirmation. A short Output allowance gives the first omitted table position. After writing, keep the same destination and start cell and use **Prepare the next part of this fitted report** to continue. Each write has its own worksheet staging limit. To write an editable chart, select it under **Content for this new worksheet**. Its complete linked helper ranges count toward Output. If chart preparation fails, check the stated reason. The fitted report remains available for table output. Excel-DNA retains unlimited Input and Output by default. [Cell limits](../global-settings.md#cell-limits)

**Slovensky.** Pri osiach s rovnakou inerciou závisia súradnice od voľby ortogonálnej bázy. Porovnávajte celý podpriestor alebo rekonštruované vzťahy. Veľkú indikátorovú správu prezerajte po častiach, riadkoch a stĺpcoch. Samostatný výpočet Burtovou metódou má limit prípravy správy 524 288 buniek. Ak príprava zlyhá, vyberte menej pozorovaní alebo úrovní kategórií.

Vstupné obmedzenia a limit výstupu sú samostatné. Ak výpočet alebo prenos správy nevykazuje merateľný pokrok 30 sekúnd, počkajte na dokončenie ostatných výpočtov alebo vyberte menší vstup. Ak je prenos neúplný alebo neplatný, technický kód v hlásení pomôže určiť, v ktorej fáze nastal problém.

Príkaz **Zapísať výsledky** overí zdroj aj cieľ a vyžiada potvrdenie. Pri nízkom limite výstupu tabla označí prvú vynechanú pozíciu. Po zápise pokračujte ďalšou časťou z rovnakého výpočtu pri pôvodnej začiatočnej bunke. Každý zápis má vlastnú kapacitu. Pri zápise upraviteľného grafu na nový hárok sa úplné prepojené pomocné oblasti započítajú do limitu výstupu. Ak príprava grafu zlyhá, skontrolujte uvedený dôvod. Tabuľky z vypočítanej správy môžete naďalej zapísať.

The map uses equal physical lengths for equal changes on its two axes in the Office preview. Labels are placed where they fit, using leaders to identify their points. Office chart helper captions can be shortened with an ellipsis and a source key where available. Read full variable and level names in the coordinates and category contribution tables. Repeated level names belong to separate variables even when their points coincide. Excel can lay out an editable chart differently after resizing.

V slovenskom paneli otvorte **Viacnásobná korešpondenčná analýza**. V prvom príklade vyberte **A1:B7** s hlavičkami. Výsledok má šesť pozorovaní a štyri kategórie. Vlastné hodnoty prvých dvoch osí sú 2/3 a 1/3. Pri zhustení popisov nájdete úplné názvy premenných a kategórií v tabuľkách súradníc a príspevkov.

---

## Output and interpretation

BESHStatNG writes results to a **new workbook** in Windows. The Office pane previews and can publish the report to an existing or new worksheet.

### 1) Data sheet

The original observation matrix is N by Q, its indicator/design matrix is N by K and the Burt matrix is K by K. Observation RowIds are not category labels. The Data sheet preserves two header rows: source variable names above the raw observations, variable block names above design-category labels, and observation/indicator values starting on row 3. The second header row beside the raw observations is blank.

Core trims categorical values and orders levels within each variable using the current culture's string ordering. Repeated category text in different variables remains in distinct category blocks. Use source column and category identity to distinguish points when variable names repeat. The MCA correspondence map displays category coordinates. Observation rows of the design retain their own source identities.

- The original categorical data (with Row ID).
- The **Design Matrix** `Z` (indicator matrix), shown with:
  - a header row of variable names (repeated across that variable’s category columns),
  - a second header row of category level names,
  - 0/1 indicator values.

This design matrix is also what is exported in `044multipleca_designmatrix.csv`.

### 2) MCA results sheet

#### Burt table

The **Burt table** `B = Z' Z` is a `K x K` block matrix (`K` = total number of category levels).

- Diagonal blocks: category frequencies for each variable,
- Off-diagonal blocks: cross-tabulations between pairs of variables.

Use the Burt table to see which category pairs co-occur often. For every retained observation, its indicator row contributes one active entry to each variable block. Cross-products of those indicator columns give the aligned Burt table. The fit decomposes the indicator matrix. The reported inertias use that fit's proportions and masses.

#### Eigenvalues (inertia)

The eigenvalues summarize how much association is captured by each axis.

- **Eigenvalue**: inertia of the axis
- **Percent**: eigenvalue divided by total inertia
- **Percent Cumulative**: cumulative percent across axes

Interpret the first few axes if they explain most of the inertia; in practice the first 1–2 axes are usually the most useful for plotting.

#### Principal coordinates for Columns/Rows (categories)

For each **category level**, BESHStatNG reports:

- **Mass**: marginal proportion (weight) of that category column
- **Distance**: squared distance from the origin in factor space
- **Inertia**: share of total inertia attributable to that category
- **Quality**: sum of cos² on the first two axes when present, for categories with defined distance

Interpretation tips:

- Categories with **high Quality** are well represented on the 2D map.
- Categories with **high Inertia** are more influential in the overall association.

#### Axis tables (Axis 1, Axis 2, ...)

For each axis and each category, BESHStatNG reports:

- **Factor**: principal coordinate on that axis
- **Cos²**: squared cosine, proportion of the category’s distance explained by that axis
- **Contribution**: contribution of the category to that axis inertia
- **Angle**: angle (degrees) derived from cos²
- **Axis Inertia Contribution**: per-category share `mass × factor²`

Categories with large absolute **Factor** values are far from the origin on that axis; categories with large **Contribution** values define the axis; categories with high **Cos²** are well represented by that axis.

!!! note "Available axes"
    The full MCA solution can contain more than two axes.  
    BESHStatNG stores diagnostics by available axis, while the charts mainly emphasize the leading low-dimensional view (usually Axis 1 and Axis 2).

#### Charts

- **Contribution plots**: contributions by category for the leading plotted axes, usually Axis 1 and Axis 2.
- **Correspondence plot**: category points on Factor 1 vs Factor 2.

!!! note "Why only categories are plotted"
    In MCA, individual points (rows of `Z`) can be numerous and are often omitted to keep the plot readable.  
    BESHStatNG’s MCA plot displays the **category levels**; labels are shown as `Variable:Category`.

Distances within the category map approximate chi-square distances between the category columns' profiles across the retained observations. Distances within a map of observation scores would describe the observation profiles. Distances between an observation score and a category coordinate do not have that interpretation. The amount of distance captured depends on the selected dimensions. Inspect cos² and contributions before interpreting separations.

---

## Mathematical details specific to MCA

Let there be `N` individuals and `Q` categorical variables. Variable `q` has `K_q` category levels, and the total number of category levels is:

`K = sum_{q=1..Q} K_q`.

### Indicator (design) matrix

The indicator matrix `Z` is `N x K`, where `z_ik = 1` if individual `i` is in category `k`, otherwise `0`.

Each row has exactly `Q` ones (one active level per variable) when there are no missing values.

### Burt table

The Burt table is:

`B = Z' Z`,

a `K x K` matrix. Blocks of `B` correspond to all pairwise contingency tables among variables; diagonal blocks contain the category frequencies.

### CA step (reused mathematics)

BESHStatNG then applies **standard correspondence analysis** to `Z` using the same CA definitions as in:

- **[Correspondence Analysis → Mathematical details](correspondence-analysis.md#mathematical-details)**

Distances, principal coordinates, contributions, cos² and quality are computed with the same formulas as CA, applied to the contingency table `Z`.

---

## R code (reference)

The MCA solution can be reproduced in R using common packages such as `ca` or `FactoMineR`.  
Axis signs may differ (mirrored plots) because the solution is invariant to multiplying an axis by `-1`.

### Build the same design matrix and Burt table

```r
dat <- read.csv("044multipleca.csv", stringsAsFactors = TRUE)

# Match BESHStatNG's alphabetical level ordering
# (BESHStatNG sorts levels within each variable)
dat[] <- lapply(dat, function(x) factor(x, levels = sort(unique(x))))

# Indicator (design) matrix: one-hot, no intercept
Z <- model.matrix(~ 0 + ., data = dat)

# Burt table
B <- t(Z) %*% Z
```

### Using ca::mjca (closest to the add-in’s indicator-matrix MCA)

```r
library(ca)

dat <- read.csv("044multipleca.csv", stringsAsFactors = TRUE)
dat[] <- lapply(dat, function(x) factor(x, levels = sort(unique(x))))

res <- mjca(dat, lambda = "indicator")

# Eigenvalues (inertia) = sv^2
res$sv^2

# Category principal coordinates
res$colcoord

# Masses and distances (names may vary by package version)
res$colmass
res$coldist
```

### Using FactoMineR::MCA (widely used; may apply additional conventions)

```r
library(FactoMineR)
library(factoextra)

dat <- read.csv("044multipleca.csv", stringsAsFactors = TRUE)
dat[] <- lapply(dat, function(x) factor(x, levels = sort(unique(x))))

res <- MCA(dat, graph = FALSE)

# Eigenvalues table
res$eig

# Category coordinates, cos2 and contributions
res$var$coord
res$var$cos2
res$var$contrib / 100  # FactoMineR returns percent contributions

# Plot similar to the correspondence plot
fviz_mca_biplot(res, repel = TRUE)

# Contribution plots similar to BESHStatNG
fviz_contrib(res, choice = "var", axes = 1)
fviz_contrib(res, choice = "var", axes = 2)
```

### Expected differences vs BESHStatNG

- **Axis sign / mirroring:** coordinates can be multiplied by `-1` without changing the solution (plots may be mirrored).
- **Eigenvalue conventions:** some MCA implementations report alternative inertias (e.g., Burt vs indicator, Benzécri/Greenacre adjustments). BESHStatNG reports the **standard CA eigenvalues** from the centered residual matrix applied to `Z` (indicator-matrix route).
- **Contribution scale:** some R outputs report contributions in **percent**; BESHStatNG reports proportions (0–1).
- **Category ordering:** ensure factor level ordering matches (BESHStatNG uses alphabetical order).
- **Rounding/formatting:** small differences may occur due to rounding and display formatting.

---

## References

- Greenacre, M. (1984). *Theory and Applications of Correspondence Analysis*. Academic Press.  
- Greenacre, M. (2017). *Correspondence Analysis in Practice* (3rd ed.). CRC Press.  
- Benzécri, J.-P. (1973). *L'Analyse des Données, Vol. 2: L'Analyse des Correspondances*. Dunod.  
- Lebart, L., Morineau, A., & Piron, M. (1995). *Statistique Exploratoire Multidimensionnelle*. Dunod.

---

## See also

- [Correspondence Analysis](correspondence-analysis.md) (simple CA on one contingency table)  
- [Principal Component Analysis](principal-component-analysis.md)  
- [Home](../index.md)

## Chart meaning and access

Read the axis labels for the displayed dimensions. Use the contribution and coordinate tables in **MCA results** for the exact percentages and positions. The chart legend distinguishes row and column points where both are plotted. If a chart is missing or labels overlap, use the tables in the new report workbook. The coordinates and contribution percentages describe the data. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).

Axis captions show the **individual percent inertia** of each plotted axis. Both hosts use numerical rank to decide which directions can be interpreted. The following charts are eligible when their data and destination are available.

| Resolved directions | Eligible MCA charts |
|---:|---|
| 0 | Design, Burt and result tables with an availability warning |
| 1 | One category contribution chart for Axis 1 |
| 2 or more | Two category contribution charts for axes 1 and 2, plus the map |

For example, select one categorical column with the same nonempty value in each of six observations. Its indicator column consists of ones and the single Burt entry is 6. Total inertia is exactly zero and no direction is resolved. Axis percentages and normalized inertia shares are undefined at total inertia zero. A centered category has undefined quality, cos² and angle. Its contribution to a resolved axis is a defined numeric zero. A contribution to an unresolved direction is undefined. Windows writes undefined fields as literal `N/A` and Office displays `Unavailable`.

Category names appear on the contribution chart's horizontal axis. The correspondence map keeps the variable-qualified marker names. The preview uses the same physical length for one unit on either axis. When creating the editable chart, the add-in measures and fits the inner plotting rectangle when the host permits custom plot-area sizing. The host can constrain this sizing. Check both scales in that case, and after resizing or editing the chart layout. Keep the linked X/Y and contribution ranges with the Excel charts when moving or removing them. Change the observations and rerun to update the fit.
