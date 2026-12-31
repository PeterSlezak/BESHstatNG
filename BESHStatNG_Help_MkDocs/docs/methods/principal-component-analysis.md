# Principal Component Analysis

In Excel for Windows, select row labels and grouping separately from the numeric PCA variables. Blank observation labels use the worksheet row number and blank group labels display `(missing)`. Duplicate labels retain separate points. Enter distinct identifiers as the intended worksheet types. Numeric 1 and text `1` can display the same caption and still belong to separate groups. Available charts depend on how many components you retain. A cumulative variance target is entered as a percentage.

**Includes:** PCA on a correlation or covariance matrix; component extraction by eigenvalue, fixed number of components, or variance threshold; scores, loadings, standardized data and reduced dataset; optional observation labels and grouping for score plots/biplots; scree, score/loading, biplot, and 3D plots.  
**Purpose:** Reduce the dimensionality of multivariate numeric data and visualize the dominant patterns among variables and observations.

## Office development task pane

Open **Principal Component Analysis** under **Multivariate Analysis**. Select a worksheet rectangle or enter a worksheet-qualified A1 range. Put observations in rows and variables in columns. Choose whether the first row contains headings. Use nonblank text headings with that option. Duplicate captions stay attached to their own source columns.

Optional observation label and group columns are numbered from 1 within the selected rectangle. Enter 0 when a role is unused. The variable list accepts comma-separated column numbers in the desired analysis order. Leave it empty to use every column except the optional label and group columns. Blank labels use the source row to identify the point. Blank groups appear as **Ungrouped**. Distinct typed group values can share a display caption.

The default fits the correlation matrix and retains eigenvalues at least 1, with a minimum of one component. For the fixed rule, enter a whole count from 1 to 100. The report shows the requested count and the count available after applying the variable limit. The cumulative variance rule accepts percentages from 1 through 99 and uses the first cumulative percentage that reaches the target at full precision. Change the matrix or extraction rule before running. Choose different horizontal and vertical components afterward to update the XY charts from the retained fit.

**Validate input**, then **Run analysis**. The report lists omitted rows and the effective observation count. Blanks, worksheet errors and nonnumeric cells in a measurement column omit that entire observation. Enter numbers as numeric cells. An invalid optional label or group leaves an otherwise complete observation in the fit. Review any input truncation before running and raise the input allowance if additional rows are needed.

The worksheet report includes the analyzed matrix, centering and scales, the complete component spectrum and eigenvector basis, selected eigenvector coefficients and variable–component correlations, and the score table. The scores are the reduced data. To obtain reconstructed values, project the scores back through the component directions and restore the centering and scaling. Covariance PCA uses centered input units, and correlation PCA uses standardized units. A variable–component correlation describes how the variable varies with the score and is reported separately from the corresponding eigenvector coefficient.

**Source workbook** shows the name captured for the analysis or **Unavailable** when the host cannot supply the name. The worksheet and range still describe the source. Republishing the retained result keeps those captured details. Run the analysis again to capture a new source.

The score and loading charts use separate XY markers, and the scree chart shows explained variance by component. Identify observations by their source rows and variables by their source columns in the result and linked chart data. Editing chart helper coordinates changes the chart display. Run the analysis again after changing the source measurements to update the statistical fit. The worksheet publication options control the destination and whether a static image can be used if the editable chart route is unavailable.

The Office score and loading previews can place labels beside points with a leader. When space is tight, fewer captions can fit. Use the score and loading tables for complete names, including duplicate captions, and enlarge the view to see more of the chart. Long text in worksheet chart helpers can be abbreviated with an ellipsis and a source key where available.

Under **Variable view**, select the loading plot or a 2D biplot with scaling `c = 0`, `0.5` or `1`. The biplot uses the selected fitted components. Each score is divided by `(√eigenvalue × √observations)^(1 − c)` on its axis. Multiply the corresponding loading coefficient by that same factor to get the vector endpoint. Switching the view keeps the fitted tables and uses the loading chart's place in the output. Both selected components must be numerically resolved.

In an editable Office worksheet biplot, each loading ray uses a pair of rows in the chart's helper range. The first is the origin. Edit the X and Y cells on the second row to move that variable's endpoint. The matching tip marker reads those cells through worksheet formulas. Restore the original values to restore the ray and marker. The helper's variable column identifies each tip, including when endpoints overlap. The fitted loading table continues to report the analysis values.

The score, loading and biplot previews use the same physical length per unit on both axes. If the automatic scale leaves one dimension too narrow in a score plot, the layout can extend that dimension's displayed range and choose wider tick intervals. The score coordinates, fit and explicit bounds stay as calculated or specified. Permitted static output uses the preview layout. Editable Excel charts request equal scaling within the inner plot area, and Excel manages the final layout. Check the scale after resizing. If the preview cannot display the axes legibly, use the result tables for the complete coordinates.

The Office Input and Output allowances each start at 100,000 positions. Review the acquired rows before fitting. The Output allowance covers the report tables and the complete backing ranges for the charts. If a chart is omitted for lack of Output, increase Output and republish the retained fit. Change Input and acquire again when you need more observations. Windows defaults to unlimited Input and Output. [Cell limits](../global-settings.md#cell-limits)

!!! note "Slovensky · biplot"
    V poli **Zobrazenie premenných** vyberte graf záťaží alebo biplot s mierkou `c = 0`, `0,5` či `1`. Biplot používa dva vybrané komponenty a pôvodné riadky. Zmena mierky znovu nespúšťa výpočet. Po zmene veľkosti grafu overte rovnakú fyzickú mierku na oboch osiach.

    V upraviteľnom biplote Office má každá záťaž dva pomocné riadky. Prvý určuje začiatok v bode (0, 0). Zmenou X a Y v druhom riadku posuniete koniec úsečky aj jeho značku. Značka číta tieto bunky cez vzorce. Obnovením pôvodných súradníc obnovíte obidve zobrazenia. Názov premennej nájdete v pomocnom stĺpci pre značky.

### Worked PCA example

Open the example in a worksheet with the first header at `A1`. Select `A1:B6` with headings, leave label and group unset, and choose **Correlation matrix** and **Fixed component count** of 2. [Download the worked multivariate example](../assets/data/multivariate-controls/multivariate-controls.csv)

The five observations have means 5 and 10. The correlation is 0.8, the eigenvalues are 1.8 and 0.2, and the scree chart shows 90% and 10%. The second worksheet variable has the opposite PC2 coefficient from the first. With the direction of PC1 proportional to `(1, 1)` and PC2 proportional to `(1, −1)`, divide each score in the table by \(\sqrt{5}\).

| Worksheet row | PC1 numerator | PC2 numerator |
| ---: | ---: | ---: |
| 2 | −3 | −1 |
| 3 | −3 | 1 |
| 4 | 0 | 0 |
| 5 | 3 | −1 |
| 6 | 3 | 1 |

The loading directions in this orientation are `(1, 1)` and `(1, −1)` divided by \(\sqrt{2}\). The variable–component correlations by variable are `(3, 1)` and `(3, −1)` divided by \(\sqrt{10}\). An alternative sign changes all coefficients, scores and plotted coordinates for that component together. The genuine zero score stays visible at the origin. A cumulative variance target of 90 retains one component for this example. Choose a target slightly above 90 or fixed count 2 to display both XY plots. With covariance instead, the sample covariance matrix has diagonal entries 10 and 2.5 with off-diagonal entries 4. Its eigenvalues are \((25\pm\sqrt{481})/4\).

To check a chart, compare the worksheet row 4 score and the row 6 score with the corresponding X and Y coordinates. Choose PC2 horizontally and PC1 vertically. The two values exchange axes and the observation keeps its row identity. The scree remains in PC1, PC2 order.

### Worked covariance example with unequal score ranges

[Download the axis and grouping example](../assets/data/multivariate-controls/pca-axis-and-groups.csv). Place the headers at `A1`, select X and Y as the only PCA variables, and retain two components of the **Covariance matrix**. Start without a grouping variable. In the Office pane select `A1:E5` with headings, set the variable list to `1,2` and leave the two optional roles unset.

The means are both zero. The covariance matrix has diagonal entries \(40000/3\) and \(4/3\), with zero covariance between the variables. PC1 and PC2 scores equal X and Y up to separate component signs. The score spans are 200 and 2. Compare the preview axes and ticks, then exchange the axes in the Office pane. The short data span moves to the horizontal axis, and its displayed range can widen to leave room for ticks. The score table and the four observation identities remain the same.

Repeat with `Group` and `Record` as the optional group and label variables. In the Office pane set the group position to 3 and the label position to 4. Series `A` contains worksheet rows 2 and 4, and series `a` contains rows 3 and 5. Selecting `AlternateGroup` instead gives `b`, `A`, `a` in that order, with rows 2 and 5 in `b`. The two `dup` labels identify separate observations. Keep the two measurement columns selected so the grouping comparison uses the same fit.

Select the Office biplot at `c = 1` with PC2 on X and PC1 on Y. Publish the editable chart. In the first loading ray's second helper row, record X and Y. Add 0.125 to X, then subtract 0.25 from Y. The tip should follow each change. Restore both values and compare the ray and tip with their original coordinates.

In Excel-DNA, add column Z as a third measurement and retain three covariance components for the 3D score plot. Use the original measurements first. The centered columns are mutually orthogonal and the descending score spans are 200, 20 and 2, corresponding to X, Z and Y up to independent signs. The 3D axes display labeled intervals even though the three score spans have different magnitudes. Each observation appears once with its original caption and group. Compare with a copy in which X is divided by 50, Y is multiplied by 1.2 and Z by 0.06. The smaller spans follow X, Y and Z in that order and equal 4, 2.4 and 1.2.

Change the retained biplot size before inspecting the destination. Excel keeps the score and loading series linked to the reviewed ranges. The pane adjusts the inner plot area for equal physical axis units where Excel permits. Check the scale again after manual resizing. Downloads come from the retained plot. See [Export Chart](../export-chart.md#office-development-pane).

### If a result or chart is unavailable

In the Office pane, inspect the worksheet output to check which PCA plots are editable and which will be omitted. Expand the editable biplot in **Worksheet plot review** to see the source worksheet, the helper block and the X and Y cells for each score, ray and tip series. Its tip markers stay linked to the ray endpoints in that block. Keep those cells with the chart. If the helper cells are unavailable, choose a clear output location. If there are too few output cells for the complete biplot backing, the review identifies the limit and retains the available tables. Increase the output allowance and inspect again using the same fit.

Correlation PCA requires variation in every included variable. Covariance PCA in both the Windows add-in and the Office pane retains constant columns when total variance is positive. Variable–component correlations are unavailable for a constant variable or a direction with zero score variance. Two complete observations and at least one numeric variable are required. The Office pane supports up to 256 variables. It keeps the numerical report and the scree plot when only one component is retained or the selected axes include a numerically unresolved component. The complete score plot can include up to 5,000 points and 24 groups. Chart eligibility also depends on the selected output allowance and the host’s available chart features.

The Windows dialog below provides separate column selectors, eigen-solver controls, standardized observations, 3D views and biplots. The Office task pane provides basic XY and scree plots with source identities in the report and chart data.

### Worked covariance example with a constant variable

[Download the covariance PCA example](../assets/data/multivariate-controls/covariance-pca-constant.csv). Place the headers at `A1`, select `A1:C6` with headings, leave label and group unset, and choose **Covariance** with a fixed count of 3.

The means are 5, 10 and 4. The sample covariance rows are `(10, 4, 0)`, `(4, 2.5, 0)` and `(0, 0, 0)`. The eigenvalues are approximately 11.732928, 0.767072 and 0, explaining 93.8634%, 6.1366% and 0%. The rank is 2. Retaining three components includes the zero score column for PC3. Fixed count 2 retains the same first two scores and loadings. Eigenvalue cutoff 1 and variance target 90% each retain one component.

Windows retains the original values and writes the literal text `N/A` in the constant variable’s standardized cells. The genuine zero z-scores for X and Y in worksheet row 4 remain numeric. The full scree and two-dimensional views are available with fixed count 3. PC3 is unresolved, so Windows omits the 3D views. Its constant-variable loading is at the origin on PC1 and PC2.

### Slovenské názvy v paneli Office

Otvorte **Analýza hlavných komponentov**. V príklade vyberte `A1:B6` s hlavičkami, **Korelačnú maticu** a **Pevný počet komponentov** 2. Sutinový graf má hodnoty 90 % a 10 %. Skóre z riadka 4 je v počiatku. Po zmene vstupných údajov spustite výpočet znova.

V [príklade s rozdielnymi rozsahmi osí a skupinami](../assets/data/multivariate-controls/pca-axis-and-groups.csv) použite X a Y, **Kovariančnú maticu** a dva komponenty. Prvá os má rozsah skóre 200 a druhá 2. Jeden dátový dielik má na oboch osiach rovnakú fyzickú dĺžku. Ak je v grafe skóre málo miesta na značky, automatická os môže dostať širší zobrazovaný rozsah a väčší krok stupnice. Tabuľka skóre, vypočítané súradnice a výslovne zadané hranice sa zachovajú. V paneli Office vymeňte osi a porovnajte súradnice. Po zmene veľkosti upraviteľného grafu skontrolujte vnútornú plochu, pretože konečné rozloženie určuje Excel.

Vyberte `Group` ako skupinu a `Record` ako označenie pozorovania. Veľkosť písmen má vplyv na členstvo v skupine. `A` obsahuje riadky 2 a 4, `a` riadky 3 a 5. Pri `AlternateGroup` je poradie skupín `b`, `A`, `a`, pričom `b` obsahuje riadky 2 a 5. Každé ponechané pozorovanie patrí práve do jednej série aj pri rovnakých popisoch. Číslo 1 a text `1` môžu mať rovnaký popis a patriť do rôznych skupín. Skupiny slúžia na zobrazenie. Výpočet PCA používa rovnaké číselné údaje.

V Excel-DNA pridajte medzi merania Z a zvoľte tri kovariančné komponenty. Pri pôvodných údajoch majú osi 3D grafu rozsahy skóre 200, 20 a 2. Zodpovedajú X, Z a Y pri prípadnej zmene znamienka celého komponentu. Skontrolujte hodnoty stupnice na všetkých osiach a jedno zobrazenie každého pozorovania v jeho skupine. Na porovnanie vytvorte kópiu, v ktorej X vydelíte číslom 50, Y vynásobíte číslom 1,2 a Z číslom 0,06. Menšie rozsahy v poradí X, Y a Z sú 4, 2,4 a 1,2.

---

## Overview

Principal Component Analysis (PCA) transforms a set of correlated numeric variables into a new set of mutually orthogonal variables called **principal components**:

- **PC1** explains the largest possible share of the total variance,
- **PC2** explains the largest remaining share, subject to being orthogonal to PC1,
- subsequent components continue in the same way.

In BESHStatNG, PCA can be performed on either:

- the **correlation matrix** (variables are standardized first; usually preferred when variables have different scales), or
- the **covariance matrix** (variables are centered but retain their original scales).

BESHStatNG writes:

- a **Data** sheet containing observation identifiers, optional group identifiers, the analyzed data, standardized data, and component scores,
- a **PCA results** sheet containing the analyzed matrix, eigenvectors, eigenvalues, explained variance, and selected component loadings,
- multiple **chart sheets** including a scree plot, 2D and 3D score plots, loading plots, and three biplots.

The PCA dialog also supports two optional observation-level variables:

- **Optional Row Label Variable** — replaces numeric worksheet row IDs with meaningful record labels on score plots and biplots, for example country, subject, sample, or specimen names.
- **Grouping Variable** — assigns observations to groups and displays those groups with different marker colors/shapes on score plots and biplots.

These two variables are **display metadata only**. They are not included in the PCA calculation and therefore do not change eigenvalues, loadings, scores, or the number of extracted components.

---

## Example dataset (used also in Scatter Plot Matrix)

Download the dataset:

- [012scatterplotmatrix.csv](../assets/data/012scatterplotmatrix/012scatterplotmatrix.csv)

The example dataset contains nine numeric variables:

- Expect
- Entertain
- Comm
- Expert
- Motivate
- Caring
- Charisma
- Passion
- Friendly

You can select all nine variables, as in the current PCA input screenshot, or use a smaller subset for a more compact example.

---

## Screenshots (BESHStatNG)

### Select Variables tab

![PCA – Select Variables](../assets/images/042pca/042pca_input.png)

The **Grouping Variable** and **Optional Row Label Variable** selectors appear on this tab. Both default to `(none)` and are optional.

### Options tab

![PCA – Options](../assets/images/042pca/042pca_options.png)

### PCA results sheet (matrix, eigenvectors, eigenvalues, % variance)

![PCA – Results sheet](../assets/images/042pca/042pca_results1.png)

### Selected Component Loadings table

![PCA – Selected component loadings](../assets/images/042pca/042pca_results2.png)

### Scree plot

![PCA – Scree plot](../assets/images/042pca/042pca_results_screeplot.png)

### Biplot (symmetric scaling)

![PCA – Biplot (symmetric)](../assets/images/042pca/042pca_results_biplot.png)

### 3D plot (loadings or scores depending on output)

![PCA – 3D plot](../assets/images/042pca/042pca_results_3Dloadingsplot.png)

---

## When to use PCA

Use PCA when you want to:

- reduce the dimensionality of a dataset before regression, clustering, or visualization,
- summarize several correlated variables using a smaller number of components,
- investigate multicollinearity or dominant multivariate structure,
- visualize observations in 2D or 3D component space,
- investigate which original variables drive the main directions of variation.

### Data requirements

- PCA analysis variables must be **numeric**.
- Each row represents one observation and each selected column represents one variable.
- You should have enough observations to estimate the correlation or covariance structure sensibly.
- Correlation PCA rejects constant variables. In covariance PCA, keep constant variables if they are useful to the report. At least one included variable must vary among the complete observations.

The optional **Row Label** and **Grouping** variables may contain text or numeric identifiers because they are not part of the numerical PCA matrix.

---

## Inputs in Excel

### Selecting analysis variables

The PCA dialog uses the multivariate variable-selection interface:

- **Worksheet Columns** lists available numeric analysis columns.
- Move the variables to analyze into **Selected Variable(s)** using `>>`.
- Use `<<` to remove selected variables.
- Use **Active Worksheet** and **Reload Sheet Data** after switching worksheets or changing the source data.

> **Tip:** Put variable names in row 1. BESHStatNG uses the worksheet headers as variable names.

### Optional Row Label Variable

Use **Optional Row Label Variable** when each observation has a meaningful identifier such as:

- country,
- patient or subject ID,
- sample name,
- treatment unit,
- site name.

The selected column:

- may contain text or numeric values,
- is **not** included in the PCA calculation,
- is written to the Data sheet as **Record ID**,
- is used instead of the worksheet row number to label observations on the 2D score plot, 3D score plot, and biplots.

If an individual row-label cell is blank, BESHStatNG falls back to that observation's worksheet **Row ID**.

If no row-label variable is selected, the original worksheet row IDs continue to be used exactly as in earlier BESHStatNG versions.

### Grouping Variable

Use **Grouping Variable** to distinguish predefined sets of observations visually, for example:

- treatment arms,
- diagnostic classes,
- geographic regions,
- species,
- experimental batches.

The selected grouping column:

- may contain text or numeric group IDs,
- is **not** included in the PCA calculation,
- is written to the Data sheet as **Group ID**,
- creates separate score-series for the groups on 2D score plots and biplots,
- is also passed to the 3D score plot for grouped display.

On 2D plots, groups use marker colors and shapes, with a legend when more than one group is present. The first four groups retain the blue-circle, orange-triangle, gray-diamond and yellow-square combination. The eight-shape and ten-color cycles repeat; keep the named groups and source table available when more groups share styles. The 3D renderer retains its selected common marker and group names, so grayscale group identification has a separate native limitation.

Blank grouping values are retained and displayed as a `(missing)` group rather than being used to exclude an otherwise valid PCA observation.

### Rules for row-label and grouping variables

The auxiliary variables are deliberately kept separate from the PCA analysis matrix:

- the **Row Label Variable** cannot also be an analysis variable,
- the **Grouping Variable** cannot also be an analysis variable,
- the Row Label and Grouping variables must be different columns.

When an auxiliary variable is selected after it has already been placed in **Selected Variable(s)**, BESHStatNG removes it from the analysis-variable list. Input validation also prevents the same column from being used simultaneously for both purposes.

The PCA numeric data are imported first and observations with invalid/missing values in the selected analysis variables are handled by the normal PCA import path. Row-label and grouping values are then read for the retained worksheet rows, so the metadata remain aligned with the PCA observations.

### Example with record IDs and groups

For a worksheet arranged like this:

| Country | RedMeat | WhiteMeat | Eggs | Milk | Fish | Cereals | Starch | Nuts | Fr&Veg | Group |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | --- |
| Albania | 10.1 | 1.4 | 0.5 | 8.9 | 0.2 | 42.3 | 0.6 | 5.5 | 1.7 | A |
| Austria | 8.9 | 14.0 | 4.3 | 19.9 | 2.1 | 28.0 | 3.6 | 1.3 | 4.3 | A |
| ... | ... | ... | ... | ... | ... | ... | ... | ... | ... | ... |

select the food-consumption variables as PCA analysis variables, then set:

- **Optional Row Label Variable:** `Country`
- **Grouping Variable:** `Group`

The PCA is still calculated only from the numeric food-consumption variables, while the score plots use country names as point labels and group A/B/C/D as visual categories.

---

## Options

### 1) Matrix type

- **Correlation MatrixType** (default)  
  Runs PCA on standardized variables. This is generally preferred if variables have different units or substantially different variances.

- **Covariance MatrixType**  
  Runs PCA on centered variables while retaining their original relative scales. A constant variable has a zero centered column and a zero row and column in the covariance matrix.

### 2) How many components to extract

BESHStatNG supports three extraction rules:

- **Based on Eigenvalue (>= cutoff)**  
  Extracts all components with eigenvalue
  \(\lambda_j \ge \text{cutoff}\).  
  For correlation PCA, a cutoff of 1 is the common **Kaiser rule**.

- **Fixed Number of Components**  
  Extracts exactly \(k\) components, subject to the number of available variables.

- **Variance Explained [%]**  
  Extracts the smallest number of components whose cumulative explained variance reaches or exceeds the requested percentage.

BESHStatNG always retains at least one component and never more components than there are analysis variables.

### 3) Convergence options

- **Convergence Criterion** (`Eps`) controls the tolerance passed to the internal eigen solver.
- **Max. Iterations** controls the maximum number of iterations/sweeps available to the eigen solver.

A smaller convergence criterion is stricter and may require more iterations.
For a covariance fit that includes a constant variable, Windows uses the centered singular value decomposition. The convergence criterion and maximum iteration settings apply to the Windows Jacobi solver used for the other fits.

---

## What PCA does

Let \(X\) be the input data matrix with:

- \(n\) rows (observations),
- \(p\) columns (analysis variables).

Write the value in row \(i\), column \(j\) as \(x_{ij}\).

### A) Centering and standardization

For each variable, compute its mean:

$$
\bar{x}_j = \frac{1}{n}\sum_{i=1}^{n}x_{ij}.
$$

The centered values are:

$$
x^{(c)}_{ij}=x_{ij}-\bar{x}_j.
$$

For **correlation PCA**, BESHStatNG also standardizes each column using its sample standard deviation:

$$
s_j=\sqrt{\frac{1}{n-1}\sum_{i=1}^{n}\left(x_{ij}-\bar{x}_j\right)^2},
\qquad
z_{ij}=\frac{x_{ij}-\bar{x}_j}{s_j}.
$$

Windows prepares standardized output for both matrix types. Standardization is undefined in a constant column because its sample standard deviation is zero.

### B) Covariance or correlation matrix

BESHStatNG uses the sample divisor \(n-1\).

For **covariance PCA**:

$$
S=\frac{(X^{(c)})^{\mathsf T}X^{(c)}}{n-1}.
$$

For **correlation PCA**:

$$
S=\frac{Z^{\mathsf T}Z}{n-1},
$$

which is the correlation matrix when the variables are standardized.

### C) Eigen-decomposition

PCA is computed from the eigen-decomposition of \(S\):

$$
Sv_j=\lambda_jv_j,
$$

where:

- \(v_j\) is the eigenvector defining component direction \(j\),
- \(\lambda_j\) is the corresponding eigenvalue.

Eigenvalues are sorted in descending order:

$$
\lambda_1\ge\lambda_2\ge\dots\ge\lambda_p.
$$

The eigenvectors are reordered consistently with the eigenvalues.

### D) Explained variance

Total variance is:

$$
\Lambda_{\mathrm{tot}}=\sum_{j=1}^{p}\lambda_j.
$$

The percentage of variance explained by component \(j\) is:

$$
\mathrm{PVE}_j=100\frac{\lambda_j}{\Lambda_{\mathrm{tot}}}.
$$

Cumulative percentage through component \(k\) is:

$$
\mathrm{CPVE}_k=\sum_{j=1}^{k}\mathrm{PVE}_j.
$$

The BESHStatNG scree plot displays **percentage variance explained** against component number.

### E) Choosing the number of components

For the eigenvalue rule:

$$
k=\left|\{j: \lambda_j\ge\text{cutoff}\}\right|.
$$

For the fixed rule, \(k\) is the requested number of components.

For the cumulative variance rule:

$$
k=\min\{j: \mathrm{CPVE}_j\ge\text{target percentage}\}.
$$

The final value is constrained to \(1\le k\le p\).

### F) Component loadings and sign convention

BESHStatNG uses the first \(k\) eigenvectors as its selected loading directions:

$$
L=[v_1\;v_2\;\cdots\;v_k].
$$

The sign of an eigenvector is mathematically arbitrary. BESHStatNG applies a deterministic sign convention: if the loading with the largest absolute magnitude in a component would be negative, the complete component direction is multiplied by \(-1\). This makes tables and plots more stable across runs.

### G) Component scores (reduced dataset)

For covariance PCA:

$$
T=X^{(c)}L.
$$

For correlation PCA:

$$
T=ZL.
$$

The \(n\times k\) matrix \(T\) contains the principal-component scores used in score plots and the reduced dataset.

The optional Row Label and Grouping variables do **not** enter any of these calculations.

---

## Steps in the add-in

1. In the Excel ribbon, choose **BESH Stat NG → Analyse → Multivariate Analysis → Principal Component Analysis**.
2. Move the numeric PCA variables into **Selected Variable(s)**.
3. Optionally choose a **Grouping Variable**.
4. Optionally choose an **Optional Row Label Variable**.
5. Open the **Options** tab and choose:
   - Correlation or Covariance matrix,
   - component extraction rule,
   - convergence criterion and maximum iterations if you want to change the defaults.
6. Click **Fit**.

---

## Output

**Data-sheet axes.** The Data sheet starts with `Row ID`, or `Record ID` when an optional label column is selected, followed by optional `Group ID`, the original variables, standardized variables and reduced component scores. The input-variable axis and retained-component axis are separate: scores have one row per retained source observation, while loadings have one row per input variable. Source worksheet RowIds remain distinct from array positions and duplicate display labels. Constant columns in covariance PCA retain their position in every applicable table.

**Retention boundary.** Existing result captions use `>` for eigenvalue and variance selection. The calculation uses the inclusive `>=` boundary. Each component uses a consistent sign across scores, loadings and charts. Directions within a tied eigenspace can vary with the solver.

BESHStatNG creates a new workbook containing a **Data** sheet, a **PCA results** sheet, and chart sheets.

### 1) Sheet: `Data`

The Data sheet contains the observation metadata followed by original data, standardized observations and scores.

#### A) Observation identifiers

If **Optional Row Label Variable = (none)**:

- the first column is **Row ID** and contains the original worksheet row numbers retained in the analysis.

If a row-label variable is selected:

- the first column is **Record ID** and contains the selected row labels,
- blank labels fall back to the corresponding worksheet row ID.

If a **Grouping Variable** is selected, the next metadata column is:

- **Group ID** — the group assigned to each retained observation.

These metadata columns are for identification and plotting only; they are not PCA variables.

#### B) Original analyzed data

After the metadata columns, BESHStatNG writes the selected analysis-variable names and the numeric values used for PCA.

#### C) Standardized data

BESHStatNG writes standardized columns with names such as:

- `Standardized_Expect`
- `Standardized_Entertain`
- `Standardized_Comm`

These columns contain the standardized \(z_{ij}\) values. In covariance PCA, the output shows literal text `N/A` only where a constant variable makes those values undefined. Covariance scores use the centered data.

#### D) Reduced dataset (scores)

Finally, BESHStatNG writes the extracted component scores. Current output headers are prefixed with `Standardized_`, for example:

- `Standardized_Reduced_Data_PC1`
- `Standardized_Reduced_Data_PC2`
- ...

The score matrix is \(T=ZL\) for correlation PCA and \(T=X^{(c)}L\) for covariance PCA.

---

### 2) Sheet: `PCA results`

The results sheet contains the main numerical PCA results.

![PCA – Results sheet (correlation matrix, eigenvectors, eigenvalues)](../assets/images/042pca/042pca_results1.png)

#### A) Correlation MatrixType / Variance-Covariance MatrixType

The first table is the matrix actually decomposed by PCA. Its title depends on the selected matrix type.

#### B) Eigenvectors

A \(p\times p\) table containing the eigenvectors corresponding to the ordered components.

#### C) Eigenvalues and explained variance

The table contains:

- **Eigenvalues**,
- **% Variance Explained**,
- **Cumulative % Explained**.

#### D) Selected Component Loadings

A \(p\times k\) table contains the selected component loading directions after the BESHStatNG sign convention has been applied.

![PCA – Selected Component Loadings](../assets/images/042pca/042pca_results2.png)

---

### 3) Charts

#### A) Scree Plot

The scree plot shows percentage variance explained against component number:

- x-axis: component number,
- y-axis: \(\mathrm{PVE}_j\).

![PCA – Scree plot](../assets/images/042pca/042pca_results_screeplot.png)

The Row Label and Grouping variables do not affect the scree plot because it summarizes components, not observations.

#### B) Score Plot 2D (PC1 vs PC2)

The 2D score plot displays the observations in the PC1/PC2 score space:

- x-axis: PC1 score,
- y-axis: PC2 score.

Observation labels are:

- the selected **Record ID** values when an Optional Row Label Variable is used,
- otherwise the retained worksheet **Row ID** values.

If a Grouping Variable is supplied, each retained observation belongs to one series. The legend follows first occurrence in the retained rows, and points keep their original order within each series. Text values such as `A` and `a` identify different groups. Identical record captions may mark different observations.

This is useful for seeing whether predefined groups occupy different regions of the PCA score space. The grouping does not influence the positions of the observations; it only changes their display.

#### C) Loading Plot 2D (PC1 vs PC2)

The 2D loading plot draws vectors from the origin to the variables' loading coordinates:

- x-axis: loading on PC1,
- y-axis: loading on PC2.

Variable names label the vectors. Row labels and groups do not affect this plot because it represents variables rather than observations.

#### D) Biplots (PC1 vs PC2)

BESHStatNG creates three biplots:

- `Biplot scale=0.0` — **GH / column-metric preserving**,
- `Biplot scale=0.5` — **SQ / symmetric**,
- `Biplot scale=1.0` — **JK / row-metric preserving**.

Let \(t_{ij}\) be the unscaled score of observation \(i\) on component \(j\), and let \(l_{rj}\) be the loading of variable \(r\) on component \(j\).

BESHStatNG defines:

$$
\alpha_j=\left(\sqrt{\lambda_j}\sqrt{n}\right)^{1-c},
\qquad c\in[0,1].
$$

The scores are scaled as:

$$
t^{(c)}_{ij}=\frac{t_{ij}}{\alpha_j},
$$

and the loadings as:

$$
l^{(c)}_{rj}=l_{rj}\alpha_j.
$$

The chart then contains:

- observation points \((t^{(c)}_{i1},t^{(c)}_{i2})\),
- loading arrows from \((0,0)\) to \((l^{(c)}_{r1},l^{(c)}_{r2})\).

Observation points use the same **Record ID/Row ID labels** and optional **group-specific markers** as the 2D score plot. Loading arrows remain labeled with the PCA variable names.

> **Interpretation tip:** `scale=0.5` provides a balanced symmetric display and is often a convenient first biplot to inspect.

Example:

![PCA – Biplot (symmetric)](../assets/images/042pca/042pca_results_biplot.png)

#### E) Score Plot 3D (PC1, PC2, PC3)

The 3D score plot uses PC1, PC2 and PC3. For covariance PCA with constant variables, retaining three components makes the table columns available. The chart also needs three resolved directions.

- The optional Row Label Variable supplies the observation labels.
- The optional Grouping Variable is passed to the 3D plotting engine so observations can be displayed by group.

If fewer than three components are extracted, this plot is not created.

#### F) Loading Plot 3D (PC1, PC2, PC3)

The 3D loading plot has the same eligibility as the 3D score plot and labels the variables. Observation row labels and grouping are not relevant to this variable-level plot.

![PCA – 3D plot](../assets/images/042pca/042pca_results_3Dloadingsplot.png)

---

## Interpreting the results

A useful workflow is:

1. **Choose correlation or covariance PCA appropriately.**  
   Correlation PCA is normally preferable when variables use different units or have markedly different variances.

2. **Inspect the scree plot and explained-variance table.**  
   Decide how many components are needed to summarize the important structure.

3. **Inspect the loadings.**  
   Variables with large absolute loadings contribute strongly to the corresponding component. Variables pointing in similar directions in a loading plot/biplot tend to have similar multivariate patterns.

4. **Inspect the score plot.**  
   Observations close together have similar profiles in the retained component space; observations far apart are more dissimilar with respect to the PCA variables.

5. **Use record labels to identify observations.**  
   Meaningful labels such as country or sample names make unusual observations and clusters much easier to identify than worksheet row numbers.

6. **Use grouping to compare known classes visually.**  
   If groups separate in the score space, their multivariate profiles differ along the displayed components. If they overlap strongly, the first components do not visually distinguish them well.

> The grouping variable is not a supervised PCA criterion. BESHStatNG computes exactly the same PCA solution with or without grouping; the groups are added only after the scores have been calculated.

---

## Compared with R

BESHStatNG correlation PCA corresponds closely to an R workflow using `prcomp()` with centering and scaling.

### Correlation PCA in R

```r
dat <- read.csv("012scatterplotmatrix.csv")
X <- dat[, c("Expect", "Entertain", "Comm", "Expert", "Motivate",
             "Caring", "Charisma", "Passion", "Friendly")]

fit <- prcomp(X, center = TRUE, scale. = TRUE)

# Scores (BESHStatNG reduced dataset)
scores <- fit$x

# Loading directions (BESHStatNG selected component loadings)
loadings <- fit$rotation

# Eigenvalues
eigenvalues <- fit$sdev^2

# Percentage variance explained
pve <- 100 * eigenvalues / sum(eigenvalues)
```

If the worksheet also contains observation metadata, keep those columns outside `X`, for example:

```r
record_id <- dat$Country
group_id <- dat$Group
```

They may then be used to label/color an R score plot without changing the PCA fit, which is conceptually the same role they have in BESHStatNG.

R's `prcomp()`, the Office workflow, and Windows covariance fits with constant variables use SVD on centered data. Windows uses Jacobi eigen-decomposition for its other fits. Results should agree up to component sign changes and possible rotations within near-tied eigenspaces.

---

## Notes and limitations

- **Missing/non-numeric PCA values:** rows containing invalid/missing values in the selected numeric PCA variables are excluded by the standard import/cleaning path before PCA is fitted.
- **Missing row labels:** a blank Optional Row Label value falls back to the retained worksheet Row ID.
- **Missing group IDs:** a blank Grouping Variable value is retained as the `(missing)` group.
- **Auxiliary variables:** row-label and grouping columns do not affect the PCA calculation and cannot simultaneously be selected as PCA analysis variables.
- **Sign flips:** eigenvector signs are arbitrary. BESHStatNG applies a deterministic sign convention, but another program may legitimately report the opposite sign for a component.
- **Near-tied eigenvalues:** component directions may rotate within a nearly degenerate eigenspace even when the represented subspace is effectively the same.
- **Correlation vs covariance:** correlation PCA removes the effect of variable scale; covariance PCA preserves it.
- **2D plots and biplots:** require at least two extracted components. A Windows covariance fit with constant variables also needs two resolved directions. A variable whose displayed coordinates are both zero stays identified in the tables.
- **3D plots:** require at least three extracted components. A Windows covariance fit with constant variables also needs three resolved directions. The fit report and full scree remain available when a view cannot be drawn.
- **Grouping is descriptive:** visual separation of predefined groups is not a formal test of group differences.

---

## See also

- [Scatter Plot Matrix](scatter-plot-matrix.md)
- [Factor Analysis](factor-analysis.md)
- [K-Means Clustering](k-means-clustering.md)
- [Hierarchical Clustering](hierarchical-clustering.md)
- [Descriptive Statistics](descriptive-statistics.md)
- [Multiple Correspondence Analysis](multiple-correspondence-analysis.md)
- [Home](../index.md)

## Windows column selection — Selected variables and labels

Choose the intended worksheet and variables in the column lists. With headers in row 1 and data through row 7, internally selected full columns acquire the equivalent row-1-to-7 dataset. Optional row/group labels follow the retained source rows. A label in an unrelated far-down row does not create an observation. User-specified K-means centers, where offered, are a separate input with their own shape and shared operation budget.

See [whole-column selection, headers, size limits and output anchors](../data-selection.md#whole-columns-in-windows-dialogs).

## Chart meaning and access

Scree, score, loading and biplot charts consume the existing prepared PCA values and automatic plot plan. Scree shows percent variance explained; score/loading axes identify the supplied components and explained variance. Loading arrows, zero guides and biplot scaling are descriptive, not confidence regions or significance decisions. Row and group labels preserve admitted source identities.

The Windows dialog retains the workbook returned when the report is created. Data, results and every chart sheet remain in that workbook even if another workbook becomes active; the results sheet remains before Data. Each renderer keeps the exact chart returned by its factory, including delegated 3D plots. A required rendering failure retires only the newly owned chart, preserving report tables and unrelated charts. Chart sheets support names, titles and labels through the installed interop, but no `Chart.AlternativeText` member; this does not certify screen-reader or native font/theme behavior. See [chart descriptions and host limits](../implementation-notes.md#chart-descriptions-and-host-limits).
