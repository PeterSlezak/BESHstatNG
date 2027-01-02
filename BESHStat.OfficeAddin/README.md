# BESHStat Office add-in

This is the **development task pane** for Excel, built with .NET 10, Blazor WebAssembly and Office.js. The [Windows Excel-DNA add-in](../BESHstatNG/README.md) remains the distributed product. The development manifest is for local testing. Mac and web distribution require separate qualification.

## What runs in the pane

The private development candidate has **72 runnable analysis IDs** and **132 typed Run registrations**. A Run registration describes an input route. Several routes can invoke the same analysis.

| Area | IDs | Methods |
|---|---:|---|
| Descriptive statistics and assumptions | 5 | Descriptive statistics, normality, outliers, homogeneity of variance and symmetry |
| Parametric tests and ANOVA | 5 | Independent and paired t-tests, one-way and repeated-measures ANOVA, ANCOVA |
| Nonparametric procedures | 9 | Cochran Q, Friedman, Kendall, Kruskal–Wallis, Mann–Whitney, Skillings–Mack, Spearman, Theil–Sen and Wilcoxon signed-rank |
| Categorical data | 4 | Proportions, 2×2, R×C and Mantel–Haenszel tables |
| Graphics | 7 | Histogram, categorical histogram, box and whiskers, violin plot, cumulative distribution, ROC and normal Q–Q plots |
| Agreement | 6 | Bland–Altman, Deming, ICC, kappa, Lin concordance and Passing–Bablok |
| Regression and mixed models | 12 | Linear, Gaussian identity, Poisson, binomial, Gamma, NB2, zero-inflated Poisson, multinomial and ordinal logit, GEE, LMM and MMRM |
| Sample size | 8 | Paired and unpaired t-tests, single and independent proportions, log-rank, Cox, ICC and Bland–Altman |
| Survival | 5 | Kaplan–Meier, log-rank, Cox PH, Aalen–Johansen and Fine–Gray |
| Multivariate analysis | 8 | PCA, Hotelling mean-vector tests, correspondence analysis, multiple correspondence analysis, k-means, hierarchical clustering, factor analysis and discriminant analysis |
| Statistical process control | 2 | Control Charts and Multivariate Control Charts, including Phase I/II monitoring and supported capability measures |
| Causal inference | 1 | Propensity Score Matching, including fitted and supplied scores, matching and design diagnostics |

Cox includes optional score-information diagnostics. Competing-risk methods provide tables, eligible inference and separate observed and fitted chart choices. Worksheet inspection identifies the available chart route for the current host and destination.

## Run locally

Use the .NET 10 SDK with the WebAssembly tools, restored packages, Node.js 20 or later and a trusted development HTTPS certificate. Run the following commands from the repository root.

```powershell
dotnet build BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj -c Debug --no-restore
dotnet run --project BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj -c Debug --no-restore --launch-profile https
```

The [HTTPS profile](Properties/launchSettings.json) serves `https://localhost:7141/`. For an authorized Excel test, sideload [manifest-dev.xml](manifest-dev.xml) in a disposable environment. Reload the manifest after ribbon changes. The standalone WasmSmoke application is retired.

## From selection to output

1. Open **Analyse** or the **Analysis** tab. Use **Find an analysis** or select the group and method. Capture the range and check role assignments. Use **Options** for language, alpha, seed, probability display and cell limits. English and Slovak resources are available.
2. Choose **Run analysis**. The pane validates the current data. Input defaults to 100,000 positions. Where available, review and approve the proposed reduced sample. Process-control and propensity-score workflows require a complete selected range. Unexpected cell handling follows each method's role validation.
3. Review the tables, exclusions, convergence and unavailable quantities. Set an existing worksheet anchor or a new worksheet. The Office pane does not create a new workbook.
4. Choose **Write results**. Output defaults to 100,000 positions. Confirm the proposed extract and occupied destination where required. Raise Output and publish again to recover a longer report from the retained fit. Changing the data or model requires renewed validation.
5. If the host reports an uncertain write, inspect the workbook before retrying. Use **Diagnostics / Log** for sanitized session information and **Export Chart** for chart availability and guidance.

## Developer map

- [AnalysisShell](Components/AnalysisShell.razor), [AnalysisPilot](Components/AnalysisPilot.razor) and [option editors](Components/OptionEditors/) provide method selection and editing. [AnalysisPilotState](Services/AnalysisPilotState.cs) coordinates the current operation and consent.
- [Common](../BESHStat.Excel.Common/README.md) owns the typed workflow. [Core](../BESHStat.Core/README.md) supplies the statistics. Validate method IDs against actual registrations and editor bindings.
- [Services](Services/) and [JavaScript adapters](wwwroot/js/) handle workbook identity, bounded transfers, worker progress, cancellation and staged publication. Large requests and responses travel in ordered fragments. Transport size and the user’s cell limits are separate checks.
- [Tests](tests/README.md) cover managed, Node, browser and live-session procedures. A Chromium run with a simulated workbook establishes browser behaviour only.

The development manifest and shared runtime page use one formula script for the BESH namespace. After editing a formula family script or catalog, run `python BESHStat.OfficeAddin/tools/generate_formula_assets.py` from the repository root to refresh the shared script and both locale catalogs. Run the same command with `--check` to verify the generated assets.

## Portable worksheet charts

Distribution charts use the same Common selection and worksheet inspection.
The pane previews prepared intervals, group boxes and closed violin profiles as SVG.
Equal-width numeric bins and discrete labels can use range-linked native columns or bars.
The native writer checks the category and value range formulas and their returned cells.
The static route rasterizes the same SVG locally after the user permits image insertion.
A chart limit, capability check or helper budget can leave its result tables available.

Passing–Bablok, distribution curves, Q–Q plots, survival and cumulative incidence use Common's renderer decision and write
editable XY charts when the Office APIs and destination can represent them.
Excel links each series to helper cells written on the destination sheet.
One shared Output allowance counts every helper rectangle after the table
prefix. Charts in a report are selected and inspected individually in report
order, including eligible legacy neighbors. The chart adapter has separate
geometry and request limits. A local preflight failure can change one route
and trigger a fresh whole-report inspection before consent. After a
publication failure the workbook recovery action identifies which writes
were verified and leaves linked data in place when drawing ownership or
deletion is uncertain.

The task pane uses SVG for preview. With permission, the writer can turn
that SVG into a static PNG and place it on the worksheet. Current route
eligibility, placement and worksheet facts must still match at publication.
See the [portable chart documentation](../docs/architecture/portable-chart-document.md).

Discrete label histograms require an explicit header setting. Violin plots accept 16–4,096 grid points per group and render all the prepared points within the aggregate drawing limit. An image consent change preserves the retained result. The preview and worksheet chart keep literal headers and labels when the pane language changes.
