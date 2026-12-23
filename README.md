# BESHStatNG

**BESHStatNG** is a free, open-source statistical add-in for **Microsoft Excel on Windows**, built with **Excel-DNA** and **VB.NET**. It brings a broad collection of statistical analyses, regression and longitudinal models, statistical process control, advanced charts, resampling tools, model-reporting utilities, and worksheet functions directly into Excel.

BESHStatNG is designed for researchers, analysts, teachers, students, biomedical users, and other Excel users who want reproducible statistical workflows without moving their data out of the spreadsheet environment.

- **Website:** https://beshstat.eu/
- **Download:** https://beshstat.eu/download/
- **Documentation:** https://beshstat.eu/beshstatng/help/latest/
- **Tutorials:** https://beshstat.eu/tutorials/
- **Validation:** https://beshstat.eu/validation/
- **GitHub Releases:** https://github.com/PeterSlezak/BESHstatNG/releases

**Product availability:** The **Windows desktop Excel-DNA add-in** is the established, supported implementation. Portable statistical libraries and a separate Office.js/WebAssembly development host are being developed toward future Excel on the web and Mac support. These development components are **not** currently a production Mac or Excel Online release. For installation and supported features, use the [official Windows download](https://beshstat.eu/download/) and [published help](https://beshstat.eu/beshstatng/help/latest/).

![BESHStatNG statistical graphics example](BESHStatNG_Help_MkDocs/docs/assets/images/121cdfplot/121cdfplot_output1.png)

## Why BESHStatNG?

BESHStatNG is intended for users who want more than Excel's built-in Analysis ToolPak while keeping an Excel-first workflow.

Key design goals include:

- **Excel-native analysis** through ribbon dialogs, workbook-based result tables, and Excel charts
- **Broad applied statistical coverage** for research, teaching, biomedical analysis, quality improvement, and routine reporting
- **Modern regression and longitudinal modeling**, including LM, GLM, GEE, MMRM, LMM, survival models, ordinal models, and multinomial models
- **Formula-driven analysis** through a large collection of Excel worksheet functions (UDFs)
- **Reproducible resampling and stochastic workflows** with configurable random seeds
- **Consistent statistical presentation**, including application-wide alpha and p-value display settings
- **Transparent validation** with unit tests, reference datasets, NIST benchmarks, and public validation materials
- **Open development** with source code, documentation, issue templates, and release history available in this repository

## Development direction

BESHStatNG is evolving toward a **portable statistical engine**, a shared spreadsheet application layer and separate host integrations. The Windows Ribbon, WinForms dialogs, Excel-native charts, UDFs and MSI remain the supported product. `BESHStat.Core` owns numerical/statistical calculations and plot geometry; `BESHStat.Excel.Common` owns validated inputs, typed requests, reports, output semantics and lifecycle contracts; Excel-DNA and Office.js own their host-specific operations. The portable libraries retain their project/assembly names but use the .NET namespaces `BESHStatNG.Core` and `BESHStatNG.Excel.Common`; the Windows root namespace remains `BESHStatNG`. See the [namespace ownership note](docs/architecture/portable-namespace-ownership.md).

Phase 04A is closed by the software owner (86/88 verified; 04A.48 stopped incomplete and 04A.74 administratively closed). Its reusable calculation, report and graphics work includes regression, survival, multivariate analysis, SPC, PSM, ROC/Q–Q, box/histogram/violin, multiple comparisons, agreement and other specialty-chart geometry. Windows still owns native Excel chart rendering, COM lifetimes, events and export. Extracting a plot payload does not create an Office chart renderer or certify numerical/native equivalence.

Phase 05 is implementing and validating shared statistical workflows. The current snapshot includes the five runnable Office analyses listed below, shared blocked/subject and categorical input foundations, corrected agreement input/result/plot binding and a range-free scalar framework for all 13 existing sample-size variants. The latter foundations are not additional public Office analysis commands. See the [cross-platform status](#cross-platform-development-status) and [current roadmap](planning/BESHStatNG_CrossPlatform_MasterPlan.md).

## Major capabilities

The following inventory describes the Windows implementation in the repository. Consult the current signed release and its published Help for the features available in a particular installed version. It is not a list of runnable Office.js methods.

### Regression and longitudinal models

BESHStatNG includes a substantial set of regression workflows:

- Multiple linear regression with continuous predictors, factors, polynomial terms, interactions, ANOVA, VIF, residual diagnostics, Cook's distance, and partial correlations
- Generalized Linear Models (GLM), including Gaussian, Binomial, Poisson, Gamma, and related workflows
- Negative Binomial regression (NB2)
- Zero-Inflated Poisson regression
- Generalized Estimating Equations (GEE), including multiple working-correlation structures and LS-estimate support
- Mixed Models for Repeated Measures (**MMRM**) with ML/REML estimation, flexible within-subject covariance structures, Kenward-Roger, Satterthwaite and other inference options, Type III tests, LS-means, contrasts, and custom estimates
- Linear Mixed Models (**LMM**) with random intercepts/slopes, flexible G-side covariance structures, optional R-side covariance models, ML/REML fitting, Kenward-Roger and Satterthwaite inference, BLUPs, residuals, and diagnostics
- Ordinal logistic regression
- Multinomial logistic regression
- Cox proportional hazards regression

### Survival and classifier reporting

- Kaplan-Meier analysis and survival plots
- Log-rank testing
- Aalen–Johansen cumulative incidence and Fine–Gray regression, with a pending extension for Gray comparisons, qualified coefficient inference and editable Windows CIF charts
- Cox proportional hazards models
- ROC analysis
- Confusion matrices and threshold-performance tables
- Sensitivity, specificity, predictive values, precision/recall, and related classifier metrics
- Calibration assessment and calibration plots
- Brier score and prediction-performance summaries

### Propensity-score and causal-inference workflows

Propensity Score Matching tools support workflows such as:

- logistic-regression or supplied propensity scores
- nearest-neighbor and optimal pair matching
- calipers and common-support restrictions
- weighting and subclassification
- coarsened exact matching
- covariate-balance diagnostics
- standardized mean differences
- Love plots
- matched-pair and sensitivity outputs

### Statistical process control

BESHStatNG includes both univariate and multivariate Statistical Process Control tools.

**Control Charts** include:

- Individuals and Moving Range charts
- X-bar, R, and S charts
- p, np, c, and u charts
- CUSUM
- EWMA
- Moving Average charts
- Phase I / Phase II workflows, historical limits, exclusions, and configurable signal rules

**Multivariate Control Charts** include:

- Hotelling's T-squared charts
- Generalized Variance charts
- PCA T-squared and PCA Q monitoring
- MEWMA
- Crosier MCUSUM
- covariance diagnostics, variable contributions, signals, and audit-oriented output

### ANOVA, classical tests, and nonparametric methods

- Paired and unpaired t-tests
- One-way ANOVA
- Repeated-measures ANOVA
- Two-way nested ANOVA
- Multiple-comparison procedures including Fisher's LSD, Bonferroni, Tukey-Kramer, Games-Howell, Dunnett and Hsu's multiple comparisons with the best (MCB)
- Multiple-comparison confidence-interval plots
- Mann-Whitney, Wilcoxon signed-rank, Kruskal-Wallis, Friedman, Cochran's Q, and Skillings-Mack tests
- Spearman and Kendall rank correlation
- Hotelling's T-squared test
- Theil-Sen simple regression
- Normality diagnostics (Shapiro–Wilk, D’Agostino–Pearson, fitted-normal Anderson–Darling and optional fixed-normal/refitted-normal Kolmogorov–Smirnov); variance-homogeneity, symmetry and outlier diagnostics

### Agreement and method comparison

- Passing-Bablok regression
- Deming regression
- Weighted Deming regression
- Bland-Altman analysis
- Lin's Concordance Correlation Coefficient
- Cohen's and weighted kappa
- Intraclass Correlation Coefficients
- resampling-based confidence intervals for supported agreement methods

### Multivariate analysis

- Principal Component Analysis (PCA), including score labels, grouping, scree plots, biplots, and 3D loading plots
- Exploratory Factor Analysis
- K-means clustering
- Hierarchical clustering
- Correspondence Analysis
- Multiple Correspondence Analysis
- Discriminant Analysis

### Sample-size planning

Sample-size tools cover a growing set of designs, including:

- paired and unpaired means
- single and independent proportions
- log-rank tests
- Cox regression
- Intraclass Correlation Coefficients
- Bland-Altman agreement
- equivalence and non-inferiority settings where supported

### Resampling

A shared resampling framework supports reusable workflows such as:

- jackknife
- bootstrap percentile intervals
- bootstrap BCa intervals
- permutation methods
- exact enumeration where applicable

See the dedicated [Resampling documentation](https://beshstat.eu/beshstatng/help/latest/methods/resampling/).

## Statistical graphics

BESHStatNG provides Excel-native charting tools alongside the statistical procedures. Current chart types include:

- Histogram, including an optional aligned horizontal Tukey box plot
- Box-and-whisker plots with configurable palettes, individual observations, mean markers/lines, and legacy appearance
- ROC and calibration plots
- Kaplan-Meier plots
- Normal probability plots
- 3D XYZ scatter plots with optional animated GIF export
- Scatter-plot matrices
- Polar plots
- Convex-hull plots
- Kite charts
- Grouped, stacked, and comparative categorical histograms
- Violin plots
- Sankey diagrams
- Dumbbell plots
- Ladder / before-after plots
- Bullet charts
- CDF and ECDF plots with grouped comparisons, percentile references, and fitted distributions
- PCA, clustering, correspondence-analysis, control-chart, and other method-specific plots

### Selected chart examples

| Sankey diagram | Dumbbell plot |
|---|---|
| ![Sankey chart example](BESHStatNG_Help_MkDocs/docs/assets/images/117sankey/117sankey_diagram1.png) | ![Dumbbell plot example](BESHStatNG_Help_MkDocs/docs/assets/images/118dumbbellplot/118dumbbellplot_output.png) |

| Bullet chart | CDF / ECDF plot |
|---|---|
| ![Bullet chart example](BESHStatNG_Help_MkDocs/docs/assets/images/120bulletchart/120bulletchart_output1.png) | ![CDF and ECDF plot example](BESHStatNG_Help_MkDocs/docs/assets/images/121cdfplot/121cdfplot_output1.png) |

More examples are available in the [online documentation](https://beshstat.eu/beshstatng/help/latest/) and [tutorials](https://beshstat.eu/tutorials/).

### Selecting worksheet inputs in Excel-DNA

Where a dialog accepts whole columns, you can select the column headings directly. Windows RefEdit inputs have no fixed total cell quota. Excel dimensions, available memory, method-specific computation limits and output capacity still apply.

Kaplan–Meier, log-rank and Aalen–Johansen use the same worksheet importer. For example, select `D:D` for time, `C:C` for status and optionally `B:B` for group. The importer finds the last occupied row across those columns and preserves blank rows inside the selection. Formatting alone does not extend the input. A formula returning empty text does. For Aalen–Johansen, set **Headers** to match the first row, choose **Discover codes**, then confirm the censor code and the causes to display. Rediscover the codes after changing the status range or encoding.

In Office, the GEE and descriptive statistics workflows disclose when a finite Input setting reduces the cohort or a finite Output setting shortens the worksheet extract. Use the original selection when reacquiring with a higher Input limit.

Global Settings includes **Cell limits**. Windows defaults are Unlimited. Office defaults are 100,000 cells each for input and output. Input limits can change the fitted sample and estimates. Output limits preserve the leading positions of an already computed result. Windows sample-size reports preview the title and report lines that will fit before creating the result sheet. Windows MMRM and LMM preview an extract and share one output allowance across Data, Model and Trace. Global coverage across legacy routes remains under review. [Cell limits, examples and supported scope](BESHStatNG_Help_MkDocs/docs/global-settings.md#cell-limits)

## Excel worksheet functions (UDFs)

In addition to ribbon-driven analyses, BESHStatNG exposes a large and growing collection of worksheet functions for reusable, formula-driven workflows.

UDF coverage includes:

- regression fitting, coefficient tables, predictions, diagnostics, LS-means, and contrasts
- MMRM and LMM workflows
- GEE, GLM, NB2, ZIP, Cox, ordinal, and multinomial models
- survival analysis
- classifier reporting and ROC workflows
- propensity-score analysis and balance diagnostics
- agreement and method-comparison methods
- sample-size calculations
- PCA and other multivariate methods
- contingency tables and proportions
- parametric and nonparametric tests
- distribution functions
- assumption checks
- chart-ready plot data

This makes it possible to create reusable analytical workbooks and teaching templates in which results update when source data change.

See the [UDF Cookbook](https://beshstat.eu/beshstatng/help/latest/udf/udf-cookbook/) for practical examples.

## Global settings and statistical presentation

BESHStatNG includes persistent application-wide settings for commonly reused analysis and reporting options.

Current global settings include:

- default significance level (**alpha**)
- default random seed
- p-value decimal precision
- formatting of very small p-values (`< threshold`, scientific notation, or fixed decimal)
- optional `> threshold` formatting for p-values very close to 1
- diagnostic trace logging

Supported result tables use the underlying numeric p-values for significance decisions while applying the selected display format separately. This preserves full numerical precision in standard Excel result cells while providing consistent presentation across supported analyses and UDF report outputs.

See [Global Settings](https://beshstat.eu/beshstatng/help/latest/global-settings/) for details.

## Documentation, tutorials, and worked examples

The documentation project contains method-specific guides, UDF references, worked examples, downloadable datasets, screenshots, global settings, chart-export guidance, and version history.

Useful starting points:

- [Getting started](https://beshstat.eu/beshstatng/help/latest/getting-started/)
- [What's new](https://beshstat.eu/beshstatng/help/latest/whats-new/)
- [MMRM](https://beshstat.eu/beshstatng/help/latest/methods/mixed-models-for-repeated-measures-mmrm/)
- [LMM](https://beshstat.eu/beshstatng/help/latest/methods/linear-mixed-models-lmm/)
- [Propensity Score Matching](https://beshstat.eu/beshstatng/help/latest/methods/propensity-score-matching/)
- [Control Charts](https://beshstat.eu/beshstatng/help/latest/methods/control-charts/)
- [Multivariate Control Charts](https://beshstat.eu/beshstatng/help/latest/methods/multivariate-control-charts/)
- [Resampling](https://beshstat.eu/beshstatng/help/latest/methods/resampling/)
- [UDF Cookbook](https://beshstat.eu/beshstatng/help/latest/udf/udf-cookbook/)
- [Tutorials](https://beshstat.eu/tutorials/)

The tutorials emphasize practical Excel workflows, interpretation, and reusable examples rather than only software syntax.

## Validation and numerical checking

BESHStatNG includes a separate unit-test project and public validation materials. The validation workflow includes:

- automated unit tests
- reference datasets
- comparison with external/reference statistical outputs where applicable
- NIST linear-regression benchmark datasets
- NIST one-way balanced ANOVA benchmark datasets
- mixed-model reference checks
- regression, resampling, and numerical-validation tests
- public test-result artifacts for release transparency

### Latest reviewed managed baseline

The owner-accepted 05.08 isolated **Debug** generation recorded 30,074 executions:

| Project | PASS | Retained FAIL |
|---|---:|---:|
| Core | 2,758 | 0 |
| Common | 11,541 | 13 |
| Windows Legacy | 15,006 | 0 |
| OfficeAddin.Tests | 708 | 0 |
| WASM Execution.Tests | 48 | 0 |
| **Total** | **30,061** | **13** |

All 188 added 05.08 executions passed. The 48 earlier GEE recoveries and one added parallel-policy guard belong to the owner’s integrated entry changes, not the sample-size implementation. The 13 retained failures are Common comparisons (eight Cox, two binomial, two MMRM Toeplitz and one GLM). They are not resolved by documentation updates. The current reference profile remains `CURRENT_OWNER_AUTHORIZED_437_SUCCESSOR` (437 files); historical references and failures are preserved. The later owner parallel-test changes are outside the reviewed census and must be reconciled in subsequent entry verification.

These are reviewed historical results for a pinned source generation, **not a fresh execution of this repository snapshot**. Development acceptance is separate from scientific and native-host approval. A managed PASS, compatibility snapshot or built WASM asset does not certify native chart equivalence, a new release or every statistical approximation.

See the current public summary on the [Validation page](https://beshstat.eu/validation/).

## Installation

The recommended installation method is the signed MSI installer available from the BESHStatNG website or GitHub Releases.

1. Download the current installer from https://beshstat.eu/download/.
2. Close Excel before installation.
3. Run the `.msi` installer.
4. Start Excel and enable the add-in if prompted.

BESHStatNG provides separate builds for 32-bit and 64-bit Excel where applicable. From version 1.0.0 onward, the MSI installer is digitally signed; the signature can be inspected in **Properties → Digital Signatures** before installation.

## Cross-platform development status

The repository contains two portable **.NET Standard 2.0** libraries, the supported Windows **.NET Framework 4.8** Excel-DNA host, and a **.NET 10** Office.js/Blazor WebAssembly development host. Independent transport and execution checks are in `tests/office-contracts`. The source version in `Directory.Build.props` is `1.2.6.0`.

### Office development host

The development catalog contains **51 analysis IDs and 102 typed Run registrations**, including the Office LMM with random intercepts and slopes, MMRM, Kaplan–Meier, log-rank and Cox proportional hazards. The grouped chooser lists supported editors. The workspace provides analysis, options, Help and diagnostics, with inspected and consented worksheet output. Supported plots can be written to a worksheet. New Workbook output and the standalone Chart Export command remain unavailable.

### Accepted development progress

Phase 06 retains its historical 06.09 hold and subsequent ZIP acceptance. Phase 07 includes fitted Cox curves, advanced MMRM comparison families, LMM random slopes, completed-fit comparisons, reusable LMM diagnostic views, portable Aalen–Johansen and corrected portable Fine–Gray point estimation. Accepted progress is **177/240 (73.8%)**, with **63 remaining**, and Phase 07 is **9/11 (81.8%)**. The 07.10 candidate remains under review. It separates pooled or group-specific censoring, Gray comparison and model covariates. It adds native Windows observed and predicted CIF charts while Office chart parity remains in 10.04. Live host checks are tracked separately.

See the [Office host README](BESHStat.OfficeAddin/README.md), [Common README](BESHStat.Excel.Common/README.md), [planning README](planning/README.md) and [verification guide](scripts/README.md).

## Build from source

The **Windows add-in**, portable libraries and Office.js/WebAssembly development host have separate verification commands. The supported Windows release is available through the signed installer. [Windows downloads](https://beshstat.eu/download/)

### Windows add-in

- Windows with Microsoft Excel desktop (match the add-in build to Excel's 32-bit or 64-bit architecture)
- Visual Studio 2026 with .NET Framework 4.8 targeting support, .NET 10 SDK/workloads as applicable, and NuGet package restore
- Open `BESHStatNG.sln`, restore dependencies, and build `BESHStatNG` in the appropriate configuration.
- Run the applicable unit tests and real-Excel smoke tests before packaging. Windows installation packaging is maintained separately under [`BESHStatNG_Installer/`](BESHStatNG_Installer/README.md).

The portable libraries target **.NET Standard 2.0**; the modern test and WebAssembly projects target **.NET 10**. They can be built and tested separately with compatible SDKs. For example:

```powershell
dotnet test BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj -c Debug --no-restore
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug --no-restore --settings BESHStat.Excel.Common.Tests/test.common.serial.runsettings
dotnet test tests/office-contracts/Execution/Execution.Tests.csproj -c Debug --no-restore
dotnet build BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj -c Debug --no-restore
```

The commands assume provisioned packages and workloads. Current development-review gates use Debug/no-restore. Release, signing, packaging and genuine Excel checks require separate authorization. The legacy `BESHStatNG.Test` project targets .NET Framework 4.8 and uses Visual Studio 2026/Test Explorer or its VSTest console. Common and Legacy have separate opt-in parallel runsettings and serial profiles for reference capture and shared-state work. The Office build is a local development artifact. [Verification scripts](scripts/README.md)

## Repository structure

| Project / folder | Purpose | Maturity |
| --- | --- | --- |
| [`BESHstatNG/`](BESHstatNG/README.md) | Excel-DNA add-in, Ribbon/WinForms UI, worksheet functions, Excel COM integration and native charting | **Stable Windows host** |
| [`BESHStat.Core/`](BESHStat.Core/README.md) | Portable numerical, statistical and graphics calculation engine | Shared library under active development |
| [`BESHStat.Excel.Common/`](BESHStat.Excel.Common/README.md) | Host-neutral spreadsheet input, analysis orchestration and result contracts | Shared layer under active development |
| [`BESHStat.OfficeAddin/`](BESHStat.OfficeAddin/README.md) | Blazor WebAssembly/Office.js development host, four-tab workspace and Ribbon, settings, read-only builders and five registered analyses, read-only preparation services and guarded table writes | **Development host; owner-accepted scoped flows, not a released product** |
| [`tests/office-contracts/`](tests/office-contracts/README.md) | Independent Office transport readers, fixtures and legacy bridge checks | **Verification only** |
| [`BESHStatNG.Test/`](BESHStatNG.Test/README.md) | Windows/legacy regression and validation tests | Tests |
| [`BESHStat.Core.Tests/`](BESHStat.Core.Tests/README.md) | Core numerical and statistical unit tests | Tests |
| [`BESHStat.Excel.Common.Tests/`](BESHStat.Excel.Common.Tests/README.md) | Shared Excel contract, catalog and application-layer tests | Tests |
| [`BESHStatNG_Help_MkDocs/`](BESHStatNG_Help_MkDocs/README.md) | MkDocs help, screenshots, examples and generated UDF documentation | Published Windows help source |
| [`BESHStatNG_Installer/`](BESHStatNG_Installer/README.md) | WiX/MSI packaging for the Windows Excel-DNA release | Windows release packaging |

`Directory.Build.props` centralizes solution version values; the Windows installer and published help are released through their own packaging/publishing steps. Public method/help metadata are authored in `BESHStatNG_Help_MkDocs/docs/_meta/methods.yml`, with Ribbon registration and worksheet function declarations validated against their actual Windows sources. Test and validation assets accompany the relevant projects. Developer verification commands are collected in [scripts/](scripts/README.md); the current architecture and forward-looking design rationale are documented in [planning/](planning/README.md) and [docs/architecture/](docs/architecture/README.md).

## Contributing and issue reporting

Contributions, bug reports, validation notes, documentation improvements, and workflow suggestions are welcome.

Before opening an issue, please check the documentation and current release notes. For reproducible bug reports, include where possible:

- BESHStatNG version
- Excel version and Office bitness
- Windows version
- exact steps to reproduce the problem
- expected and actual behavior
- full error message or relevant log excerpt
- a simplified workbook, screenshot, or sample dataset
- whether the issue occurs through a ribbon dialog, worksheet function, or both

If you submit a fix, validation notes are especially useful: describe how the change was tested and whether related unit tests, reference outputs, documentation, or example workbooks were updated.

Useful links:

- [Open an issue](https://github.com/PeterSlezak/BESHstatNG/issues/new/choose)
- [Issue tracker](https://github.com/PeterSlezak/BESHstatNG/issues)
- [Releases](https://github.com/PeterSlezak/BESHstatNG/releases)

## Project status

The **Windows Excel-DNA add-in remains the supported and distributed product**. Core/Common and the Office.js/Blazor host are the actively developed cross-platform path. The owner accepted the 05.13 shared Spearman correction and Office workflow, which are integrated in main. The 05.14 Wilcoxon signed-rank correction and Office workflow are subject to separate owner review. The Cox PH enhancement (07.11) remains planned with independent statistical verification.

The 05.10 Outliers editor provides Grubbs and two-sided Rosner generalized ESD with consented reports that retain source-row identities. The shared Rosner correction can change Windows and worksheet-function results. [Univariate Outliers](BESHStatNG_Help_MkDocs/docs/methods/univariate-outliers.md)

The accepted 05.11 changes add consented Office table workflows for [Homogeneity of Variance](BESHStatNG_Help_MkDocs/docs/methods/homogeneity-of-variance.md) and [Symmetry](BESHStatNG_Help_MkDocs/docs/methods/symmetry.md), with passive geometry and the existing grouped input policies. The accepted [Paired T-test](BESHStatNG_Help_MkDocs/docs/methods/paired-t-tests.md) has physical-row alignment, complete-pair reports, and optional passive geometry of first-minus-second differences. [Spearman](BESHStatNG_Help_MkDocs/docs/methods/spearman-rank-correlation.md) uses the same paired source model and a consented table-only report. The [Wilcoxon candidate](BESHStatNG_Help_MkDocs/docs/methods/wilcoxon-signed-rank-test.md) reuses the ordered pair source and adds signed-rank inference, a qualified shift interval, and optional Sign Test and descriptives.

See the [development roadmap](planning/BESHStatNG_CrossPlatform_MasterPlan.md) and [verification status](#validation-and-numerical-checking). Published Windows release information is in [What's New](https://beshstat.eu/beshstatng/help/latest/whats-new/) and [Releases](https://github.com/PeterSlezak/BESHstatNG/releases).

## Support and links

- **Website:** https://beshstat.eu/
- **Download:** https://beshstat.eu/download/
- **Documentation:** https://beshstat.eu/beshstatng/help/latest/
- **Tutorials:** https://beshstat.eu/tutorials/
- **Validation:** https://beshstat.eu/validation/
- **Releases:** https://github.com/PeterSlezak/BESHstatNG/releases
- **Issues:** https://github.com/PeterSlezak/BESHstatNG/issues

## Additional screenshots

![BESHStatNG chart example](BESHStatNG_Help_MkDocs/docs/assets/images/120bulletchart/120bulletchart_output1.png)

### 3D scatter plot

![3D scatter plot example](BESHStatNG_Help_MkDocs/docs/assets/images/0113dscatterplot/0113dscatterplot_result.png)

![Animated 3D scatter plot example](BESHStatNG_Help_MkDocs/docs/assets/images/0113dscatterplot/0113dscatterplot_result_animation.gif)

## License

BESHStatNG is released under the [Apache License 2.0](LICENSE).

Windows data selection is documented in [the selection guide](BESHStatNG_Help_MkDocs/docs/data-selection.md#whole-columns-in-windows-dialogs). Developer review and owner native checks use the [whole-column checklist](docs/testing/windows-whole-column-owner-checklist.md); managed tests do not certify native Excel event capture or rendering.
