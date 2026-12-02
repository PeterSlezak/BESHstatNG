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

BESHStatNG is evolving toward a **portable statistical engine**, a common spreadsheet application layer and separate host integrations. The existing Windows ribbon, WinForms dialogs, native Excel charts, UDFs and MSI remain the **supported user product**. `BESHStat.Core` owns statistical and graphics calculations; `BESHStat.Excel.Common` owns validated spreadsheet inputs, typed analysis requests, output semantics and lifecycle contracts; Excel-DNA and Office.js perform their respective host-specific operations. Their .NET namespaces are now `BESHStatNG.Core` and `BESHStatNG.Excel.Common`; Windows retains `BESHStatNG`. The [namespace ownership and compatibility note](docs/architecture/portable-namespace-ownership.md) explains the intentional CLR source/binary change, unchanged assembly and worksheet identities, and managed verification and owner review status.

The independent Office.js/Blazor WebAssembly development host contains software-scope ANOVA/Kruskal–Wallis workflows for One-Way ANOVA and Kruskal–Wallis, including source capture, live results, post-hoc comparisons, guarded output, readback and fresh overwrite consent. Its four-tab task pane provides **Analysis, Options, Export Chart (not implemented), and Diagnostics / Log**, alongside a capability-aware Ribbon, Help, About, global p-value settings, and read-only worksheet-based model-specification previews. Other documented methods may appear as unavailable; **this is not a production Mac or Excel Online release**.

Source and ownership audits cover the accepted software scopes; they do not discharge stopped 04A.48's original source-census, scientific or native obligations. Migration work includes portable regression, survival, multivariate, SPC and PSM workflows; output semantics; ROC/Q–Q, box/histogram/violin, XYZ/scatter-matrix/3D coordinates; specialty-chart geometry; and comparison, agreement and Love-plot series preparation. **Windows continues to own native Excel charts, rendering, COM lifetimes and events.** Reusable Kaplan–Meier/Cox and SPC chart preparation is present in Core/Common and consumed by Windows; it does not supply an Office chart renderer. Subsequent Office method and chart exposure requires its own handlers, UI, rendering and host validation. LibreOffice remains an architectural possibility, not an implemented client.

## Major capabilities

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
- Multiple-comparison procedures including Fisher's LSD, Bonferroni, Tukey-Kramer, and Games-Howell
- Multiple-comparison confidence-interval plots
- Mann-Whitney, Wilcoxon signed-rank, Kruskal-Wallis, Friedman, Cochran's Q, and Skillings-Mack tests
- Spearman and Kendall rank correlation
- Hotelling's T-squared test
- Theil-Sen simple regression
- normality, variance-homogeneity, symmetry, and outlier diagnostics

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

Development migration acceptance is separate from scientific and native-host approval. Historical test failures and errors remain recorded, and compatibility snapshots do not establish independent statistical or Excel chart equivalence.

See the current public summary on the [Validation page](https://beshstat.eu/validation/).

## Installation

The recommended installation method is the signed MSI installer available from the BESHStatNG website or GitHub Releases.

1. Download the current installer from https://beshstat.eu/download/.
2. Close Excel before installation.
3. Run the `.msi` installer.
4. Start Excel and enable the add-in if prompted.

BESHStatNG provides separate builds for 32-bit and 64-bit Excel where applicable. From version 1.0.0 onward, the MSI installer is digitally signed; the signature can be inspected in **Properties → Digital Signatures** before installation.

## Cross-platform development status

The source includes two portable **.NET Standard 2.0** libraries, the supported Windows **.NET Framework 4.8** Excel-DNA host, a **.NET 10** Office.js/Blazor WebAssembly development host and a separate WebAssembly smoke/regression harness.

The Office development host implements typed, bounded workbook input; a method catalog and capability-limited Ribbon; runnable **One-Way ANOVA and Kruskal–Wallis**; grouped-column, grouped-row and long-format data; guarded existing/new-worksheet result writing; settings, Help, sanitized diagnostics and a read-only model/specification builder. Managed and simulated-host checks cover these scoped capabilities; current genuine Office-host confirmation is not established by this documentation reconciliation; the application is **not** a generally distributed Mac, Excel Online or Office desktop product. Its Chart Export tab is currently informational, New Workbook output is unavailable, and the broader documented method catalog does not imply executable Office support.

Cross-platform completion still requires reconciliation of deferred numerical/native issues, broader registered Office workflows, Office chart rendering/export, possible Office Custom Functions and explicit platform qualification. Portable plot calculations already extracted from Windows are **not** automatically available in the Office task pane. Local builds and simulated browser tests do not establish genuine Office-host, Mac or release-wide platform support; earlier owner statements remain separate historical evidence.

Consult [`BESHStat.OfficeAddin/README.md`](BESHStat.OfficeAddin/README.md), the [shared application layer](BESHStat.Excel.Common/README.md) and the [roadmap](planning/README.md) for current scope and development boundaries.

## Build from source

This repository includes the **Windows add-in**, two portable libraries, a production-oriented Office.js/WebAssembly development host, and an independent WebAssembly regression harness. For ordinary users, the [signed Windows installer](https://beshstat.eu/download/) is recommended instead of a source build.

### Windows add-in

- Windows with Microsoft Excel desktop (match the add-in build to Excel's 32-bit or 64-bit architecture)
- Visual Studio 2026 with .NET Framework 4.8 targeting support, .NET 10 SDK/workloads as applicable, and NuGet package restore
- Open `BESHStatNG.sln`, restore dependencies, and build `BESHStatNG` in the appropriate configuration.
- Run the applicable unit tests and real-Excel smoke tests before packaging. Windows installation packaging is maintained separately under [`BESHStatNG_Installer/`](BESHStatNG_Installer/README.md).

The portable libraries target **.NET Standard 2.0**; the modern test and WebAssembly projects target **.NET 10**. They can be built and tested separately with compatible SDKs. For example:

```powershell
dotnet test BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj -c Release
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Release
dotnet build BESHStat.WasmSmoke/BESHStat.WasmSmoke.csproj -c Release
dotnet build BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj -c Release
```

The legacy `BESHStatNG.Test` project targets .NET Framework 4.8 and is usually run from Visual Studio/Test Explorer on Windows. The Office.js project is under active development and separate from the WebAssembly regression harness; building either does **not** install a production Mac/Excel Online product. Consult the project-level README files for details.

## Repository structure

| Project / folder | Purpose | Maturity |
| --- | --- | --- |
| [`BESHstatNG/`](BESHstatNG/README.md) | Excel-DNA add-in, Ribbon/WinForms UI, worksheet functions, Excel COM integration and native charting | **Stable Windows host** |
| [`BESHStat.Core/`](BESHStat.Core/README.md) | Portable numerical, statistical and graphics calculation engine | Shared library under active development |
| [`BESHStat.Excel.Common/`](BESHStat.Excel.Common/README.md) | Host-neutral spreadsheet input, analysis orchestration and result contracts | Shared layer under active development |
| [`BESHStat.OfficeAddin/`](BESHStat.OfficeAddin/README.md) | Blazor WebAssembly/Office.js development host, four-tab workspace and Ribbon, settings, read-only builders and guarded ANOVA/KW writes | **Development host; owner-accepted scoped flows, not a released product** |
| [`BESHStat.WasmSmoke/`](BESHStat.WasmSmoke/README.md) | Independent Blazor WASM + Office.js compatibility and regression harness | **Experimental test harness** |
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

The **Windows Excel-DNA add-in remains the supported and distributed product**, with active updates to statistical methods, native Excel charts, documentation and numerical verification. The portable Core/Common projects and the Office.js/Blazor host form a **separate, actively validated cross-platform development path**. The Office prototype has advanced beyond connectivity demonstrations to real Excel Online acceptance of selected analysis, navigation and safe-write workflows, but **no general-availability Mac or Excel Online edition is released**.

The Windows migration audit and substantial Core/Common extraction have been accepted; the next planned implementation is reusable survival and SPC chart data, with later scientific/native reconciliation and additional Office workflows still subject to separate validation. The current [development roadmap](planning/BESHStatNG_CrossPlatform_MasterPlan.md) distinguishes accepted code from planned features and restricted release gates. Published Windows release information is in [What's New](https://beshstat.eu/beshstatng/help/latest/whats-new/) and [Releases](https://github.com/PeterSlezak/BESHstatNG/releases).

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
