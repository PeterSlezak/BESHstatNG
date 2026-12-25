# BESHStatNG

**Statistical analysis in Microsoft Excel for Windows.** Select worksheet data, fit a model or run a test, and put the results back into Excel as tables and editable charts. BESHStatNG is free and open source under the [Apache 2.0 license](LICENSE).

[Download for Windows](https://beshstat.eu/download/) · [What’s new](https://beshstat.eu/beshstatng/help/latest/whats-new/) · [User guide](https://beshstat.eu/beshstatng/help/latest/) · [Tutorials](https://beshstat.eu/tutorials/) · [Validation](https://beshstat.eu/validation/) · [Releases](https://github.com/PeterSlezak/BESHstatNG/releases)

| Where you work | What to use |
|---|---|
| Excel desktop on Windows | The signed Excel-DNA installer. Choose the build matching your **Excel** bitness. |
| Office development task pane | The [Office development project](BESHStat.OfficeAddin/README.md) is separate from the distributed Windows installer. |

## Get started

1. Close Excel, run the signed Windows installer and reopen Excel. Look for the **BESH Stat NG** ribbon tab.
2. Enter `Value` in A1 and the numbers 2, 4, 6, 8 and 10 in A2 through A6.
3. Choose **Analyse → Assumptions → Descriptive Statistics**. Select `A1:A6` with the header, or select `A2:A6` without it.
4. Send the report to **New Worksheet**. Check that the count is **5** and the mean is **6**.

For repeatable calculations in cells, use the [worksheet function cookbook](https://beshstat.eu/beshstatng/help/latest/udf/udf-cookbook/). The Windows add-in provides 274 worksheet functions, including model fitting, predictions, contrasts and chart data.

## Survival and longitudinal analysis

Choose **Analyse → Survival Analysis**. Start with the question you want to answer.

| Question | Method | What to look for |
|---|---|---|
| How does event-free survival change over time? | Kaplan-Meier Plot | Survival estimates, censoring and the step plot |
| Do groups differ in survival? | Logrank Test | A comparison of survival curves |
| How are predictors associated with the hazard? | Cox Regression | Hazard ratios, intervals, diagnostics and fitted survival |
| What is the probability of a particular event when another event can prevent it? | Aalen–Johansen | Cumulative incidence by cause and group, observed curves and optional Gray’s test |
| How do predictors relate to a selected cause’s cumulative incidence? | Fine–Gray Regression | Subdistribution hazard ratios, eligible coefficient inference and predicted incidence curves for selected profiles |

**Cox diagnostics.** The optional [proportional hazards test](BESHStatNG_Help_MkDocs/docs/methods/cox-regression.md#ph-assumption-tests) checks whether predictor effects vary over time. It uses the score and information approach of R’s `survival::cox.zph` with identity, log, rank and Kaplan–Meier time transformations. A small global p-value suggests that at least one effect may vary over time. Inspect the coefficient and term results for effects that warrant a closer look.

**Repeated observations.** Use mixed models for repeated measures (MMRM) and linear mixed models (LMM) for longitudinal data, or generalized estimating equations (GEE) for correlated responses. Check the reported covariance structure, convergence and availability of inference. Unsupported tests and intervals can be withheld even when estimates are available.

### Try a competing-risks example

Paste this tab-separated sample into cell A1 on an empty worksheet.

```text
ID	Time	Status	x
A	1	2	1
B	2	0	0
C	3	1	0
D	3	1	1
E	4	1	0
F	4	1	1
```

1. Open **Fine–Gray Regression**. Assign `Time`, `Status` and `ID` to their corresponding roles. Add `x` as a numeric predictor and include it in the model.
2. Discover the integer status codes. Set **0** as censoring and **1** as the target. Code **2** represents a competing event. Keep censoring pooled. A censoring group changes how censoring is estimated.
3. Fit the model. The coefficient for `x` is approximately **−0.46213** and the subdistribution hazard ratio is **0.62994**. This six-row example illustrates the calculation. It is too small for substantive conclusions.

For observed incidence, run **Aalen–Johansen** with the same time and status columns. Displaying only cause 1 still accounts for cause 2. Treating a competing event as ordinary censoring and subtracting Kaplan–Meier survival from one answers a different question.

## Selecting data and controlling report size

Windows dialogs that accept whole columns can use references such as `D:D` for time, `C:C` for status and `B:B` for group. Kaplan–Meier, log-rank and Aalen–Johansen share the same range handling. Check **Headers** and rediscover event codes after changing the status range or encoding.

Use **Settings → Cell limits** on Windows or **Options** in the Office development pane. Each limit applies across the analysis, including multiple ranges or result sheets.

| Setting | Windows default | Office development default | When the limit applies |
|---|---:|---:|---|
| Input | Unlimited | 100,000 cells | Review the smaller sample before calculation. A different sample can change the estimates and tests. |
| Output | Unlimited | 100,000 cells | Preview the part of the computed report that fits. Raise Output and publish again from the retained result. |

Headers and blank positions count. A cutoff can occur partway through a row. A record missing required fields at that boundary cannot be analysed as a complete observation. For example, 40,003 cells across four columns with one header row admit **9,999 complete observations** and three cells of the next row. If you need more observations, raise **Input** and rerun from the original selection. Raising **Output** alone only changes the report.

Check warnings and the proposed destination before writing. A shortened report can leave older cells beyond the cutoff intact. Use a new worksheet when you need a clean comparison. Excel grid, memory and method-specific limits still apply with Unlimited selected.

**Other settings.** Set a default significance level, random seed and p-value display precision. Supported reports keep the numeric p-value for calculations, even when a threshold such as `< 0.001` is displayed.

## Other Windows tools

| Area | Examples |
|---|---|
| Explore and compare | Descriptive statistics, normality and outlier tests, t-tests, ANOVA, repeated measures and multiple comparisons |
| Rank and categorical data | Mann–Whitney, Wilcoxon, Kruskal–Wallis, Friedman, Spearman, Kendall, contingency tables, Fisher and Mantel–Haenszel tests |
| Regression | Linear models, generalized linear models, binary, ordinal and multinomial models, negative binomial and zero-inflated Poisson regression |
| Agreement and study design | Bland–Altman, Deming, Passing–Bablok, kappa, concordance, intraclass correlation and sample-size planning |
| Multivariate and observational studies | PCA, factor and correspondence analysis, clustering, discriminant analysis, propensity-score matching and balance diagnostics |
| Quality and graphics | Control charts, process capability, ROC curves, Q–Q plots, histograms, violin plots, 3D scatter and specialized charts |

[Resampling methods](https://beshstat.eu/beshstatng/help/latest/methods/resampling/) include bootstrap, jackknife and permutation procedures where supported. Record the seed, analysis options, exclusions and installed version when sharing results.

### Selected charts

| Sankey diagram | Dumbbell plot |
|---|---|
| ![Flow widths connecting categories](BESHStatNG_Help_MkDocs/docs/assets/images/117sankey/117sankey_diagram1.png) | ![Paired values joined by group](BESHStatNG_Help_MkDocs/docs/assets/images/118dumbbellplot/118dumbbellplot_output.png) |

<details>
<summary>More examples from the Windows add-in</summary>

![Bullet chart with targets and performance bands](BESHStatNG_Help_MkDocs/docs/assets/images/120bulletchart/120bulletchart_output1.png)

![Cumulative distribution plot](BESHStatNG_Help_MkDocs/docs/assets/images/121cdfplot/121cdfplot_output1.png)

![Rotating three-dimensional scatter plot](BESHStatNG_Help_MkDocs/docs/assets/images/0113dscatterplot/0113dscatterplot_result_animation.gif)

</details>

## Verify a fresh checkout

Use Windows with the .NET SDK and runtime required by the test and Office projects, the matching `wasm-tools` workload, Visual Studio 2026 with MSBuild, the .NET Framework 4.8 targeting pack and Test Platform, Node.js, and Python 3.10+ with PyYAML. The strict Help builds need MkDocs Material. Scientific examples also use NumPy, SciPy, pandas and R with the packages listed by each example. Use a short clone path on Windows and enable repository-local Git long paths if required by historical test paths.

Run from the root of a fresh checkout. Put verification logs outside the clone.

```powershell
powershell -NoProfile -File scripts/verify-beshstatng.ps1 -Configuration Debug -VisualStudio 2026 -Legacy -Js -Wasm -PythonExe <python.exe> -ResultsDirectory <results>
```

The build checks and provisions the authenticated historical test inputs before Common and Windows test discovery. The tracked manifest maps every logical fixture path to hash-pinned bytes under `tests/verification-data`. It checks the SHA-256 and length before using an existing destination, and reports a mismatch without replacing that file. Move a conflicting generated fixture aside and retry. A missing or corrupt tracked payload requires a restored checkout of that path. The `.dna` file preserves its authenticated mixed line endings even when Git autocrlf changes. The preflight also checks its LF-normalized source hash.

For direct unfiltered tests use separate result directories or filenames. Invoke the Visual Studio developer shell for MSBuild and `vstest.console.exe`.

```powershell
dotnet test BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj -c Debug
dotnet test BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj -c Debug
dotnet test BESHStat.OfficeAddin/tests/OfficeAddin.Tests.csproj -c Debug
dotnet test tests/office-contracts/Execution/Execution.Tests.csproj -c Debug
dotnet build BESHStat.OfficeAddin/BESHStat.OfficeAddin.csproj -c Debug
msbuild BESHStatNG.Test/BESHStatNG.Tests.vbproj /t:Restore /p:RestorePackagesConfig=true "/p:SolutionDir=$($PWD.Path)/" /p:Configuration=Debug
msbuild BESHStatNG.Test/BESHStatNG.Tests.vbproj /t:Build /m /p:Configuration=Debug /p:PythonExe=<python.exe>
vstest.console.exe BESHStatNG.Test/bin/Debug/BESHStatNG.Test.dll
```

The Legacy restore uses the configured NuGet sources. It creates the repository-local `packages` directory and restores the SDK project references. Check `packages/ExcelDna.AddIn.1.9.0/build` for the imported props and targets. The Windows Debug build produces the 32-bit and 64-bit XLLs. The wrapper builds the Office WebAssembly project and runs the managed and Node suites. Browser integration uses [the Office development instructions](BESHStat.OfficeAddin/README.md).

For offline verification, use a configured local NuGet source containing the declared `.nupkg` files, including the Excel-DNA packages, or use `-NoRestore` after completing restore in that clone. A warmed package directory alone does not recreate project assets in a new clone. Use `NUGET_PACKAGES` and `NUGET_HTTP_CACHE_PATH` to select cache directories for a clean restore. If `vswhere` cannot find MSBuild, check the selected Visual Studio version and workloads. If `python` resolves to the Windows Store alias, supply `-PythonExe` with the interpreter from your verification environment.

Run the Help and catalog tests with `python -m unittest discover -s BESHStatNG_Help_MkDocs/tests` and `python -m unittest discover -s BESHstatNG/tools/tests`. From `BESHStatNG_Help_MkDocs`, build both editions with `python -m mkdocs build --strict -f mkdocs.latest.yml --site-dir <site>/latest` and `python -m mkdocs build --strict -f mkdocs.version.yml --site-dir <site>/v1.3.0.0`. Run `python tests/check_built_help.py --site-root <site>` on those outputs.

## Support

To [report a problem](https://github.com/PeterSlezak/BESHstatNG/issues/new/choose), include the BESHStatNG version, Excel version and bitness, operating system, selected method, settings and steps to reproduce it. Give the expected and actual results. Use a small synthetic example and remove confidential data from screenshots and logs.
