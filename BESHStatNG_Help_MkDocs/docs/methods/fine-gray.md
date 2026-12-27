# Fine–Gray subdistribution-hazard regression

How does a baseline predictor relate to the probability of relapse by a given day, when death before relapse can occur? A death before relapse is a **competing event** because it prevents relapse from being recorded as the first event. **Right censoring** means follow-up ended while the subject was event-free, so their later outcome is unknown. The **cumulative incidence function (CIF)** is the probability of a given first event by a stated time in the presence of the other causes.

Fine–Gray relates baseline predictors to the target event’s CIF through a proportional subdistribution-hazard model. Use it when you want adjusted associations or relapse probabilities at specific times for specified predictor values. For a descriptive probability with no regression adjustment, use [Aalen–Johansen](aalen-johansen.md).

## Example dataset

### Six subjects for checking the arithmetic

Paste the training data into **A1:D7**. The subjects start event-free at enrollment, **Time** is days since enrollment, and **Status** is 0 for censoring, 1 for relapse and 2 for death before relapse. **ID** is optional. **x** is a baseline predictor coded 0 or 1.

<pre><code>ID&#9;Time&#9;Status&#9;x
A&#9;1&#9;2&#9;1
B&#9;2&#9;0&#9;0
C&#9;3&#9;1&#9;0
D&#9;3&#9;1&#9;1
E&#9;4&#9;1&#9;0
F&#9;4&#9;1&#9;1
</code></pre>

[Training CSV](../assets/data/fine-gray-extension-hand-data.csv)

Paste the separate prediction profiles into **G1:H3**. Each profile is a set of predictor values for prediction. The column heading `x` must match the training predictor’s heading.

<pre><code>Profile&#9;x
P0&#9;0
P1&#9;1
</code></pre>

[Profile CSV](../assets/data/fine-gray-extension-hand-profiles.csv) · [Expected output CSV](../assets/data/fine-gray-extension-hand-expected.csv) · [Observed and fitted curve checks](../assets/data/fine-gray-extension-hand-curves.csv)

Keep expected results on a separate sheet for comparison. When building the model, select **D** for the training predictor. The identically named column H belongs only to the prediction range.

### 180 subjects for a multi-predictor workflow

Use the [180-subject training CSV](../assets/data/fine-gray-extension-worked-data.csv) on a fresh sheet. Use `time` as simulated follow-up in days, `status` as the first-event code, `id` as the optional ID, `x` and `z` as numeric baseline predictors, and `group` for the unadjusted comparison. Status 1 denotes relapse, 2 denotes death before relapse and 3 denotes a separate first event that prevents relapse. Status 0 is right censoring. For this run omit the profile range or make a separate range with both predictor headings. Compare with the [expected results CSV](../assets/data/fine-gray-extension-worked-expected.csv), which also shows the other causes’ Gray results from a separate cause-by-cause comparison. The Fine–Gray fit tests only its selected cause when Gray’s test is requested.

## Run the analysis

### Excel for Windows

1. On the **BESH Stat NG** ribbon choose **Analyse → Survival Analysis → Fine–Gray Regression**. On **Fine–Gray**, leave **Headers** checked for this sheet. On **Select Variables**, select the worksheet. Move column B to **Time** and C to **Event status** using their **>>** buttons. Move column D to **Predictor Variable(s)**.
2. On **Build Model**, select the training `x` in **Selected Variables** and click **Add >>**. Check **Selected Effects**. Moving `x` to the predictor list in step 1 makes it available for model building. This second step includes it in the fitted model. Use **Add as Categorical Factor >>** for a categorical main effect.
3. On **Fine–Gray**, set **Time unit** to `days` and optionally choose A under **Subject ID**. In the **Censoring group** list, select **Pooled (default)**. If a column was selected previously, **Use pooled** on **CIF and inference** restores this choice. With **Code type** set to **Integer**, choose **Discover status codes**. Check **Censor** for 0 and **Target** for 1. Keep 2 in the map as a competing cause. Enter informative labels.
4. Under **Prediction profiles**, select `G1:H3`. Enter `2 3 4 5` under **Horizons (space separated, blank = target times)**. Leave the field blank for a table at target-event days 3 and 4.
5. On **CIF and inference**, set **Coefficient confidence level (%)** to `95` for the worked check. For the unadjusted comparison, choose D under **Comparison group for Gray’s test and observed CIF** and select **Gray’s test**. For charts, select **Observed CIF by group** or **Fine–Gray predicted CIF by profile**, or both. The predicted chart needs the profile range. You can draw the observed chart without the test or leave the comparison group unassigned to show one pooled observed curve.
6. Choose **Fit**. A successful fit opens a new, unsaved workbook with **Data** first and **Fine-Gray Regression** open for review. In this example, **Data** contains all six subjects, with source row numbers 2 through 7. The report lists one censor, four target events and one competing event. Use **File → Save As** to keep the new workbook. **Interrupt** cancels a pending calculation.

### Office development task pane

1. Choose **Analyse → Survival Analysis → Fine–Gray regression**. Select `A1:D7` as the training rectangle, indicate that it includes headers, and validate. Assign **Time**, **Event status** and optional **Subject ID**. In **Censoring group**, choose **Pooled (default)**.
2. Under **Predictors**, check the training `x`. Leave **Categorical predictor** clear for this example. Set **Time unit** to `days`, then choose **Discover codes** under **Status codes**. Confirm **Censor** for 0 and **Target event** for 1. Leave 2 as a competing cause.
3. Select `G1:H3` as the **Profile range with text IDs in the first column** and enter `2 4 5` under **Reporting horizons separated by spaces (blank = target times)**. In **Comparison and inference**, enter `0.05` for the coefficient interval alpha. For the unadjusted comparison, turn on **Gray’s test for observed cumulative incidence** and select training `x` as the comparison group.
4. Under **Cumulative incidence charts**, select **Fine–Gray predicted CIF by profile** and, if desired, **Observed CIF by group**. Run and check the preview. The predicted lines jump at days 3 and 4 even with day 3 absent from the table. Day 5 is outside the observed follow-up and has no plotted value.
5. In **Write results**, choose and inspect the destination. When the required chart features and room for the linked data are available, the pane publishes an editable Excel XY chart. If a static worksheet image is offered, the pane inserts it only with your permission. You can publish the tables independently.

### Slovenské názvy v paneli Office

Vyberte **Fineova–Grayova regresia**. Priraďte **Stav udalosti**, zvoľte **Vyhľadať kódy**, potvrďte 0 ako **Cenzorovanie** a 1 ako **Cieľová udalosť**. V poli **Skupina cenzorovania** vyberte **Spoločne (predvolené)**. Stĺpec `x` použite ako prediktor, prípadne aj ako **Porovnávaciu skupinu pre Grayov test a pozorovanú CIF**. Predikčné profily zadajte samostatne a časy pre tabuľku oddeľte medzerami. V časti **Grafy kumulatívnej incidencie** vyberte **Predikovaná CIF podľa profilov (Fine–Gray)**, prípadne aj **Pozorovaná CIF podľa skupín**.

## Brief interpretation

With pooled censoring, the estimated coefficient for `x` is **−0.46213**, for a subdistribution hazard ratio (sHR) of **0.62994**. The 95% sHR interval is **0.19805 to 2.00365** and the two-sided Wald p-value is **0.43376**. The fitted day-4 relapse probabilities are **77.0%** for P0 and **60.4%** for P1. A report might say “In this illustration, the estimated subdistribution hazard ratio for relapse comparing \(x=1\) with \(x=0\) was 0.63 (95% CI 0.20–2.00). The corresponding fitted day-4 cumulative incidence was 60.4% and 77.0%, respectively.”

The interval is wide and spans one, with large decreases and increases both compatible with this approximation. An sHR of 0.63 refers to the relative subdistribution hazard. To compare absolute or relative risks, use the two fitted CIFs at a specified time. The six records illustrate the arithmetic and provide little information for substantive inference.

<a id="what-the-model-estimates"></a>

## When to use it

Use independent subjects with one row per person, fixed baseline predictors, a common event-free time origin and mutually exclusive first-event codes. Fine–Gray assumes proportional subdistribution hazards, an appropriate covariate specification, and independent censoring with adequate support in the population used to estimate censoring. Reliable inference also needs enough target events and predictor variation. A large number of subjects with very few target events can still produce a poor fit.

| Question about relapse | Method | Quantity |
|---|---|---|
| What is the observed probability of relapse by time \(t\), with death possible before relapse? | [Aalen–Johansen](aalen-johansen.md) | First-event probability by time |
| Do observed relapse CIFs differ across independent groups? | [Gray’s test](aalen-johansen.md#grays-test) | Unadjusted comparison of relapse curves |
| How do predictors relate to relapse incidence? | Fine–Gray regression | Subdistribution hazard ratios and model-based CIFs |
| How do predictors relate to the rate of relapse among subjects still free of either event? | [Cause-specific Cox regression](cox-regression.md) | Cause-specific hazard ratios |
| How long do subjects remain free of either event, or how does that survival differ across groups? | [Kaplan–Meier](kaplan-meier-plot.md) / [log-rank](logrank-test.md) | Event-free survival and its group comparison, with either event coded as a failure |

This workflow supports additive main effects, including treatment-coded factors. Use a design-specific method for delayed entry, interval censoring, time-varying predictors or effects, recurrent or multiple events per subject, case weights, correlated subjects or separate baseline hazards. The Fine–Gray workflow does not impute missing data or supply a proportionality test.

## Inputs and options

### Which column does what?

| Role | Effect of assigning it |
|---|---|
| Predictor | Estimates a regression coefficient. Numeric predictors use their supplied units. Categorical predictors use indicator columns relative to a reference level. |
| Censoring group | Estimates a separate censoring distribution for each level. The groups share one baseline and the same coefficients. The default **Pooled (default)** estimates a single distribution. |
| Comparison group for Gray’s test and observed CIF | Splits the retained subjects into groups for an unadjusted test and for observed curves. The comparison column can also be the predictor or censoring group. In the Office editor, a column assigned as **Censoring group** is unavailable in the predictor checklist. |
| Prediction profile | Supplies predictor values at which to evaluate the already fitted model. It does not contribute observations or define a censoring group. |

### Choices that affect the calculation or report

| Option | Default and what to change |
|---|---|
| Headers and training rows | Windows starts with **Headers** on. In Office select the matching header mode for the training rectangle. After **Reload Sheet Data**, a change of sheet or a change to the headers, check all roles and confirm the status map again. |
| Time and missing values | Times must be finite and nonnegative. `input units` is the default label. Enter `days` or another common unit without changing the numbers. **Skip missing rows** is on by default. It excludes the record jointly from fitting and censoring estimation if a selected training role is blank. Clear it to stop on missing records. Malformed values still require correction. |
| Subject ID | Leave unassigned or supply one nonblank unique ID per subject. Time, status, ID and other selected roles must refer to the same records. |
| Status map | **Integer** is the initial code type. Use one type throughout, either exact integers within \(\pm(2^{53}-1)\) or nonblank text codes of up to 128 characters. Text matching preserves case and spaces. Confirm exactly one censor and one target. Every other observed event code must be mapped as a competing cause. Rediscover after changing the status range, headers or code type. |
| Factor references | Blank uses the smallest retained numeric level for numeric factors and the first retained level for text factors. To override on Windows, enter the predictor’s worksheet column letter and reference value under **Factor references**, choosing **Numeric** for a numeric reference. In Office enter the value under the categorical predictor and select **Numeric reference** when appropriate. The level must occur among retained training rows. |
| Censoring group | Select a column if different censoring distributions are scientifically warranted. Each retained subject needs a group value. Check follow-up support in each level. Use **Pooled (default)** when a common censoring distribution is appropriate. |
| Confidence | Windows starts at one minus the global default alpha (95% for alpha 0.05) and accepts a percentage under **Coefficient confidence level (%)**. Office starts at alpha 0.05 and takes an alpha strictly between 0 and 1. These settings control eligible coefficient intervals and the report highlighting threshold. Numeric p-values use global display settings. |
| Comparison and charts | Gray’s test and both charts are off initially. Gray requires a comparison column with at least two observed groups and a valid group for each fitted subject. The observed chart accepts groups or the pooled cohort. The predicted chart requires profiles. |
| Profiles and horizons | The optional rectangle needs a header row, nonblank text in column one and headings matching fitted predictors. In Windows the text IDs must be unique. The Office pane allows repeated labels and identifies profiles by worksheet row. Use finite numeric values for continuous predictors and retained levels for categorical predictors. List finite nonnegative reporting horizons separated by spaces in the training time units. A blank field reports at all target-event times. |

For a text-coded version of the six-subject example, use `censored`, `relapse` and `death` in place of codes 0, 1 and 2. Replace the numeric `x` with `Control` and `Treated`, include `x` as a categorical effect and set `Control` as the reference. Use the same values in the profile range.

**Input** cell limits can shorten training, comparison or profile data. Review the retained records, especially a partial row at the cutoff. Approve **Analyze retained data** if the Office pane asks. **Output** limits clip the worksheet extract. In Office you can raise Output and choose **Write results** again from the retained fit. See [Global Settings](../global-settings.md#cell-limits).

## Mathematical details

<a id="risk-sets-and-interpretation"></a>

### Subdistribution hazard and censoring weights

Let \(F_k(t\mid x)=P(T\le t,J=k\mid x)\), with \(T\) the time to first event and \(k\) the target cause. The subdistribution hazard measures the instantaneous increase in this CIF per unit probability still free of the **target** event, including people who already had a competing event. In continuous time \(h_k^*(t\mid x)=F_k'(t\mid x)/(1-F_k(t\mid x))\) and

$$
h_k^*(t\mid x)=h_{k0}^*(t)\exp(x^\top\beta).
$$

For a one-unit increase in predictor \(x_m\), holding other predictors fixed, the sHR is \(\exp(\beta_m)\). For a treatment-coded category it compares that level with its reference. A cause-specific hazard conditions on being free of every event. The sHR concerns a different risk set and does not directly give a risk ratio, probability difference or causal effect.

Let \(T_i\) be subject \(i\)’s observed follow-up and \(g_i\) their censoring group. Estimate censoring survival \(\widehat G_g\) by a Kaplan–Meier product within each group (or in the whole cohort for pooled censoring). At each censor time multiply by \(1-c_g/Y_g\), where \(c_g\) is the censor count and \(Y_g\) the ordinary pre-time risk set. All events stop observation for this calculation. A left limit \(t-\) excludes censors exactly at \(t\). Let \(C(t)\) contain subjects who had a competing event strictly before \(t\). At a target time the weights are

$$
w_i(t)=
\begin{cases}
1, & T_i\ge t,\\
\widehat G_{g_i}(t-)/\widehat G_{g_i}(T_i-), & i\in C(t),\\
0, & \text{otherwise}.
\end{cases}
$$

Target events, competing events and censors tied at \(t\) are still observed at that time and get unit weight. Prior competitors remain in the denominator to represent people who can no longer relapse but are still free of relapse as a first event. A known zero censoring survival gives zero weight when the ratio is defined. A needed positive censoring tail beyond the group’s last observation is unsupported and can stop the fit. Check that the selected censoring groups represent the follow-up mechanism and have enough follow-up for the required comparisons.

### Fitting the model and predicting

Use the distinct target times \(t_j\). Let \(E_j\) be the subjects having the target event at that time and \(d_{kj}=|E_j|\). Define the denominator and normalized risk contributions as

$$
\begin{aligned}
D_j(\beta)&=\sum_i w_i(t_j)\exp(x_i^\top\beta),\\
p_{ij}&=\frac{w_i(t_j)\exp(x_i^\top\beta)}{D_j(\beta)},\\
\bar x_j&=\sum_i p_{ij}x_i.
\end{aligned}
$$

Breslow ties use one denominator for every target event in the block. The fitted log pseudo-partial likelihood, score and information are

$$
\ell(\beta)=\sum_j\left[\sum_{i\in E_j}x_i^\top\beta-d_{kj}\log D_j(\beta)\right],
$$

$$
\begin{aligned}
U(\beta)&=\sum_j\sum_{i\in E_j}(x_i-\bar x_j),\\
I(\beta)&=\sum_j d_{kj}V_j,\qquad
V_j=\sum_i p_{ij}v_{ij}v_{ij}^\top,
\end{aligned}
$$

Here \(v_{ij}=x_i-\bar x_j\) is the subject’s centered design vector. The fit seeks a finite solution with a small score and usable information in every fitted direction. Convergence indicates that the numerical fit met its stopping criteria. It does not establish that the model assumptions hold. The pseudo-likelihood describes fit under this risk weighting.

The **Baseline jump** is \(d_{kj}/D_j(\widehat\beta)\). Its sum through time \(t\) is \(\widehat H_{k0}(t)\), reported as **Cumulative baseline hazard**. The baseline uses zero for every numeric predictor and the reference level for every factor. Use a realistic profile if that design is outside the data range. Coefficients and hazard ratios refer to the supplied predictor units.

$$
\widehat F_k(t\mid x)=1-\exp\{-\widehat H_{k0}(t)\exp(x^\top\widehat\beta)\}.
$$

Predictions are right-continuous, including at a genuine target event at time zero. They are zero before the first target event within follow-up and unavailable beyond the last observation. Separate fits for different causes do not impose a joint probability constraint.

<a id="coefficient-inference-and-observed-comparisons"></a>

### Coefficient uncertainty

The **estimated-censoring sandwich** follows the `cmprsk` 2.2-12 convention for eligible fits. It uses individual score residuals and an adjustment for the censoring hazard estimated from the same data. To describe the calculation, evaluate \(p_{ij}\), \(\bar x_j\) and \(I\) at \(\widehat\beta\). The raw score residual for subject \(i\) is

$$
r_i=\sum_j(\mathbf 1_{i\in E_j}-d_{kj}p_{ij})(x_i-\bar x_j).
$$

For pooled censoring, let \(s\) run over distinct censor times, \(Y(s)\) be the ordinary pre-time risk count and \(c(s)\) the censor count. At each \(s\), the vector \(K(s)\) sums the weighted design contrasts of competitors strictly earlier than \(s\) over target blocks \(t_j\ge s\). Define the censoring residual at \(s\) as the subject’s observed censor indicator minus its expected censor increment while at risk.

$$
\begin{aligned}
K(s)&=\sum_{j:t_j\ge s}\sum_{i\in C(s)}d_{kj}p_{ij}v_{ij},\\
m_i(s)&=\mathbf 1_{T_i=s,\ i\text{ censored}}-
                \mathbf 1_{T_i\ge s}\frac{c(s)}{Y(s)},\\
\psi_i &= r_i+\sum_s\frac{K(s)}{Y(s)}m_i(s),\\
\widehat V &= I^{-1}\left(\sum_i\psi_i\psi_i^\top\right)I^{-1}.
\end{aligned}
$$

The inverse information matrix appears on both sides of the sum of the adjusted residual outer products. The adjustment uses the specified convention for censor ties. A competitor at the censor time is excluded from that time’s \(K(s)\). If censoring contributes no adjustment, the ordinary individual score residuals suffice. Covariances are reported in the original design units.

The standard error is \(SE_m=\sqrt{\widehat V_{mm}}\). The Wald statistic is \(z=\widehat\beta_m/SE_m\) with two-sided \(p=2\Phi(-|z|)\). At confidence level \(1-\alpha\), the coefficient interval is \(\widehat\beta_m\pm z_{1-\alpha/2}SE_m\). Exponentiate both endpoints for the sHR limits. These are large-sample approximations.

When separate censoring groups have a censor at or after a competing event within that group and by the last target time, the report withholds coefficient inference because the needed grouped censoring adjustment is outside the supported covariance. Valid coefficients, baseline and predictions can still be available. Grouped fits without such an adjustment can report inference if the covariance is estimable. Ill-conditioned or unrepresentable covariance and limits can also leave results unavailable. Baseline and prediction standard errors, intervals and bands are unavailable in all cases.

<a id="six-subject-worked-control"></a>

## Worked example with six subjects

Subject A has the competing event on day 1. At day 2, one of the five subjects still ordinarily at risk is censored. Before days 3 and 4 the censoring survival is \(1-1/5=4/5\). It was 1 just before A’s event, so A’s weight in both target blocks is \(4/5\).

Let \(r=\exp(\beta)\). At day 3 the ordinary risk set has two \(x=0\) and two \(x=1\) subjects. At day 4 it has one of each. A adds \((4/5)r\) on both days, so the denominators are \(2+(14/5)r\) and \(1+(9/5)r\). Each target block includes one event with \(x=1\) and one with \(x=0\). The score equation simplifies to

$$
\begin{gathered}
2-2\frac{(14/5)r}{2+(14/5)r}-2\frac{(9/5)r}{1+(9/5)r}=0,\\
63r^2=25.
\end{gathered}
$$

The positive root is \(5/\sqrt{63}\). Dividing the two events at each time by the fitted denominator gives the following baseline jumps.

| Check | Value |
|---|---:|
| Coefficient | −0.462129451 |
| sHR | 0.629940788 |
| Coefficient SE | 0.590368780 |
| Two-sided Wald p | 0.433755740 |
| 95% sHR interval | 0.198050942 to 2.003653164 |
| Baseline jump at day 3 | 0.531373033 |
| Baseline jump at day 4 | 0.937253933 |
| Cumulative baseline at day 4 | 1.468626967 |
| Day-4 CIF for P0 | 0.769758603 |
| Day-4 CIF for P1 | 0.603527275 |
| Gray’s test for comparison group `x` | χ² 0.477469412, df 1, p 0.489570810 |

Day 2 precedes the first target event, so both model-based predictions are zero. Day 5 is beyond the latest follow-up and has blank predictions. The pooled observed Aalen–Johansen relapse CIF is **5/6** by day 4. The cause-specific Cox coefficient with Breslow ties is **0** because the ordinary risk sets omit A and are balanced on `x` at both target times.

Gray’s test compares the groups’ observed cumulative incidence curves without adjusting for other predictors. The Wald test asks whether the coefficient of `x` is zero in the fitted Fine–Gray model. Here, `x` is the only predictor and has two levels. Under this model, a zero coefficient implies equal cumulative incidence curves. The tests use different statistics and variance estimates, so their p-values can differ.

### Read the larger example

With both numeric predictors and pooled censoring, the coefficients for `x` and `z` are approximately **0.115913** and **−0.000180**. With `group` as the comparison column, the relapse Gray test is **χ² = 6.988176, df = 2, p = 0.030376**. It compares observed relapse curves across North, East and West. If you also use `group` for censoring, the coefficients are about **0.117930** and **−0.001764**, and this fit withholds coefficient inference. The difference illustrates the censoring choice and does not establish that either specification is more appropriate for other data.

## Output tables and charts

### The Excel for Windows workbook

**Data** contains one row per fitted subject in the order used for analysis. **Row ID** is the original worksheet row number. **Subject ID**, if selected, is a separate column. Follow-up time uses the specified time unit, and event status retains the original code. The optional censoring and Gray comparison groups have separate headings. Missing records excluded from the fit, unrelated source columns and prediction profiles stay outside **Data**.

The predictor columns show the values used in the fit. When the model includes factors, columns beginning **Design:** show the fitted coding. For a numeric-only model, the predictor columns are also the design columns. Find factor reference levels and event code definitions in **Fine-Gray Regression**. Predictions and exclusions appear in the report.

Windows **Output** defaults to **Unlimited**. A saved finite limit applies to the whole workbook. Excel writes **Data** first, then the report in table order. If the limit shortens the output, review the first omitted sheet position and the cell counts before confirming. Fitted subject counts still describe the full analysis, even when **Data** ends mid-row. The charts are omitted from an extract. Increase **Output** in [Global settings](../global-settings.md#cell-limits) and choose **Fit** again to write more of the retained results. Save the workbook you want to keep. The source workbook stays unchanged.

In the Office development task pane, review the tables and requested chart previews, then choose a worksheet destination with **Write results**. The complete curve uses its own data. A large report can leave too few Output positions for linked chart data. Increasing Output or reviewing a different destination uses the retained fit.

| Report section, in order | What to read |
|---|---|
| Fine–Gray summary | Check fitted and excluded records, target cause, follow-up, units, censoring choice, convergence, effective information rank and inference availability. The pseudo-likelihood and iteration count describe the fit. Review the small-sample warning if present. |
| Event and censor codes, censoring distribution groups | Confirm each code, label and count. The censoring group counts correspond to the data used to estimate censoring distributions. |
| Fitted treatment contrasts | For categorical effects, check which level is the reference and which levels enter the design. |
| Fixed effects and subdistribution hazard ratios | Read the sHR per unit or relative to the reference, conditional on other predictors. Eligible fits include **SE(beta)**, **Wald z**, **Two-sided p**, and intervals on both scales. If covariance is unavailable the table can contain just coefficients and sHRs. |
| Coefficient covariance in original design units | Available with eligible inference. Diagonal elements are squared standard errors. Off-diagonal elements describe dependence between estimates. |
| Zero-design baseline at target failures | **Ordinarily at risk** counts subjects observed at that time. The **Weighted relative-hazard denominator** also includes weighted prior competitors. Read **Target failures**, **Baseline jump**, **Cumulative baseline hazard** and each block’s pseudo-likelihood contribution. |
| Predicted cumulative incidence | For each profile and horizon, read the linear predictor, cumulative incidence and availability. A blank outside support is unavailable. A numeric zero before target events is valid. |
| Exclusions and optional comparison | Review excluded rows and missing roles. When Gray’s test was requested, check its statistic, df, p-value, availability and the group counts for the selected cause. |

**Observed CIF by group** draws Aalen–Johansen steps for the retained regression cohort, with each group’s line ending at its last follow-up. **Fine–Gray predicted CIF by profile** draws fitted steps at the target-event times up to the cohort’s last follow-up. Both start at zero before the first jump. The predicted chart uses the full fitted time grid even when the table requests only a few horizons. Curve uncertainty bands are unavailable.

If the summary withholds the coefficient covariance, report eligible point estimates and the reason intervals are unavailable. A blank p-value is unavailable, rather than evidence for a p-value of zero.

## Practical troubleshooting

| Symptom | Likely cause and action |
|---|---|
| No target events | Check which code is marked **Target**, the selected range and the retained status counts. With no target events use a descriptive report for the observed sample. |
| Status discovery or confirmation fails | Check cell types, missing values and exact text. Rediscover and confirm after changing ranges or header settings. Keep all observed competing codes in the map. |
| The predictor is missing from the fit | Check **Selected Effects** and the worksheet column letter in Windows, or the predictor checkbox in Office. Review exclusions and verify variation among retained subjects. |
| A profile is rejected | Include headers matching the original predictor names and all fitted predictor columns. Check the text ID, numeric cells and whether each supplied factor level occurred in training. |
| Censoring support is inadequate | Inspect censoring and competing-event times in each selected level. Use pooling only if a common censoring distribution is justified. Otherwise reconsider the estimable follow-up and study design. |
| Rank loss, monotone likelihood or nonconvergence | Check constant or redundant predictors, sparse factor levels and whether a level nearly determines target occurrence. Reconsider model complexity and data support before interpreting coefficients. A refused fit provides a reason in place of fitted tables. |
| The expected table is incomplete | Check the selected horizons and **Output** limit. Review training and profile counts for an **Input** cutoff before rerunning. |

## Reproduce the example

Save the six-subject training and profile CSVs in one folder. Use R with **cmprsk** and **survival**. The confidence interval below comes from the estimated-censoring covariance. The baseline check uses the reported Breslow jumps.

~~~r
d <- read.csv("fine-gray-extension-hand-data.csv")
profiles <- read.csv("fine-gray-extension-hand-profiles.csv")
fit <- cmprsk::crr(d$Time, d$Status, cov1 = as.matrix(d["x"]),
                   failcode = 1, cencode = 0, gtol = 1e-10)
b <- unname(fit$coef[1])
se <- sqrt(fit$var[1, 1])
print(c(beta = b, sHR = exp(b), SE = se, p = 2 * pnorm(-abs(b / se))))
print(exp(b + c(-1, 1) * qnorm(0.975) * se))
print(data.frame(Time = fit$uftime, Jump = fit$bfitj))
print(data.frame(Profile = profiles$Profile,
                 CIF4 = -expm1(-sum(fit$bfitj) * exp(profiles$x * b))))
print(cmprsk::cuminc(d$Time, d$Status, d$x, cencode = 0, rho = 0)$Tests)
print(coef(survival::coxph(survival::Surv(Time, Status == 1) ~ x,
                           data = d, ties = "breslow")))
~~~

- The [standalone R example](../assets/data/fine-gray-worked.R) uses **cmprsk** and **survival**. The [standalone Python example](../assets/data/fine-gray-worked.py) uses the standard library.
- For the extended comparisons, save the [R reference](../assets/data/fine-gray-extension-reference.R) and [Python reference](../assets/data/fine-gray-extension-reference.py). Run R first to produce the input and comparison tables, then run Python against that output folder. The R script accepts an optional first argument for the R library path and a second for the output directory. With no arguments it writes to `fine-gray-reference`. The Python script requires **NumPy** and **SciPy** and accepts that directory as its argument.
- The standalone examples also show the effect of adding 200 to both training and profile `x`. Matched predictions, coefficient and sHR stay the same. The zero-design baseline changes because an input value of zero now denotes a different profile.

## References

- Fine JP, Gray RJ. A proportional hazards model for the subdistribution of a competing risk. *Journal of the American Statistical Association*. 1999, 94(446), 496–509. [Article](https://doi.org/10.1080/01621459.1999.10474144)
- Gray RJ. A class of K-sample tests for comparing the cumulative incidence of a competing risk. *Annals of Statistics*. 1988, 16(3), 1141–1154. [Article](https://doi.org/10.1214/aos/1176350951)
- R documentation. [cmprsk::crr and predict.crr](https://cran.r-project.org/web/packages/cmprsk/refman/cmprsk.html#crr) · [survival::coxph](https://stat.ethz.ch/R-manual/R-devel/library/survival/html/coxph.html)

## Related methods

[Aalen–Johansen and Gray’s test](aalen-johansen.md) · [Cox regression](cox-regression.md) · [Kaplan–Meier plot](kaplan-meier-plot.md) · [Log-rank test](logrank-test.md)
