# Aalen–Johansen cumulative incidence

What is the probability of relapse by day 4 when death before relapse can occur? A death before relapse is a **competing event** because it prevents relapse from being recorded as the first event. **Right censoring** means follow-up stopped while the person was still event-free, so their subsequent outcome is unknown. The **cumulative incidence function (CIF)** is the probability of experiencing a specified first event by a given time in the presence of the other causes.

Aalen–Johansen estimates this probability directly from observed first events and follow-up. Use it to describe the probability of relapse in one cohort or in each of several groups. Use **Gray’s test** for an unadjusted comparison of those group curves, or [Fine–Gray regression](fine-gray.md) to relate relapse incidence to predictors.

## Example dataset

Paste the block into **A1:C11**. All ten synthetic subjects start event-free at enrollment (day 0). **Time** is days from enrollment to first event or last known event-free follow-up. **Status** is 0 for censoring, 1 for relapse and 2 for death before relapse. **ID** is optional. This dataset has no comparison groups.

<pre><code>ID&#9;Time&#9;Status
S01&#9;0&#9;0
S02&#9;1&#9;1
S03&#9;1&#9;2
S04&#9;1&#9;0
S05&#9;2&#9;0
S06&#9;3&#9;1
S07&#9;3&#9;1
S08&#9;3&#9;2
S09&#9;4&#9;2
S10&#9;4&#9;0
</code></pre>

[Excel-ready CSV](../assets/data/aalen-johansen-worked-data.csv) · [R audit](../assets/data/aalen-johansen-worked.R) · [Python audit](../assets/data/aalen-johansen-worked.py)

## Run the analysis

### Excel for Windows

1. On the **BESH Stat NG** ribbon choose **Analyse → Survival Analysis → Aalen–Johansen**. On **Input**, select **Survival Times** `B1:B11` and **Event status** `C1:C11`. Leave **Group ID (Optional)** empty for the pooled curve.
2. Under **Output**, choose **New Worksheet**. You can also choose **New Workbook**, or choose **Output Range** and specify the starting cell for the report. Check that the destination has room for the tables.
3. On **Aalen–Johansen**, keep **Headers** checked, set **Units** to `days` and optionally select `A1:A11` under **Subject ID**. With **Code type** set to **Integer**, choose **Discover codes**. In the **Status map**, check **Censor** for 0 and **Show CIF** for both 1 and 2. Enter labels such as Relapse and Death before relapse.
4. Select **Observed CIF by group** for an editable Excel step chart. With no group selection, it shows one pooled curve per displayed cause. Leave **Gray’s test by Group ID** off for this sheet. Choose **Compute** and review the counts and probabilities.
5. For a group comparison, use the [six-subject example](fine-gray.md#example-dataset) on a separate sheet. Use its time and status columns and select the training `x` column under **Group ID (Optional)**. Map the same three codes, show cause 1 and select **Gray’s test by Group ID**. The resulting comparison is described under [Gray’s test](#grays-test).

### Office development task pane

1. Choose **Analyse → Survival Analysis → Aalen–Johansen**. Select the rectangle `A1:C11`, indicate that it includes headers and validate the selection. Assign **Time**, **Event status** and optionally **Subject ID**. Leave **Descriptive group** empty for the ten-subject example.
2. Set **Time unit** to `days`. Use **Discover codes** or add the entries under **Status codes**. Confirm **Censor** for 0 and **Show incidence** for 1 and 2. For the six-subject example, include `x` in the rectangle, assign it to **Descriptive group**, and turn on **Gray’s test for observed cumulative incidence**.
3. Under **Cumulative incidence charts**, select **Observed CIF by group**. Run the analysis and check the preview. At day 4 the two cause curves reach (19/45). The day 1 and day 3 jumps occur at the same numeric positions on both lines.
4. Choose the worksheet destination and inspect **Write results**. When the destination supports the required chart features and has room for the linked data, the result is an editable Excel XY chart. If the pane offers a worksheet image, it inserts a static copy only with your permission. You can publish the tables independently.

### Slovenské názvy v paneli Office

Vyberte **Aalenov–Johansenov odhad**. Priraďte čas, **Stav udalosti** a podľa potreby **Identifikátor subjektu** alebo **Opisnú skupinu**. V časti **Kódy stavov** použite **Vyhľadať kódy**, označte 0 ako **Cenzorovanie** a pri kódoch 1 a 2 vyberte **Zobraziť incidenciu**. Graf zapnete voľbou **Pozorovaná CIF podľa skupín**. Pri porovnaní skupín zvoľte **Grayov test pozorovanej kumulatívnej incidencie**.

## Brief interpretation

The estimated probability of relapse by day 4 is **19/45 = 42.2%**, and the probability of death before relapse is also **42.2%**. The estimated probability of remaining free of either event is **7/45 = 15.6%**. These estimates account for follow-up that ended early. For example, you could report “In this illustration, the estimated four-day cumulative incidence of relapse was 42.2%, accounting for death before relapse as a competing event.”

Censoring the deaths and reporting one minus Kaplan–Meier survival gives **7/15 = 46.7%**. That is a net-risk calculation based on the relapse hazard. It answers a different question from the probability of relapse in the presence of death. Clearing **Show CIF** for death still yields **42.2%** for relapse.

## When to use it

Use independent subjects with one record per person, a common event-free time origin and mutually exclusive first-event codes. For each group, people lost to follow-up should have the same future event process as those still followed at comparable times. Small groups, few events or little late follow-up make step heights and tail estimates sensitive to individual observations. The charts end at each group’s last observed time.

| Research question about relapse | Method | Quantity |
|---|---|---|
| What is the probability of relapse by time \(t\), with death possible before relapse? | Aalen–Johansen | Observed first-event probability by time |
| Do observed relapse probabilities differ across groups? | Gray’s test | Unadjusted comparison of entire relapse CIFs |
| How do baseline predictors relate to relapse incidence? | [Fine–Gray regression](fine-gray.md) | Subdistribution hazard ratios and model-based CIFs |
| How do predictors relate to the instantaneous rate of relapse among people still free of either event? | [Cause-specific Cox regression](cox-regression.md) | Cause-specific hazard ratios |
| How long do people stay free of either event, or how does that survival differ across groups? | [Kaplan–Meier](kaplan-meier-plot.md) / [log-rank](logrank-test.md) | Survival and its group comparison, with either event coded as a failure |

This workflow accepts right-censored first-event data. Use a method designed for delayed entry, interval censoring, recurrent events, arbitrary state transitions, clustered observations or weighted data if those are part of your study. Missing values are handled as described below, without imputation.

## Inputs and codes

| Setting | Default and what to check |
|---|---|
| Time and alignment | Use finite, nonnegative numbers in a common unit. Keep all selected ranges on the same worksheet rows. In Windows you can select whole columns, such as `B:B` for time and `C:C` for status. Keep unrelated entries out of the selected columns and set **Headers** to match. |
| Headers and units | Windows **Headers** starts checked. Include the headings in the selected ranges or clear it for data-only ranges. In Office use the selection’s header setting. **Units** / **Time unit** starts as `input units` and sets a label. It does not convert values. |
| Missing values | **Skip missing** is on by default. A blank required time, status or selected ID/group excludes the whole row. Clear the setting to stop on missing data. Correct invalid values even when another field in the same row is blank. |
| Subject ID and group | Both are optional. Supply a unique nonblank ID per subject throughout the selection when using **Subject ID**. A group column needs a valid value for each retained subject. Groups share the status dictionary and get separate risk sets. To pool, leave the group unassigned and recompute with a single risk set. An average of group curves generally differs from that pooled estimate. |
| Code type | Start with **Integer** for exact integer codes. Use **Text** for nonblank text codes of up to 128 characters. Use one type across the map and status column. Text matching preserves case and spaces. Numeric and text versions of the same digits are distinct. Integer codes must be within \(\pm(2^{53}-1)\) and must be entered exactly in Excel. |
| Status map | Confirm exactly one **Censor** code and at least one cause to show. Zero can be an event when another code represents censoring. Give causes distinct labels after trimming spaces and ignoring letter case. Unknown codes stop the calculation. Enter a known but absent cause in an extra map row. Its CIF is zero over the observed support, including in an all-censored sample. |
| Show CIF | Select which cause results to display. All event causes, including undisplayed ones, enter event-free survival and the risk sets. |
| Gray’s test and chart | Both start off. The test needs a group column and enough information to estimate its covariance. The optional observed chart works with or without groups and independently of the test. |

Rediscover codes and confirm the role assignments after changing the status range, headers or code type. Review the map even when rediscovery on the same selection retains confirmed roles and manually entered codes.

**Input** cell limits can shorten the data used for every calculation. In Office, review and approve **Analyze retained data** if offered. **Output** limits shorten the worksheet extract from the completed calculation. Raise Input and recompute to change the cohort. Raise Output and publish the result again to recover clipped columns or tables. See [Global Settings](../global-settings.md#cell-limits).

<a id="what-the-estimate-means"></a>

## Mathematical details

Let \(T\) be time to the first event and \(J\) its cause. The population probabilities are \(F_k(t)=P(T\le t,J=k)\) for cause \(k\) and \(S(t)=P(T>t)\) for event-free survival.

At each distinct observed time \(t_j\), \(Y_j\) is **At risk** immediately before the time, \(d_{kj}\) is the count of cause \(k\), \(d_j=\sum_k d_{kj}\) is **Failures**, and \(c_j\) is **Censors**. Start with survival 1 and every CIF 0. The contribution for cause \(k\) is the fraction failing from that cause among those at risk, multiplied by the probability of reaching that time event-free.

$$
\begin{aligned}
\Delta\widehat F_k(t_j)&=\widehat S(t_j-)\frac{d_{kj}}{Y_j},\\
\widehat F_k(t)&=\sum_{t_j\le t}\Delta\widehat F_k(t_j).
\end{aligned}
$$

All events reduce survival, and all events and censors leave before the next risk set.

$$
\begin{aligned}
\widehat S(t_j)&=\widehat S(t_j-)\left(1-\frac{d_j}{Y_j}\right),\\
Y_{j+1}&=Y_j-d_j-c_j.
\end{aligned}
$$

Use the same pre-time denominator for all events and censors tied at a time, including at zero. A censor-only time changes the next risk set but leaves all probabilities unchanged. The reported estimates are right-continuous, so the value exactly at a time includes that time’s jump. The last block can exhaust the risk set while leaving positive estimated survival if some of those subjects were censored.

At each block the decrease in survival equals the sum of the CIF increments. Thus survival plus **all** cause probabilities sums to one, up to rounding. With one event cause the CIF is \(1-\widehat S_{\rm KM}(t)\).

## Worked example

| Day | At risk | Relapse | Death | Censors | Survival after | Relapse CIF | Death CIF |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 0 | 10 | 0 | 0 | 1 | 1 | 0 | 0 |
| 1 | 9 | 1 | 1 | 1 | 7/9 | 1/9 | 1/9 |
| 2 | 6 | 0 | 0 | 1 | 7/9 | 1/9 | 1/9 |
| 3 | 5 | 2 | 1 | 0 | 14/45 | 19/45 | 12/45 |
| 4 | 2 | 0 | 1 | 1 | 7/45 | 19/45 | 19/45 |

At day 3, five subjects are still at risk and pre-time survival is \(7/9\). The two relapses contribute \((7/9)(2/5)=14/45\). Added to \(1/9=5/45\), that gives **19/45**. The one death contributes \(7/45\). Survival falls to \((7/9)(1-3/5)=14/45\) and two subjects remain at risk. Day 4 transfers another \(7/45\) to death and leaves no subjects under follow-up. If deaths are recoded as censored, the relapse-only Kaplan–Meier complement is \(1-(8/9)(3/5)=7/15\).

### Gray’s test

The null hypothesis is that the selected cause has the same CIF across \(K\) independent groups. BESHStatNG uses the unstratified test with \(\rho=0\), so the time weight is one. The modified risk sets still matter. Prior competing events enter through the probability of remaining free of the **target** event, whereas an ordinary log-rank test works with the event-free risk process.

For group \(g\) at block \(j\), let \(S_g^-\) and \(F_g^-\) be the pre-time Aalen–Johansen survival and target CIF, \(Y_g\) the ordinary risk count, \(d_g\) the target count and \(e_g\) the combined competing-event count. Suppress \(j\) in these quantities for readability. Define \(q_g=Y_g/S_g^-\) while \(Y_g>0\), and \(q_g=0\) otherwise. The modified risk is \(R_g=q_g(1-F_g^-)\). With \(d=\sum_g d_g\), the score for group \(g\) adds the observed minus expected target count at each block.

$$
U_g=\sum_j\left(d_g-d\frac{R_g}{\sum_h R_h}\right).
$$

The covariance accounts for estimation of the risk process and for ties. For each failure block use \(Q=\sum_g q_g\), null CIF jump \(a=d/Q\), and pooled null CIF \(B_j=\sum_{\ell\le j}a_\ell\). Define the partition matrix \(P_{hg}=q_h(\mathbf 1_{h=g}-q_g/Q)\), and let \(A_j=\sum_{\ell\le j} P_\ell a_\ell/(1-B_{\ell-1})\) accumulate the target jumps (zero contributions at blocks without targets). For a group at risk define \(b_g=(1-B_j)/S_g^+\) if post-time survival \(S_g^+>0\), or zero otherwise, and \(L_g=(A_{\rm last}-A_j)_{\cdot g}\).

Each group at risk contributes outer products to \(V\). The target vector is \(v_g=P_{\cdot g}+(1-b_g)L_g\), with weight \(a/q_g\) times \((Q S_g^- - d)/(Q S_g^- - 1)\) for \(d>1\), or just \(a/q_g\) for \(d=1\). There is no target contribution when \(d=0\). If \(e_g>0\) and \(S_g^+>0\), the competing-event vector is \(b_g L_g\) with weight \(e_g/q_g^2\) multiplied by \((Y_g-e_g)/(Y_g-1)\) for \(e_g>1\). These adjustments use pre-block counts for ties and the post-block probabilities for the covariance.

The scores sum to zero. Drop one redundant group component and use the matching covariance submatrix \(V_*\). The statistic \(U_*^\top V_*^{-1}U_*\) has an asymptotic chi-square reference with \(K-1\) degrees of freedom when the contrasts are estimable. A comparison can be unavailable with only one observed group, no target events, or a singular or poorly determined covariance. The test allows up to 32 observed groups, with an additional limit depending on the number of times and groups.

Using the six-subject Fine–Gray training data and `x` as group gives day-4 relapse CIFs of **1** for `x=0` and **2/3** for `x=1`. The unadjusted Gray result for relapse is **χ² = 0.477469412, df = 1, p = 0.489570810**. The sample is useful for checking the calculation and too small to draw a reliable group conclusion. One test is reported per displayed cause. If you assess several causes, plan how to handle multiplicity, for example by pre-specifying the primary cause or adjusting across the tests. The p-value compares curves across time. It does not test the difference at day 4 alone.

## Output

| Report section | What to read |
|---|---|
| Aalen–Johansen summary | Check selected, retained and excluded records and the time unit. In the example all ten subjects are retained. The initial state precedes any observation at time zero. |
| Censor and cause codes | **Source code** is the worksheet value. Use the label and status index to identify each cause. **Display position** is blank for the censor and for undisplayed causes. **Observed subjects** can legitimately be zero. |
| Samples by group | **Subjects**, **Failures** and **Censors** describe each group, or the pooled cohort. Failures count events of all causes. |
| Risk sets and right-continuous probabilities | Each row is a group and observed time. **Survival before** and **Survival after** straddle the block. Each displayed cause shows its failure count, increment and cumulative incidence. The probabilities are on the 0–1 scale. |
| Rows excluded for missing input | When present, use the worksheet row and missing roles to audit the exclusion. |
| Gray’s test and comparison counts | When requested, read the statistic, degrees of freedom, p-value and availability for each cause. Check group subject, target, competing-event and censor counts. The p-value display follows the global settings. |

The chart starts at zero before the first block, jumps vertically at times with the displayed event, and stays flat between jumps. Read the height just after a step. Each line ends at the last follow-up for its group. An ending flat segment can simply indicate limited follow-up. Curve standard errors, intervals and confidence bands are unavailable. Gray’s test uses its own group-score covariance and can report a p-value even though there are no curve intervals.

If the test is unavailable, check the group counts and reason, and report the descriptive CIFs with their follow-up limits. A blank test result is unavailable. A curve value of zero is a probability estimate.

## Practical troubleshooting

| Symptom | Likely cause and action |
|---|---|
| Times or subjects appear to be missing | Check the selected range, header setting, excluded rows and **Input** limit. Keep all roles aligned. |
| The map rejects an apparently valid code | Check the cell type, capitalisation and spaces. Rediscover codes after editing the data, then confirm **Censor** and **Show CIF**. |
| The grouped comparison is unavailable | Check that every retained subject has a group and at least two groups remain. Review target counts and follow-up before interpreting the curves. |
| The last table is cut off | Raise **Output** and write the result again. Use a new worksheet if the destination contains older results. |
| A cause is missing or never jumps | Check **Show CIF** and the status counts. A known cause with no observed events has a zero CIF. A hidden cause still reduces survival. |

## Reproduce the example

Save the ten-subject CSV in your working folder. In R, use **survival** and place the censor level first so the two remaining levels are treated as first-event states. `timefix = FALSE` preserves distinct observed times.

~~~r
library(survival)
d <- read.csv("aalen-johansen-worked-data.csv")
d$Event <- factor(d$Status, levels = c(0, 1, 2))
fit <- survfit(Surv(Time, Event, type = "mstate") ~ 1, data = d,
               timefix = FALSE, se.fit = FALSE, conf.type = "none")
print(data.frame(Time = fit$time, fit$pstate))
stopifnot(isTRUE(all.equal(unname(tail(fit$pstate, 1)[1, ]),
                           c(7, 19, 19) / 45)))
~~~

For the group test, save the [six-subject training CSV](../assets/data/fine-gray-extension-hand-data.csv) and run the following with **cmprsk**.

~~~r
g <- read.csv("fine-gray-extension-hand-data.csv")
cmprsk::cuminc(g$Time, g$Status, group = g$x, cencode = 0, rho = 0)$Tests
~~~

The [standalone R audit](../assets/data/aalen-johansen-worked.R) requires **survival**. The [Python audit](../assets/data/aalen-johansen-worked.py) uses the standard library. Both can run on their own and accept `--tsv` to print the input.

## References

- Aalen OO, Johansen S. An empirical transition matrix for non-homogeneous Markov chains based on censored observations. *Scandinavian Journal of Statistics*. 1978, 5(3), 141–150. [Article](https://www.jstor.org/stable/4615704)
- Gray RJ. A class of K-sample tests for comparing the cumulative incidence of a competing risk. *Annals of Statistics*. 1988, 16(3), 1141–1154. [Article](https://doi.org/10.1214/aos/1176350951)
- R documentation. [survival::Surv](https://stat.ethz.ch/R-manual/R-devel/library/survival/html/Surv.html) · [survival::survfit](https://stat.ethz.ch/R-manual/R-devel/library/survival/html/survfit.formula.html) · [cmprsk::cuminc](https://cran.r-project.org/web/packages/cmprsk/refman/cmprsk.html#cuminc)

## Related methods

[Fine–Gray regression](fine-gray.md) · [Cox regression](cox-regression.md) · [Kaplan–Meier plot](kaplan-meier-plot.md) · [Log-rank test](logrank-test.md)
