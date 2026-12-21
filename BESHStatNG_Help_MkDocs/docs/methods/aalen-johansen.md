# Aalen–Johansen cumulative incidence

The portable point estimator is under software-owner review. Windows and Office tabular access is scheduled for 07.10. Curve rendering is scheduled separately for 10.04.

## What the estimate means

The cumulative incidence function (CIF) for cause $k$ estimates the probability of experiencing that cause as the **first** event by time $t$ in the presence of the other causes. Each subject starts event-free at the same origin. Each record supplies one follow-up time and either a first event or right censoring. The interpretation assumes independent subjects and non-informative censoring within each group. In particular, future event occurrence and cause among people still followed should represent those censored at comparable times.

The same risk set serves every failure and censor at a tied time. For $Y$ subjects at risk, $d_k$ first events for cause $k$ and $d$ first events of any cause, the incidence increment is $S_{\text{before}}d_k/Y$. Event-free survival becomes $S_{\text{before}}(Y-d)/Y$. All failures and censors at that time are then removed. A censor-only time leaves every probability unchanged. Survival plus the full set of incidences sums to one up to floating-point rounding.

Treating a competing event as censored in Kaplan–Meier estimates a different quantity. The observed-world cause-specific risk uses the event-free survival from **all** failures, including competing causes. With one cause, the CIF reduces to one minus Kaplan–Meier survival.

## Inputs and codes

Time is a finite nonnegative number in a common unit. A status map declares the censor code and at least one cause. Use either numeric integer codes in the inclusive range $[-(2^{53}-1),2^{53}-1]$ or nonblank text codes of up to 128 characters throughout a map. Numeric zero has one identity and may be an event when a different code is assigned to censoring. For example, a map could use `8` for censoring, `0` for one event and `-20` for another. Text codes are ordinal and case-sensitive, with spaces retained. A numeric cell and text containing the same digits are distinct types. Cause labels must be distinct after trimming and case-insensitive comparison.

Unknown codes are errors. A declared cause with no observed events has a zero CIF, including in an all-censored sample. A display subset changes which cause columns appear. All declared causes still enter the computation. Each group uses its own risk sets and the same status dictionary. A pooled curve comes from one risk process over the pooled observations.

When supplied, a subject ID must be unique across the full selection. Selected columns must align on their physical rows. The caller specifies whether headers are present and whether blank selected roles exclude a row or cause an error. Invalid times and statuses cause an error even if another field is blank. The design supports one first event per subject with right censoring. It excludes delayed entry, recurrent events, arbitrary transitions, other censoring types, weights and imputation.

## Worked example

Map status `0` to censoring and statuses `1` and `2` to distinct causes. The identifiers below are synthetic. Download the [R example](../assets/data/aalen-johansen-worked.R) or the [Python example](../assets/data/aalen-johansen-worked.py). Both print the audit; pass `--tsv` to either example to print the input.

```text
ID	Time	Status
S01	0	0
S02	1	1
S03	1	2
S04	1	0
S05	2	0
S06	3	1
S07	3	1
S08	3	2
S09	4	2
S10	4	0
```

| Time | At risk | Cause 1 | Cause 2 | Censored | Survival after | Cause 1 CIF | Cause 2 CIF |
|---:|---:|---:|---:|---:|---:|---:|---:|
| 0 | 10 | 0 | 0 | 1 | 1 | 0 | 0 |
| 1 | 9 | 1 | 1 | 1 | 7/9 | 1/9 | 1/9 |
| 2 | 6 | 0 | 0 | 1 | 7/9 | 1/9 | 1/9 |
| 3 | 5 | 2 | 1 | 0 | 14/45 | 19/45 | 12/45 |
| 4 | 2 | 0 | 1 | 1 | 7/45 | 19/45 | 19/45 |

After time 4 the risk set is empty and estimated event-free survival is 7/45. The cause-1 CIF is 19/45 even when only cause 1 is displayed. The cause-censored Kaplan–Meier complement gives 7/15 in this example.

## Output

At each observed time the audit gives the group, risk set size, total failures, censors, survival before and after the block, and each requested cause's failures, incidence increment and right-continuous CIF. The initial state precedes the observation at time zero. Counts are integers and probabilities retain full precision. The summary and legends report units, sample sizes, status identities, labels and display order. Excluded rows report their worksheet rows and missing roles. Standard errors, covariance, confidence limits and tests are unsupported.

The R example uses the multistate product integral, with the censor level first and `timefix = FALSE` to keep distinct binary64 times distinct. [R survival::Surv documentation](https://stat.ethz.ch/R-manual/R-devel/library/survival/html/Surv.html) · [R survival::survfit documentation](https://stat.ethz.ch/R-manual/R-devel/library/survival/html/survfit.formula.html)
