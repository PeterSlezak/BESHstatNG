# Cochran's Q Test

Cochran’s Q compares success proportions across matched binary measurements. Each row represents one block and each column one treatment. Use numeric 0 or 1. Two treatment columns reduce to the uncorrected McNemar statistic.

## Run in Office

Select the full rectangular range and indicate whether it contains a header row. Choose **Validate**, **Run analysis**, and **Inspect**. Review the destination, then approve **Write**. Header labels may repeat. The original worksheet columns distinguish treatments.

A missing response excludes the entire block. Numeric zero remains a response. Complete all-zero and all-one blocks contribute to the treatment percentages. They add no within-block information for Q. Office rejects invalid cells and values other than 0 or 1. The native Windows dialog has one range and no test-specific alpha, pairwise, exact, descriptive, or chart options. There is no worksheet function.

The report shows Q, its asymptotic chi-square upper tail, degrees of freedom, block counts and omissions, and counts and percentages of ones. With variation between responses inside at least one block, equal treatment totals give Q = 0 and p = 1. If all complete blocks are concordant, Q is undefined. Unavailable inference is blank and blocks writing. Windows and Office evaluate the upper tail directly. The worksheet stores the numeric probability at binary64 precision, even when the displayed value is rounded. A probability may round to zero when it is below binary64 range. Complete concordant blocks count in the percentages and contribute zero to both parts of the Q ratio.

## Worked data

    A,B,C
    1,0,0
    1,1,0
    1,0,1
    0,1,0
    1,1,1
    0,0,0

The treatment totals are (4, 3, 2). The denominator is 8, Q is 1.5, and the two-degree-of-freedom p-value is approximately 0.47236655. With 40 copies of the block 0,0,1, Q is 80 and the upper tail is about 4.2483542553e-18. See the [native example data](../assets/data/022cochransq/022cochransq.csv), [R reproduction](../assets/data/cochrans-q.R), and [Python reproduction](../assets/data/cochrans-q.py).

![Native Cochran's Q input](../assets/images/022cochransq/022cochransq_input.png)

See [Cochran C variance testing](homogeneity-of-variance.md) for the independent-groups procedure.
