# Skillings–Mack Test

Skillings–Mack compares treatment ranks in blocked designs where some observations are missing. Place blocks in rows and treatments in columns. Choose whether the range has a header row and leave missing responses blank. Two observations in a block are enough to contribute a comparison.

## Run in Office

Choose **Validate**, **Run analysis**, and **Inspect**, then approve **Write** for the inspected destination. The analyzed table keeps the source worksheet rows and missing positions. Blocks with zero or one observed treatment contribute no comparison. Repeated treatment labels retain their distinct column positions.

Ranks are computed among the observed treatments and ties use midranks. Each score is centered and weighted by the number of treatments observed in its block. The Windows convention uses pair co-observation counts as the covariance structure, including for tied blocks. This gives an approximate chi-square upper tail with one fewer degree of freedom than the number of treatments when the comparison graph is connected. The Windows dialog has no test-specific options. There are no pairwise, exact, simulation, descriptive, chart or worksheet-function outputs.

Every selected treatment must connect through a chain of within-block comparisons. Windows and Office retain all selected columns, including fully missing treatments and treatments observed only in singleton blocks. For an unsupported design, the diagnostic identifies these treatments or the separate comparison groups and blocks writing. Supply blocks that link the groups, or explicitly reselect supported treatment columns and rerun. Windows and Office evaluate the chi-square upper tail directly. With a connected all-tied design, the centered scores are zero, so this covariance convention gives statistic zero and nominal p = 1. This reflects the absence of rank contrasts in the observed blocks.

## Worked data

    A,B,C,D
    1,3,,2
    2,,4,
    ,1,3,
    2,4,3,
    ,,5,4

All five blocks contribute, even though no block is complete. The statistic is 37/7, with three degrees of freedom and p approximately 0.15203206. For rows (1, 2, blank) and (2, 1, blank), the third treatment has no comparisons and the statistic is unavailable. Adding (blank, 4, 5) connects the third treatment through the second and gives statistic 1 with two degrees of freedom. See the [native example data](../assets/data/023skillingsmack/023skillingsmack.csv), [R reproduction](../assets/data/skillings-mack.R), and [Python reproduction](../assets/data/skillings-mack.py).

![Native Skillings–Mack input](../assets/images/023skillingsmack/023skillingsmack_input.png)
