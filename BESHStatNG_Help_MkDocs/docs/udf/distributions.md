# Distributions UDFs

_Generated from the current ExcelUDFs VB declarations and authored numerical documentation notes._

## BESH.DIST.F_PDF

Computes the probability density function (PDF) of the F distribution.

**Function wizard:** F distribution PDF (equivalent to F.DIST(x, df1, df2, FALSE)).

### Syntax

`=BESH.DIST.F_PDF(x, df1, df2)`

### Parameters

- **x** — Point at which to evaluate the density (must be ≥ 0).
- **df1** — Numerator degrees of freedom (must be > 0). Non-integer values are supported.
- **df2** — Denominator degrees of freedom (must be > 0). Non-integer values are supported.

### Returns

The value of the F distribution PDF at `x`.
If inputs are invalid or the density is not finite, returns `#NUM!`.

### Notes

This is the worksheet-friendly wrapper around
`distributions.Distributions.F_PDF(x, df1, df2)`.

Relation to Excel:

`F.DIST(x, df1, df2, FALSE)` ↔ `BESH.DIST.F_PDF(x, df1, df2)`

Relation to R:

`df(x, df1, df2)` ↔ `BESH.DIST.F_PDF(x, df1, df2)`

Behavior at x = 0: the F density behaves like `x^(df1/2 - 1)` as `x → 0`.
Therefore:

- If `df1 > 2`, then `f(0) = 0`.
- If `df1 = 2`, then `f(0) = 1`.
- If `df1 < 2`, the density diverges (infinite) and this UDF returns `#NUM!`.

### Example

```

=BESH.DIST.F_PDF(1.25, 5, 10)
```

## BESH.DIST.PRTRNG

Studentized range distribution CDF: returns `P(0 ≤ Q ≤ q)`.

**Function wizard:** Studentized range CDF: returns P(0 ≤ Q ≤ q) for df=v and r groups (AS190).

### Syntax

`=BESH.DIST.PRTRNG(q, v, r)`

### Parameters

- **q** — Studentized range value (must be > 0).
- **v** — Degrees of freedom (must be ≥ 1). Non-integer values are supported.
- **r** — Number of groups/samples (must be ≥ 2).

### Returns

The probability `P(0 ≤ Q ≤ q)`. If inputs are invalid or the internal routine reports failure,
returns `#NUM!`.

### Notes

The supported lower CDF uses finite-degree chi-square scale mixing and
direct two-/three-group distribution identities with bounded quadrature.
The retained function-wizard description names AS190; it is not a claim
that the current supported finite-domain numerical path is that old algorithm.
Positive infinite degrees of freedom alone select the infinite-df limit.
Invalid domains or unresolved numerical work return the existing #NUM! error.

### Example

```

=BESH.DIST.PRTRNG(3.5, 20, 5)
```

## BESH.DIST.PRTRNG.TAIL

Studentized range distribution upper tail: returns `P(Q > q)`.

**Function wizard:** Studentized range upper-tail: returns P(Q > q) = 1 - BESH.DIST.PRTRNG(q,v,r).

### Syntax

`=BESH.DIST.PRTRNG.TAIL(q, v, r)`

### Parameters

- **q** — Studentized range value (must be > 0).
- **v** — Degrees of freedom (must be ≥ 1).
- **r** — Number of groups/samples (must be ≥ 2).

### Returns

The probability `P(Q > q)`. If inputs are invalid, returns `#NUM!`.

### Notes

The upper tail is evaluated directly under the same studentized-range law.
Mathematically it equals one minus the lower CDF; subtracting a separately
rounded CDF need not produce identical binary64 bits. For q=3.5, v=20 and
r=5, the upper tail is approximately 0.136502351570404. Direct evaluation
also preserves small positive tails when a lower CDF rounds to one.
The returned prepared numeric value is transported without rounding through
the worksheet wrapper; invalid inputs retain boxed #NUM! and the supported
q=0 endpoints are lower CDF zero and upper tail one.

### Example

```

=BESH.DIST.PRTRNG.TAIL(3.5, 20, 5)
```
