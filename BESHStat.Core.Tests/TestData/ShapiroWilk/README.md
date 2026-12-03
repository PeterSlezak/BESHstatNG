The retained 4,999 observations are copied byte-for-byte from accepted 04A.80's
`analysis/ad-review/actual-common-sine-4999.csv`, SHA-256
`d6cf9db70ccc442c0e14bdf4709f9448380fee9817ba9bfb3afa54b874ca3046`.
This is the actual admitted Common sample, including five values differing by one
ULP from the separately recorded legacy sine reconstruction. The hexadecimal
column records little-endian IEEE binary64 bytes; do not regenerate this fixture.

Fresh R 4.5.1 `shapiro.test()` on those bytes gives W=0.95492905747488332 and
p=9.6406770638211072e-37, log(p)=-82.929657099787377. W and p are checked separately;
the log-p budget accounts for W rounding and AS R94 arithmetic, and rejects zero.
Private supplemental receipts retain the original failure, R script/raw results
and independent Decimal normal-tail references. This is prospective regression
evidence, not a rewrite of the historical nonpass or native acceptance.
