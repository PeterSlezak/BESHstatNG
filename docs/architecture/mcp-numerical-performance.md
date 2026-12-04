# Dunnett and Hsu MCB numerical execution

The [feature crosswalk](manifests/mcp-numerical-performance.json) records owning
source/docs and preserved evidence boundaries; dated reconciliation inventories
remain unchanged.

Finite-df definitions, admission, quadrature tolerances, error estimates, root
stopping rules and the conservative Hsu upper bracket are unchanged. Dunnett
uses actual common-control correlations and two-sided family probabilities.
Hsu calibrates every possible-best partition and projects every feasible gap
box. Core owns the numerics; report, chart, transport, Windows controls and
output ownership retain their interfaces.

## Work eliminated

Each integrator owns standard-normal coefficient storage for its lifetime. The
scoped helper uses the existing error-function polynomials, coefficients,
branches and arithmetic order, including PNorm's midpoint/sign/complement and
nonfinite behavior. Global PNorm and its other callers are unchanged. Reusing
mathematical storage does not activate the stopped GH/native work or change any
04A.48 disposition.

A process-local cache holds completed design-dependent critical brackets and,
for Hsu, the original upper-tail probability certificate. Entries contain only
immutable numerical scalars. No observations, means, variance, group IDs, labels,
reports, workbook identities, mutable arrays or cancellation tokens are retained.
Only successful whole analyses publish, after contrast/projection checks and a
final cooperative cancellation check. Failed, cancelled, exhausted and partial
families publish nothing.

Keys contain method/tail/policy version, exact df/alpha binary64 bits,
control/candidate count and all competitor counts with multiplicity. Dunnett
retains treatment order to preserve union-recurrence rounding. Hsu uses its
already-sorted multiset. Hsu calibration receives no direction: orientation first
enters subsequent projection, so direction sharing preserves its pivotal
distribution and arithmetic. Current result identities/partitions are rebuilt.
Changed means/MSE never reuse observed adjusted probabilities or bounds.

The shared FIFO holds at most 64 entries with keys no longer than 512 UTF-16
units. Accounted key/certificate payload is bounded by 73,728 bytes, excluding
bounded CLR collection/object overhead. Eviction follows publication order;
hits do not reorder entries. Numerical solves run outside the short lock.
Concurrent misses solve independently with their original caller budgets;
duplicate solves remain possible. There are no background workers, shared
evaluators, waiting callers or in-flight cache entries.

## Budgets, cancellation and fallback

Shared reuse requires the exact existing default budgets: Dunnett 64,000,000
checked units; Hsu 256,000,000 cumulative, 64,000,000 per solve and 300,000 ms.
All nondefault work/time budgets bypass reuse, including more generous budgets.
Admission, pooled-variance, domain and cancellation checks run on hits.
Single-contrast Student paths and direct Tail APIs have no shared calibration
cache.

Developer process AppContext switch `BESHStatNG.DisableMcpCalibrationCache`
retains sequential calibration with coefficient storage reuse.
`BESHStatNG.DisableMcpOptimizations` disables both changes and calls original
PNorm. Configure switches before analysis; neither is a user-facing option/UDF.
Internal `McpCalibrationCache.Clear()` clears entries/counters for exclusive
tests/benchmarks. It is not a barrier: active successful solves can publish
afterward. Cancellation remains cooperative, including the ordinary short race
after the final check and before return. No token or caller-specific limit is
cached.

Hsu result/per-calibration Work counts current physical checked units; cached
calibration contributes zero units and sets Reused. Every current projection
pair still charges work. A reused probability's Evaluations retains original
certificate provenance. Dunnett probability Evaluations remains cumulative work
of its current evaluator, so it decreases when preceding calibration is reused.
Elapsed time is measured afresh. These telemetry differences do not imply that
validation/projection takes no work.

## Verification and measurement

Private original Debug assemblies have source/runtime/compiler/hash provenance.
Both net10 and net48 matched all 2,314 original PNorm/helper output bit patterns,
including special values and branch-adjacent inputs. Original independent
R/Python scripts reproduced 441 reference fields within unchanged budgets.
Candidate comparisons and final censuses are separate proof; reference
reproducibility alone is not candidate verification.

Separate original-source profiling counted 25 Dunnett tail calls/about 10.1
million normal-CDF calls and 102 Hsu tail calls/about 46.0 million normal-CDF
calls for the unequal four-group calibration. Original net10 allocations were
about 5.56 GB and 25.60 GB, respectively. Instrumented elapsed time is excluded
from primary performance comparisons.

The batch review records workload-specific elapsed/CPU/allocation/work/cache
samples, denominators, timeouts and machine load. Cold means no shared entries;
process/JIT startup and warmups are separate. Warm full analyses change means
and variance. Rotating signatures and constrained callers remain separate.
Cold unequal designs can remain expensive; warm Dunnett analyses still integrate
each distinct observed statistic. No universal factor or native timing is claimed.

Initial matched Debug net48 characterization of the worked four-group unequal
design used five measured samples after one retained warmup. Full Core analysis
medians were about 8.5 to 2.2 seconds for Dunnett and 28 to 9 seconds for Hsu on
cold designs, exceeding the 2x engineering goal. Repeated-design calibration
exceeded 5x for both methods; full warm Dunnett still spent about 0.23 seconds
on fresh adjusted probabilities. These are source-qualified characterization
results; the private delivery separately pins final committed-byte checks,
raw ranges, preparation timings and unchanged slow/censored cases. Early net10
samples affected by another CPU workload remain diagnostic evidence. The
single-contrast route allocates neither a normal workspace nor a pending shared
certificate dictionary; its sub-millisecond timing variations are reported
separately rather than hidden in a combined average.

Original fixtures, tolerances, wire schemas and active tests remain authoritative.
Native Excel, browser/WASM runtime, Office/Mac, trimming, AOT and deployment are
NOT_RUN. Stopped 04A.48 and formal 04A.74 exit obligations remain open.
