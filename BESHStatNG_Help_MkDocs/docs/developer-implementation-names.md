# Implementation names for .NET consumers

Portable APIs remain in `BESHStatNG.Core` and `BESHStatNG.Excel.Common`; Windows APIs remain in `BESHStatNG`. Source files, types, helpers and tests now describe their responsibility rather than the roadmap stage that introduced them. For example, `Dunnett53` is `Dunnett`, `FittedNormalKs63Options` is `FittedNormalKsOptions`, and Common `Chart34` is `ChartPreparation`.

Managed clients must update code/reflection references and recompile. Assembly names, target frameworks and supported worksheet formulas are unchanged. Excel export names, parameter names/defaults, user options, result formats, chart lifecycle and scientific calculations retain their established contracts. Explicit serialized names and URIs may retain old digits because saved payload compatibility is separate from CLR naming.

Scientific names such as ICC11, NB2 and AR1, genuine protocol versions and historical fixture/evidence identities remain meaningful. No old-name forwarding types are supplied. The repository architecture naming guide and private review symbol/path map provide the full migration crosswalk.

Validation is managed Debug scope only. Native add-in loading, Excel chart rendering and old saved-data checks remain owner tasks. This maintenance change makes no new scientific or host availability claim.

Typed output transport is opt-in. `PortableOutputCodec` uses stable versioned IDs
independent of these CLR names. It retains table scalar types and IEEE bits,
including tiny stored p-values, negative zero and explicit unavailable values;
chart profiles carry stored geometry and metadata without recalculation. Existing
raw DataContract and Office output formats remain unchanged. A serialized result
does not enable a method in Office or certify a browser/WASM runtime. The repository
architecture guide `docs/architecture/typed-output-contracts.md` and its coverage
matrix distinguish supported profiles, internal/legacy data and deferred host work.

The opt-in v1 transport requires canonical signed Int32 JSON tokens for structural
fields: `0`, positive digits without leading zero, or a minus sign followed by
nonzero-leading digits. Decimal/exponent spellings (`1.0`, `1e0`), `-0`, rounded
near-integer fractions, underflow aliases and overflow reject on managed and
passive JavaScript read boundaries. Existing unsigned metadata/scientific values
remain exact strings. Ordinary unknown metadata may still contain fractional
numbers or large exponents; no historical DataContract reader is tightened.
