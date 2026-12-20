# Prospective typed transport fixtures

These are new opt-in version-one payloads emitted by actual managed producer
tests during 04A.73. They are separate from the 43 protected historical raw wire
captures and the 17 owning geometry fixtures; they replace none of that evidence.
They are transport regressions, not scientific goldens or native screenshots.

`PortableFeatureTransportTests`, the profile-specific transport tests and the
managed execution consumer tests produce the payloads with `BESH_TYPED_CAPTURE`.
Tests compare each original value/type/bit/identity to decoded objects. Separate
Node tests inspect encoded fields using independent UTF-16/IEEE decoders.
`PortableFixtureReaderTests` then verifies exact reads/rewrites in net10 and net48
under en-US, sk-SK and de-DE. Source datasets are deterministic synthetic inputs
or the already checked-in retained Shapiro fixture; no live workbook is captured.

The private review includes exact capture-command/TRX aliases and payload hashes.
Fixtures are copied only if new or byte-identical; a changed payload requires an
explicit field review. Empty/unavailable/raw field examples do not assert valid
inference or drawable geometry where the owning model makes no such assertion.

Hsu's existing summary contains an actual elapsed-millisecond measurement. Its
first emitted value is retained in the fixture; later producer timings can vary.
The private ledger identifies those exact fields/bits and preserves each raw
capture. Serialization remains deterministic for the same object; neither the
codec nor the fixture copier removes or normalizes a stopwatch measurement.
