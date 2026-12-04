# Exact structural integer raw-token cases

These are prospective malformed-input and positive-control definitions. They do
not replace any of the 261 typed-output producer fixtures. Each case refers to
one of those exact ASCII payloads and changes a checked raw substring at an
explicit offset. No mutation serializes an already rounded JavaScript Number.
`nested-grubbs` applies the same operation to the UTF-16LE/base64 scatter payload
and re-encodes only that string. Offsets are equal in ASCII and UTF-16 code units.

The v1 structural integer grammar is `0|-[1-9][0-9]*|[1-9][0-9]*`, followed by the
existing typed range/domain checks. Decimal/exponent integer spellings and `-0`
are rejected for declared integer members. Ordinary unknown metadata still uses
strict general JSON number grammar, including fractions and large exponents.
The existing UInt32 KS seed is a canonical nonzero decimal **string**, not a JSON
numeric field; its positive/range/type controls preserve that separate contract.

`expectedRewrite` is `fixture` for ignored-metadata/escaped-key controls and
`mutated` for exact canonical value changes. Managed tests can verify deterministic
write/read/write behavior against this independent raw expectation. Node tests
verify actual reader acceptance and mapped values. This corpus asserts no new
scientific inference, runtime method activation or native/browser execution.
