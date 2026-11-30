# Descriptive implementation names

Active source files, CLR symbols, managed harnesses and tests use names describing their responsibility. Roadmap and campaign labels belong in planning and historical evidence. Scientific notation (`ICC11`, `NB2`, `AR1`, `2D`), actual schema/algorithm versions and established UI ordinals remain meaningful names.

The namespace roots remain `BESHStatNG.Core`, `BESHStatNG.Excel.Common` and Windows `BESHStatNG`. Assembly/project names and frameworks are unchanged. Renamed managed APIs are an intentional source and binary compatibility break: update imports, reflection lookups and symbol references, then recompile .NET consumers. There are no old-name aliases or forwarding types. Excel workbook formulas and supported serialized formats retain their established identities.

| Previous managed name | Descriptive name |
|---|---|
| `Dunnett53` | `Dunnett` |
| `HsuMcb56` | `HsuMcb` |
| `FittedNormalKs63Options` | `FittedNormalKsOptions` |
| `BESHStatNG.Excel.Common.Chart34` | `BESHStatNG.Excel.Common.ChartPreparation` |
| `CreatedChart52` | `CreatedStatisticalChart` |
| `MigrationFixture04A02` | `SpreadsheetTableReferenceFixture` |

For example, use `Imports BESHStatNG.Excel.Common.ChartPreparation` in VB or `using BESHStatNG.Excel.Common.ChartPreparation;` in C#. A declaration rename does not change the owning assembly or introduce a new statistical method. The private review delivery contains the complete assembly-qualified symbol/path map and retained-exception ledger; the examples above are not an exhaustive migration list.

## Stable and historical identities

Explicit DataContract names and namespace URIs remain frozen, including names containing `52` and the original `Chart34` URI family. The CLR-side `ContractNamespace` mapping follows `ChartPreparation`, while its wire namespace remains the original URI. RNG algorithm versions, fingerprint prefixes, registered detail discriminators, analysis/option/error IDs, worksheet exports and parameter defaults remain unchanged.

Historical fixture paths/hashes and original failures remain evidence for their original sources. Current source guards validate the reviewed current bytes separately; replacing an original pin with a current hash is rejected. Historical replay tools retain their original source/version binding. Current tools, generated code, project Compile/Link entries and reflection lookups use current names.

Renamed linked test sources keep their substantive assertions, fixtures, tolerances and categories. Compiler-bound declaration/reference edits, per-symbol identity maps, case-insensitive collision checks, actual project builds and baseline/final result crosswalks establish the intended structural scope. Function/Sub counts remain a separate gate from worksheet export and statistical feature counts.

## Validation boundary

Only managed Debug compilation and tests are authorized for this change. Review receipts record actual outcomes, inherited failures and unrun checks. Native Excel/COM, browser/WASM execution, packaging and scientific/phase acceptance remain outside this checkpoint. Owner checks include both Visual Studio solutions, add-in loading, representative models/UDFs/charts, input errors, settings/Help and old saved supported payloads. The stopped historical native gates are unchanged.
