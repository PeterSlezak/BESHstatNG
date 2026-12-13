# BESHStatNG_Help_MkDocs — method and UDF documentation

This project contains the source for the [published BESHStatNG help](https://beshstat.eu/beshstatng/help/latest/), including authored method guides, UDF reference pages, examples, downloadable datasets, screenshots, settings guidance and release notes. The published material primarily documents the **supported Windows Excel-DNA product**; Office.js/WebAssembly remains an unreleased development client. The source version in `../Directory.Build.props` is `1.2.6.0` in the 13 December 2026 snapshot; source or local build version does not prove publication. Its current four-tab task pane links to version-aware home, method, global-settings and Chart Export help; chart export itself is not implemented in Office.

## Sources of truth

- `docs/_meta/methods.yml` is the canonical **authored method/help metadata catalog** (stable identity, classification, URLs and Windows Ribbon correspondence).
- `../BESHstatNG/Resources/RibbonXML.xml` is authoritative for buttons/callbacks actually declared by the Windows Ribbon.
- `<ExcelFunction>` attributes in `../BESHstatNG/src/ExcelUDFs/` are authoritative for actual worksheet-function exports.
- `udf_method_links.yml` provides curated links from UDF entries to method help; method metadata should be reconciled, not duplicated in independently edited inventories.

The YAML describes **documented methods**, not proof that the Office.js application exposes an executable handler for each. The generated Common method catalog is navigation/help metadata; actual execution is guarded by the typed analysis-handler registry. The current Common runtime registry contains five analysis IDs and ten handlers; the Office editors cover One-Way ANOVA, Kruskal–Wallis, Descriptive Statistics, independent two-sample t-test and Mann–Whitney. Portable graphics/report foundations alone neither activate another public Office method nor establish published Help availability.

## Current documentation scope

The owner-accepted Phase 05 work through 05.08 covers shared supplements,
descriptive/independent-sample workflows, native-style Office defaults and
Ignore/Warn/Error numeric observation admission, blocked/categorical input
foundations, six-family agreement preparation and all thirteen existing
range-free sample-size variants. Maintain their method Help, option metadata,
worked examples and availability notes as part of the same implementation.
Blocked, categorical, agreement and sample-size preparation in Office is
read-only engineering scope, not additional public Run/Write commands.
Preserve existing Windows statistical and UDF behavior; do not describe the
new stricter scalar-request validation as a change to every legacy UDF.

05.09 (Normality tests and distribution checks) is the next authorized workflow
after 05.08 integration verification. Existing native normality Help should
retain Shapiro–Wilk tiny-tail, Anderson–Darling calibration-domain and KS
fixed/refitted/tied-data qualifications. The planned 07.11 Cox PH score-information
enhancement is not an implemented R-compatibility result. Lin CCC's existing
sample-moment convention and other retained scientific limitations remain
documented until separately authorized correction.

## Relevant scripts

| File | Purpose |
| --- | --- |
| `mkdocs_beshstatng.py` | Builds local latest and versioned help trees based on `../Directory.Build.props` |
| `generate_udf_docs_v2.py` | Generates UDF reference pages from VB attributes/comments with curated method links |
| `generate_help_resolver_routes.py` | Generates the version-aware method-help route allowlist from validated metadata |
| `mkdocs_hooks.py` | Static build hooks, including JavaScript module MIME support for latest help |
| `update_udf_docs.ps1` | UDF documentation update workflow |

Windows generated `HelpLinks.vb`/`HelpContext.vb` are produced by tooling under `../BESHstatNG/tools/` and should not become a second hand-edited catalog.

Current UDF reference generation reads `../BESHstatNG/src/ExcelUDFs`, plus the
authored prose-only `docs/_meta/udf_numerical_notes.yml` corrections. Missing XML prose for six accepted opt-in exports is completed by `docs/_meta/udf_contract_notes.yml`; syntax always comes from the actual declaration, including zero-argument functions. The display-only contract notes must describe exactly those declared arguments and cannot alter export names, order, types, defaults or XML-comment contracts. The notes
cannot add exported names, syntax, parameters, return types or host availability.
Use `generate_udf_docs_v2.py --check` with the normal source/output/metadata
arguments, or `update_udf_docs.ps1 -Check -PythonExe <existing-python>`, to verify
regeneration without writing pages. A local build is not a publication.

## Build and preview

Install Python, MkDocs and the configured theme/extensions. From this directory:

```powershell
python mkdocs_beshstatng.py --mode serve --project . --props ../Directory.Build.props
python mkdocs_beshstatng.py --mode build --project . --props ../Directory.Build.props
```

The build creates a latest site and a version-specific site under `.site/`. The documentation version derives from the shared four-component `BeshVersion`; use the value present in the checked-in build properties rather than a fixed value in documentation. Do not assume rebuilding local pages publishes them.

The Help resolver first verifies the exact requested published version's method page and then falls back to the latest equivalent; it is bounded and does not enumerate older releases. Latest output includes `assets/javascripts/.htaccess` to serve `.mjs` with a JavaScript MIME type when the web server honors that configuration. Upload hidden files and test real HTTP status, content type, redirects and canonical URLs after publication. The shared `BeshHelpResolverPublished` build setting in `Directory.Build.props` must reflect the owner's verified publication state; coordinate host rebuilds if changing it.

## Validation before documentation changes

The accepted 05.08 review records both strict MkDocs builds (latest/versioned),
21 generated outputs byte-identical across two passes, and retained historical
metadata/Help inventories (274 Windows exports, 1,006 arguments, 205 HelpTopics).
One generated UDF-page successor is documented for authored prose; do not
assume all historical generated hashes can never change. The 1,860 Node checks
are the combined Office/WASM/Help population. These are reviewed results, not
a fresh validation of this README revision or evidence of live publication.

From the repository root:

```powershell
python BESHstatNG/tools/validate_methods_catalog.py
python BESHstatNG/tools/generate_analysis_metadata.py --check
python -B BESHStatNG_Help_MkDocs/generate_help_resolver_routes.py --check
python -m unittest discover -s BESHstatNG/tools/tests -p "test_*.py" -v
python -m unittest discover -s BESHStatNG_Help_MkDocs/tests -p "test_*.py" -v
node --test BESHStatNG_Help_MkDocs/tests/help-resolver.test.mjs
```

For UDF updates inspect `python generate_udf_docs_v2.py --help`; use its supported source/output and method-link arguments, review generated diffs and validate that the exported function inventory is represented. Keep hand-authored method pages and historical released-version trees intact unless explicitly updated.

## Development direction

Maintain one consistent method identity across published help, Windows Ribbon behavior and Common navigation. Portability-only changes do not require rebranding every existing Windows chart as available in Office; when a future batch changes user-facing behavior, update the method page, metadata/help route, relevant host help and examples in that same change. Clearly distinguish Windows Chart Export from the Office Export Chart informational tab, and never portray all documented Windows methods/UDFs as already available on Mac/Excel Online. The latest reviewed generation has native Excel-DNA, live Office/Edge and browser WASM NOT_RUN; Mac UNOBSERVED. See [planning/README.md](../planning/README.md) for accepted progress and future work. Continue generating help/UDF pages from their appropriate authorities and test output before publishing.
