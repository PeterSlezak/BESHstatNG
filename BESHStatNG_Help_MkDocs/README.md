# BESHStatNG Help

[Read the published guide](https://beshstat.eu/beshstatng/help/latest/) · [Project overview](../README.md) · [Verification guide](../scripts/README.md)

One set of sources generates the **latest** and **versioned** Help sites. Use a full checkout with the `docs/` tree, assets, examples and downloads. A source-only export can omit these files.

## Where to make a change

| Content | Authoritative source |
|---|---|
| Method identity, classification and Help links | `docs/_meta/methods.yml` and the corresponding method pages |
| Ribbon labels and command callbacks | [Windows ribbon](../BESHstatNG/Resources/RibbonXML.xml) |
| Worksheet function signatures | [ExcelUDFs](../BESHstatNG/src/ExcelUDFs/) and [curated method links](udf_method_links.yml) |
| Office availability | [Common analysis registrations](../BESHStat.Excel.Common/src/Analysis/) and the [Office editors](../BESHStat.OfficeAddin/README.md) |
| Version and navigation | [Build properties](../Directory.Build.props), [base configuration](mkdocs.base.yml) and [Help builder](mkdocs_beshstatng.py) |

Update the guide with the feature. Include the input format, option defaults, output interpretation, exclusions, known limitations and a reproducible example. Keep screenshots, links and downloadable R or Python examples consistent across editions.

For survival methods, distinguish ordinary survival from cumulative incidence and Gray’s test from Fine–Gray regression. Explain coefficient inference eligibility, Cox time transforms and joint tests. Show how Input changes the analysed sample and Output changes the published extract. Label Windows-only charts and development features explicitly.

## Check metadata and routes

From the repository root, use a provisioned Python environment with the project’s MkDocs dependencies and Node.js.

```powershell
python BESHstatNG/tools/validate_methods_catalog.py
python BESHstatNG/tools/generate_analysis_metadata.py --check
python -B BESHStatNG_Help_MkDocs/generate_help_resolver_routes.py --check
python -m unittest discover -s BESHstatNG/tools/tests -p "test_*.py" -v
python -m unittest discover -s BESHStatNG_Help_MkDocs/tests -p "test_*.py" -v
node --test BESHStatNG_Help_MkDocs/tests/help-resolver.test.mjs
```

## Preview and build

From `BESHStatNG_Help_MkDocs/`, start a local preview with the following command. Stop the server before building.

```powershell
python mkdocs_beshstatng.py --mode serve --project . --props ../Directory.Build.props
```

Build both editions and require strict validation.

```powershell
python mkdocs_beshstatng.py --mode build --project . --props ../Directory.Build.props
python -m mkdocs build --strict -f mkdocs.latest.yml
python -m mkdocs build --strict -f mkdocs.version.yml
```

Inspect `.site/latest/` and the matching version directory. Follow the rendered method links and download the examples from both editions. Compare their bytes with the intended source and rerun worked examples before publishing. A local build does not publish either site.
