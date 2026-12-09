"""Pure managed profile selection and receipt validation; it never launches tests.

The caller supplies an authenticated complete current runtime case inventory.
That inventory is observed discovery/execution metadata, never a numeric oracle.
Actual assembly binding and catalog provenance belong to the outer coordinator.
"""
from __future__ import annotations
from collections import Counter, defaultdict
from dataclasses import dataclass
import copy
import json


@dataclass(frozen=True)
class Suite:
    tfm: str
    project: str
    assembly: str


SUITES = {
    "Core": Suite("net10.0", "BESHStat.Core.Tests/BESHStat.Core.Tests.vbproj", "BESHStat.Core.Tests.dll"),
    "Common": Suite("net10.0", "BESHStat.Excel.Common.Tests/BESHStat.Excel.Common.Tests.vbproj", "BESHStat.Excel.Common.Tests.dll"),
    "Legacy": Suite("net48", "BESHStatNG.Test/BESHStatNG.Tests.vbproj", "BESHStatNG.Test.dll"),
    "OfficeAddin.Tests": Suite("net10.0", "BESHStat.OfficeAddin/tests/OfficeAddin.Tests.csproj", "OfficeAddin.Tests.dll"),
    "Execution.Tests": Suite("net10.0", "BESHStat.WasmSmoke/tests/Execution/Execution.Tests.csproj", "Execution.Tests.dll"),
}


class SelectionError(ValueError):
    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code = code


def identity_fields(row: dict) -> tuple:
    if not isinstance(row, dict):
        raise SelectionError("CASE_SCHEMA", "Runtime case must be an object")
    fields = [row.get(k) for k in ("runtime", "actual_project", "assembly", "class", "method", "name", "occurrence")]
    if (any(not isinstance(x, str) or not x for x in fields[:6])
            or type(fields[6]) is not int or fields[6] < 0):
        raise SelectionError("CASE_SCHEMA", "Runtime case requires exact nonempty fields and nonnegative occurrence")
    return tuple(fields)


def validate_catalog(rows: list[dict]) -> None:
    if not isinstance(rows, list):
        raise SelectionError("CATALOG_SCHEMA", "Complete runtime catalog must be an array")
    if not rows:
        raise SelectionError("EMPTY_CATALOG", "A zero-case catalog cannot certify selection")
    seen = set()
    projects = set()
    groups = defaultdict(list)
    for row in rows:
        if not isinstance(row, dict):
            raise SelectionError("CASE_SCHEMA", "Runtime case must be an object")
        project = row.get("project")
        if project not in SUITES:
            raise SelectionError("UNKNOWN_PROJECT", "Unknown actual test project")
        suite = SUITES[project]
        if row.get("runtime") != suite.tfm:
            raise SelectionError("UNKNOWN_FRAMEWORK", "Runtime differs from fixed project framework")
        if row.get("actual_project") != suite.project or row.get("assembly") != suite.assembly:
            raise SelectionError("PROJECT_ASSEMBLY_MISMATCH", "Actual project/assembly contract differs")
        fields = identity_fields(row)
        if fields in seen:
            raise SelectionError("DUPLICATE_CASE", "Duplicate exact runtime-qualified case")
        seen.add(fields)
        projects.add(project)
        groups[fields[:-1]].append(fields[-1])
        raw = row.get("canonical_case_identity")
        try:
            decoded = json.loads(raw)
        except (TypeError, json.JSONDecodeError) as exc:
            raise SelectionError("CASE_IDENTITY", "Raw canonical identity is absent/invalid") from exc
        if decoded != list(fields):
            raise SelectionError("CASE_IDENTITY", "Raw identity disagrees with exact fields")
    if projects != set(SUITES):
        raise SelectionError("MISSING_PROJECT", "Complete catalog requires all five actual managed projects")
    for occurrences in groups.values():
        if sorted(occurrences) != list(range(len(occurrences))):
            raise SelectionError("OCCURRENCE_GAP", "Raw display occurrence multiplicity has a gap")


def validate_manifest(manifest: dict, rows: list[dict]) -> tuple[set[str], set[tuple[str, str]]]:
    if not isinstance(manifest, dict) or set(manifest) != {"schema", "legacy_classes", "legacy_methods", "rationale"}:
        raise SelectionError("PROFILE_SCHEMA", "Unexpected or missing profile manifest members")
    if manifest["schema"] != "managed-development-profile-v1":
        raise SelectionError("PROFILE_SCHEMA", "Unknown test-tool profile schema")
    classes = manifest["legacy_classes"]
    methods = manifest["legacy_methods"]
    if (not isinstance(classes, list) or not isinstance(methods, list)
            or any(not isinstance(x, str) or not x for x in classes)
            or any(not isinstance(x, dict) or set(x) != {"class", "method"}
                   or any(not isinstance(x[k], str) or not x[k] for k in ["class", "method"]) for x in methods)
            or not isinstance(manifest["rationale"], str) or not manifest["rationale"]):
        raise SelectionError("PROFILE_SCHEMA", "Profile requires explicit whole classes/methods and rationale")
    if any(not all(c.isalnum() or c in "._+`" for c in value) for value in classes):
        raise SelectionError("FILTER_VALUE", "Class contains unsupported filter syntax")
    pairs = [(x["class"], x["method"]) for x in methods]
    if any(not all(c.isalnum() or c in "._+`" for c in value) for pair in pairs for value in pair):
        raise SelectionError("FILTER_VALUE", "Method contains unsupported filter syntax")
    if len(set(classes)) != len(classes) or len(set(pairs)) != len(pairs):
        raise SelectionError("DUPLICATE_SELECTION", "Duplicate manifest selection")
    if any(cls in classes for cls, _ in pairs):
        raise SelectionError("DUPLICATE_SELECTION", "Whole-class and exact-method selections overlap")
    legacy = [x for x in rows if x["project"] == "Legacy"]
    known_classes = {x["class"] for x in legacy}
    known_methods = {(x["class"], x["method"]) for x in legacy}
    if not set(classes).issubset(known_classes) or not set(pairs).issubset(known_methods):
        raise SelectionError("DRIFTED_SELECTION", "A curated legacy class/method is absent from current inventory")
    if not classes and not pairs:
        raise SelectionError("EMPTY_LEGACY_SELECTION", "Fast profile must include actual legacy coverage")
    # VSTest '~' is contains, not startswith. Prove each generated class predicate
    # selects precisely the class, including possible containing namespaces.
    for row in legacy:
        fqn = row["class"] + "." + row["method"]
        for cls in classes:
            if ((cls + ".") in fqn) != (row["class"] == cls):
                raise SelectionError("FILTER_PREFIX_COLLISION", "Class predicate also matches a different actual class")
    return set(classes), set(pairs)


def plan_profile(profile: str, rows: list[dict], manifest: dict | None = None) -> dict:
    if not isinstance(profile, str) or profile not in {"full", "fast"}:
        raise SelectionError("UNKNOWN_PROFILE", "Only explicit full and fast profiles are supported")
    validate_catalog(rows)
    classes: set[str] = set()
    methods: set[tuple[str, str]] = set()
    if profile == "fast":
        classes, methods = validate_manifest(manifest, rows)
    included = []
    omitted = []
    for row in rows:
        selected = (profile == "full" or row["project"] != "Legacy" or row["class"] in classes
                    or (row["class"], row["method"]) in methods)
        if selected:
            included.append(copy.deepcopy(row))
        else:
            omitted.append({"canonical_case_identity": row["canonical_case_identity"],
                            "project": row["project"], "prior_outcome": row.get("outcome"),
                            "status": "NOT_RUN_FAST_PROFILE"})
    filters = {name: None for name in SUITES}
    if profile == "fast":
        filters["Legacy"] = "|".join(["FullyQualifiedName~" + name + "." for name in sorted(classes)]
                                    + ["FullyQualifiedName=" + cls + "." + method for cls, method in sorted(methods)])
        if len(filters["Legacy"]) > 24_000:
            raise SelectionError("FILTER_LENGTH", "Filter exceeds conservative direct command-argument budget")
    counts = Counter(x["project"] for x in included)
    if set(counts) != set(SUITES) or any(x == 0 for x in counts.values()):
        raise SelectionError("EMPTY_SELECTED_PROJECT", "Every profile must exercise all five managed projects")
    return {"schema": "managed-profile-plan-v1", "profile": profile,
            "scope": "DEVELOPMENT_SELECTION_NOT_RELEASE_GATE" if profile == "fast" else "FULL_MANAGED_POPULATION",
            "filters": filters, "included": included, "omitted": omitted,
            "included_counts": dict(counts), "full_inventory_count": len(rows),
            "qualification": "Exact raw identities/multiplicities retained; no historical raw ordinal is assigned a typed null/empty input."}


def validate_executions(plan: dict, actual_rows: list[dict], child_exits: dict[str, int | None]) -> dict:
    expected = Counter(identity_fields(x) for x in plan["included"])
    actual = Counter(identity_fields(x) for x in actual_rows)
    if expected != actual:
        raise SelectionError("EXECUTION_SELECTION_MISMATCH", "Executed cases/multiplicity differ from the actual current selected inventory")
    if not isinstance(child_exits, dict) or set(child_exits) != set(SUITES):
        raise SelectionError("MISSING_CHILD_EXIT", "All five actual child launch/exits must remain visible")
    if any(type(x) is not int for x in child_exits.values()):
        raise SelectionError("CHILD_LAUNCH_ERROR", "Unlaunched or missing child cannot be a passing profile")
    outcomes = Counter(x.get("outcome") for x in actual_rows)
    if any(x not in {"Passed", "Failed"} for x in outcomes):
        raise SelectionError("UNEXPECTED_EXECUTION_OUTCOME", "Skipped/aborted/unknown outcomes remain explicit infrastructure errors")
    exit_code = 1 if any(child_exits.values()) or outcomes["Failed"] else 0
    return {"schema": "managed-profile-execution-v1", "profile": plan["profile"],
            "actual_exit": exit_code, "actual_child_exits": child_exits, "actual_outcomes": dict(outcomes),
            "omitted": plan["omitted"], "coverage_scope": plan["scope"],
            "qualification": "Fast omissions are NOT_RUN_FAST_PROFILE, never PASS or waived. Full remains authoritative."}
