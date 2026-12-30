"""Version 2 predecessor accounting and read-only managed successor audit."""

from collections import Counter
import hashlib
import json
import re
import xml.etree.ElementTree as ET


ANCHOR = "ea6d3993eafd59bcd9d32d5699ae00facc0b6cb0"
CENSUS = {"PASS": 515, "FAIL": 122, "ERROR": 56, "SETUP_PREVENTED": 21,
          "REPLAY_PASS": 17, "REFERENCED": 26, "BLOCKED": 75}
NONPASS = {"FAIL", "ERROR", "SETUP_PREVENTED"}
HISTORICAL = {"BLOCKED", "REPLAY_PASS", "REFERENCED"}
ARTIFACTS = {
    "Core": ("Core.trx", "Core"),
    "Common": ("Common.trx", "Common"),
    "Legacy": ("Legacy.trx", "Legacy"),
    "OfficeAddin": ("OfficeAddin.trx", "OfficeAddin.Tests"),
    "OfficeExecution": ("OfficeExecution.trx", "Execution.Tests"),
}
DIGEST = re.compile(r"[a-f0-9]{64}\Z")


def subcase_digest(name):
    # Hash the exact Unicode identity. The private evidence keeps the literal
    # names, including synthetic drive and account examples.
    return hashlib.sha256(name.encode("utf-8")).hexdigest()


def read_revision(path):
    def unique_keys(pairs):
        result = {}
        for key, value in pairs:
            if key in result:
                raise ValueError(f"Duplicate key in Scripts successor plan: {key!r}")
            result[key] = value
        return result

    with path.open(encoding="utf-8") as stream:
        return json.load(stream, object_pairs_hook=unique_keys)


def apply_revision(classified, revision, accepted_plan_sha):
    if (revision["version"] != 2 or revision["suite"] != "scripts" or
            revision["baselineTree"] != ANCHOR or revision["basePlanSha256"] != accepted_plan_sha):
        raise ValueError("The Scripts successor plan does not match the accepted baseline")
    census = Counter()
    seen = set()
    roles_used = set()
    augmented = dict(classified)
    expected_subtests = Counter()
    groups = revision["behaviorGroups"]
    for row in revision["identities"]:
        identity = row["identity"]
        if identity in seen:
            raise ValueError(f"Duplicate successor ownership: {identity!r}")
        seen.add(identity)
        prior = row["priorOutcome"]
        census[prior] += 1
        previous = classified.get(identity)
        active = previous is not None and not previous["owner"].startswith("historical-")
        disposition = row["disposition"]
        if prior in HISTORICAL:
            if previous is None or active or disposition != "preserved-archive":
                raise ValueError(f"Historical ownership changed without explanation: {identity!r}")
        elif prior in NONPASS:
            if not active:
                raise ValueError(f"Nonpass identity lacks its original current owner: {identity!r}")
            roles = row["behavior"]
            if disposition not in {"historical-only", "historical-and-current", "current-unresolved"}:
                raise ValueError(f"Unknown nonpass disposition: {identity!r}")
            if len(set(roles)) != len(roles) or any(role not in groups for role in roles):
                raise ValueError(f"Unaccounted successor role: {identity!r}")
            if ((disposition == "historical-and-current" and not roles) or
                    (disposition == "historical-only" and roles)):
                raise ValueError(f"Mixed ownership is inconsistent: {identity!r}")
            roles_used.update(roles)
            for field in ("reason", "requires", "recovery", "source", "priorDiagnostics"):
                if not row.get(field):
                    raise ValueError(f"Missing successor field {field!r}: {identity!r}")
            for field in ("assertionSha256", "testModuleSha256"):
                if not DIGEST.fullmatch(row[field]):
                    raise ValueError(f"Missing original assertion/module pin: {identity!r}")
            if previous.get("assertionSha256") not in (None, row["assertionSha256"]):
                raise ValueError(f"Original assertion hash changed: {identity!r}")
            augmented[identity] = dict(previous, purpose=row["purpose"], source=row["source"],
                                       reason=row["reason"], requires=row["requires"], recovery=row["recovery"],
                                       evidence=row["priorDiagnostics"], assertionSha256=row["assertionSha256"],
                                       testModuleSha256=row["testModuleSha256"],
                                       owner="current-review" if disposition == "current-unresolved" else "historical-blocked")
        elif prior == "PASS":
            if disposition != "current-unchanged" or (previous and not active):
                raise ValueError(f"A previously passing current check lost ownership: {identity!r}")
            if previous is None:
                augmented[identity] = dict(identity=identity, owner="current", prior="ABSENT_FROM_V1_PLAN",
                                           purpose="Current behavior in accepted P8C7–P8C11 execution",
                                           source=row["source"], reason="Preserve the accepted active identity")
        for event in row.get("priorSubcases", []):
            key = identity, event["nameSha256"]
            if (prior != "PASS" or event["count"] < 1 or key in expected_subtests or
                    not DIGEST.fullmatch(key[1])):
                raise ValueError(f"Invalid or duplicate preserved subcase: {key!r}")
            expected_subtests[key] = event["count"]
    if census != CENSUS or set(classified) - seen:
        raise ValueError(f"Accepted 832-case successor census changed: {dict(census)}")
    if set(groups) != roles_used:
        raise ValueError("Successor groups must belong to at least one original assertion")
    required_current = set()
    for role, group in groups.items():
        python = group.get("python", [])
        managed = group.get("managed", [])
        if not group["purpose"] or not (python or managed) or len(python) != len(set(python)):
            raise ValueError(f"Empty or ambiguous behavior group: {role!r}")
        required_current.update(python)
        methods = [(row["suite"], row["class"], row["method"]) for row in managed]
        if len(set(methods)) != len(methods):
            raise ValueError(f"Duplicate managed successor in group: {role!r}")
        for row in managed:
            if (row["suite"] not in ARTIFACTS or not row["class"] or not row["method"] or
                    not row["names"] or any(not name or type(count) is not int or count < 1
                                            for name, count in row["names"].items())):
                raise ValueError(f"Malformed managed successor in group: {role!r}")
    return augmented, required_current, expected_subtests


def lost_subcases(expected, events):
    recorded = Counter((row["identity"], subcase_digest(row["subcase"])) for row in events
                       if row["kind"] == "subtest" and row["outcome"] == "PASS")
    return [dict(identity=key[0], subcaseSha256=key[1], missing=count)
            for key, count in (expected - recorded).items()]


def managed_successor_issues(groups, observed):
    issues = []
    for group, coverage in groups.items():
        for item in coverage.get("managed", []):
            identity = item["suite"], item["class"], item["method"]
            actual = observed.get(identity, {})
            passed = Counter({name: count for (name, outcome), count in actual.items() if outcome == "Passed"})
            missing = Counter(item["names"]) - passed
            nonpassing = [[name, outcome, count] for (name, outcome), count in sorted(actual.items())
                          if outcome != "Passed"]
            if missing or nonpassing:
                issues.append(dict(group=group, suite=identity[0], testClass=identity[1], method=identity[2],
                                  missingPassingCases=dict(missing), nonpassingCases=nonpassing))
    return issues


def audit_managed_successors(results_dir, revision_path, plan_path, load_plan, file_hash):
    """Read final primary TRX without starting a test runner."""
    from run_managed_verification import read_trx, VerificationError

    output = results_dir / "python-managed-successor-accounting.json"
    revision = read_revision(revision_path)
    _, classified = load_plan(plan_path)
    apply_revision(classified, revision, file_hash(plan_path))
    groups = revision["behaviorGroups"]
    expected = {(row["suite"], row["class"], row["method"])
                for group in groups.values() for row in group.get("managed", [])}
    observed = {}
    files = []
    errors = []
    for suite, (filename, project) in ARTIFACTS.items():
        if not any(key[0] == suite for key in expected):
            continue
        path = results_dir / filename
        if not path.is_file():
            errors.append(dict(suite=suite, receipt=filename, error="No completed primary TRX"))
            continue
        try:
            rows = read_trx(path, project)
        except (ValueError, OSError, VerificationError, ET.ParseError) as error:
            errors.append(dict(suite=suite, receipt=filename, error=str(error)))
            continue
        files.append(dict(suite=suite, receipt=filename, sha256=file_hash(path), primaryRows=len(rows)))
        for row in rows:
            key = suite, row["class"], row["method"]
            if key in expected:
                observed.setdefault(key, Counter())[(row["name"], row["outcome"])] += 1
    issues = managed_successor_issues(groups, observed)
    report = dict(version=1, suitesLaunched=0, planSha256=file_hash(revision_path), primaryFiles=files,
                  methods=[dict(suite=suite, testClass=class_name, method=method,
                                outcomes=[[name, outcome, count] for (name, outcome), count in sorted(cases.items())])
                           for (suite, class_name, method), cases in sorted(observed.items())],
                  errors=errors, issues=issues, exit=int(bool(errors or issues)))
    with output.open("x", encoding="utf-8", newline="\n") as stream:
        json.dump(report, stream, ensure_ascii=True, indent=2)
        stream.write("\n")
    return report["exit"]
