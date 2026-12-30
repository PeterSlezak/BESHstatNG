"""Discover the Scripts suite once and preserve each test's execution ownership."""

import argparse
from collections import Counter
from python_successor_accounting import (apply_revision, audit_managed_successors,
                                         lost_subcases, read_revision)
import hashlib
import inspect
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import time
import unittest


ROOT = Path(__file__).resolve().parents[1]
PLAN = ROOT / "scripts/verification/python-scripts-v1.json"
SUITE = "scripts"
SUCCESSORS = ROOT / "scripts/verification/python-scripts-v2.json"
ARCHIVE_OWNERS = {"historical-reference", "historical-blocked", "historical-replay"}
OWNERS = {"current", "current-review"} | ARCHIVE_OWNERS
ARCHIVE_HASH = re.compile(r"[a-f0-9]{64}\Z")
SETUP_ID = re.compile(r"setUpClass \(([^)]+)\)\Z")
REPLAY_ENTRY = re.compile(r"\w+ \(([\w.]+)\) \.\.\. (ok|FAIL|ERROR)\Z")


def file_hash(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def load_plan(path):
    def unique_keys(pairs):
        result = {}
        for key, value in pairs:
            if key in result:
                raise ValueError(f"Duplicate JSON key in Scripts plan: {key!r}")
            result[key] = value
        return result

    with path.open(encoding="utf-8") as stream:
        plan = json.load(stream, object_pairs_hook=unique_keys)
    if plan["version"] != 1 or plan["suite"] != SUITE:
        raise ValueError("Unsupported Scripts verification plan")
    cases = {}
    for row in plan["cases"]:
        identity = row["identity"]
        if identity in cases:
            raise ValueError(f"Duplicate classified test identity: {identity!r}")
        if row["owner"] not in OWNERS:
            raise ValueError(f"No valid execution owner for {identity!r}")
        for field in ("purpose", "source", "prior", "reason"):
            if not row.get(field):
                raise ValueError(f"Missing {field} for {identity!r}")
        if row["owner"] in ARCHIVE_OWNERS:
            if not ARCHIVE_HASH.fullmatch(row.get("assertionSha256", "")):
                raise ValueError(f"No historical assertion identity for {identity!r}")
            if not ARCHIVE_HASH.fullmatch(row.get("testModuleSha256", "")):
                raise ValueError(f"No historical test module identity for {identity!r}")
            if not row.get("requires") or not row.get("evidence"):
                raise ValueError(f"No historical prerequisite or evidence for {identity!r}")
            if row["owner"] == "historical-blocked" and not row.get("recovery"):
                raise ValueError(f"No archival recovery condition for {identity!r}")
            if row["owner"] == "historical-reference":
                evidence = row["evidence"]
                if not ARCHIVE_HASH.fullmatch(evidence.get("sha256", "")) or not evidence.get("artifact"):
                    raise ValueError(f"No immutable result for {identity!r}")
        cases[identity] = row

    expected = plan["baseline"]["topLevel"]
    outcomes = Counter(row["prior"] for row in cases.values() if row["prior"] != "SETUP_PREVENTED")
    if outcomes != expected:
        raise ValueError(f"Preserved Scripts execution census differs: {dict(outcomes)}")
    prevented = {key for key, row in cases.items() if row["prior"] == "SETUP_PREVENTED"}
    setup_cases = [identity for row in plan["baseline"]["failedSetups"] for identity in row["prevented"]]
    if Counter(setup_cases) != Counter(prevented):
        raise ValueError("Historical setup failures do not account for their prevented methods")
    replay_names = set()
    for context in plan["replays"]:
        name = context["name"]
        if not re.fullmatch(r"[a-z0-9-]+", name) or name in replay_names or not context["files"]:
            raise ValueError(f"Invalid historical replay context: {name!r}")
        if not all(ARCHIVE_HASH.fullmatch(value) for value in context["files"].values()):
            raise ValueError(f"Invalid historical replay byte pins: {name!r}")
        replay_names.add(name)
    if any(row.get("context") not in replay_names
           for row in cases.values() if row["owner"] == "historical-replay"):
        raise ValueError("An archival replay case has no authenticated context")
    return plan, cases


def leaves(suite):
    for item in suite:
        if isinstance(item, unittest.TestSuite):
            yield from leaves(item)
        else:
            yield item


def assertion_hash(test):
    source = inspect.getsource(getattr(test, test._testMethodName))
    return hashlib.sha256(source.encode("utf-8")).hexdigest()


def module_hash(test):
    path = Path(inspect.getsourcefile(type(test)))
    return hashlib.sha256(path.read_bytes().replace(b"\r\n", b"\n")).hexdigest()


def partition(discovered, classified):
    tests = {}
    for test in discovered:
        identity = test.id()
        if identity in tests:
            raise ValueError(f"Duplicate discovered Scripts identity: {identity!r}")
        tests[identity] = test
    missing = sorted(classified.keys() - tests.keys())
    if missing:
        raise ValueError(f"Previously classified Scripts identities were lost: {missing!r}")
    routes = {}
    for identity, test in tests.items():
        decision = classified.get(identity)
        if decision is None:
            decision = {
                "identity": identity,
                "owner": "current-review",
                "purpose": "Newly discovered Scripts regression check",
                "prior": "ABSENT_FROM_BASELINE",
                "reason": "Unknown identities enter the current execution stream by default",
            }
        elif decision["owner"] in ARCHIVE_OWNERS:
            if assertion_hash(test) != decision["assertionSha256"] or module_hash(test) != decision["testModuleSha256"]:
                decision = dict(decision, owner="current-review",
                                reason="An archived assertion or test module changed and requires current review")
        routes[identity] = decision
    if not tests or not any(row["owner"] not in ARCHIVE_OWNERS for row in routes.values()):
        raise ValueError("No current Scripts tests were selected")
    return tests, routes


class EventResult(unittest.TextTestResult):
    def __init__(self, stream, descriptions, verbosity):
        super().__init__(stream, descriptions, verbosity)
        self.started = []
        self.started_identities = set()
        self.events = []

    def record(self, test, outcome, subtest=None):
        identity = test.id()
        setup = SETUP_ID.fullmatch(identity)
        if subtest is not None:
            self.events.append(dict(kind="subtest", identity=identity, subcase=subtest.id(), outcome=outcome))
        elif setup:
            self.events.append(dict(kind="setup", identity=setup[1], outcome=outcome))
        elif identity in self.started_identities:
            self.events.append(dict(kind="test", identity=identity, outcome=outcome))
        else:
            self.events.append(dict(kind="fixture", identity=identity, outcome=outcome))

    def startTest(self, test):
        self.started.append(test.id())
        self.started_identities.add(test.id())
        super().startTest(test)

    def addSuccess(self, test):
        super().addSuccess(test)
        self.record(test, "PASS")

    def addFailure(self, test, err):
        super().addFailure(test, err)
        self.record(test, "FAIL")

    def addError(self, test, err):
        super().addError(test, err)
        self.record(test, "ERROR")

    def addSkip(self, test, reason):
        super().addSkip(test, reason)
        parent = getattr(test, "test_case", None)
        self.record(test if parent is None else parent, "SKIP", test if parent is not None else None)

    def addExpectedFailure(self, test, err):
        super().addExpectedFailure(test, err)
        self.record(test, "EXPECTED_FAILURE")

    def addUnexpectedSuccess(self, test):
        super().addUnexpectedSuccess(test)
        self.record(test, "UNEXPECTED_SUCCESS")

    def addSubTest(self, test, subtest, err):
        super().addSubTest(test, subtest, err)
        outcome = "PASS" if err is None else "FAIL" if issubclass(err[0], test.failureException) else "ERROR"
        self.record(test, outcome, subtest)


def current_outcomes(expected, started, events):
    starts = Counter(started)
    parents = Counter(event["identity"] for event in events if event["kind"] == "test")
    setup = {event["identity"]: event["outcome"] for event in events if event["kind"] == "setup"}
    bad_children = {event["identity"] for event in events
                    if event["kind"] == "subtest" and event["outcome"] != "PASS"}
    if starts - Counter(expected) or parents - Counter(expected):
        raise ValueError("Scripts execution contains unexpected or repeated test identities")
    by_test = {event["identity"]: event["outcome"] for event in events if event["kind"] == "test"}
    outcomes = {}
    for identity in expected:
        cls = identity.rpartition(".")[0]
        if identity in starts:
            outcomes[identity] = by_test.get(identity, "SUBTEST_NONPASS" if identity in bad_children else "INCOMPLETE")
        elif cls in setup:
            outcomes[identity] = "SETUP_PREVENTED"
        else:
            outcomes[identity] = "NOT_RUN"
    return outcomes


def archive_outcome(decision, evidence_dir):
    if decision["owner"] == "historical-blocked":
        return {"outcome": "BLOCKED", "requires": decision["requires"],
                "recovery": decision["recovery"], "searchEvidence": decision["evidence"]}
    evidence = decision["evidence"]
    if evidence_dir is None:
        return {"outcome": "BLOCKED", "requires": f"Authenticated archival result {evidence['artifact']}",
                "recovery": "Supply the read-only original results directory", "searchEvidence": evidence}
    path = (evidence_dir / evidence["artifact"]).resolve()
    if not path.is_relative_to(evidence_dir) or not path.is_file() or file_hash(path) != evidence["sha256"]:
        return {"outcome": "BLOCKED", "requires": f"Exact archival result {evidence['artifact']}",
                "recovery": "Recover the artifact with the pinned SHA-256", "searchEvidence": evidence}
    return {"outcome": "REFERENCED", "evidence": evidence}


def context_drift(directory, required):
    unavailable = []
    for name, expected in required.items():
        path = (directory / name).resolve()
        if not path.is_relative_to(directory) or not path.is_file() or file_hash(path) != expected:
            unavailable.append(name)
    extras = {path.relative_to(directory).as_posix() for path in directory.rglob("*")
              if path.is_file()} - required.keys()
    return sorted(set(unavailable) | extras)


def replay_context(context, selected, replay_root, results_dir):
    name = context["name"]
    directory = (replay_root / name).resolve() if replay_root else None
    valid_location = (directory is not None and directory.is_dir() and directory.is_relative_to(replay_root)
                      and not directory.is_relative_to(ROOT))
    changed = context_drift(directory, context["files"]) if valid_location else sorted(context["files"])
    receipt = {"context": name, "selected": selected, "authority": context["authority"], "exit": None}
    if not valid_location or changed:
        receipt.update(outcome="BLOCKED", missingOrChanged=changed,
                       recovery="Materialize the pinned original files in a separate replay context")
        return receipt, dict.fromkeys(selected, "BLOCKED")

    command = [sys.executable, "-B", "-m", "unittest", "-v", *selected]
    cwd = directory / "scripts/tests"
    stdout = results_dir / f"python-archive-{name}.stdout.log"
    stderr = results_dir / f"python-archive-{name}.stderr.log"
    start = time.monotonic()
    with stdout.open("xb") as out, stderr.open("xb") as err:
        process = subprocess.run(command, cwd=cwd, stdout=out, stderr=err, check=False,
                                 stdin=subprocess.DEVNULL, env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    after = context_drift(directory, context["files"])
    body = stderr.read_text(encoding="utf-8")
    entries = [REPLAY_ENTRY.fullmatch(line) for line in body.splitlines()]
    recorded = [(entry[1], entry[2]) for entry in entries if entry]
    exactly = Counter(key for key, _ in recorded) == Counter(selected)
    outcomes = dict.fromkeys(selected, "UNACCOUNTED")
    if exactly and not after:
        for key, status in recorded:
            outcomes[key] = "REPLAY_PASS" if status == "ok" else f"REPLAY_{status}"
        if process.returncode != 0 and all(outcome == "REPLAY_PASS" for outcome in outcomes.values()):
            outcomes = dict.fromkeys(selected, "UNACCOUNTED")
    receipt.update(command=command, cwd=str(cwd), seconds=time.monotonic() - start, exit=process.returncode,
                   stdout=stdout.name, stderr=stderr.name, produced=recorded, contextDrift=after)
    return receipt, outcomes


def verify(results_dir, evidence_dir, replay_root):
    plan, classified = load_plan(PLAN)
    revision = read_revision(SUCCESSORS)
    classified, required_current, expected_subtests = apply_revision(classified, revision, file_hash(PLAN))
    loader = unittest.TestLoader()
    discovery = loader.discover(str(ROOT / "scripts/tests"), pattern="test_*.py")
    discovered = list(leaves(discovery))
    tests, routes = partition(discovered, classified)
    current = [key for key, row in routes.items() if row["owner"] not in ARCHIVE_OWNERS]
    current_ids = set(current)
    if required_current - current_ids:
        raise ValueError(f"Required successor identities are not active: {sorted(required_current - current_ids)!r}")
    archived = [key for key in tests if key not in current_ids]
    if len(current) + len(archived) != len(discovered):
        raise ValueError("Scripts execution ownership differs from discovery")
    result = unittest.TextTestRunner(verbosity=2, resultclass=EventResult).run(
        unittest.TestSuite(tests[key] for key in current))
    outcomes = current_outcomes(current, result.started, result.events)
    subcase_issues = lost_subcases(expected_subtests, result.events)
    replays = []
    for context in plan["replays"]:
        selected = [key for key in archived if routes[key].get("context") == context["name"]
                    and routes[key]["owner"] == "historical-replay"]
        if selected:
            receipt, replayed = replay_context(context, selected, replay_root, results_dir)
            replays.append(receipt)
            for key, outcome in replayed.items():
                routes[key] = dict(routes[key], present={"outcome": outcome, "replay": context["name"]})
    for key in archived:
        if routes[key]["owner"] != "historical-replay":
            routes[key] = dict(routes[key], present=archive_outcome(routes[key], evidence_dir))
    for key, outcome in outcomes.items():
        routes[key] = dict(routes[key], present={"outcome": outcome})
    exit_code = int(bool(loader.errors) or not result.wasSuccessful() or
                    subcase_issues or any(outcome != "PASS" for outcome in outcomes.values()))
    report = {
        "version": 2,
        "suite": SUITE,
        "pythonVersion": sys.version,
        "planSha256": file_hash(SUCCESSORS),
        "originalPlanSha256": file_hash(PLAN),
        "predecessorCrosswalk": revision["identities"],
        "managedSuccessorsRequireFinalAudit": sorted(name for name, group in revision["behaviorGroups"].items()
                                                     if group.get("managed")),
        "currentSuccessors": {name: outcomes[name] for name in sorted(required_current)},
        "preservedSubcaseCount": sum(expected_subtests.values()),
        "lostSubcases": subcase_issues,
        "baseline": plan["baseline"],
        "discovered": list(tests),
        "discoveryErrors": loader.errors,
        "currentSelected": current,
        "historicalSelected": archived,
        "testsRun": result.testsRun,
        "currentOutcomes": dict(Counter(outcomes.values())),
        "historicalOutcomes": dict(Counter(routes[key]["present"]["outcome"] for key in archived)),
        "historicalReplays": replays,
        "cases": list(routes.values()),
        "events": result.events,
        "exit": exit_code,
    }
    with (results_dir / "python-scripts-accounting.json").open("x", encoding="utf-8", newline="\n") as stream:
        json.dump(report, stream, ensure_ascii=True, indent=2)
        stream.write("\n")
    print(f"Scripts: {len(tests)} discovered, {len(current)} current, {len(archived)} historical",
          flush=True)
    return exit_code


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--results-directory", required=True, type=Path)
    parser.add_argument("--archive-evidence", type=Path,
                        default=os.environ.get("BESHSTAT_PYTHON_ARCHIVE_EVIDENCE"))
    parser.add_argument("--archive-contexts", type=Path,
                        default=os.environ.get("BESHSTAT_PYTHON_ARCHIVE_CONTEXTS"))
    parser.add_argument("--audit-managed-successors", action="store_true",
                        help="read already-produced final TRX receipts without launching suites")
    args = parser.parse_args(argv)
    args.results_directory.mkdir(parents=True, exist_ok=True)
    if args.audit_managed_successors:
        return audit_managed_successors(args.results_directory, SUCCESSORS, PLAN, load_plan, file_hash)
    if (args.results_directory / "python-scripts-accounting.json").exists():
        parser.error("Scripts result directory already contains an execution receipt")
    try:
        return verify(args.results_directory,
                      args.archive_evidence.resolve() if args.archive_evidence else None,
                      args.archive_contexts.resolve() if args.archive_contexts else None)
    except (OSError, ValueError, KeyError) as error:
        with (args.results_directory / "python-scripts-accounting.json").open("x", encoding="utf-8") as stream:
            json.dump(dict(version=1, suite=SUITE, error=str(error), exit=2), stream, ensure_ascii=True)
        print(f"Scripts verification could not account for execution: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
