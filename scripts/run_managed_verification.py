"""Serial, prebuilt Debug full/fast managed verification with exact receipts.

Default selection is all five actual managed projects without a test filter.
Default action is a command plan; --execute is required to launch tests. No
build, restore, install, Release or native/Office/browser activation is performed.
Fast is limited to a pinned current-build full-census snapshot. Drift requires
a new complete full snapshot; omissions never become PASS or a release waiver.
"""
from __future__ import annotations
from collections import Counter, defaultdict
from pathlib import Path
import argparse
import datetime
import hashlib
import json
import os
import subprocess
import sys
import time
import xml.etree.ElementTree as ET
import managed_selection as selection
import protected_test_inputs as inputs

ROOT = Path(__file__).resolve().parents[1]
NS = "{http://microsoft.com/schemas/VisualStudio/TeamTest/2010}"
ASSEMBLIES = {
    "Core": "BESHStat.Core.Tests/bin/Debug/net10.0/BESHStat.Core.Tests.dll",
    "Common": "BESHStat.Excel.Common.Tests/bin/Debug/net10.0/BESHStat.Excel.Common.Tests.dll",
    "Legacy": "BESHStatNG.Test/bin/Debug/BESHStatNG.Test.dll",
    "OfficeAddin.Tests": "BESHStat.OfficeAddin/tests/bin/Debug/net10.0/OfficeAddin.Tests.dll",
    "Execution.Tests": "BESHStat.WasmSmoke/tests/Execution/bin/Debug/net10.0/Execution.Tests.dll",
}
OWN_ASSEMBLIES = {
    "Core": "BESHstatNG/bin/Debug/BESHStat.Core.dll",
    "Common": "BESHstatNG/bin/Debug/BESHStat.Excel.Common.dll",
    "WindowsHost": "BESHstatNG/bin/Debug/BESHStatNG.dll",
}
DEFAULT_VSTEST = Path("C:/Program Files/Microsoft Visual Studio/18/Community/Common7/IDE/Extensions/TestPlatform/vstest.console.exe")
PROOF_KEYS = {"compiled_case_source_join", "compiled_projects", "compiler_sources", "typed_provider_map", "build_commands"}


class VerificationError(ValueError):
    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code = code


def sha(path: Path) -> str:
    with Path(path).open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def file_pin(path: Path) -> dict:
    path = Path(path).resolve()
    return {"path": str(path), "bytes": path.stat().st_size, "sha256": sha(path)}


def check_pin(pin: dict, *, expected_path: Path | None = None) -> Path:
    if (not isinstance(pin, dict) or not isinstance(pin.get("path"), str)
            or type(pin.get("bytes")) is not int or not isinstance(pin.get("sha256"), str)):
        raise VerificationError("PIN_SCHEMA", "File pin requires exact path/size/SHA256")
    path = Path(pin["path"]).resolve()
    if path.suffix.casefold() in {".snk", ".pfx", ".p12", ".pem", ".key"}:
        raise VerificationError("SENSITIVE_PIN", "Signing/private key bodies are never read by the test coordinator")
    if expected_path is not None and path != expected_path.resolve():
        raise VerificationError("PIN_PATH", "Pinned path differs from the intended input/assembly")
    if not path.is_file() or path.stat().st_size != pin["bytes"] or sha(path) != pin["sha256"]:
        raise VerificationError("PIN_DRIFT", "A current pinned file is missing or different: " + str(path))
    return path


def load_json(path: Path):
    if Path(path).suffix.casefold() in {".snk", ".pfx", ".p12", ".pem", ".key"}:
        raise VerificationError("SENSITIVE_PIN", "Signing/private key bodies are never read by the test coordinator")
    with Path(path).open("r", encoding="utf-8-sig") as stream:
        return json.load(stream)


def save_new(path: Path, value) -> None:
    raw = json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False).encode("utf-8") + b"\n"
    with Path(path).open("xb") as stream:
        stream.write(raw)


def read_trx(path: Path, suite_name: str) -> list[dict]:
    """Stream primary TRX identities; never retain/rewrite large stdout bodies."""
    if suite_name not in selection.SUITES:
        raise VerificationError("UNKNOWN_PROJECT", "Unknown actual test project")
    spec = selection.SUITES[suite_name]
    definitions = {}
    results = []
    counters = None
    execution_ids = set()
    for _, node in ET.iterparse(path, events=("end",)):
        if node.tag == NS + "UnitTest":
            method = node.find(NS + "TestMethod")
            if method is None:
                raise VerificationError("TRX_DEFINITION", "Actual UnitTest lacks TestMethod")
            definition = (method.attrib.get("className", ""), method.attrib.get("name", ""))
            identifier = node.attrib.get("id")
            if not identifier or not all(definition):
                raise VerificationError("TRX_DEFINITION", "Actual definition lacks identity fields")
            if identifier in definitions and definitions[identifier] != definition:
                raise VerificationError("TRX_DEFINITION_COLLISION", "Stable test ID has conflicting definitions")
            definitions[identifier] = definition
            node.clear()
        elif node.tag == NS + "UnitTestResult":
            attributes = dict(node.attrib)
            execution = attributes.get("executionId")
            if not execution or execution in execution_ids:
                raise VerificationError("TRX_EXECUTION_COLLISION", "Actual execution GUID is missing/duplicated")
            execution_ids.add(execution)
            results.append(attributes)
            node.clear()
        elif node.tag == NS + "Counters":
            counters = dict(node.attrib)
            node.clear()
        elif node.tag in {NS + "Output", NS + "ErrorInfo", NS + "StdOut", NS + "StdErr"}:
            node.clear()
    if not results or counters is None:
        raise VerificationError("ZERO_OR_MALFORMED_TRX", "Primary TRX has no completed cases/counters")
    if int(counters.get("total", -1)) != len(results):
        raise VerificationError("TRX_COUNTERS", "Actual TRX total differs from its result population")
    outcomes = Counter(x.get("outcome") for x in results)
    for field, outcome in [("passed", "Passed"), ("failed", "Failed")]:
        if int(counters.get(field, -1)) != outcomes[outcome]:
            raise VerificationError("TRX_COUNTERS", "Actual TRX outcome counter differs from result records")
    rows = []
    occurrences = Counter()
    for attributes in results:
        test_id = attributes.get("testId")
        if test_id not in definitions:
            raise VerificationError("TRX_DEFINITION", "Actual result lacks a registered definition")
        cls, method = definitions[test_id]
        name = attributes.get("testName", "")
        prefix = (spec.tfm, spec.project, spec.assembly, cls, method, name)
        occurrence = occurrences[prefix]
        occurrences[prefix] += 1
        fields = [*prefix, occurrence]
        rows.append({"canonical_case_identity": json.dumps(fields, ensure_ascii=False, separators=(",", ":")),
                     "runtime": spec.tfm, "project": suite_name, "actual_project": spec.project,
                     "assembly": spec.assembly, "class": cls, "method": method, "name": name,
                     "occurrence": occurrence, "outcome": attributes.get("outcome"),
                     "testId": test_id, "executionId": attributes["executionId"],
                     "raw_trx": str(Path(path).resolve()), "duration": attributes.get("duration")})
    return rows


def serial_settings(path: Path) -> None:
    if path.stat().st_size > 64_000:
        raise VerificationError("RUNSETTINGS_SCHEMA", "Unexpectedly large runsettings file")
    root = ET.parse(path).getroot()
    if (root.findtext("RunConfiguration/MaxCpuCount") != "1"
            or root.findtext("MSTest/Parallelize/Workers") != "1"
            or root.findtext("MSTest/Parallelize/Scope") != "MethodLevel"):
        raise VerificationError("RUNSETTINGS_SERIAL", "Profile requires the declared serial settings")
    if any("filter" in node.tag.lower() for node in root.iter()):
        raise VerificationError("RUNSETTINGS_FILTER", "Hidden runsettings filters are not allowed")


def read_case_ledger(path: Path) -> list[dict]:
    with path.open("r", encoding="utf-8") as stream:
        return [json.loads(line) for line in stream if line.strip()]


def _identity_counter(rows: list[dict]) -> Counter:
    return Counter(selection.identity_fields(row) for row in rows)


def validate_binding(binding_path: Path, policy_path: Path, settings_path: Path,
                     input_plan_path: Path) -> tuple[list[dict], dict]:
    binding = load_json(binding_path)
    if (not isinstance(binding, dict) or binding.get("schema") != "managed-build-catalog-v1"
            or binding.get("complete_full_profile") is not True
            or Path(binding.get("source_root", "")).resolve() != ROOT.resolve()):
        raise VerificationError("CATALOG_BINDING_SCHEMA", "Fast requires a complete current-build full-census binding")
    catalog_path = check_pin(binding["catalog"])
    rows = read_case_ledger(catalog_path)
    selection.validate_catalog(rows)
    if type(binding["catalog"].get("total")) is not int or binding["catalog"]["total"] != len(rows):
        raise VerificationError("CATALOG_COUNT", "Catalog total differs from exact current raw identities")
    primaries = binding.get("primary_trxs")
    if not isinstance(primaries, dict) or set(primaries) != set(selection.SUITES):
        raise VerificationError("PRIMARY_TRX_SCOPE", "All five actual full primary TRXs are required")
    observed = []
    for name in selection.SUITES:
        pin = primaries[name]
        path = check_pin(pin)
        if path.suffix.casefold() != ".trx" or type(pin.get("actual_exit")) is not int:
            raise VerificationError("PRIMARY_TRX_SCHEMA", "Primary TRX and actual child exit are required")
        cases = read_trx(path, name)
        if pin.get("cases") != len(cases):
            raise VerificationError("PRIMARY_TRX_COUNT", "Pinned full-suite count differs from actual TRX")
        observed.extend(cases)
    selection.validate_catalog(observed)
    if _identity_counter(rows) != _identity_counter(observed):
        raise VerificationError("CATALOG_PRIMARY_MISMATCH", "Caller catalog is not the complete pinned full TRX population")
    # Outcomes are independently checked too; an incomplete/self-rehashed catalog
    # cannot relabel a retained red record as green in omission metadata.
    observed_status = {selection.identity_fields(x): x["outcome"] for x in observed}
    if any(x.get("outcome") != observed_status[selection.identity_fields(x)] for x in rows):
        raise VerificationError("CATALOG_OUTCOME_MISMATCH", "Catalog outcomes differ from actual pinned full TRXs")
    assemblies = binding.get("assemblies")
    if not isinstance(assemblies, dict) or set(assemblies) != set(ASSEMBLIES):
        raise VerificationError("ASSEMBLY_SCOPE", "Every actual current test assembly must be bound")
    for name, relative in ASSEMBLIES.items():
        check_pin(assemblies[name], expected_path=ROOT / relative)
    own = binding.get("own_assemblies")
    if not isinstance(own, dict) or set(own) != set(OWN_ASSEMBLIES):
        raise VerificationError("OWN_ASSEMBLY_SCOPE", "Current Core/Common/host identities must be bound")
    for name, relative in OWN_ASSEMBLIES.items():
        check_pin(own[name], expected_path=ROOT / relative)
    for name in ["source_pins", "reference_pins"]:
        pins = binding.get(name)
        if not isinstance(pins, list) or not pins:
            raise VerificationError("SOURCE_BUILD_SCOPE", "Actual compiler/provider/source/reference pins are required")
        seen = set()
        for pin in pins:
            path = check_pin(pin)
            if str(path).casefold() in seen:
                raise VerificationError("DUPLICATE_PIN", "Duplicate source/reference binding")
            seen.add(str(path).casefold())
    proofs = binding.get("proofs")
    if not isinstance(proofs, dict) or set(proofs) != PROOF_KEYS:
        raise VerificationError("SOURCE_PROOF_SCOPE", "Actual compiled/source/provider/build proof set is required")
    for pin in proofs.values():
        check_pin(pin)
    # Source join completeness is independently compared with the primary census;
    # it is not replaced by hashing current source and accepting it automatically.
    source_join = read_case_ledger(Path(proofs["compiled_case_source_join"]["path"]))
    join_counter = Counter()
    for row in source_join:
        fields = json.loads(row["canonical_case_identity"])
        join_counter[tuple(fields)] += 1
        declaration = row.get("compiled_source")
        if (not isinstance(declaration, dict) or declaration.get("source_match_count") != 1
                or not declaration.get("compiled_token") or len(declaration.get("source_matches", [])) != 1):
            raise VerificationError("SOURCE_JOIN_DECLARATION", "Runtime case lacks its exact registered compiled/source declaration")
    if join_counter != _identity_counter(rows):
        raise VerificationError("SOURCE_JOIN_CASE_MISMATCH", "Compiled/source case join is incomplete or duplicated")
    compiler_sources = load_json(Path(proofs["compiler_sources"]["path"]))
    if not isinstance(compiler_sources, list) or not compiler_sources:
        raise VerificationError("COMPILER_SOURCE_SCHEMA", "Actual evaluated Compile source inventory is required")
    pinned_sources = {str(Path(x["path"]).resolve()).casefold(): x for x in binding["source_pins"]}
    for row in compiler_sources:
        relative = row["path"]
        path = Path(relative)
        path = path if path.is_absolute() else ROOT / path
        if not row.get("evaluated_compile_matches") or row.get("project") not in selection.SUITES:
            raise VerificationError("COMPILE_REGISTRATION", "Source lacks an actual evaluated Compile registration")
        if str(path.resolve()).casefold() not in pinned_sources:
            raise VerificationError("COMPILE_SOURCE_UNPINNED", "Evaluated compiler source is absent from the source binding")
        check_pin({**row["pin"], "path": str(path)})
    projects = load_json(Path(proofs["compiled_projects"]["path"]))
    if not isinstance(projects, list) or {x.get("label") for x in projects} != set(selection.SUITES) or len(projects) != 5:
        raise VerificationError("COMPILED_PROJECT_SCOPE", "Actual compiler inventory requires exactly five test projects")
    for project in projects:
        name = project["label"]
        props = project["properties"]
        expected = selection.SUITES[name]
        framework_ok = (props.get("TargetFramework") == expected.tfm
                        if name != "Legacy" else props.get("TargetFramework") in {"", "net48"}
                        and props.get("TargetFrameworkVersion") == "v4.8"
                        and props.get("TargetFrameworkIdentifier") == ".NETFramework")
        if (not framework_ok or props.get("Configuration") != "Debug"
                or Path(props.get("Project", "")).resolve() != (ROOT / expected.project).resolve()
                or Path(props.get("TargetPath", "")).resolve() != (ROOT / ASSEMBLIES[name]).resolve()):
            raise VerificationError("COMPILED_PROJECT_CONTRACT", "Actual compiler project/TFM/output differs")
        check_pin(project["compiler_arguments"])
    check_pin(binding["settings"], expected_path=settings_path)
    check_pin(binding["input_plan"], expected_path=input_plan_path)
    if binding["input_plan"]["sha256"] != inputs.APPROVED_AUTHORITY.sha256:
        raise VerificationError("INPUT_AUTHORITY", "Binding does not preserve original input-plan authority")
    check_pin(binding["profile_policy"], expected_path=policy_path)
    serial_settings(settings_path)
    return rows, binding


def commands(plan: dict | None, result_root: Path, settings: Path, vstest: Path) -> list[dict]:
    result = []
    for name, spec in selection.SUITES.items():
        folder = result_root / name
        if name == "Legacy":
            argv = [str(vstest), str(ROOT / ASSEMBLIES[name]), "/Settings:" + str(settings),
                    "/Logger:trx;LogFileName=results.trx", "/ResultsDirectory:" + str(folder)]
        else:
            argv = ["dotnet", "test", spec.project, "-c", "Debug", "--no-build", "--no-restore",
                    "--settings", str(settings), "--logger", "trx;LogFileName=results.trx",
                    "--results-directory", str(folder)]
        expression = plan["filters"][name] if plan else None
        if expression:
            argv += (["/TestCaseFilter:" + expression] if name == "Legacy" else ["--filter", expression])
        result.append({"project": name, "argv": argv, "cwd": str(ROOT), "results_directory": str(folder)})
    return result


def _result_root(path: Path, original_root: Path) -> Path:
    path = path.absolute()
    checkout = ROOT.resolve()
    original = original_root.resolve()
    permitted = [checkout / ".beshstat-review"]
    if checkout.is_relative_to(original / ".beshstat-review"):
        permitted.append(checkout.parent)
    elif checkout == original:
        permitted.append(original / ".beshstat-review")
    if not any(path.resolve().is_relative_to(root) for root in permitted):
        raise VerificationError("RESULT_SCOPE", "Results must stay in the local review area")
    if path.exists() or path.is_symlink():
        raise VerificationError("RESULT_COLLISION", "Refusing to overwrite an existing run")
    owner = checkout if path.is_relative_to(checkout) else original
    inputs._guard(owner, path.relative_to(owner).as_posix())
    path.mkdir(parents=True, exist_ok=False)
    inputs._guard(owner, path.relative_to(owner).as_posix())
    return path


def run(args) -> int:
    setup_started = time.monotonic()
    if args.profile == "fast" and args.binding is None:
        raise VerificationError("FAST_BINDING_REQUIRED", "Fast requires a pinned current-build complete full snapshot")
    input_plan = inputs.load_approved_plan(args.input_plan)
    settings = args.settings.resolve()
    serial_settings(settings)
    policy_path = args.policy.resolve()
    plan = None
    binding = None
    if args.binding is not None:
        rows, binding = validate_binding(args.binding, policy_path, settings, args.input_plan.resolve())
        plan = selection.plan_profile(args.profile, rows, load_json(policy_path) if args.profile == "fast" else None)
    for relative in ASSEMBLIES.values():
        if not (ROOT / relative).is_file():
            raise VerificationError("ASSEMBLY_MISSING", "Serial prebuilt Debug assemblies are required; no implicit build")
    if not args.vstest.is_file():
        raise VerificationError("VSTEST_MISSING", "Installed legacy test platform is unavailable")
    out = _result_root(args.results_directory, input_plan.original_source_root)
    inputs.run_preflight(input_plan, args.original_input_root, ROOT, out / "input-before")
    planned = commands(plan, out, settings, args.vstest)
    before_assemblies = {name: file_pin(ROOT / path) for name, path in ASSEMBLIES.items()}
    manifest = {"schema": "managed-verification-run-v1", "profile": args.profile,
                "execute": args.execute, "source_root": str(ROOT), "commands": planned,
                "settings": file_pin(settings), "input_plan": file_pin(args.input_plan),
                "policy": file_pin(policy_path) if args.profile == "fast" else None,
                "binding": file_pin(args.binding) if args.binding else None,
                "assemblies_before": before_assemblies, "selection": plan,
                "scope": "Current-build-snapshot development selection" if args.profile == "fast" else "Unfiltered prebuilt five-project managed population; external build provenance required when no catalog binding supplied",
                "no_restore_build_release_or_native": True}
    save_new(out / "command-plan.json", manifest)
    if not args.execute:
        save_new(out / "result.json", {"status": "NOT_RUN_COMMAND_PLAN_ONLY", "profile": args.profile,
                                      "actual_cases_executed": 0, "all_cases_pass": False})
        print("NOT_RUN_COMMAND_PLAN_ONLY", str(out))
        return 0
    actual = []
    exits = {}
    launches = []
    parse_errors = []
    started = time.monotonic()
    setup_wall = started - setup_started
    for command in planned:
        name = command["project"]
        folder = Path(command["results_directory"])
        folder.mkdir(exist_ok=False)
        temporary = folder / "temp"
        temporary.mkdir()
        env = os.environ.copy()
        env.update(TEMP=str(temporary), TMP=str(temporary), TMPDIR=str(temporary),
                   PYTHONDONTWRITEBYTECODE="1", DOTNET_CLI_TELEMETRY_OPTOUT="1",
                   DOTNET_SKIP_FIRST_TIME_EXPERIENCE="1", DOTNET_CLI_WORKLOAD_UPDATE_NOTIFY_DISABLE="true",
                   BESHSTAT_04A02_SOURCE_ROOT=str(ROOT), VSTestSetting=str(settings))
        capture = folder / "captures"
        for key, leaf in [("BESH_TYPED_CAPTURE", "typed"), ("BESH_5961_CAPTURE", "report"),
                          ("BESH_INPUT_CHART_CAPTURE", "charts"), ("BESH_CHART_SEMANTIC_CAPTURE", "semantics"),
                          ("BESH_MCB_CAPTURE", "mcb"), ("BESH_DUNNETT_PROBABILITIES", "dunnett")]:
            target = capture / leaf
            target.mkdir(parents=True, exist_ok=True)
            env[key] = str(target)
        env["BESH_DUNNETT_CAPTURE"] = str(capture / "dunnett/worked.tsv")
        row = {**command, "started_utc": datetime.datetime.now(datetime.timezone.utc).isoformat()}
        begin = time.monotonic()
        with (folder / "stdout.log").open("xb") as stdout, (folder / "stderr.log").open("xb") as stderr:
            try:
                child = subprocess.run(command["argv"], cwd=ROOT, env=env, stdout=stdout,
                                       stderr=stderr, shell=False)
                exits[name] = child.returncode
            except OSError as exc:
                exits[name] = None
                row["launch_error"] = str(exc)
        row.update(actual_exit=exits[name], monotonic_wall_seconds=time.monotonic() - begin)
        trx = folder / "results.trx"
        if trx.exists():
            try:
                cases = read_trx(trx, name)
                actual.extend(cases)
                row["actual_cases"] = len(cases)
                row["raw_trx"] = file_pin(trx)
            except (OSError, VerificationError, ET.ParseError) as exc:
                code = exc.code if isinstance(exc, VerificationError) else "TRX_PARSE_ERROR"
                parse_errors.append({"project": name, "code": code, "message": str(exc)})
        else:
            parse_errors.append({"project": name, "code": "TRX_MISSING"})
        launches.append(row)
        save_new(folder / "command.json", row)
    wall = time.monotonic() - started
    postflight_started = time.monotonic()
    save_new(out / "actual-commands.json", launches)
    with (out / "actual-case-ledger.jsonl").open("x", encoding="utf-8", newline="\n") as stream:
        for row in actual:
            stream.write(json.dumps(row, ensure_ascii=False, separators=(",", ":")) + "\n")
    inputs.run_preflight(input_plan, args.original_input_root, ROOT, out / "input-after")
    for name, pin in before_assemblies.items():
        check_pin(pin, expected_path=ROOT / ASSEMBLIES[name])
    if binding is not None:
        # Recheck source/build/reference authority after execution without reparsing
        # the historical full TRXs a second time.
        for key in ["source_pins", "reference_pins"]:
            for pin in binding[key]:
                check_pin(pin)
        for pin in binding["own_assemblies"].values():
            check_pin(pin)
    if parse_errors:
        save_new(out / "result.json", {"status": "VERIFICATION_ERROR", "profile": args.profile,
                                      "actual_child_exits": exits, "actual_cases_observed": len(actual),
                                      "errors": parse_errors, "all_cases_pass": False,
                                      "qualification": "All five selected suites attempted; primary raw failures retained. Incomplete/malformed results never certify a census."})
        print("VERIFICATION_ERROR malformed/missing primary TRX; actual exits retained", file=sys.stderr)
        return 2
    if plan is not None:
        result = selection.validate_executions(plan, actual, exits)
        exit_code = result["actual_exit"]
    else:
        selection.validate_catalog(actual)
        if any(x["outcome"] not in {"Passed", "Failed"} for x in actual):
            raise VerificationError("UNEXPECTED_EXECUTION_OUTCOME", "Unfiltered run contains skipped/unknown outcomes")
        if any(type(x) is not int for x in exits.values()):
            raise VerificationError("CHILD_LAUNCH_ERROR", "An unlaunched suite is not a full passing run")
        exit_code = 1 if any(exits.values()) or any(x["outcome"] == "Failed" for x in actual) else 0
        result = {"profile": "full", "actual_exit": exit_code, "actual_child_exits": exits,
                  "actual_outcomes": dict(Counter(x["outcome"] for x in actual)), "omitted": [],
                  "qualification": "All five prebuilt assemblies unfiltered; no prior full-catalog completeness or fresh compilation claim without external build provenance."}
    result.update(status="COMPLETED_WITH_NONZERO_TEST_EXIT" if exit_code else "COMPLETED_SELECTED_EXECUTIONS",
                  actual_cases_executed=len(actual), monotonic_whole_execution_wall_seconds=wall,
                  child_process_wall_seconds=sum(x["monotonic_wall_seconds"] for x in launches),
                  setup_and_snapshot_validation_wall_seconds=setup_wall,
                  orchestration_and_primary_parse_wall_seconds=wall-sum(x["monotonic_wall_seconds"] for x in launches),
                  postflight_and_accounting_wall_seconds=time.monotonic()-postflight_started,
                  builds_and_setup_in_execution_wall=False, native="NOT_RUN")
    save_new(out / "result.json", result)
    print(result["status"], "profile=" + args.profile, "cases=" + str(len(actual)), "exit=" + str(exit_code))
    return exit_code


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--profile", choices=["full", "fast"], default="full")
    parser.add_argument("--binding", type=Path)
    parser.add_argument("--policy", type=Path, default=ROOT / "scripts/managed-verification-profiles.json")
    parser.add_argument("--input-plan", type=Path, required=True)
    parser.add_argument("--original-input-root", type=Path, required=True)
    parser.add_argument("--settings", type=Path, required=True)
    parser.add_argument("--results-directory", type=Path, required=True)
    parser.add_argument("--vstest", type=Path, default=DEFAULT_VSTEST)
    parser.add_argument("--execute", action="store_true")
    args = parser.parse_args(argv)
    try:
        return run(args)
    except (OSError, ValueError, KeyError, TypeError, ET.ParseError) as exc:
        code = exc.code if isinstance(exc, (VerificationError, selection.SelectionError, inputs.PreflightError)) else "INFRASTRUCTURE_ERROR"
        print(json.dumps({"status": "VERIFICATION_ERROR", "code": code, "message": str(exc)}), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
