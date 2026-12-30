"""Synthetic full-TRX/source binding and process-double tests, never managed fits."""
from __future__ import annotations
from pathlib import Path
from types import SimpleNamespace
import copy
import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import xml.etree.ElementTree as ET

SCRIPTS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPTS))
spec = importlib.util.spec_from_file_location("managed_verification_under_test", SCRIPTS / "run_managed_verification.py")
v = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = v
spec.loader.exec_module(v)


class ManagedVerificationTests(unittest.TestCase):
    def write(self, relative, data):
        path = self.root / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(data)
        return path

    def jsonfile(self, relative, value):
        return self.write(relative, (json.dumps(value, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))

    def row(self, project, cls, method, name, occurrence=0, outcome="Passed"):
        suite = v.selection.SUITES[project]
        fields = [suite.tfm, suite.project, suite.assembly, cls, method, name, occurrence]
        return dict(project=project, runtime=suite.tfm, actual_project=suite.project, assembly=suite.assembly,
                    **{"class": cls}, method=method, name=name, occurrence=occurrence, outcome=outcome,
                    canonical_case_identity=json.dumps(fields, ensure_ascii=False, separators=(",", ":")))

    def trx(self, path, rows):
        ns = v.NS
        root = ET.Element(ns + "TestRun")
        results = ET.SubElement(root, ns + "Results")
        definitions = ET.SubElement(root, ns + "TestDefinitions")
        seen = set()
        for i, row in enumerate(rows):
            identifier = row["class"] + "." + row["method"]
            ET.SubElement(results, ns + "UnitTestResult", testId=identifier, executionId="execution-" + str(i),
                          testName=row["name"], outcome=row["outcome"], duration="00:00:00.0010000")
            if identifier not in seen:
                seen.add(identifier)
                definition = ET.SubElement(definitions, ns + "UnitTest", id=identifier)
                ET.SubElement(definition, ns + "TestMethod", className=row["class"], name=row["method"])
        summary = ET.SubElement(root, ns + "ResultSummary")
        ET.SubElement(summary, ns + "Counters", total=str(len(rows)), executed=str(len(rows)),
                      passed=str(sum(x["outcome"] == "Passed" for x in rows)),
                      failed=str(sum(x["outcome"] == "Failed" for x in rows)))
        path.parent.mkdir(parents=True, exist_ok=True)
        ET.ElementTree(root).write(path, encoding="utf-8", xml_declaration=True)

    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix="managed-tool-")
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name) / "checkout"
        self.root.mkdir()
        self.original = Path(temp.name) / "original"
        self.original.mkdir()
        rootpatch = patch.object(v, "ROOT", self.root)
        rootpatch.start()
        self.addCleanup(rootpatch.stop)
        self.rows = [self.row(name, "Tests." + name.replace(".", "_"), "ActualRoute", "ActualRoute",
                              outcome="Failed" if name == "Common" else "Passed")
                     for name in v.selection.SUITES if name != "Legacy"]
        self.rows += [self.row("Legacy", "Tests.LegacyHost", "NullContract", "NullContract ()", 0),
                      self.row("Legacy", "Tests.LegacyHost", "NullContract", "NullContract ()", 1),
                      self.row("Legacy", "Tests.LegacyOther", "Independent", "Independent", outcome="Failed")]
        self.catalog = self.write(".beshstat-review/snapshot/cases.jsonl",
                                  b"".join((json.dumps(x, ensure_ascii=False) + "\n").encode("utf-8") for x in self.rows))
        self.policy = self.jsonfile("scripts/managed-verification-profiles.json", {
            "schema": "managed-development-profile-v1", "legacy_classes": ["Tests.LegacyHost"],
            "legacy_methods": [], "rationale": "Synthetic broad modern + whole actual legacy host group; never outcome based"})
        self.settings = self.write(".beshstat-review/snapshot/serial.runsettings", b"<RunSettings><RunConfiguration><MaxCpuCount>1</MaxCpuCount></RunConfiguration><MSTest><Parallelize><Workers>1</Workers><Scope>MethodLevel</Scope></Parallelize></MSTest></RunSettings>")
        self.input_plan = self.write(".beshstat-review/snapshot/synthetic-plan.json", b"synthetic metadata only")
        payload = b"frozen\x00input\n"
        (self.original / "evidence").mkdir()
        (self.original / "evidence/input.txt").write_bytes(payload)
        self.write("evidence/input.txt", payload)
        self.input_authority = v.inputs.PlanAuthority(v.sha(self.input_plan), 1, len(payload))
        self.plan = v.inputs.ApprovedPlan(self.input_authority, self.original, "historical-lineage-only",
                                         (v.inputs.InputSpec("evidence/input.txt", len(payload), __import__("hashlib").sha256(payload).hexdigest(), "CANDIDATE/NOT_GOLDEN synthetic original"),))
        authoritypatch = patch.object(v.inputs, "APPROVED_AUTHORITY", self.input_authority)
        authoritypatch.start()
        self.addCleanup(authoritypatch.stop)
        self.vstest = self.write("test-platform/vstest.console.exe", b"synthetic process-double only, not executable")
        assemblies = {name: v.file_pin(self.write(path, ("synthetic-test-" + name).encode())) for name, path in v.ASSEMBLIES.items()}
        own = {name: v.file_pin(self.write(path, ("synthetic-own-" + name).encode())) for name, path in v.OWN_ASSEMBLIES.items()}
        source = self.write("Synthetic/Inputs.vb", b"'Synthetic compiler metadata fixture only\n")
        reference = self.write("Synthetic/reference.dll", b"synthetic reference only")
        primaries = {}
        for name in v.selection.SUITES:
            records = [x for x in self.rows if x["project"] == name]
            path = self.root / ".beshstat-review/snapshot" / (name + ".trx")
            self.trx(path, records)
            primaries[name] = {**v.file_pin(path), "cases": len(records), "actual_exit": 1 if any(x["outcome"] == "Failed" for x in records) else 0}
        joined = []
        for row in self.rows:
            joined.append({"canonical_case_identity": row["canonical_case_identity"], "compiled_source": {
                "source_match_count": 1, "compiled_token": "06000001",
                "source_matches": [{"File": "Synthetic/Inputs.vb", "Line": 1, "Signature": "Synthetic metadata fixture, not a real compilation"}]}})
        sourcejoin = self.write(".beshstat-review/snapshot/source-join.jsonl", b"".join((json.dumps(x) + "\n").encode() for x in joined))
        compiler_sources = self.jsonfile(".beshstat-review/snapshot/compiler-sources.json", [
            {"project": name, "path": "Synthetic/Inputs.vb", "pin": {**v.file_pin(source), "path": "Synthetic/Inputs.vb"}, "evaluated_compile_matches": [{"link": ""}]}
            for name in v.selection.SUITES])
        projects = []
        for name, suite in v.selection.SUITES.items():
            args = self.write(".beshstat-review/snapshot/" + name + ".arguments.txt", b"synthetic compiler arguments, not a real build")
            props = {"Project": str(self.root / suite.project), "TargetFramework": suite.tfm,
                     "Configuration": "Debug", "TargetPath": str(self.root / v.ASSEMBLIES[name])}
            if name == "Legacy":
                props.update(TargetFramework="", TargetFrameworkVersion="v4.8", TargetFrameworkIdentifier=".NETFramework")
            projects.append({"label": name, "properties": props, "compiler_arguments": v.file_pin(args)})
        compiled_projects = self.jsonfile(".beshstat-review/snapshot/projects.json", projects)
        providers = self.jsonfile(".beshstat-review/snapshot/providers.json", {"synthetic_typed_inputset": [None, ""], "historical_rawordinal_mapping": "NOT_OBSERVABLE"})
        builds = self.jsonfile(".beshstat-review/snapshot/builds.json", {"scope": "Synthetic shape tests; no actual compiler launched"})
        self.binding_data = {"schema": "managed-build-catalog-v1", "source_root": str(self.root), "complete_full_profile": True,
            "catalog": {**v.file_pin(self.catalog), "total": len(self.rows)}, "primary_trxs": primaries,
            "assemblies": assemblies, "own_assemblies": own, "source_pins": [v.file_pin(source)],
            "reference_pins": [v.file_pin(reference)], "settings": v.file_pin(self.settings),
            "input_plan": v.file_pin(self.input_plan), "profile_policy": v.file_pin(self.policy),
            "proofs": {"compiled_case_source_join": v.file_pin(sourcejoin), "compiled_projects": v.file_pin(compiled_projects),
                       "compiler_sources": v.file_pin(compiler_sources), "typed_provider_map": v.file_pin(providers), "build_commands": v.file_pin(builds)}}
        self.binding = self.jsonfile(".beshstat-review/snapshot/binding.json", self.binding_data)

    def args(self, profile="full", execute=False, binding=None):
        return SimpleNamespace(profile=profile, execute=execute, binding=binding, policy=self.policy,
                               input_plan=self.input_plan, original_input_root=self.original,
                               settings=self.settings, results_directory=self.root / ".beshstat-review/run",
                               vstest=self.vstest)

    def validate(self):
        return v.validate_binding(self.binding, self.policy, self.settings, self.input_plan)

    def assert_code(self, code, function):
        with self.assertRaises((v.VerificationError, v.selection.SelectionError)) as caught:
            function()
        self.assertEqual(code, caught.exception.code)

    def test_primary_trx_parser_retains_exact_duplicate_multiplicity(self):
        rows = v.read_trx(Path(self.binding_data["primary_trxs"]["Legacy"]["path"]), "Legacy")
        self.assertEqual([0, 1], [x["occurrence"] for x in rows if x["method"] == "NullContract"])
        self.assertEqual(v._identity_counter([x for x in self.rows if x["project"] == "Legacy"]), v._identity_counter(rows))

    def test_complete_primary_bound_catalog_is_a_shape_proof_not_numeric_oracle(self):
        rows, _ = self.validate()
        self.assertEqual(v._identity_counter(self.rows), v._identity_counter(rows))

    def test_self_rehashed_incomplete_caller_catalog_is_rejected_by_primary_trxs(self):
        self.catalog.write_text("\n".join(json.dumps(x) for x in self.rows[:-1]) + "\n", encoding="utf-8")
        self.binding_data["catalog"] = {**v.file_pin(self.catalog), "total": len(self.rows) - 1}
        self.binding.write_text(json.dumps(self.binding_data), encoding="utf-8")
        self.assert_code("CATALOG_PRIMARY_MISMATCH", self.validate)

    def test_self_rehashed_outcome_relabel_cannot_hide_red_omission(self):
        changed = copy.deepcopy(self.rows)
        changed[-1]["outcome"] = "Passed"
        self.catalog.write_text("\n".join(json.dumps(x) for x in changed) + "\n", encoding="utf-8")
        self.binding_data["catalog"] = {**v.file_pin(self.catalog), "total": len(changed)}
        self.binding.write_text(json.dumps(self.binding_data), encoding="utf-8")
        self.assert_code("CATALOG_OUTCOME_MISMATCH", self.validate)

    def test_source_reference_and_assembly_drift_fail_closed(self):
        for pin in [self.binding_data["source_pins"][0], self.binding_data["reference_pins"][0], self.binding_data["assemblies"]["Core"]]:
            path = Path(pin["path"])
            with self.subTest(path=path.relative_to(self.root).as_posix()):
                old = path.read_bytes()
                path.write_bytes(old + b"drift")
                self.assert_code("PIN_DRIFT", self.validate)
                path.write_bytes(old)

    def test_wrong_source_checkout_and_missing_full_project_are_rejected(self):
        data = copy.deepcopy(self.binding_data)
        data["source_root"] = str(self.original)
        self.binding.write_text(json.dumps(data), encoding="utf-8")
        self.assert_code("CATALOG_BINDING_SCHEMA", self.validate)
        data = copy.deepcopy(self.binding_data)
        del data["primary_trxs"]["Execution.Tests"]
        self.binding.write_text(json.dumps(data), encoding="utf-8")
        self.assert_code("PRIMARY_TRX_SCOPE", self.validate)

    def test_duplicate_or_missing_source_join_is_not_accepted(self):
        path = Path(self.binding_data["proofs"]["compiled_case_source_join"]["path"])
        lines = path.read_bytes().splitlines(keepends=True)
        path.write_bytes(b"".join(lines[:-1] + [lines[0]]))
        self.binding_data["proofs"]["compiled_case_source_join"] = v.file_pin(path)
        self.binding.write_text(json.dumps(self.binding_data), encoding="utf-8")
        self.assert_code("SOURCE_JOIN_CASE_MISMATCH", self.validate)

    def test_default_command_plan_is_all_five_no_build_no_restore_without_filters(self):
        planned = v.commands(None, self.root / ".beshstat-review/output", self.settings, self.vstest)
        self.assertEqual(set(v.selection.SUITES), {x["project"] for x in planned})
        self.assertFalse(any("filter" in arg.lower() for row in planned for arg in row["argv"]))
        for row in planned:
            if row["project"] != "Legacy":
                self.assertIn("--no-build", row["argv"])
                self.assertIn("--no-restore", row["argv"])
        self.assertEqual(str(self.vstest), next(x for x in planned if x["project"] == "Legacy")["argv"][0])

    def test_fast_binding_is_required_before_any_launch(self):
        with patch.object(v.subprocess, "run") as launch:
            self.assert_code("FAST_BINDING_REQUIRED", lambda: v.run(self.args("fast", True)))
        launch.assert_not_called()

    def test_command_plan_never_launches_or_claims_pass(self):
        with patch.object(v.inputs, "load_approved_plan", return_value=self.plan), patch.object(v.subprocess, "run") as launch:
            self.assertEqual(0, v.run(self.args()))
        launch.assert_not_called()
        result = v.load_json(self.root / ".beshstat-review/run/result.json")
        self.assertEqual("NOT_RUN_COMMAND_PLAN_ONLY", result["status"])
        self.assertFalse(result["all_cases_pass"])

    def test_process_double_attempts_remaining_suites_and_preserves_nonzero_exits(self):
        calls = []
        def fake_process(argv, **kwargs):
            self.assertFalse(kwargs["shell"])
            if "--results-directory" in argv:
                folder = Path(argv[argv.index("--results-directory") + 1])
            else:
                folder = Path(next(x.split(":", 1)[1] for x in argv if x.startswith("/ResultsDirectory:")))
            name = folder.name
            calls.append(name)
            self.trx(folder / "results.trx", [x for x in self.rows if x["project"] == name])
            return subprocess.CompletedProcess(argv, 1 if name in {"Common", "Legacy"} else 0)
        with patch.object(v.inputs, "load_approved_plan", return_value=self.plan), patch.object(v.subprocess, "run", side_effect=fake_process):
            self.assertEqual(1, v.run(self.args(execute=True)))
        self.assertEqual(list(v.selection.SUITES), calls)
        result = v.load_json(self.root / ".beshstat-review/run/result.json")
        self.assertEqual(2, result["actual_outcomes"]["Failed"])
        self.assertEqual(1, result["actual_child_exits"]["Common"])
        self.assertEqual(1, result["actual_child_exits"]["Legacy"])
        self.assertEqual([], result["omitted"])

    def test_missing_primary_after_child_zero_is_not_a_passing_census(self):
        with patch.object(v.inputs, "load_approved_plan", return_value=self.plan), patch.object(v.subprocess, "run", return_value=subprocess.CompletedProcess([], 0)) as launch:
            self.assertEqual(2, v.run(self.args(execute=True)))
        self.assertEqual(5, launch.call_count)
        result = v.load_json(self.root / ".beshstat-review/run/result.json")
        self.assertFalse(result["all_cases_pass"])
        self.assertEqual(5, len(result["errors"]))

    def test_differing_real_input_refuses_before_launch_without_copy_or_skip(self):
        self.write("evidence/input.txt", b"owner-change")
        with patch.object(v.inputs, "load_approved_plan", return_value=self.plan), patch.object(v.subprocess, "run") as launch:
            with self.assertRaises(v.inputs.PreflightError) as caught:
                v.run(self.args(execute=True))
        self.assertEqual("INPUT_PREFLIGHT", caught.exception.code)
        launch.assert_not_called()
        self.assertEqual(b"owner-change", (self.root / "evidence/input.txt").read_bytes())

    def test_results_cannot_escape_or_overwrite_a_prior_attempt(self):
        self.assert_code("RESULT_SCOPE", lambda: v._result_root(self.root.parent / "outside", self.original))
        existing = self.root / ".beshstat-review/old"
        existing.mkdir(parents=True)
        (existing / "owner.txt").write_bytes(b"original")
        self.assert_code("RESULT_COLLISION", lambda: v._result_root(existing, self.original))
        self.assertEqual(b"original", (existing / "owner.txt").read_bytes())

    def test_nonserial_or_hidden_filter_settings_are_refused(self):
        self.settings.write_text("<RunSettings><RunConfiguration><MaxCpuCount>4</MaxCpuCount></RunConfiguration></RunSettings>")
        self.assert_code("RUNSETTINGS_SERIAL", lambda: v.serial_settings(self.settings))
        self.settings.write_text("<RunSettings><RunConfiguration><MaxCpuCount>1</MaxCpuCount><TestCaseFilter>passed_only</TestCaseFilter></RunConfiguration><MSTest><Parallelize><Workers>1</Workers><Scope>MethodLevel</Scope></Parallelize></MSTest></RunSettings>")
        self.assert_code("RUNSETTINGS_FILTER", lambda: v.serial_settings(self.settings))

    def test_sensitive_key_pin_is_refused_before_any_file_read(self):
        pin = {"path": str(self.root / "private.pfx"), "bytes": 0, "sha256": "0" * 64}
        with patch.object(Path, "open") as read:
            self.assert_code("SENSITIVE_PIN", lambda: v.check_pin(pin))
        read.assert_not_called()


if __name__ == "__main__":
    unittest.main(verbosity=2)
