"""Synthetic, adversarial IO tests; never provision or rewrite historical inputs."""
from __future__ import annotations
from contextlib import contextmanager, redirect_stderr
from pathlib import Path
from types import SimpleNamespace
import copy
import hashlib
import importlib.util
import io
import json
import os
import stat
import sys
import tempfile
import unittest
from unittest.mock import patch

MODULE = Path(__file__).resolve().parents[1] / "protected_test_inputs.py"
spec = importlib.util.spec_from_file_location("protected_inputs_under_test", MODULE)
p = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = p
spec.loader.exec_module(p)


class ProtectedInputPreflightTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory(prefix="protected-inputs-")
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.source = self.root / "source"
        self.destination = self.root / "checkout"
        self.old_destination = self.root / "historical-checkout"
        self.source.mkdir()
        self.destination.mkdir()
        self.payloads = {
            "evidence/alpha.txt": b"frozen\x00alpha\n",
            "docs/reference.txt": b"independent-reference\r\n",
            "TestResults/old-case.json": b'{"original":"not golden"}\n',
        }
        self.document = {"source_root_readonly": str(self.source),
                         "destination_root": str(self.old_destination), "files": []}
        for name, raw in self.payloads.items():
            path = self.source / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(raw)
            self.document["files"].append({"path": name, "bytes": len(raw),
                "sha256": hashlib.sha256(raw).hexdigest(),
                "reason": "CANDIDATE/NOT_GOLDEN — retain exact original bytes",
                "source_path": str(path), "destination_path": str(self.old_destination / name)})
        self.plan = self.decode(self.document)

    def decode(self, document, *, count=None, size=None):
        raw = json.dumps(document, ensure_ascii=False).encode("utf-8")
        authority = p.PlanAuthority(hashlib.sha256(raw).hexdigest(),
            len(document.get("files", [])) if count is None else count,
            sum(x["bytes"] for x in document.get("files", []) if isinstance(x, dict)
                and type(x.get("bytes")) is int) if size is None else size)
        return p._decode_plan(raw, authority)

    def receipt(self, name="run"):
        return self.source / ".beshstat-review" / name

    def run_preflight(self, *, provision=False, receipt="run"):
        return p.run_preflight(self.plan, self.source, self.destination,
                               self.receipt(receipt), provision_missing=provision)

    def existing_inputs(self):
        return [name for name in self.payloads if (self.destination / name).exists()]

    def provision_exact(self):
        for name, raw in self.payloads.items():
            path = self.destination / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(raw)

    def assert_code(self, code, function):
        with self.assertRaises(p.PreflightError) as caught:
            function()
        self.assertEqual(code, caught.exception.code)
        return caught.exception

    def test_real_cli_authority_is_fixed_and_has_no_hash_override(self):
        self.assertEqual("942b8a203a5b4200369023f2432d3cf8afa12d5f25d9b9031c937ec26328b270",
                         p.APPROVED_AUTHORITY.sha256)
        self.assertEqual((437, 6002676, 376162),
                         (p.APPROVED_AUTHORITY.count, p.APPROVED_AUTHORITY.total_bytes, p.APPROVED_PLAN_BYTES))
        error = io.StringIO()
        with redirect_stderr(error), self.assertRaises(SystemExit) as caught:
            p.main(["--plan", str(self.root / "irrelevant.json"),
                    "--source-root", str(self.source), "--receipt-dir", str(self.receipt()),
                    "--expected-sha256", "self-authored"])
        self.assertEqual(2, caught.exception.code)
        self.assertIn("unrecognized arguments: --expected-sha256", error.getvalue())

    def test_real_loader_refuses_wrong_size_and_same_size_wrong_hash(self):
        path = self.root / "plan.json"
        path.write_bytes(b"{}")
        self.assert_code("PLAN_SIZE", lambda: p.load_approved_plan(path))
        path.write_bytes(b"x" * p.APPROVED_PLAN_BYTES)
        self.assert_code("PLAN_SHA256", lambda: p.load_approved_plan(path))
        self.assertEqual([], self.existing_inputs())

    def test_cli_plan_error_returns_nonzero_without_input_copy(self):
        path = self.root / "invalid.json"
        path.write_bytes(b"{}")
        error = io.StringIO()
        with patch.object(p, "ROOT", self.destination), redirect_stderr(error):
            code = p.main(["--plan", str(path), "--source-root", str(self.source),
                           "--receipt-dir", str(self.receipt()), "--provision-missing"])
        self.assertEqual(2, code)
        self.assertEqual("PREFLIGHT_ERROR", json.loads(error.getvalue())["status"])
        self.assertEqual([], self.existing_inputs())

    def test_synthetic_policy_preserves_original_order_reason_and_lineage(self):
        self.assertEqual(tuple(self.payloads), tuple(x.path for x in self.plan.files))
        self.assertEqual(str(self.old_destination), self.plan.original_destination_root)
        self.assertTrue(all("CANDIDATE/NOT_GOLDEN" in x.reason for x in self.plan.files))

    def test_invalid_json_and_shape_fail_closed(self):
        raw = b"{"
        self.assert_code("PLAN_JSON", lambda: p._decode_plan(raw,
            p.PlanAuthority(hashlib.sha256(raw).hexdigest(), 0, 0)))
        self.assert_code("PLAN_SCHEMA", lambda: self.decode({"files": {}}))
        doc = copy.deepcopy(self.document)
        doc["files"] = ["not a record"]
        self.assert_code("PLAN_SCHEMA", lambda: self.decode(doc))

    def test_wrong_population_count_or_bytes_fails_closed(self):
        self.assert_code("PLAN_POPULATION", lambda: self.decode(self.document, count=2))
        self.assert_code("PLAN_POPULATION", lambda: self.decode(self.document, size=1))

    def test_bad_record_fields_are_not_coerced(self):
        for field, value in [("bytes", True), ("bytes", -1), ("sha256", "123"),
                             ("sha256", "A" * 64), ("reason", "")]:
            with self.subTest(field=field, value=value):
                doc = copy.deepcopy(self.document)
                doc["files"][0][field] = value
                self.assert_code("PLAN_SCHEMA", lambda: self.decode(doc))

    def test_duplicate_and_case_colliding_paths_fail_closed(self):
        for duplicate in ["evidence/alpha.txt", "Evidence/ALPHA.txt"]:
            with self.subTest(path=duplicate):
                doc = copy.deepcopy(self.document)
                row = copy.deepcopy(doc["files"][0])
                row["path"] = duplicate
                doc["files"].append(row)
                self.assert_code("DUPLICATE_PATH", lambda: self.decode(doc))

    def test_unsafe_windows_and_relative_components_are_rejected(self):
        names = ["", "/absolute", "//server/share/file", "C:/absolute", "a\\b",
                 "../escape", "a/../escape", "a//b", "a/./b", "a/", "a:stream",
                 "NUL", "folder/COM1.txt", "LPT9", "CON.csv", "trailing.", "space ", "a/\x00b"]
        for name in names:
            with self.subTest(path=repr(name)):
                self.assert_code("UNSAFE_PATH", lambda: p._relative(name))

    def test_original_absolute_path_authority_is_checked(self):
        for field in ["source_path", "destination_path"]:
            with self.subTest(field=field):
                doc = copy.deepcopy(self.document)
                doc["files"][0][field] = str(self.root / "outside.txt")
                self.assert_code("PLAN_PATH_AUTHORITY", lambda: self.decode(doc))

    def test_wrong_original_source_root_is_refused_before_receipt_or_copy(self):
        wrong = self.root / "wrong-source"
        wrong.mkdir()
        self.assert_code("SOURCE_ROOT_AUTHORITY", lambda: p.run_preflight(
            self.plan, wrong, self.destination, self.receipt(), provision_missing=True))
        self.assertFalse(self.receipt().exists())
        self.assertEqual([], self.existing_inputs())

    def test_receipt_must_stay_inside_local_review_scope(self):
        self.assert_code("RECEIPT_SCOPE", lambda: p.run_preflight(
            self.plan, self.source, self.destination, self.root / "outside-receipt", provision_missing=True))
        self.assertFalse((self.root / "outside-receipt").exists())

    def test_default_verify_missing_never_provisions(self):
        self.assert_code("INPUT_PREFLIGHT", lambda: self.run_preflight())
        self.assertEqual([], self.existing_inputs())
        before = json.loads((self.receipt() / "before.json").read_bytes())
        self.assertEqual(3, len(before["observations"]))
        self.assertEqual(3, len(before["errors"]))

    def test_missing_source_stops_all_copy_but_retains_all_before_observations(self):
        (self.source / "docs/reference.txt").unlink()
        self.assert_code("INPUT_PREFLIGHT", lambda: self.run_preflight(provision=True))
        before = json.loads((self.receipt() / "before.json").read_bytes())
        self.assertEqual(3, len(before["observations"]))
        self.assertEqual("SOURCE_MISSING_OR_DIFFERENT", before["errors"][0]["code"])
        self.assertEqual([], self.existing_inputs())
        self.assertEqual([], json.loads((self.receipt() / "result.json").read_bytes())["copied"])

    def test_wrong_source_hash_refuses_without_filling_other_missing_files(self):
        target = self.source / "evidence/alpha.txt"
        target.write_bytes(b"x" * len(self.payloads["evidence/alpha.txt"]))
        self.assert_code("INPUT_PREFLIGHT", lambda: self.run_preflight(provision=True))
        self.assertEqual([], self.existing_inputs())

    def test_wrong_source_size_is_not_read_as_unbounded_data(self):
        target = self.source / "evidence/alpha.txt"
        target.write_bytes(b"much longer and unapproved source bytes")
        self.assert_code("INPUT_PREFLIGHT", lambda: self.run_preflight(provision=True))
        before = json.loads((self.receipt() / "before.json").read_bytes())
        self.assertIsNone(before["observations"][0]["source"]["sha256"])
        self.assertEqual("NOT_READ_DIFFERENT_SIZE", before["observations"][0]["source"]["hash_scope"])

    def test_differing_existing_destination_is_preserved_and_no_other_copy_starts(self):
        target = self.destination / "docs/reference.txt"
        target.parent.mkdir(parents=True)
        target.write_bytes(b"owner-modification")
        self.assert_code("INPUT_PREFLIGHT", lambda: self.run_preflight(provision=True))
        self.assertEqual(b"owner-modification", target.read_bytes())
        self.assertEqual(["docs/reference.txt"], self.existing_inputs())

    def test_directory_at_input_destination_is_not_a_missing_file_workaround(self):
        target = self.destination / "evidence/alpha.txt"
        target.mkdir(parents=True)
        self.assert_code("INPUT_PREFLIGHT", lambda: self.run_preflight(provision=True))
        result = json.loads((self.receipt() / "result.json").read_bytes())
        self.assertTrue(any(x["code"] == "INPUT_TYPE" for x in result["errors"]))

    def test_explicit_provision_copies_exact_bytes_and_freezes_real_absence_first(self):
        original_write = p._write_new_input
        def verify_before_exists(path, data):
            before = json.loads((self.receipt() / "before.json").read_bytes())
            self.assertTrue(all(not x["destination"]["exists"] for x in before["observations"]))
            original_write(path, data)
        with patch.object(p, "_write_new_input", side_effect=verify_before_exists):
            result = self.run_preflight(provision=True)
        self.assertEqual("PASS_EXACT_ORIGINAL_INPUTS", result["status"])
        self.assertEqual(3, result["copied_count"])
        for name, data in self.payloads.items():
            self.assertEqual(data, (self.destination / name).read_bytes())
        self.assertFalse(self.old_destination.exists(), "Historical destination lineage is never a copy target")

    def test_already_exact_verification_has_no_input_write(self):
        self.provision_exact()
        times = {name: (self.destination / name).stat().st_mtime_ns for name in self.payloads}
        with patch.object(p, "_write_new_input") as write:
            result = self.run_preflight()
        write.assert_not_called()
        self.assertEqual(0, result["copied_count"])
        self.assertEqual(times, {name: (self.destination / name).stat().st_mtime_ns for name in self.payloads})

    def test_explicit_provision_only_fills_absent_files(self):
        target = self.destination / "evidence/alpha.txt"
        target.parent.mkdir(parents=True)
        target.write_bytes(self.payloads["evidence/alpha.txt"])
        stamp = target.stat().st_mtime_ns
        result = self.run_preflight(provision=True)
        self.assertEqual(2, result["copied_count"])
        self.assertEqual(stamp, target.stat().st_mtime_ns)

    def test_repeated_receipt_refuses_and_preserves_original_observations(self):
        self.run_preflight(provision=True)
        before = (self.receipt() / "before.json").read_bytes()
        result = (self.receipt() / "result.json").read_bytes()
        with self.assertRaises(FileExistsError):
            self.run_preflight(provision=True)
        self.assertEqual(before, (self.receipt() / "before.json").read_bytes())
        self.assertEqual(result, (self.receipt() / "result.json").read_bytes())

    def test_windows_reparse_and_symbolic_link_flags_are_recognized(self):
        self.assertTrue(p._reparse(SimpleNamespace(st_mode=stat.S_IFDIR, st_file_attributes=0x400)))
        self.assertTrue(p._reparse(SimpleNamespace(st_mode=stat.S_IFLNK)))
        self.assertFalse(p._reparse(SimpleNamespace(st_mode=stat.S_IFDIR)))

    def test_reparse_input_component_refuses_before_copy(self):
        forbidden = (self.source / "evidence").lstat().st_ino
        original = p._reparse
        with patch.object(p, "_reparse", side_effect=lambda info: info.st_ino == forbidden or original(info)):
            self.assert_code("INPUT_PREFLIGHT", lambda: self.run_preflight(provision=True))
        result = json.loads((self.receipt() / "result.json").read_bytes())
        self.assertTrue(any(x["code"] == "PATH_REPARSE" for x in result["errors"]))
        self.assertEqual([], self.existing_inputs())

    def test_reparse_root_is_not_followed(self):
        forbidden = self.source.lstat().st_ino
        original = p._reparse
        with patch.object(p, "_reparse", side_effect=lambda info: info.st_ino == forbidden or original(info)):
            self.assert_code("ROOT_REPARSE", lambda: self.run_preflight(provision=True))
        self.assertFalse(self.receipt().exists())

    def test_changed_source_during_read_is_a_preflight_error(self):
        target = self.source / "evidence/alpha.txt"
        original_open = Path.open
        @contextmanager
        def changed_open(path, *args, **kwargs):
            with original_open(path, *args, **kwargs) as stream:
                yield stream
            if path == target and args and args[0] == "rb":
                info = target.stat()
                os.utime(target, ns=(info.st_atime_ns, info.st_mtime_ns + 1_000_000))
        with patch.object(Path, "open", changed_open):
            self.assert_code("INPUT_PREFLIGHT", lambda: self.run_preflight(provision=True))
        result = json.loads((self.receipt() / "result.json").read_bytes())
        self.assertTrue(any(x["code"] == "INPUT_CHANGED" for x in result["errors"]))
        self.assertEqual([], self.existing_inputs())

    def test_concurrently_appearing_destination_is_not_overwritten(self):
        original = p._write_new_input
        def appeared(path, data):
            path.write_bytes(b"appeared-owner-bytes")
            original(path, data)
        with patch.object(p, "_write_new_input", side_effect=appeared):
            self.assert_code("COPY_OR_POSTFLIGHT_IO", lambda: self.run_preflight(provision=True))
        self.assertEqual(b"appeared-owner-bytes", (self.destination / "evidence/alpha.txt").read_bytes())
        self.assertFalse((self.destination / "docs/reference.txt").exists())

    def test_partial_copy_failure_retains_created_bytes_and_original_before_receipt(self):
        original = p._write_new_input
        def partial(path, data):
            if path.name == "reference.txt":
                with path.open("xb") as stream:
                    stream.write(data[:2])
                raise OSError("synthetic partial-write failure")
            original(path, data)
        with patch.object(p, "_write_new_input", side_effect=partial):
            self.assert_code("COPY_OR_POSTFLIGHT_IO", lambda: self.run_preflight(provision=True))
        self.assertEqual(self.payloads["evidence/alpha.txt"], (self.destination / "evidence/alpha.txt").read_bytes())
        self.assertEqual(self.payloads["docs/reference.txt"][:2], (self.destination / "docs/reference.txt").read_bytes())
        self.assertFalse((self.destination / "TestResults/old-case.json").exists())
        before = json.loads((self.receipt() / "before.json").read_bytes())
        self.assertTrue(all(not x["destination"]["exists"] for x in before["observations"]))
        self.assertEqual("PREFLIGHT_ERROR", json.loads((self.receipt() / "result.json").read_bytes())["status"])

    def test_postflight_source_change_is_not_reported_as_pass(self):
        original = p._write_new_input
        calls = []
        def mutate_after_copy(path, data):
            original(path, data)
            calls.append(path)
            if len(calls) == 3:
                target = self.source / "evidence/alpha.txt"
                target.write_bytes(b"x" * len(self.payloads["evidence/alpha.txt"]))
        with patch.object(p, "_write_new_input", side_effect=mutate_after_copy):
            self.assert_code("POSTFLIGHT_DIFFERENT", lambda: self.run_preflight(provision=True))
        self.assertEqual(3, len(self.existing_inputs()))
        self.assertEqual("PREFLIGHT_ERROR", json.loads((self.receipt() / "result.json").read_bytes())["status"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
