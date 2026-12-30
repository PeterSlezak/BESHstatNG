"""Focused controls for the Scripts execution and identity accounting."""

import hashlib
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest


sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import run_python_verification as verify


def fixture():
    class Fixture(unittest.TestCase):
        def runTest(self):
            pass

    return Fixture()


def historical(test, owner="historical-blocked"):
    return {
        "identity": test.id(),
        "owner": owner,
        "purpose": "Compare the original fixture byte for byte",
        "source": "fixture.py",
        "prior": "FAIL",
        "reason": "The original assertion requires the exact archived fixture",
        "requires": "Original archived fixture",
        "evidence": {"artifact": "original.log", "sha256": hashlib.sha256(b"original").hexdigest()},
        "assertionSha256": verify.assertion_hash(test),
        "testModuleSha256": verify.module_hash(test),
        "recovery": "Recover the exact fixture",
    }


class ScriptsVerificationTests(unittest.TestCase):
    def test_accidental_exclusion_cannot_disappear(self):
        original = fixture()
        classified = {original.id(): historical(original)}
        with self.assertRaisesRegex(ValueError, "identities were lost"):
            verify.partition([], classified)

    def test_duplicate_discovery_is_refused(self):
        test = fixture()
        with self.assertRaisesRegex(ValueError, "Duplicate discovered"):
            verify.partition([test, fixture()], {})

    def test_duplicate_classification_is_refused(self):
        row = historical(fixture())
        plan = {"version": 1, "suite": "scripts", "cases": [row, row]}
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "plan.json"
            path.write_text(json.dumps(plan), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "Duplicate classified"):
                verify.load_plan(path)

    def test_missing_prerequisite_is_not_execution_or_pass(self):
        row = historical(fixture(), owner="historical-reference")
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory)
            self.assertEqual("BLOCKED", verify.archive_outcome(row, path)["outcome"])
            (path / "original.log").write_bytes(b"wrong")
            self.assertEqual("BLOCKED", verify.archive_outcome(row, path)["outcome"])
            (path / "original.log").write_bytes(b"original")
            self.assertEqual("REFERENCED", verify.archive_outcome(row, path)["outcome"])

    def test_missing_archival_prerequisite_metadata_is_refused(self):
        row = historical(fixture())
        del row["requires"]
        plan = {"version": 1, "suite": "scripts", "cases": [row]}
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "plan.json"
            path.write_text(json.dumps(plan), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "No historical prerequisite"):
                verify.load_plan(path)

    def test_incomplete_replay_context_does_not_launch_a_suite(self):
        test = fixture()
        selected = [test.id()]
        required = "scripts/tests/fixture.py"
        context = {"name": "checks", "authority": "synthetic",
                   "files": {required: hashlib.sha256(b"example").hexdigest()}}
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory)
            (path / "checks").mkdir()
            receipt, outcomes = verify.replay_context(context, selected, path.resolve(), path)
            self.assertIsNone(receipt["exit"])
            self.assertEqual([required], receipt["missingOrChanged"])
            self.assertEqual({test.id(): "BLOCKED"}, outcomes)
            self.assertEqual(["checks"], sorted(item.name for item in path.iterdir()))

    def test_unknown_identity_is_current_and_stale_classification_reopens(self):
        test = fixture()
        row = historical(test)
        row["assertionSha256"] = "0" * 64
        _, known = verify.partition([test], {test.id(): row})
        _, unknown = verify.partition([test], {})
        self.assertEqual("current-review", known[test.id()]["owner"])
        self.assertEqual("current-review", unknown[test.id()]["owner"])

    def test_subtest_and_failed_class_setup_have_separate_accounting(self):
        class Subcase(unittest.TestCase):
            def test_parent(self):
                with self.subTest(case="passes"):
                    pass
                with self.subTest(case="fails"):
                    self.fail("controlled")

        class Setup(unittest.TestCase):
            @classmethod
            def setUpClass(cls):
                raise RuntimeError("controlled")

            def test_never_starts(self):
                self.fail("must not start")

        selected = [Subcase("test_parent"), Setup("test_never_starts")]
        result = unittest.TextTestRunner(
            stream=io.StringIO(), resultclass=verify.EventResult).run(unittest.TestSuite(selected))
        expected = [test.id() for test in selected]
        self.assertEqual(1, result.testsRun)
        self.assertEqual(["subtest", "subtest", "setup"], [event["kind"] for event in result.events])
        self.assertEqual(["PASS", "FAIL", "ERROR"], [event["outcome"] for event in result.events])
        self.assertEqual(dict(zip(expected, ["SUBTEST_NONPASS", "SETUP_PREVENTED"], strict=True)),
                         verify.current_outcomes(expected, result.started, result.events))
