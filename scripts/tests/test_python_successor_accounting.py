"""Negative controls for the exact Scripts predecessor and subcase census."""

from collections import Counter
import copy
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import python_successor_accounting as successor
import run_python_verification as original


class SuccessorAccountingTests(unittest.TestCase):
    def inputs(self):
        _, old = original.load_plan(original.PLAN)
        return old, successor.read_revision(original.SUCCESSORS), original.file_hash(original.PLAN)

    def test_exact_census_preserves_all_active_and_archived_identities(self):
        old, revised, pin = self.inputs()
        routes, required, subcases = successor.apply_revision(old, revised, pin)
        self.assertEqual(832, len(routes))
        self.assertEqual(515, sum(not row["owner"].startswith("historical-") for row in routes.values()))
        self.assertEqual(203, sum(subcases.values()))
        self.assertIn("test_04a_current_behavior.Current04ABehaviorTests.test_current_method_metadata_keeps_edition_claims_and_routes",
                      required)

    def test_lost_and_duplicate_predecessor_cannot_be_hidden(self):
        old, revised, pin = self.inputs()
        lost = copy.deepcopy(revised)
        lost["identities"].pop()
        with self.assertRaisesRegex(ValueError, "census changed"):
            successor.apply_revision(old, lost, pin)
        revised["identities"].append(revised["identities"][0])
        with self.assertRaisesRegex(ValueError, "Duplicate successor ownership"):
            successor.apply_revision(old, revised, pin)

    def test_mixed_case_cannot_lose_its_current_successor(self):
        old, revised, pin = self.inputs()
        row = next(row for row in revised["identities"] if row["disposition"] == "historical-and-current")
        row["behavior"] = []
        with self.assertRaisesRegex(ValueError, "Mixed ownership"):
            successor.apply_revision(old, revised, pin)

    def test_missing_subtest_is_an_active_failure_even_with_parent_pass(self):
        identity = "test_x.Class.test_method"
        case = f"{identity} (role='source')"
        case_sha = successor.subcase_digest(case)
        expected = Counter({(identity, case_sha): 2})
        event = dict(kind="subtest", identity=identity, subcase=case, outcome="PASS")
        events = [event, event, dict(kind="test", identity=identity, outcome="PASS")]
        self.assertEqual([], successor.lost_subcases(expected, events))
        self.assertEqual([dict(identity=identity, subcaseSha256=case_sha, missing=1)],
                         successor.lost_subcases(expected, events[1:]))
