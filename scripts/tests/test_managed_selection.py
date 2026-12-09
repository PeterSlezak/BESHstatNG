"""Synthetic selection tests; no managed process or statistical fitting runs."""
from __future__ import annotations
from pathlib import Path
import copy
import importlib.util
import json
import sys
import unittest

MODULE = Path(__file__).resolve().parents[1] / "managed_selection.py"
spec = importlib.util.spec_from_file_location("managed_selection_under_test", MODULE)
m = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = m
spec.loader.exec_module(m)


class ManagedSelectionTests(unittest.TestCase):
    def row(self, project, cls, method, name=None, occurrence=0, outcome="Passed"):
        suite = m.SUITES[project]
        row = dict(project=project, runtime=suite.tfm, actual_project=suite.project,
                   assembly=suite.assembly, **{"class": cls}, method=method,
                   name=name or method, occurrence=occurrence, outcome=outcome)
        fields = [row[k] for k in ["runtime", "actual_project", "assembly", "class", "method", "name", "occurrence"]]
        row["canonical_case_identity"] = json.dumps(fields, ensure_ascii=False, separators=(",", ":"))
        return row

    def setUp(self):
        self.rows = [self.row(name, "Project." + name.replace(".", "_"), "ActualRoute",
                              outcome="Failed" if name == "Common" else "Passed")
                     for name in m.SUITES if name != "Legacy"]
        self.rows += [
            self.row("Legacy", "BESHStatNG.Test.Host", "Projection"),
            self.row("Legacy", "BESHStatNG.Test.Host", "NullContract", "NullContract ()", 0),
            self.row("Legacy", "BESHStatNG.Test.Host", "NullContract", "NullContract ()", 1),
            self.row("Legacy", "BESHStatNG.Test.HostExtra", "Projection", outcome="Failed"),
            self.row("Legacy", "BESHStatNG.Test.Parametric_Tests", "LegacyOnly"),
            self.row("Legacy", "BESHStatNG.Test.Parametric_Tests", "LegacyOnlyExtra"),
        ]
        self.rows[5]["testId"] = self.rows[6]["testId"] = "same-historical-display-testId"
        self.rows[5]["parameter_to_rawordinal_mapping"] = "NOT_OBSERVABLE"
        self.rows[6]["parameter_to_rawordinal_mapping"] = "NOT_OBSERVABLE"
        self.manifest = {"schema": "managed-development-profile-v1",
            "legacy_classes": ["BESHStatNG.Test.Host"],
            "legacy_methods": [{"class": "BESHStatNG.Test.Parametric_Tests", "method": "LegacyOnly"}],
            "rationale": "Broad modern and actual legacy host/only-runtime guards; never selected by outcomes"}

    def assert_code(self, code, function):
        with self.assertRaises(m.SelectionError) as caught:
            function()
        self.assertEqual(code, caught.exception.code)

    def test_default_full_has_every_case_and_no_filter_or_omission(self):
        plan = m.plan_profile("full", self.rows)
        self.assertEqual(self.rows, plan["included"])
        self.assertEqual([], plan["omitted"])
        self.assertTrue(all(x is None for x in plan["filters"].values()))
        self.assertEqual("FULL_MANAGED_POPULATION", plan["scope"])

    def test_fast_keeps_all_modern_and_whole_selected_legacy_provider_rows(self):
        plan = m.plan_profile("fast", self.rows, self.manifest)
        legacy = [x for x in plan["included"] if x["project"] == "Legacy"]
        self.assertEqual(4, len(legacy))
        self.assertEqual(4, sum(x["project"] != "Legacy" for x in plan["included"]))
        null_rows = [x for x in legacy if x["method"] == "NullContract"]
        self.assertEqual([0, 1], [x["occurrence"] for x in null_rows])
        self.assertEqual(["NOT_OBSERVABLE", "NOT_OBSERVABLE"],
                         [x["parameter_to_rawordinal_mapping"] for x in null_rows])
        self.assertEqual(2, len({x["canonical_case_identity"] for x in null_rows}))

    def test_whole_class_filter_has_exact_full_type_followed_by_dot(self):
        plan = m.plan_profile("fast", self.rows, self.manifest)
        self.assertEqual("FullyQualifiedName~BESHStatNG.Test.Host.|FullyQualifiedName=BESHStatNG.Test.Parametric_Tests.LegacyOnly",
                         plan["filters"]["Legacy"])
        self.assertNotIn("HostExtra", [x["class"].rsplit(".", 1)[-1] for x in plan["included"]])
        self.assertNotIn("LegacyOnlyExtra", [x["method"] for x in plan["included"]])

    def test_omitted_retained_failures_are_explicit_not_run_never_pass(self):
        plan = m.plan_profile("fast", self.rows, self.manifest)
        failed = [x for x in plan["omitted"] if x["prior_outcome"] == "Failed"]
        self.assertEqual(1, len(failed))
        self.assertEqual("NOT_RUN_FAST_PROFILE", failed[0]["status"])
        self.assertEqual("DEVELOPMENT_SELECTION_NOT_RELEASE_GATE", plan["scope"])
        self.assertTrue(any(x["project"] == "Common" and x["outcome"] == "Failed" for x in plan["included"]))

    def test_profile_selection_never_depends_on_outcome(self):
        other = copy.deepcopy(self.rows)
        for row in other:
            row["outcome"] = "Failed" if row["outcome"] == "Passed" else "Passed"
        left = m.plan_profile("fast", self.rows, self.manifest)
        right = m.plan_profile("fast", other, self.manifest)
        self.assertEqual([x["canonical_case_identity"] for x in left["included"]],
                         [x["canonical_case_identity"] for x in right["included"]])

    def test_selected_metadata_is_a_detached_snapshot(self):
        plan = m.plan_profile("full", self.rows)
        original = copy.deepcopy(plan["included"])
        self.rows[0]["name"] = "caller mutation after planning"
        self.rows[0]["outcome"] = "NotExecuted"
        self.assertEqual(original, plan["included"])

    def test_oversized_direct_filter_refuses_without_truncating_classes(self):
        rows = [x for x in self.rows if x["project"] != "Legacy"]
        classes = ["BESHStatNG.Test." + "A" * 80 + str(i) for i in range(400)]
        rows.extend(self.row("Legacy", cls, "Projection") for cls in classes)
        manifest = copy.deepcopy(self.manifest)
        manifest["legacy_classes"] = classes
        manifest["legacy_methods"] = []
        self.assert_code("FILTER_LENGTH", lambda: m.plan_profile("fast", rows, manifest))

    def test_unknown_profile_is_not_a_fallback_full_or_green_run(self):
        for value in ["quick", "FAST", "", None, []]:
            with self.subTest(value=value):
                self.assert_code("UNKNOWN_PROFILE", lambda: m.plan_profile(value, self.rows, self.manifest))

    def test_empty_or_malformed_catalog_never_passes(self):
        self.assert_code("EMPTY_CATALOG", lambda: m.plan_profile("full", []))
        self.assert_code("CATALOG_SCHEMA", lambda: m.plan_profile("full", {}))
        self.assert_code("CASE_SCHEMA", lambda: m.plan_profile("full", self.rows + ["not a case"]))

    def test_all_five_projects_are_required(self):
        self.assert_code("MISSING_PROJECT", lambda: m.plan_profile("full", [x for x in self.rows if x["project"] != "Execution.Tests"]))

    def test_unknown_project_and_framework_are_hard_errors(self):
        rows = copy.deepcopy(self.rows)
        rows[0]["project"] = "PretendProject"
        self.assert_code("UNKNOWN_PROJECT", lambda: m.plan_profile("full", rows))
        rows = copy.deepcopy(self.rows)
        rows[0]["runtime"] = "net99.0"
        self.assert_code("UNKNOWN_FRAMEWORK", lambda: m.plan_profile("full", rows))

    def test_project_and_actual_assembly_contract_are_checked(self):
        for field in ["assembly", "actual_project"]:
            with self.subTest(field=field):
                rows = copy.deepcopy(self.rows)
                rows[0][field] = "different"
                self.assert_code("PROJECT_ASSEMBLY_MISMATCH", lambda: m.plan_profile("full", rows))

    def test_duplicate_exact_case_is_not_deduplicated(self):
        self.assert_code("DUPLICATE_CASE", lambda: m.plan_profile("full", self.rows + [self.rows[0]]))

    def test_duplicate_display_occurrences_are_allowed_but_gaps_are_not(self):
        m.plan_profile("full", self.rows)
        rows = copy.deepcopy(self.rows)
        old = rows[6]
        replacement = self.row("Legacy", old["class"], old["method"], old["name"], 2)
        rows[6] = replacement
        self.assert_code("OCCURRENCE_GAP", lambda: m.plan_profile("full", rows))

    def test_raw_identity_must_match_exact_fields(self):
        rows = copy.deepcopy(self.rows)
        rows[0]["canonical_case_identity"] = "not-json"
        self.assert_code("CASE_IDENTITY", lambda: m.plan_profile("full", rows))
        rows[0]["canonical_case_identity"] = "[]"
        self.assert_code("CASE_IDENTITY", lambda: m.plan_profile("full", rows))

    def test_missing_manifest_or_unknown_schema_is_a_hard_error(self):
        self.assert_code("PROFILE_SCHEMA", lambda: m.plan_profile("fast", self.rows))
        for field, value in [("schema", "future-unsupported"), ("legacy_classes", None), ("rationale", "")]:
            with self.subTest(field=field):
                manifest = copy.deepcopy(self.manifest)
                manifest[field] = value
                self.assert_code("PROFILE_SCHEMA", lambda: m.plan_profile("fast", self.rows, manifest))

    def test_outcome_or_skip_selector_cannot_be_smuggled_into_profile(self):
        for member in ["passed_only", "skip_failing", "case_exclusions"]:
            with self.subTest(member=member):
                manifest = copy.deepcopy(self.manifest)
                manifest[member] = True
                self.assert_code("PROFILE_SCHEMA", lambda: m.plan_profile("fast", self.rows, manifest))

    def test_filter_syntax_injection_is_refused(self):
        manifest = copy.deepcopy(self.manifest)
        manifest["legacy_classes"] = ["BESHStatNG.Test.Host|FullyQualifiedName~Everything"]
        self.assert_code("FILTER_VALUE", lambda: m.plan_profile("fast", self.rows, manifest))

    def test_duplicate_and_overlapping_selection_members_are_rejected(self):
        manifest = copy.deepcopy(self.manifest)
        manifest["legacy_classes"] *= 2
        self.assert_code("DUPLICATE_SELECTION", lambda: m.plan_profile("fast", self.rows, manifest))
        manifest = copy.deepcopy(self.manifest)
        manifest["legacy_methods"] *= 2
        self.assert_code("DUPLICATE_SELECTION", lambda: m.plan_profile("fast", self.rows, manifest))
        manifest = copy.deepcopy(self.manifest)
        manifest["legacy_methods"].append({"class": "BESHStatNG.Test.Host", "method": "Projection"})
        self.assert_code("DUPLICATE_SELECTION", lambda: m.plan_profile("fast", self.rows, manifest))

    def test_missing_curated_group_is_drift_not_a_silent_omission(self):
        for kind in ["class", "method"]:
            with self.subTest(kind=kind):
                manifest = copy.deepcopy(self.manifest)
                if kind == "class":
                    manifest["legacy_classes"] = ["Missing.Class"]
                else:
                    manifest["legacy_methods"][0]["method"] = "NoLongerPresent"
                self.assert_code("DRIFTED_SELECTION", lambda: m.plan_profile("fast", self.rows, manifest))

    def test_no_legacy_coverage_cannot_be_called_fast(self):
        manifest = copy.deepcopy(self.manifest)
        manifest["legacy_classes"] = []
        manifest["legacy_methods"] = []
        self.assert_code("EMPTY_LEGACY_SELECTION", lambda: m.plan_profile("fast", self.rows, manifest))

    def test_contains_predicate_namespace_collision_is_detected_before_execution(self):
        rows = self.rows + [self.row("Legacy", "Other.BESHStatNG.Test.Host", "Projection")]
        self.assert_code("FILTER_PREFIX_COLLISION", lambda: m.plan_profile("fast", rows, self.manifest))

    def test_execution_multiplicity_and_missing_or_extra_case_are_exact(self):
        plan = m.plan_profile("fast", self.rows, self.manifest)
        exits = {name: 0 for name in m.SUITES}
        m.validate_executions(plan, list(reversed(plan["included"])), exits)
        self.assert_code("EXECUTION_SELECTION_MISMATCH", lambda: m.validate_executions(plan, plan["included"][:-1], exits))
        self.assert_code("EXECUTION_SELECTION_MISMATCH", lambda: m.validate_executions(plan, plan["included"] + [plan["included"][0]], exits))

    def test_nonzero_child_exit_is_preserved_and_propagated(self):
        plan = m.plan_profile("fast", self.rows, self.manifest)
        exits = {name: 0 for name in m.SUITES}
        exits["Common"] = 1
        exits["Legacy"] = -1073741819
        result = m.validate_executions(plan, plan["included"], exits)
        self.assertEqual(1, result["actual_exit"])
        self.assertEqual(exits, result["actual_child_exits"])
        self.assertEqual(1, result["actual_outcomes"]["Failed"])
        self.assertEqual(plan["omitted"], result["omitted"])

    def test_failed_rows_cannot_appear_green_even_if_a_child_reports_zero(self):
        plan = m.plan_profile("fast", self.rows, self.manifest)
        result = m.validate_executions(plan, plan["included"], {name: 0 for name in m.SUITES})
        self.assertEqual(1, result["actual_exit"])

    def test_missing_launch_or_exit_never_passes(self):
        plan = m.plan_profile("full", self.rows)
        exits = {name: 0 for name in m.SUITES}
        del exits["Common"]
        self.assert_code("MISSING_CHILD_EXIT", lambda: m.validate_executions(plan, self.rows, exits))
        exits["Common"] = None
        self.assert_code("CHILD_LAUNCH_ERROR", lambda: m.validate_executions(plan, self.rows, exits))

    def test_skipped_or_aborted_outcome_is_not_a_reduced_successful_census(self):
        plan = m.plan_profile("full", self.rows)
        for outcome in ["NotExecuted", "Skipped", "Aborted", None]:
            with self.subTest(outcome=outcome):
                rows = copy.deepcopy(self.rows)
                rows[0]["outcome"] = outcome
                self.assert_code("UNEXPECTED_EXECUTION_OUTCOME", lambda: m.validate_executions(plan, rows, {name: 0 for name in m.SUITES}))

    def test_literal_surrogate_escape_and_scalar_display_are_not_normalized(self):
        rows = copy.deepcopy(self.rows)
        rows[0] = self.row("Core", "Project.Core", "Unicode", "Unicode (秘密\\ud83d\\udd12)")
        plan = m.plan_profile("full", rows)
        after = copy.deepcopy(rows)
        after[0] = self.row("Core", "Project.Core", "Unicode", "Unicode (秘密🔒)")
        self.assert_code("EXECUTION_SELECTION_MISMATCH", lambda: m.validate_executions(plan, after, {name: 0 for name in m.SUITES}))


if __name__ == "__main__":
    unittest.main(verbosity=2)
