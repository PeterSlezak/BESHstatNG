"""Executable controls for the behavior carried forward from versioned 04A snapshots."""

from collections import Counter
import importlib.util
import json
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest.mock import patch


ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))
import python_successor_accounting as verification


def read(relative):
    return (ROOT / relative).read_text(encoding="utf-8-sig")


def module(name, relative):
    spec = importlib.util.spec_from_file_location(name, ROOT / relative)
    result = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(result)
    return result


def member(text, name):
    """Select a uniquely named VB member and ignore comments/formatting for call-order checks."""
    start = re.compile(
        rf"(?im)^(?P<indent>[ \t]*)(?:Public|Private|Friend)(?:\s+Shared)?\s+"
        rf"(?P<kind>Sub|Function)\s+{name}\s*\("
    )
    matches = list(start.finditer(text))
    if len(matches) != 1:
        raise AssertionError(f"Expected one production member named {name}")
    opening = matches[0]
    end = re.search(rf"(?im)^{opening['indent']}End\s+{opening['kind']}\b", text[opening.end():])
    if end is None:
        raise AssertionError(f"Could not delimit member {name}")
    without_comments = re.sub(r"(?m)^[ \t]*'.*$", "", text[opening.end():opening.end() + end.start()])
    return re.sub(r"\s+", "", without_comments).casefold()


def in_order(body, *calls):
    index = 0
    for call in calls:
        pattern = re.sub(r"\s+", "", call).casefold()
        position = body.find(pattern, index)
        if position < 0:
            raise AssertionError(f"Production call missing or out of sequence: {call}")
        index = position + len(pattern)


def check_report_verification(source):
    finish = re.search(
        r"(?ims)^    Friend Sub CompleteWorkbook\(report As DeferredWorksheetWorkbook, verify As Action, disclosure As String\).*?^    End Sub",
        source,
    )
    if finish is None:
        raise AssertionError("Retained workbook overload with source verifier is absent")
    complete = member(finish[0], "CompleteWorkbook")
    in_order(complete, "verify()", "workbookReport = report", "sourceCheck = Sub()", "verify()")
    publish = member(source, "PublishWorkbook")
    in_order(publish, "EnsureCurrent()", "If workbookReport Is Nothing",
             "workbookReport.Publish(owner, AddressOf EnsureCurrent, inputNotice)")


class Current04ABehaviorTests(unittest.TestCase):
    def test_startup_rejects_each_tampered_artifact_before_parsing(self):
        handoff = module("current_startup_04a", "scripts/04a02/reference_handoff_c13.py")
        with tempfile.TemporaryDirectory() as folder:
            scratch = Path(folder)
            for name in handoff.STARTUP_HASHES:
                with self.subTest(artifact=name):
                    # Only the object under test is real on disk. Neither owner evidence nor
                    # the substitute boundary witnesses are parsed or used for qualification.
                    (scratch / name).write_bytes(b"synthetic deliberately corrupted bytes")
                    read_digest = handoff.r.digest

                    def digest(path):
                        self.assertEqual(scratch, path.parent)
                        return read_digest(path) if path.name == name else handoff.STARTUP_HASHES[path.name]

                    with (patch.object(handoff, "JOB", scratch),
                          patch.object(handoff.r, "pins", return_value=(None,) * 5),
                          patch.object(handoff.r, "digest", side_effect=digest),
                          patch.object(handoff.r.v2, "strict_json") as parser):
                        with self.assertRaisesRegex(handoff.r.Refused, "C12 original drift: " + re.escape(name)):
                            handoff.verified_startup("C30-SYN-ANOVA")
                        parser.assert_not_called()

    def test_mixed_model_gui_prepares_before_publish_and_strict_udf_keeps_distinct_parser(self):
        mmrm = read("BESHstatNG/src/UI/Ui18MMRM.vb")
        in_order(member(mmrm, "WriteMMRMResults"), "PrepareDataSheet(", "BuildMMRMModelTables(",
                 "ShouldWriteTrace(", "limits.VerifySettings(verifyOutput:=False)",
                 "MixedModelWorkbookOutput.Prepare(", "CompleteWorkbook(output, inputOperation)", "PublishWorkbook(Me)")
        in_order(member(mmrm, "BuildMMRMModelTables"), "MixedModelReportPolicy.Project(", "Return report.LegacyTables()")
        for family, form, udffile in (("MMRM", "Ui18MMRM", "MixedModelUDFs"), ("LMM", "Ui19LMM", "LmmUDFs")):
            with self.subTest(family=family):
                gui = read(f"BESHstatNG/src/UI/{form}.vb")
                udf = read(f"BESHstatNG/src/ExcelUDFs/Regression/{udffile}.vb")
                self.assertRegex(gui, rf"MixedModelWorkflowPolicy\.DecideFit\(\s*MixedModelWorkflowKind\.{family}\b")
                self.assertRegex(udf, rf'ParseMixedModelFitMethodStrict\(\s*fitMethod,\s*"{family}"\)')
        in_order(member(read("BESHstatNG/src/ExcelUDFs/UdfScalarUtilities.vb"), "ParseMixedModelFitMethodStrict"),
                 "Return Global.BESHStatNG.Excel.Common.UdfScalarUtilitiesOptions.ParseMixedModelFitMethodStrict(")
        strict = member(read("BESHStat.Excel.Common/src/Analysis/UdfOptionPreparation.vb"), "ParseMixedModelFitMethodStrict")
        self.assertIn("thrownewargumentexception(", strict)

    def test_multivariate_roles_are_captured_before_fit_and_writer_is_bound_to_source(self):
        source = read("BESHstatNG/src/UI/Ui11PCA.vb")
        in_order(member(source, "ExecuteWorksheetAnalysis"), "If fittedWorkbook.CanReplay() Then",
                 "PublishWorkbook(Me)", "Return", "BeginWorkbook(", "GetDiscriminantData()", "RunDiscriminantAnalysis(inputs)")
        in_order(member(source, "GetDiscriminantData"), "ValidateAuxiliaryRoles(", "importKeys.Add(groupingKey)",
                 "importKeys.Add(key)", "BuildExcelRefList(", "Return PrepareMultivariateInputs(ref)")
        in_order(member(source, "RunDiscriminantAnalysis"), "WorkflowAdapter.Run(inputs.Main, selected",
                 "WriteDiscriminantData(", "ProjectReport(", "CompleteWorkbook(workbookReport, AddressOf inputs.Verify",
                 "PublishWorkbook(Me)")
        in_order(member(source, "GetSelectedPcaGroups"), "inputs.AuxiliaryColumns.ContainsKey(key)",
                 "ReadPcaGroups(MyData.RowIds, inputs.AuxiliaryColumns(key), AddressOf inputs.Verify",
                 "WindowsWorksheetIo.Identity(Me.pWorkbook)", "WindowsWorksheetIo.Identity(Me.pWorksheet)")
        in_order(member(source, "ReadPcaGroups"), "ReadAuxiliaryLabels(rowIds, column",
                 "keys.Add(PcaGroupingKey(value))", "Return (labels, keys.ToArray())")

    def test_prepublication_verification_cannot_be_removed_from_a_retained_fit(self):
        source = read("BESHstatNG/src/DM/StatisticalOutputSession.vb")
        check_report_verification(source)
        target = "workbookReport.Publish(owner, AddressOf EnsureCurrent, inputNotice)"
        self.assertEqual(1, source.count(target))
        with self.assertRaisesRegex(AssertionError, "Production call missing"):
            check_report_verification(source.replace(target, "workbookReport.Publish(owner, Nothing, inputNotice)"))

    def test_publication_privacy_policy_rejects_injected_local_paths(self):
        scanner = module("maintained_publication_privacy", "scripts/verify-04a14-publication.py")
        with tempfile.TemporaryDirectory(prefix="publication-privacy-") as directory:
            scratch = Path(directory)
            path = scratch / "synthetic.json"
            with patch.object(scanner, "ROOT", scratch):
                path.write_text(json.dumps({"path": "records/public-candidate.json"}), encoding="utf-8")
                self.assertEqual([], scanner.scan(["synthetic.json"])[0])
                # Use a fictitious path. The scanner returns path/category, never the secret value.
                injected = "/".join(("Z:", "Users", "ExampleFixture", "injected.txt"))
                path.write_text(json.dumps({"path": injected}), encoding="utf-8")
                findings = scanner.scan(["synthetic.json"])[0]
                self.assertIn("profile_or_home", {row["category"] for row in findings})
                self.assertNotIn(injected, json.dumps(findings))

    def test_current_method_metadata_keeps_edition_claims_and_routes(self):
        sys.path.insert(0, str(ROOT / "BESHstatNG/tools"))
        try:
            generator = module("p8c12_authoritative_metadata", "BESHstatNG/tools/generate_analysis_metadata.py")
            self.assertEqual(read(generator.OUTPUT_REL), generator.render_catalog(ROOT))
            metadata = generator._load_yaml(ROOT / generator.YAML_REL)
        finally:
            sys.path.pop(0)
        methods = {row["slug"]: row for row in metadata["methods"] + metadata["officeMethods"]}
        for slug in ("correspondence-analysis", "multiple-correspondence-analysis", "discriminant-analysis",
                     "factor-analysis", "hierarchical-clustering", "k-means-clustering",
                     "generalized-estimating-equations-gee", "mixed-models-for-repeated-measures-mmrm",
                     "linear-mixed-models-lmm", "control-charts", "multivariate-control-charts"):
            with self.subTest(slug=slug):
                row = methods[slug]
                page = read(f"BESHStatNG_Help_MkDocs/docs/methods/{slug}.md")
                self.assertTrue(row["short"].strip())
                self.assertRegex(page, r"(?m)^# .+")
        for slug in ("correspondence-analysis", "multiple-correspondence-analysis"):
            self.assertIn("Office development", read(f"BESHStatNG_Help_MkDocs/docs/methods/{slug}.md"))

    def test_compiled_successor_receipts_detect_missing_or_nonpassing_rows(self):
        required = {"group": {"managed": [
            {"suite": "Common", "class": "Exact.Type", "method": "Method",
             "names": {"Method (first)": 1, "Method (second)": 1}}
        ]}}
        exact = ("Common", "Exact.Type", "Method")
        first = ("Method (first)", "Passed")
        second = ("Method (second)", "Passed")
        present = {exact: Counter([first, second])}
        self.assertEqual([], verification.managed_successor_issues(required, present))
        missing = {exact: Counter([first])}
        issues = verification.managed_successor_issues(required, missing)
        self.assertEqual({"Method (second)": 1}, issues[0]["missingPassingCases"])
        nonpassing = {exact: Counter([first, second, ("Method (new)", "Failed")])}
        issues = verification.managed_successor_issues(required, nonpassing)
        self.assertEqual([["Method (new)", "Failed", 1]], issues[0]["nonpassingCases"])
