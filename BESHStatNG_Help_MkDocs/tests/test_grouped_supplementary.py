"""Prospective grouped-output documentation and independent worked-example guards.

No product output supplies these arithmetic expectations. Existing reference
packets and historical tests are unchanged.
"""
from fractions import Fraction
from pathlib import Path
import math
import unittest

ROOT = Path(__file__).resolve().parents[2]
DOCS = ROOT / "BESHStatNG_Help_MkDocs/docs"


def read(relative):
    return (ROOT / relative).read_text(encoding="utf-8-sig")


class GroupedSupplementaryHelpTests(unittest.TestCase):
    def test_documented_ordinary_input_has_independent_exact_anova_and_rank_arithmetic(self):
        text = (DOCS / "methods/one-way-anova.md").read_text(encoding="utf-8-sig")
        block = text.split("| A | B | C |", 1)[1].split("\n\n", 1)[0].splitlines()[2:]
        rows = [[Fraction(cell.strip()) for cell in line.strip("|").split("|")]
                for line in block if line.startswith("|")]
        self.assertEqual([[1, 2, 5], [2, 3, 6], [3, 4, 7]], rows)
        groups = list(zip(*rows))
        means = [sum(group) / len(group) for group in groups]
        grand = sum(sum(group) for group in groups) / 9
        within = sum((x - mean) ** 2 for group, mean in zip(groups, means) for x in group)
        between = sum(len(group) * (mean - grand) ** 2 for group, mean in zip(groups, means))
        self.assertEqual(Fraction(6), within)
        self.assertEqual(Fraction(26), between)
        f_statistic = (between / 2) / (within / 6)
        self.assertEqual(Fraction(13), f_statistic)
        # Exact F(2,6) survival for this positive F.
        p_value = (Fraction(6) / (6 + 2 * f_statistic)) ** 3
        self.assertEqual(Fraction(27, 4096), p_value)
        self.assertEqual(0.006591796875, float(p_value))
        weights = [Fraction(len(group), 1) / (sum((x - mean) ** 2 for x in group) / (len(group) - 1))
                   for group, mean in zip(groups, means)]
        weighted_mean = sum(w * mean for w, mean in zip(weights, means)) / sum(weights)
        correction_sum = sum((1 - w / sum(weights)) ** 2 / (len(group) - 1)
                             for group, w in zip(groups, weights))
        welch = (sum(w * (mean - weighted_mean) ** 2 for w, mean in zip(weights, means)) / 2) / (1 + correction_sum / 4)
        self.assertEqual(Fraction(78, 7), welch)
        self.assertEqual(Fraction(4), 8 / (3 * correction_sum))
        pooled = sorted(x for group in groups for x in group)
        ranks = {x: Fraction(sum(i + 1 for i, value in enumerate(pooled) if value == x), pooled.count(x))
                 for x in set(pooled)}
        rank_sums = [sum(ranks[x] for x in group) for group in groups]
        self.assertEqual([8, 13, 24], rank_sums)
        raw_h = Fraction(12, 90) * sum(total ** 2 / len(group) for total, group in zip(rank_sums, groups)) - 30
        tie_sum = sum(pooled.count(x) ** 3 - pooled.count(x) for x in set(pooled))
        corrected_h = raw_h / (1 - Fraction(tie_sum, 9 ** 3 - 9))
        self.assertEqual(Fraction(268, 45), raw_h)
        self.assertEqual(Fraction(1072, 177), corrected_h)
        differences = [rank_sums[i] / 3 - rank_sums[j] / 3 for i, j in ((0, 1), (0, 2), (1, 2))]
        self.assertEqual([Fraction(-5, 3), Fraction(-16, 3), Fraction(-11, 3)], differences)
        error_squared = (Fraction(90, 12) - Fraction(tie_sum, 12 * 8)) * Fraction(2, 3)
        self.assertEqual(Fraction(59, 12), error_squared)
        self.assertTrue(all(0 <= min(1, 3 * math.erfc(abs(float(d)) / math.sqrt(2 * float(error_squared)))) <= 1
                            for d in differences))

    def test_pages_explain_intentional_host_defaults_and_independent_choices(self):
        anova = (DOCS / "methods/one-way-anova.md").read_text(encoding="utf-8-sig")
        kw = (DOCS / "methods/kruskal-wallis-test.md").read_text(encoding="utf-8-sig")
        for term in ("Office and Windows defaults", "Office starts and resets", "all four homogeneity tests", "DefaultAlpha",
                     "Dunnett, Hsu and Cochran C start off", "Force English", "stale control",
                     "0.006591796875", "78/7", "C6:K34", "C29:H34"):
            self.assertIn(term, anova)
        for term in ("Dunn on", "Omitted typed options keep Dunn on and the supplements off.", "DefaultAlpha", "1072/177", "268/45",
                     "Bonferroni-adjusted", "No native Dunn forest chart", "confidence intervals",
                     "All-equal data", "same observations drive the test and every supplement"):
            self.assertIn(term, kw)
        for text in (anova, kw):
            self.assertIn("Box whiskers describe spread, not mean", text)
            self.assertIn("captured once", text)

    def test_help_distinguishes_complete_plot_data_from_host_rendering_and_certification(self):
        pages = [(DOCS / "methods/one-way-anova.md").read_text(encoding="utf-8-sig"),
                 (DOCS / "methods/kruskal-wallis-test.md").read_text(encoding="utf-8-sig")]
        for text in pages:
            compact = " ".join(text.split())
            for term in ("Plot data available; chart not rendered", "New Workbook is unavailable in Office",
                         "Chart Export", "new worksheet", "Office table wire v2",
                         "Undefined (NaN)", "Undefined (+Infinity)", "Undefined (-Infinity)", "native Excel error cells"):
                self.assertIn(term, compact)
        for text in pages:
            self.assertIn('Windows', text)
            self.assertIn('box', text)
        architecture = read("docs/architecture/grouped-supplementary-preparation.md")
        for term in ("OutputPlotData", "version 1", "StatisticalPlotSpec", "table-first",
                     "6,000-point chart height", "NewWorkbook", "Partial mutation"):
            self.assertIn(term, architecture)
        for path in ("BESHStat.OfficeAddin/Resources/Ui.resx", "BESHStat.OfficeAddin/Resources/Ui.sk.resx"):
            self.assertIn('name="PlotDataAvailable"', read(path))
            self.assertIn('name="PlotDataOnly"', read(path))

    def test_ownership_document_matches_shipping_prepared_consumers(self):
        architecture = read("docs/architecture/grouped-supplementary-preparation.md")
        for name in ("GroupedAnalysisSupplementaryResult", "AssumptionReportInput", "BoxPlotDataCore.Compute",
                     "PrepareSupplements(workflow)", "AnalysisPilotState.RunAsync", "OutputDocument.FromPreparedAnalysis",
                     "IWorkbookAdapter.WriteAsync", "productionWriter.mjs", "options.dunnett-control-stale"):
            self.assertIn(name, architecture)
        adapter = read("BESHstatNG/src/DM/WindowsAnovaWorkflowAdapter.vb")
        prepared_path = adapter.split("Private Shared Function AdaptSupplements", 1)[1].split("Public Shared Function Repeated", 1)[0]
        self.assertIn('New graphics.BoxPlot(prepared.BoxPlot, "")', prepared_path)
        self.assertIn("prepared.Tables.Select", prepared_path)
        self.assertNotIn("BoxPlotDataCore.Compute", prepared_path)
        self.assertNotIn("BuildSupplements", prepared_path)
        form = read("BESHstatNG/src/UI/UibyID.vb")
        self.assertEqual(2, form.count("WindowsAnovaWorkflowAdapter.PrepareSupplements(workflow, executionRun.Execution.Token)"))
        self.assertEqual(2, form.count("Dim options = CaptureGroupedAnalysisOptions(alpha)"))
        shared = read("BESHStat.Excel.Common/src/Analysis/GroupedAnalysisSupplementaryResult.vb")
        self.assertIn("BoxPlotDataCore.Compute(input.Groups, input.Names)", shared)
        self.assertIn("AnovaWorkflowPolicy.BuildSupplements(input, options, cancellation)", shared)


if __name__ == "__main__":
    unittest.main()
