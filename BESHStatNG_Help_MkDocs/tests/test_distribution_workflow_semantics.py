"""Guard documented inference/availability distinctions and current Q-Q contracts."""
from pathlib import Path
import unittest

DOCS = Path(__file__).resolve().parents[1] / "docs" / "methods"


def page(name):
    return (DOCS / (name + ".md")).read_text(encoding="utf-8-sig")


class DistributionWorkflowSemanticsTests(unittest.TestCase):
    def test_ad_and_ks_keep_their_distinct_unavailable_and_uncertainty_meanings(self):
        text = page("normality-tests")
        self.assertIn("8 <= n <= 8192", text)
        self.assertIn("0 <= z <= 1.159", text)
        self.assertIn("Beyond the approximate 0.005 critical value", text)
        self.assertIn("unavailable AD p remains `NaN`", text)
        self.assertIn("not a numeric p or decision", text)
        self.assertIn("p=(b+1)/(B+1)", text)
        self.assertIn("refits both parameters in **every** simulated sample", text)
        self.assertIn("Wilson 95% binomial interval", text)
        self.assertIn("simulation error only", text)
        self.assertNotIn("p < 0.005 is guaranteed", text)

    def test_known_shapiro_tail_and_constant_report_failures_stay_explicit(self):
        normality = page("normality-tests")
        descriptive = page("descriptive-statistics")
        #The original active-defect assertions are preserved in accepted72 evidence.
        #These prospective guards describe the independently verified correction.
        self.assertIn("PNorm(-z)", normality)
        self.assertIn("9.6406770638211072e-37", normality)
        self.assertIn("unavailable Shapiro–Wilk inference", normality)
        self.assertIn("valid other-group results remain", normality)
        self.assertIn("Constant data and unavailable quantities", descriptive)
        self.assertIn("Singleton sample variance, SD and SEM are unavailable", descriptive)
        self.assertIn("When the mean is zero, the coefficient of variation is undefined.", descriptive)
        self.assertIn("For nonconstant data with a zero mean, the report may display 0.", descriptive)
        self.assertIn("Do not interpret that value as zero variability.", descriptive)
        self.assertNotIn("**Retained constant-data failure:**", normality)
        self.assertNotIn('!!! warning "Retained constant-data failure"', descriptive)

    def test_normal_plot_names_and_quartile_example_match_the_current_contract(self):
        text = page("normal-plot")
        self.assertIn("Select this chart in Excel for Windows.", text)
        self.assertIn("uses the same scores and reference line as the ordinary plot", text)
        self.assertNotIn("DetrendedNormalPlot68", text)
        self.assertNotIn("DetrendedNormalPlotSpec68", text)
        self.assertIn("(floor(h) + ceiling(h)) / 2", text)
        self.assertIn("quantile(x, c(0.25, 0.75), type = 2)", text)
        self.assertIn("replaces the ordinary normal-score Y coordinate", text)
        self.assertIn("signed deviation from the selected reference line", text)
        self.assertIn("no fabricated confidence band", text)
        self.assertIn("**Ordinary-only (the default):**", text)
        self.assertIn("descriptive write occur before the ordinary charts", text)
        self.assertIn("**Detrended enabled (alone or with ordinary):**", text)
        self.assertIn("provisional\nowned charts are created before report/AutoFit writes", text)

    def test_passing_bablok_nonrejection_is_not_equivalence_or_a_global_alpha_control(self):
        text = page("passing-bablok-regression")
        self.assertNotIn("Methods are statistically equivalent", text)
        self.assertIn("does **not** establish equivalence or practical interchangeability", text)
        self.assertIn("This dialog has no alpha control", text)
        self.assertIn("Core default `alpha = 0.05`", text)
        self.assertIn("changing Global Settings does not change this dialog", text)
        self.assertIn("not a guarantee of valid inference for every repeated-measures design", text)


if __name__ == "__main__":
    unittest.main()
