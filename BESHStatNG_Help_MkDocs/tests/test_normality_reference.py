"""Regression checks for the downloadable, standard-library normality reference."""
from decimal import Decimal as D
from math import erfc, sqrt
from pathlib import Path
import runpy
from statistics import NormalDist
import unittest

reference = runpy.run_path(str(Path(__file__).resolve().parents[1]
    / "docs/assets/data/normality-five/normality.py"))


class NormalityReferenceTests(unittest.TestCase):
    def test_tails_agree_with_erfc_and_are_monotone(self):
        points = list(map(D, ("-30", "-19.95", "-9", "-6", "-3.001", "-3", "-2", "0",
                              "2", "3", "3.001", "6", "9", "19.95", "30")))
        cdf = [reference["normal_cdf"](x) for x in points]
        tail = [reference["normal_survival"](x) for x in points]
        self.assertEqual(cdf, sorted(cdf))
        self.assertEqual(tail, sorted(tail, reverse=True))
        for x, lower, upper in zip(points, cdf, tail):
            with self.subTest(x=x):
                self.assertTrue(lower.is_finite() and upper.is_finite())
                self.assertTrue(0 <= lower <= 1 and 0 <= upper <= 1)
                self.assertEqual(lower, reference["normal_survival"](-x))
                self.assertEqual(lower + upper, D(1))
                for actual, expected in ((lower, erfc(-float(x) / sqrt(2)) / 2),
                                         (upper, erfc(float(x) / sqrt(2)) / 2)):
                    self.assertLessEqual(abs(float(actual) / expected - 1), 3e-13)

    def test_extreme_fitted_cvm_and_reflection(self):
        sample = [*range(1, 400), 1_000_000_000]
        expected = D("33.22310829782632463957680494514108")
        for values in (sample, [-x for x in sample]):
            with self.subTest(first=values[0]):
                w2, probability = reference["cramer_von_mises"](values)
                self.assertLess(abs(w2 - expected), D("5e-31"))
                self.assertIsNone(probability)
                w, probability = reference["shapiro_francia"](values)
                self.assertTrue(0 < w < 1 and 0 < probability < D("1e-30"))

    def test_five_independent_controls(self):
        expected = (
            ("0.9865768494104318", "0.9952832028920645", "0.01820044015852066", "0.9756084917711185"),
            ("0.8974111855616999", "0.1736809953864411", "0.04404313112909919", "0.5684979976846483"),
            ("0.8476001039703431", "0.05178624776731518", "0.06959446955159079", "0.2550188608838335"),
            ("0.6417650865088533", "0.0009240118010129455", "0.2297584150862725", "0.001656683994558712"),
            ("0.2285982149181116", "3.533397205314354e-8", "1.407818993946013", None),
        )
        for (name, sample), row in zip(reference["_acceptance_groups"]().items(), expected):
            for field, (result, target) in enumerate(zip(reference["fitted_tests"](sample), row)):
                with self.subTest(sample=name, field=field):
                    if target is None:
                        self.assertIsNone(result)
                        continue
                    target = D(target)
                    tolerance = D("1e-12") if field % 2 == 0 else (
                        target * D("1e-7") if target < D("1e-5") else D("1e-10"))
                    self.assertLessEqual(abs(result - target), tolerance)

    def test_nearly_perfect_scores_and_separate_size_gates(self):
        n = 20
        sample = [NormalDist().inv_cdf((i + 0.625) / (n + 0.25)) for i in range(n)]
        statistic, probability = reference["shapiro_francia"](sample)
        self.assertTrue(D("0.9999999999999999") < statistic <= 1)
        self.assertTrue(D("0.9999999999999999") < probability <= 1)
        with self.assertRaisesRegex(ValueError, "5 to 5000"):
            reference["shapiro_francia"](range(5001))
        self.assertIsNotNone(reference["cramer_von_mises"](range(5001))[0])
        self.assertIsNotNone(reference["shapiro_francia"](range(5))[0])
        with self.assertRaisesRegex(ValueError, "at least 8"):
            reference["cramer_von_mises"](range(5))

    def test_rejects_nonfinite_and_constant_samples(self):
        for method in ("shapiro_francia", "cramer_von_mises"):
            with self.subTest(method=method):
                with self.assertRaisesRegex(ValueError, "constant"):
                    reference[method]([2] * 10)
                for invalid in ("NaN", "Infinity", "-Infinity"):
                    with self.assertRaisesRegex(ValueError, "finite"):
                        reference[method]([*range(9), invalid])


if __name__ == "__main__":
    unittest.main()
