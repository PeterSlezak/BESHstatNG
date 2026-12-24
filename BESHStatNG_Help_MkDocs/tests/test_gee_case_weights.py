"""GEE documentation must describe actual options and retain the worksheet contract."""
from pathlib import Path
import sys
import unittest

HELP = Path(__file__).resolve().parents[1]
ROOT = HELP.parent
sys.path.insert(0, str(HELP))
import generate_udf_docs_v2 as generator


class GeeCaseWeightDocumentationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.guide = (HELP / 'docs/methods/generalized-estimating-equations-gee.md').read_text('utf-8')
        cls.fit = next(d for d in generator.parse_udfs_from_vb(
            ROOT / 'BESHstatNG/src/ExcelUDFs/Regression/GeeUDFs.vb')
            if d.excel_name == 'BESH.REGR.GEE_FIT')

    def test_case_weight_mean_variance_and_availability_are_distinguished(self):
        for text in ['observation case weights', 'Sigma=phi*V0', 'inverse transpose',
                     'Zero-weight rows', 'sum(w)', 'n/(n−p)', 'sqrt(w)',
                     'Weighted QIC/QICu are explicitly unavailable', '1,024',
                     '14/3', '1105/2916', '64/729']:
            self.assertIn(text, self.guide)
        self.assertNotIn('Current implementation does not apply weights', self.guide)
        self.assertNotIn('**Intercept** is always included.', self.guide)

    def test_formula_examples_distinguish_relative_names_r_and_python(self):
        for text in ['`0 + A`', '`A - 1`', "`0 + 'x'`", '`y ~ x - 1`',
                     'to_numpy()', 'off with no predictors is rejected']:
            self.assertIn(text, self.guide)
        params = dict(self.fit.params)
        self.assertIn('0 + A', params['formula'])
        self.assertIn('A - 1', params['formula'])
        self.assertIn('zero-weight rows', params['weights'])

    def test_original_fit_parameter_order_defaults_and_return_are_preserved(self):
        expected = ['y', 'x', 'clusterId', 'time', 'varNames', 'family', 'link',
                    'covariance', 'stdErrType', 'offset', 'weights', 'formula',
                    'formulaAddressing', 'dispersion', 'power', 'maxIter', 'tol',
                    'alpha', 'useP', 'startParams']
        self.assertEqual(expected, [p.name for p in self.fit.signature])
        self.assertEqual([False] * 3 + [True] * 17,
                         [p.optional for p in self.fit.signature])
        self.assertTrue(all(p.default is None for p in self.fit.signature[:3]))
        self.assertTrue(all(p.default == 'Nothing' for p in self.fit.signature[3:]))
        self.assertIn('handle', self.fit.returns.lower())
        self.assertNotIn('intercept', expected)

    def test_open_reference_branches_and_host_limits_are_visible(self):
        for text in ['weighted QIC', 'multiple valid roots',
                     'initial values', 'Rejected before fitting',
                     'Office Regression menu', 'statsmodels 0.15.0', 'geepack 1.3.13']:
            self.assertIn(text.lower(), self.guide.lower())
        self.assertIn('The Office GEE editor accepts an optional case-weight column', self.guide)
        architecture = (ROOT / 'docs/architecture/gee-case-weights.md').read_text('utf-8')
        self.assertIn('0.97275475141243', architecture)
        # D3/D6 prospective solver-contract successor; exact old clause/source retained privately.
        for text in ['A certified primary root is retained.',
                     'safeguarded coupled mean/association solver',
                     'remaining requested iteration budget',
                     'at most 128 mean-step attempts',
                     'does not select a root by quasi-likelihood',
                     'No ridge, pseudoinverse',
                     'covariance from the coupled Jacobian',
                     'Cancellation/interruption does not trigger a new seed',
                     'Current-root convergence does not prove uniqueness.']:
            self.assertIn(text, architecture)
        self.assertIn('not retrospectively certify', architecture)


if __name__ == '__main__':
    unittest.main()
