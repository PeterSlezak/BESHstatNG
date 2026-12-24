"""Coverage and negative guards for the maintained source-to-documentation audit."""
import copy
import json
from pathlib import Path
import sys
import unittest

HELP = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(HELP))
import validate_reconciliation as audit


class DocumentationReconciliationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.inventory = json.loads(audit.INVENTORY.read_text(encoding='utf-8'))

    def test_inventory_covers_current_method_route_and_export_contracts(self):
        self.assertEqual([], audit.validate(self.inventory))
        coverage = self.inventory['coverage']
        self.assertEqual((78, 81, 86, 274, 1006), tuple(coverage[k] for k in (
            'methods', 'help_routes', 'ribbon_button_occurrences', 'exports', 'declared_arguments')))
        backlog = json.loads(audit.BACKLOG.read_text(encoding='utf-8'))
        self.assertEqual({x['id'] for x in self.inventory['items'] if x['status'] in {
            'OPEN_IMPLEMENTATION', 'OPEN_EVIDENCE'}}, {x['id'] for x in backlog['items']})

    def test_omitted_duplicate_and_changed_contracts_are_rejected(self):
        omitted = copy.deepcopy(self.inventory)
        omitted['items'] = [x for x in omitted['items'] if x['id'] != 'catalog:Proportions']
        self.assertIn('catalog coverage differs from canonical methods', audit.validate(omitted))
        duplicate = copy.deepcopy(self.inventory)
        duplicate['items'].append(duplicate['items'][0])
        self.assertIn('Inventory identities must be nonempty and unique', audit.validate(duplicate))
        drift = copy.deepcopy(self.inventory)
        item = next(x for x in drift['items'] if x['id'] == 'export:BESH.SURV.COX_PRED_STRATA')
        item['parameter_contract'][1:3] = reversed(item['parameter_contract'][1:3])
        self.assertIn('Ordered worksheet argument/default drift: BESH.SURV.COX_PRED_STRATA', audit.validate(drift))
        availability = copy.deepcopy(self.inventory)
        item = next(x for x in availability['items'] if x['id'] == 'catalog:ROCCurve')
        item['actual_behavior']['analysis_id'] = 'anova.oneway'
        self.assertIn('Metadata identity/availability drift: ROCCurve', audit.validate(availability))

    def test_native_and_historical_boundaries_remain_explicit(self):
        text = (HELP / 'docs/implementation-status.md').read_text(encoding='utf-8')
        for phrase in ['desktop Excel for Windows', 'development host',
                       'Curve standard errors, intervals and bands are unavailable.',
                       'Baseline and prediction uncertainty are unavailable.']:
            self.assertIn(phrase, text)
        history = (audit.ROOT / 'docs/architecture/help-history/implementation-status.md').read_text(encoding='utf-8')
        for phrase in ['report-based conditional review', '205 existing export HelpTopic',
                       'That confirmation is limited to the reported CA scenario.']:
            self.assertIn(phrase, history)
        backlog = json.loads(audit.BACKLOG.read_text(encoding='utf-8'))
        self.assertEqual('OWNER_PENDING / NOT_RUN', backlog['native']['remaining'])
        self.assertIn('MayRunNative=False', (audit.ROOT / 'docs/architecture/documentation-reconciliation.md').read_text(encoding='utf-8'))


if __name__ == '__main__':
    unittest.main()
