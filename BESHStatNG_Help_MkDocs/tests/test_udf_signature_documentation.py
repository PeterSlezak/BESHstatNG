"""Worksheet documentation consumes declarations while preserving protected XML prose."""
from pathlib import Path
import copy
import sys
import tempfile
import unittest

HELP = Path(__file__).resolve().parents[1]
ROOT = HELP.parent
sys.path.insert(0, str(HELP))
import generate_udf_docs_v2 as generator


EXPECTED = {
    'BESH.REGR.GLM_INFERENCE_V1': ['handle'],
    'BESH.REGR.GLM_REPORT_V1': ['handle', 'weightMeaning'],
    'BESH.REGR.GLMNB_INFERENCE_V1': ['handle'],
    'BESH.REGR.GLMNB_REPORT_V1': ['handle', 'weightMeaning'],
    'BESH.REGR.MMRM_CS_INFERENCE_V1': ['response', 'fixedDesign', 'subjectIds', 'visits', 'sourceRowIds', 'alpha'],
    'BESH.SURV.COX_PRED_STRATA': ['handle', 'newX', 'strata', 'timeGrid'],
}


class UdfSignatureDocumentationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.docs = [doc for path in (ROOT / 'BESHstatNG/src/ExcelUDFs').rglob('*.vb')
                    for doc in generator.parse_udfs_from_vb(path)]

    def test_all_declarations_and_xml_parameter_orders_are_accounted_for(self):
        self.assertEqual(296, len(self.docs))
        self.assertEqual(1147, sum(len(doc.signature) for doc in self.docs))
        for doc in self.docs:
            self.assertIsNotNone(doc.return_type, doc.excel_name)
            if doc.params:
                self.assertEqual([name for name, _ in doc.params], [p.name for p in doc.signature], doc.excel_name)
        for name in ('BESH.REGR.LMM_CLEAR_ALL', 'BESH.REGR.MMRM_CLEAR_ALL'):
            doc = next(d for d in self.docs if d.excel_name == name)
            self.assertIn(f'`={name}()`', generator.render_udf(doc))

    def test_missing_xml_prose_gets_exact_declared_syntax_and_return_contract(self):
        docs = copy.deepcopy(self.docs)
        before = {d.excel_name: (copy.deepcopy(d.params), d.returns) for d in docs}
        generator._apply_contract_notes(docs, HELP / 'docs/_meta/udf_contract_notes.yml')
        self.assertEqual(before, {d.excel_name: (d.params, d.returns) for d in docs})
        for name, expected in EXPECTED.items():
            doc = next(d for d in docs if d.excel_name == name)
            self.assertEqual(expected, [p.name for p in doc.signature])
            rendered = generator.render_udf(doc)
            self.assertIn(f'`={name}({", ".join(expected)})`', rendered)
            self.assertIn('### Returns', rendered)
            self.assertEqual(set(expected), set(doc.contract_parameters))
            self.assertTrue(all(doc.contract_parameters.values()))
        cs = next(d for d in docs if d.excel_name == 'BESH.REGR.MMRM_CS_INFERENCE_V1')
        self.assertTrue(cs.signature[-1].optional)
        self.assertEqual('0.05R', cs.signature[-1].default)
        self.assertIn('optional declaration default 0.05', generator.render_udf(cs))

    def test_pk_bilingual_notes_cover_the_ordered_worksheet_contract(self):
        docs = copy.deepcopy(self.docs)
        generator._apply_contract_notes(docs, HELP / 'docs/_meta/udf_contract_notes.yml')
        pk = {doc.excel_name: doc for doc in docs if doc.excel_name.startswith('BESH.PK.')}
        self.assertEqual(22, len(pk))
        self.assertEqual(['time', 'conc', 'dose', 'route', 'timeUnit', 'concUnit', 'doseUnit', 'integration',
                          'terminalMask', 'infusionDuration', 'ivOrigin', 'suppliedC0', 'lloq', 'cutoff',
                          'partialStart', 'partialEnd'],
                         [p.name for p in pk['BESH.PK.NCA'].signature])
        self.assertEqual(['handle'], [p.name for p in pk['BESH.PK.PARAMS'].signature])
        for name, doc in pk.items():
            arguments = [p.name for p in doc.signature]
            if name not in ('BESH.PK.NCA', 'BESH.PK.PARAMS'):
                required = ['time', 'conc']
                if name in ('BESH.PK.CL', 'BESH.PK.Vd', 'BESH.PK.CL_pre', 'BESH.PK.Vd_pre'):
                    required += ['dose']
                self.assertEqual(required + ['route', 'integration', 'term', 'Tinf'], arguments, name)
                self.assertEqual(required, [p.name for p in doc.signature if not p.optional], name)
            self.assertEqual(set(arguments), set(doc.contract_parameters), name)
            self.assertTrue(all(' / ' in description for description in doc.contract_parameters.values()), name)
            self.assertIn(' / ', doc.contract_returns, name)

    def test_attribute_commas_quotes_arrays_and_optional_literals_are_not_arguments(self):
        source = ['Public Function Demo(',
                  ' <ExcelArgument(Name:="label", Description:="comma, quote ""x"" and >")> label As Object,',
                  ' matrix As Double(,), Optional title As String = "a,b") As Object']
        args, returned = generator._declared_signature(source, 0)
        self.assertEqual(['label', 'matrix', 'title'], [p.name for p in args])
        self.assertEqual(['Object', 'Double(,)', 'String'], [p.vb_type for p in args])
        self.assertEqual('comma, quote "x" and >', args[0].description)
        self.assertEqual('"a,b"', args[-1].default)
        self.assertEqual('Object', returned)
        for invalid in [['Public Sub NotAFunction()', 'End Sub', 'Public Function Later() As Object'],
                        ['Public Function Unsupported() As Nullable(Of Integer)']]:
            with self.assertRaises(ValueError):
                generator._declared_signature(invalid, 0)

    def test_authored_contract_prose_cannot_change_or_add_an_argument_or_export(self):
        docs = copy.deepcopy(self.docs)
        with tempfile.TemporaryDirectory() as folder:
            notes = Path(folder) / 'notes.yml'
            for text in ['BESH.NOT_EXPORTED:\n  parameters: {}\n  returns: invented\n',
                         'BESH.REGR.GLM_REPORT_V1:\n  parameters: {handle: h, invented: x}\n  returns: table\n',
                         'BESH.REGR.GLM_REPORT_V1:\n  parameters: {handle: h, weightMeaning: w}\n  returns: table\n  default: invented\n',
                         'BESH.REGR.GLM_INFERENCE_V1:\n  parameters: {handle: h, handle: duplicate}\n  returns: table\n']:
                notes.write_text(text, encoding='utf-8')
                with self.assertRaises(ValueError):
                    generator._apply_contract_notes(docs, notes)

    def test_declared_schema_and_wrapper_returns_are_independent_source_witnesses(self):
        coxtable = (ROOT / 'BESHStat.Excel.Common/src/Results/CoxStratifiedPredictionReport.vb').read_text(encoding='utf-8')
        for title in ['Subject', 'Stratum', 'Time', 'CumHazard', 'Survival']:
            self.assertIn('= "' + title + '"', coxtable)
        policy = (ROOT / 'BESHStat.Excel.Common/src/Results/PriorWeightReportTablesV1.vb').read_text(encoding='utf-8')
        self.assertIn('Dim table(4 + p, 3) As Object', policy)
        self.assertIn('UNAVAILABLE_SEE_STATUS', policy)
        nb = (ROOT / 'BESHStat.Core/src/RegModels/Nb2InferenceCandidate.vb').read_text(encoding='utf-8')
        self.assertIn('CurvatureStandardError', nb)


if __name__ == '__main__':
    unittest.main()
