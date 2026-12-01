"""Fixed accepted worksheet catalog, independent of the current scanned source."""
import json
from pathlib import Path

CONTRACT = json.loads((Path(__file__).parent / 'fixtures/authorized-windows-worksheet-catalog.json').read_text(encoding='utf-8'))
AUTHORIZED_EXPORTS = CONTRACT['exports']
AUTHORIZED_PAGES = set(CONTRACT['generated_pages'])
AUTHORIZED_CATEGORIES = set(AUTHORIZED_EXPORTS.values())
ADDITIVE_EXPORTS = (
    'BESH.REGR.GLM_INFERENCE_V1', 'BESH.REGR.GLM_REPORT_V1',
    'BESH.REGR.GLMNB_INFERENCE_V1', 'BESH.REGR.GLMNB_REPORT_V1',
    'BESH.REGR.MMRM_CS_INFERENCE_V1', 'BESH.SURV.COX_PRED_STRATA',
)
