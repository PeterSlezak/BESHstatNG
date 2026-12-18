import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createProductionWriter } from '../wwwroot/js/productionWriter.mjs';
import { createWorkbookTransport } from '../wwwroot/js/workbookAdapter.mjs';
import { pilotWorkbook } from './helpers/pilotWorkbook.mjs';
import { readDocument } from '../../BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs';

const captures = process.env.BESHSTAT_CATEGORICAL_LOGIT_CAPTURES;
if (captures) for (const kind of ['Multinomial', 'Ordinal']) {
    const sample = JSON.parse(readFileSync(join(captures, 'writer', `${kind}.json`), 'utf8'));
    const tables = readDocument(sample.document).filter(item => item.kind === 'table');
    const ids = tables.map(item => item.id);
    assert.ok(ids.includes('table-categorical-logit-coefficients'));
    assert.ok(ids.includes('table-categorical-logit-factors'));
    assert.ok(ids.includes('table-categorical-logit-covariance'));
    assert.ok(ids.includes('table-categorical-logit-rows'));
    for (const scenario of ['empty', 'approve', 'decline', 'source-changed', 'overlap']) {
        test(`${kind} compiled consented writer ${scenario}`, async () => {
            const workbook = pilotWorkbook(), source = sample.source;
            workbook.cells.clear();
            workbook.sheets.get('sheet-1').name = source.worksheetName;
            workbook.state.selected = { row:source.startRow, col:source.startColumn, rows:source.rowCount, cols:source.columnCount };
            for (const [r, row] of source.rows.entries()) for (const [c, cell] of row.entries()) {
                if (cell.kind === 0) continue;
                workbook.state.setCell(source.startRow + r, source.startColumn + c,
                    cell.kind === 1 ? cell.numberValue : cell.textValue, cell.kind === 1 ? 'Double' : 'String');
            }
            const writer = createProductionWriter(workbook.scope);
            const transport = createWorkbookTransport(workbook.scope, { writer });
            try {
                const pin = await transport.pinSource(workbook.state.snapshot());
                assert.equal(pin.code, 'workbook.ok');
                const plan = structuredClone(sample.plan), intent = structuredClone(sample.intent);
                intent.workbookIdentity = pin.sessionIdentity;
                intent.worksheetIdentity = 'sheet-1';
                const first = plan.tables[0].bounds;
                if (scenario === 'overlap') {
                    const delta = source.startColumn - first.startColumn;
                    for (const box of [plan.target, plan.usedBounds, ...plan.tables.map(t => t.bounds), ...intent.regions.map(r => r.bounds), intent]) {
                        if (box?.startColumn != null) box.startColumn += delta;
                        if (box?.endColumn != null) box.endColumn += delta;
                    }
                }
                const occupied = ['approve', 'decline'].includes(scenario);
                if (occupied) workbook.state.setCell(first.startRow, first.startColumn, 'existing');
                const inspection = await transport.prepareOutput(plan, intent, pin.sourceToken);
                assert.equal(workbook.state.mutations, 0);
                if (scenario === 'overlap') { assert.notEqual(inspection.code, 'workbook.ok'); return; }
                assert.equal(inspection.code,'workbook.ok');
                if (scenario === 'source-changed') workbook.state.setCell(source.startRow + 1, source.startColumn, 'changed');
                const consent = occupied ? { inspection, approved:scenario === 'approve' } : null;
                const result = await transport.write(plan, intent, consent);
                if (scenario === 'empty' || scenario === 'approve') {
                    assert.equal(result.code, 'output.completed');
                    assert.deepEqual(result.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
                    for (const table of plan.tables) for (const cell of table.cells) {
                        const actual = workbook.cells.get(`sheet-1:${table.bounds.startRow + cell.row}:${table.bounds.startColumn + cell.column}`);
                        assert.equal(actual?.value ?? '', cell.value.numberValue ?? cell.value.booleanValue ?? cell.value.textValue ?? '');
                        assert.equal(actual?.hasFormula ?? false, false);
                        if (cell.isPValue) assert.equal(actual?.format, plan.pvalueNumberFormat);
                    }
                } else {
                    assert.equal(result.code, scenario === 'decline' ? 'output.cancelled' : 'output.consent-stale');
                    assert.equal(workbook.state.mutations, 0);
                }
            } finally { await writer.dispose(); }
        });
    }
}
