import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createProductionWriter } from '../wwwroot/js/productionWriter.mjs';
import { createWorkbookTransport } from '../wwwroot/js/workbookAdapter.mjs';
import { pilotWorkbook } from './helpers/pilotWorkbook.mjs';
import { readDocument } from '../../BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs';

const captures = process.env.BESHSTAT_GEE_OFFICE_CAPTURES;
if (captures) {
    const sample = JSON.parse(readFileSync(join(captures, 'gee-office-write.json'), 'utf8'));
    test('GEE portable document retains coefficients, p-values, physical rows and withheld criteria', () => {
        const tables = readDocument(sample.document).filter(item => item.kind === 'table');
        const coef = tables.find(item => item.id === 'table-gee-coefficients').table;
        const rows = tables.find(item => item.id === 'table-gee-rows').table;
        const model = tables.find(item => item.id === 'table-gee-model').table;
        const pValues = sample.plan.tables.find(item => item.artifactId === 'table-gee-coefficients').cells.filter(cell => cell.isPValue);
        assert.equal(pValues.length, 2);
        for (const p of pValues) {
            assert.equal(p.value.kind, 'number');
            assert.equal(coef.values[p.row * coef.columns + p.column].value, p.value.numberValue);
        }
        const body = rows.titleRows + rows.headerTopRows;
        assert.equal(rows.rows - body, 34);
        for (let i = 0; i < 34; i++) assert.equal(rows.values[(body + i) * rows.columns].value, BigInt(sample.source.startRow + i + 1));
        for (const label of ['QIC', 'QICu']) {
            const index = model.values.findIndex(cell => cell.value === label);
            assert.ok(index >= 0);
            assert.ok(model.values[index + 1].value == null);
        }
    });

    for (const scenario of ['empty', 'approve', 'decline', 'no-consent', 'source-changed', 'output-changed', 'protected', 'partial', 'overlap']) {
        test(`GEE compiled consented writer ${scenario}`, async () => {
            const h = pilotWorkbook();
            const source = sample.source;
            h.cells.clear();
            h.sheets.get('sheet-1').name = source.worksheetName;
            h.state.selected = { row: source.startRow, col: source.startColumn, rows: source.rowCount, cols: source.columnCount };
            for (const [r, row] of source.rows.entries()) for (const [c, cell] of row.entries()) {
                if (cell.kind === 0) continue;
                h.state.setCell(source.startRow + r, source.startColumn + c, cell.kind === 1 ? cell.numberValue : cell.textValue,
                    cell.kind === 1 ? 'Double' : 'String');
            }
            const writer = createProductionWriter(h.scope);
            const transport = createWorkbookTransport(h.scope, { writer });
            try {
                const pin = await transport.pinSource(h.state.snapshot());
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
                const occupied = ['approve', 'decline', 'no-consent'].includes(scenario);
                if (occupied) h.state.setCell(first.startRow, first.startColumn, 'existing');
                if (scenario === 'protected') h.state.protected = true;
                const inspection = await transport.prepareOutput(plan, intent, pin.sourceToken);
                assert.equal(h.state.mutations, 0);
                if (scenario === 'protected' || scenario === 'overlap') {
                    assert.notEqual(inspection.code, 'workbook.ok');
                    assert.equal(h.state.mutations, 0);
                    return;
                }
                assert.equal(inspection.code, 'workbook.ok');
                if (scenario === 'source-changed') h.state.setCell(source.startRow + 1, source.startColumn, 123);
                if (scenario === 'output-changed') h.state.setCell(first.startRow, first.startColumn, 'changed');
                if (scenario === 'partial') h.state.rejectCommit = true;
                const consent = occupied && scenario !== 'no-consent' ? { inspection, approved: scenario === 'approve' } : null;
                const result = await transport.write(plan, intent, consent);
                if (scenario === 'empty' || scenario === 'approve') {
                    assert.equal(result.code, 'output.completed');
                    assert.deepEqual(result.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
                    for (const table of plan.tables) for (const cell of table.cells) {
                        const actual = h.cells.get(`sheet-1:${table.bounds.startRow + cell.row}:${table.bounds.startColumn + cell.column}`);
                        assert.equal(actual?.value ?? '', cell.value.numberValue ?? cell.value.booleanValue ?? cell.value.textValue ?? '');
                        assert.equal(actual?.hasFormula ?? false, false);
                        if (cell.isPValue) assert.equal(actual?.format, plan.pvalueNumberFormat);
                    }
                } else if (scenario === 'partial') {
                    assert.equal(result.code, 'output.mutation-uncertain');
                    assert.equal(result.mutationMayHaveOccurred, true);
                } else {
                    assert.equal(result.code, scenario === 'decline' ? 'output.cancelled' : 'output.consent-stale');
                    assert.equal(h.state.mutations, 0);
                }
            } finally { await writer.dispose(); }
        });
    }
}
