import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createProductionWriter } from '../wwwroot/js/productionWriter.mjs';
import { createWorkbookTransport } from '../wwwroot/js/workbookAdapter.mjs';
import { pilotWorkbook } from './helpers/pilotWorkbook.mjs';
import { readDocument } from '../../BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs';

const captures = process.env.BESHSTAT_LINEAR_MODEL_CAPTURES;
const cases = ['empty', 'approve', 'decline', 'no-consent', 'source-changed', 'output-changed',
    'overlap', 'protected', 'out-of-grid', 'partial'];

if (captures) {
    const capture = JSON.parse(readFileSync(join(captures, 'linear-model-hand-workflow.json'), 'utf8'));
    const decoded = readDocument(capture.document);
    test('LM compiled tables preserve roles, physical rows and literal labels', () => {
        const tables = decoded.filter(item => item.kind === 'table');
        assert.deepEqual(tables.map(item => item.id), capture.plan.tables.map(table => table.artifactId));
        for (const [index, item] of tables.entries()) {
            const table = capture.plan.tables[index], model = item.table;
            for (const cell of table.cells) {
                const original = model.values[cell.row * model.columns + cell.column].value;
                assert.equal(cell.value.numberValue ?? cell.value.textValue ?? cell.value.booleanValue ?? '',
                    (typeof original === 'bigint' ? Number(original) : original) ?? '');
                const bodyRow = cell.row - model.titleRows - model.headerTopRows + 1;
                const bodyCol = cell.column - model.headerLeftColumns + 1;
                const pvalue = bodyRow > 0 && bodyRow <= model.rows - model.titleRows - model.headerTopRows - model.footerRows &&
                    (model.pvalueColumns.includes(bodyCol) || model.pvalueCells.some(address => address.row === bodyRow && address.column === bodyCol));
                assert.equal(cell.isPValue, pvalue, `${item.id} row ${cell.row} column ${cell.column}`);
            }
        }
        const residuals = tables.find(table => table.id === 'table-linear-model-residuals').table;
        const row = index => Number(residuals.values[index * residuals.columns].value);
        assert.deepEqual(Array.from({ length: 5 }, (_, i) => row(i + 1)), [4, 5, 7, 8, 9]);
        const coefficients = tables.find(table => table.id === 'table-linear-model-coefficients').table;
        assert.ok(coefficients.values.some(cell => cell.value === '=X'));
    });

    const tail = JSON.parse(readFileSync(join(captures, 'tail-witness.json'), 'utf8'));
    test('LM compiled portable reader keeps the same positive small tail as the writer plan', () => {
        const tables = readDocument(tail.document).filter(item => item.kind === 'table');
        for (const index of [2, 3]) {
            const model = tables[index].table;
            const bridgeCell = tail.plan.tables[index].cells.find(cell => cell.isPValue &&
                cell.value.numberValue === tail.probability);
            assert.ok(bridgeCell);
            assert.equal(bridgeCell.value.kind, 'number');
            assert.equal(model.values[bridgeCell.row * model.columns + bridgeCell.column].value, tail.probability);
        }
        assert.ok(tail.probability > 0 && tail.probability < 2e-56);
    });

    const scenarios = cases.map(scenario => ({ scenario, sample: capture, suffix: '' })).concat(
        ['empty', 'decline', 'partial'].map(scenario => ({ scenario, sample: tail, suffix: ' small tail' })));
    for (const { scenario, sample, suffix } of scenarios) test(`LM compiled consented writer · ${scenario}${suffix}`, async () => {
        const host = pilotWorkbook();
        const source = sample.source;
        host.cells.clear();
        host.sheets.get('sheet-1').name = source.worksheetName;
        host.state.selected = { row: source.startRow, col: source.startColumn, rows: source.rowCount, cols: source.columnCount };
        for (const [r, row] of source.rows.entries()) for (const [c, cell] of row.entries()) {
            if (cell.kind === 0) continue;
            host.state.setCell(source.startRow + r, source.startColumn + c, cell.kind === 1 ? cell.numberValue : cell.textValue,
                cell.kind === 1 ? 'Double' : 'String');
        }
        const writer = createProductionWriter(host.scope);
        const transport = createWorkbookTransport(host.scope, { writer });
        try {
            const pin = await transport.pinSource(host.state.snapshot());
            assert.equal(pin.code, 'workbook.ok');
            const plan = structuredClone(sample.plan), intent = structuredClone(sample.intent);
            intent.workbookIdentity = pin.sessionIdentity;
            intent.worksheetIdentity = 'sheet-1';
            const target = plan.tables[0].bounds;
            if (['approve', 'decline', 'no-consent'].includes(scenario)) host.state.setCell(target.startRow, target.startColumn, 'existing');
            if (scenario === 'protected') host.state.protected = true;
            if (scenario === 'out-of-grid') intent.startColumn = 16385;
            if (scenario === 'overlap') {
                const columns = source.startColumn - target.startColumn, rows = source.startRow - target.startRow;
                intent.startColumn += columns;
                intent.startRow += rows;
                plan.target.startColumn += columns;
                plan.target.startRow += rows;
                const shift = bounds => ({ startColumn: bounds.startColumn + columns, endColumn: bounds.endColumn + columns,
                    startRow: bounds.startRow + rows, endRow: bounds.endRow + rows });
                plan.usedBounds = shift(plan.usedBounds);
                for (const table of plan.tables) table.bounds = shift(table.bounds);
                for (const region of intent.regions) region.bounds = shift(region.bounds);
            }
            const inspection = await transport.prepareOutput(plan, intent, pin.sourceToken);
            assert.equal(host.state.mutations, 0);
            if (['protected', 'out-of-grid', 'overlap'].includes(scenario)) {
                assert.notEqual(inspection.code, 'workbook.ok');
                return;
            }
            assert.equal(inspection.code, 'workbook.ok');
            if (scenario === 'source-changed') host.state.setCell(source.startRow + 1, source.startColumn, 123);
            if (scenario === 'output-changed') host.state.setCell(target.startRow, target.startColumn, 'changed');
            if (scenario === 'partial') host.state.rejectCommit = true;
            const consent = ['approve', 'decline'].includes(scenario) ? { inspection, approved: scenario === 'approve' } : null;
            const result = await transport.write(plan, intent, consent);
            if (['empty', 'approve'].includes(scenario)) {
                assert.equal(result.code, 'output.completed');
                assert.deepEqual(result.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
                for (const table of plan.tables) for (const cell of table.cells) {
                    const actual = host.cells.get(`sheet-1:${table.bounds.startRow + cell.row}:${table.bounds.startColumn + cell.column}`);
                    assert.equal(actual?.value ?? '', cell.value.numberValue ?? cell.value.booleanValue ?? cell.value.textValue ?? '');
                    assert.equal(actual?.hasFormula ?? false, false);
                    if (cell.isPValue) assert.equal(actual?.format, plan.pvalueNumberFormat);
                }
            } else if (scenario === 'partial') {
                assert.equal(result.code, 'output.mutation-uncertain');
                assert.equal(result.mutationMayHaveOccurred, true);
            } else {
                assert.equal(result.code, scenario === 'decline' ? 'output.cancelled' : 'output.consent-stale');
                assert.equal(host.state.mutations, 0);
            }
            const before = host.state.mutations;
            assert.notEqual((await transport.write(plan, intent, consent)).code, 'output.completed');
            assert.equal(host.state.mutations, before);
        } finally { await writer.dispose(); }
    });
}
