import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createProductionWriter } from '../wwwroot/js/productionWriter.mjs';
import { createWorkbookTransport } from '../wwwroot/js/workbookAdapter.mjs';
import { pilotWorkbook } from './helpers/pilotWorkbook.mjs';
import { readDocument } from '../../BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs';

const captures = process.env.BESHSTAT_LINEAR_MODEL_CAPTURES;
if (captures) {
    const sample = JSON.parse(readFileSync(join(captures, 'poisson-log-hand-workflow.json'), 'utf8'));
    const tiny = JSON.parse(readFileSync(join(captures, 'poisson-log-tiny-corrected.json'), 'utf8'));
    const weighted = JSON.parse(readFileSync(join(captures, 'poisson-log-weighted-corrected.json'), 'utf8'));
    const tail = JSON.parse(readFileSync(join(captures, 'poisson-log-positive-tail.json'), 'utf8'));
    const tables = readDocument(sample.document).filter(item => item.kind === 'table');

    test('Poisson compiled readers preserve native tables, p-value roles and physical rows', () => {
        assert.deepEqual(tables.map(item => item.id), sample.plan.tables.map(table => table.artifactId));
        const result = tables.find(table => table.id === 'table-poisson-log-rows').table;
        assert.deepEqual([4, 5, 7, 8, 9, 10], Array.from({ length: 6 },
            (_, index) => Number(result.values[(index + 1) * result.columns].value)));
        const expected = sample.plan.tables[0].cells.filter(cell => cell.isPValue);
        assert.equal(expected.length, 2);
        for (const cell of expected) {
            assert.equal(cell.value.kind, 'number');
            assert.ok(cell.value.numberValue > 0 && cell.value.numberValue <= 1);
            const model = tables[0].table;
            assert.equal(model.values[cell.row * model.columns + cell.column].value, cell.value.numberValue);
        }
        assert.ok(tables[0].table.values.some(cell => cell.value === '=X'));
        const fit = readDocument(tiny.document).find(table => table.id === 'table-poisson-log-fit').table;
        assert.equal(fit.values[7 * fit.columns + 3].value, tiny.probability);
        assert.ok(tiny.probability > 0 && tiny.probability < 6e-86);
        const qualified = readDocument(weighted.document).find(table => table.id === 'table-poisson-log-fit').table;
        for (const row of [7, 11, 12, 13]) assert.ok(qualified.values[row * qualified.columns + 1].value == null);
        assert.match(qualified.values[5 * qualified.columns].value, /descriptive unweighted/);
        const plan = tail.plan.tables.find(table => table.artifactId === 'table-poisson-log-fit');
        const cell = plan.cells.find(value => value.isPValue && value.value.numberValue === tail.probability);
        assert.equal(cell.value.kind, 'number');
        const positive = readDocument(tail.document).find(table => table.id === plan.artifactId).table;
        assert.equal(positive.values[cell.row * positive.columns + cell.column].value, tail.probability);
        assert.ok(tail.probability > 0 && tail.probability < 4e-11);
    });

    for (const scenario of ['empty', 'approve', 'decline', 'no-consent', 'source-changed', 'output-changed', 'protected', 'partial', 'small-tail', 'extreme-tail', 'weighted-omissions', 'forged-family-artifact']) {
        test(`Poisson compiled consented writer Â· ${scenario}`, async () => {
            const host = pilotWorkbook();
            const scenarioSample = { 'small-tail': tail, 'extreme-tail': tiny, 'weighted-omissions': weighted }[scenario] ?? sample;
            const source = scenarioSample.source;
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
                const plan = structuredClone(scenarioSample.plan), intent = structuredClone(scenarioSample.intent);
                intent.workbookIdentity = pin.sessionIdentity;
                intent.worksheetIdentity = 'sheet-1';
                const target = plan.tables[0].bounds;
                const occupied = ['approve', 'decline', 'no-consent'].includes(scenario);
                if (occupied) host.state.setCell(target.startRow, target.startColumn, 'existing');
                if (scenario === 'protected') host.state.protected = true;
                if (scenario === 'forged-family-artifact') {
                    plan.tables[0].artifactId = 'table-nb2-coefficients';
                    const inspection = await transport.prepareOutput(plan, intent, pin.sourceToken);
                    assert.notEqual(inspection.code, 'workbook.ok');
                    assert.notEqual((await transport.write(plan, intent, null)).code, 'output.completed');
                    assert.equal(host.state.mutations, 0);
                    return;
                }
                const inspection = await transport.prepareOutput(plan, intent, pin.sourceToken);
                assert.equal(host.state.mutations, 0);
                if (scenario === 'protected') {
                    assert.notEqual(inspection.code, 'workbook.ok');
                    return;
                }
                assert.equal(inspection.code, 'workbook.ok');
                if (scenario === 'source-changed') host.state.setCell(source.startRow + 1, source.startColumn, 123);
                if (scenario === 'output-changed') host.state.setCell(target.startRow, target.startColumn, 'changed');
                if (scenario === 'partial') host.state.rejectCommit = true;
                const consent = occupied && scenario !== 'no-consent' ? { inspection, approved: scenario === 'approve' } : null;
                const result = await transport.write(plan, intent, consent);
                if (['empty', 'approve', 'small-tail', 'extreme-tail', 'weighted-omissions'].includes(scenario)) {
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
}
