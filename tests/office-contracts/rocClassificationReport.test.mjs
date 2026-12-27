import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { readDocument } from './js/portableOutputContracts.mjs';

const prepared = readFileSync(new URL('./fixtures/chart-document/roc-classification-report.json', import.meta.url), 'utf8');
const positive = [.9, .7, .4];
const negative = [.7, .3];

function checkReport(document) {
    const report = readDocument(document);
    const summary = report.find(item => item.id === 'table-roc-summary').table;
    const cutoffs = report.find(item => item.id === 'table-roc-cutoffs').table;
    const chart = report.find(item => item.reference?.key === 'roc-curve').reference.data.chart;
    const rows = table => Array.from({ length: table.rows }, (_, i) =>
        table.values.slice(i * table.columns, (i + 1) * table.columns).map(cell => cell.value));
    const values = rows(summary);
    assert.deepEqual(values.slice(1, 7), [
        ['Positive class', '=Pozitívne'],
        ['Positive source', 'column:1'],
        ['Negative class', '@Negatívne'],
        ['Negative source', 'column:2'],
        ['Score direction', 'Higher scores'],
        ['Decision rule', 'score ≥ c → positive; score < c → negative']
    ]);
    const pairs = positive.flatMap(p => negative.map(n => p > n ? 1 : p === n ? .5 : 0));
    const auc = pairs.reduce((sum, pair) => sum + pair, 0) / pairs.length;
    assert.deepEqual(values[7], ['Wilcoxon AUC', auc]);
    assert.deepEqual(summary.pvalueCells, [{ row: 12, column: 2 }]);
    for (const [cutoff, sensitivity, specificity] of rows(cutoffs).slice(1)) {
        if (typeof cutoff !== 'number' || !Number.isFinite(cutoff)) continue;
        assert.ok(Math.abs(sensitivity - positive.filter(score => score >= cutoff).length / positive.length) < 1e-14);
        assert.ok(Math.abs(specificity - negative.filter(score => score < cutoff).length / negative.length) < 1e-14);
    }
    const points = chart.series.find(series => series.id === 'roc').points;
    const area = points.slice(1).reduce((sum, point, index) =>
        sum + (points[index].x - point.x) * (points[index].y + point.y) / 2, 0);
    assert.ok(Math.abs(area - auc) < 1e-14);
    assert.equal(chart.series[0].groupLabel, values[1][1]);
    assert.equal(chart.annotations.find(label => label.key === 'roc-negative-class').text, values[3][1]);
    assert.deepEqual(chart.dependencies, [{
        tableId: 'table-roc-summary', firstRow: 1, firstColumn: 1, lastRow: 7, lastColumn: 2
    }]);
}

test('ROC report independently decodes both literal class identities, the rule and numeric cutoffs', () => checkReport(prepared));

for (const [label, row, changed] of [
    ['missing class metadata', 1, ''],
    ['reversed equality rule with the same AUC', 6, 'score > c → positive; score ≤ c → negative']
]) {
    test(`ROC report expectation catches ${label}`, () => {
        const document = JSON.parse(prepared);
        const summary = document.artifacts[0].table;
        const cell = summary.values[2 * row + 1];
        const encoded = Buffer.from(changed, 'utf16le').toString('base64');
        const key = Object.keys(cell).find(name => typeof cell[name] === 'string' && name !== 'kind');
        assert.ok(key);
        cell[key] = encoded;
        const mutated = JSON.stringify(document);
        assert.doesNotThrow(() => readDocument(mutated), 'valid transport, wrong report');
        assert.throws(() => checkReport(mutated), assert.AssertionError);
    });
}
