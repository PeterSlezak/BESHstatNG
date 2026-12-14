import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { readDocument } from '../wwwroot/js/portableOutputContracts.mjs';

const fixtures = fileURLToPath(new URL('./fixtures/typed-output/', import.meta.url));
const captureFolder = process.env.BESH_SPEARMAN_JS_CAPTURE;
const fixture = name => readFileSync(join(fixtures, 'spearman-' + name + '.json'), 'utf8');
const encode = value => Buffer.from(value, 'utf16le').toString('base64');
const primary = artifacts => artifacts.find(item => item.id === 'table-spearman-rank-correlation').table;
const pRows = artifacts => primary(artifacts).pvalueCells.map(cell => [cell.row, cell.column]);

test('Spearman managed table document retains paired physical rows, tied inference, level, and raw descriptives', () => {
    const report = readDocument(fixture('tied-overlap')), calculation = report.spearman;
    assert.equal(calculation.firstSource.address, 'A20:A29');
    assert.equal(calculation.secondSource.address, 'K20:K29');
    assert.equal(calculation.candidateCount, 9);
    assert.equal(calculation.firstName, 'Measurement');
    assert.equal(calculation.secondName, 'Measurement');
    assert.equal(calculation.alpha, .1);
    assert.deepEqual(calculation.pairs.map(pair => [pair.originalOrdinal, pair.first.worksheetRow, pair.second.worksheetRow]),
        [[1, 21, 21], [2, 22, 22], [4, 24, 24], [5, 25, 25], [6, 26, 26], [7, 27, 27], [8, 28, 28], [9, 29, 29]]);
    assert.deepEqual(calculation.excluded, [{ ordinal: 3, row: 23, reason: 'incomplete-pair' }]);
    assert.ok(Math.abs(calculation.rho - .8518518518518519) < 1e-14);
    assert.ok(Math.abs(calculation.student[0] - .007252399085170737) < 1e-15);
    assert.deepEqual(calculation.exact, [496 / 40320, 40168 / 40320, 248 / 40320]);
    assert.ok(Math.abs(calculation.limits[0] - .4832864557332317) < 1e-14);
    assert.ok(Math.abs(calculation.limits[1] - .9639189864927639) < 1e-14);
    assert.match(primary(report).values[6].value, /^Approximate Fisher 90%/);
    assert.deepEqual(pRows(report), [[4, 2], [5, 2], [6, 2], [7, 2], [8, 2], [9, 2]]);
    assert.equal(report.find(item => item.id === 'table-1').table.values[8].value, 8n);
    assert.equal(report.some(item => item.kind === 'plot'), false);
});

test('Spearman managed table documents retain distinct unavailable rho, t, exact, and interval fields', () => {
    const moderate = readDocument(fixture('moderate-untied'));
    assert.equal(moderate.spearman.exact, null);
    assert.ok(Math.abs(moderate.spearman.student[0] - .000011183037701493202) < 1e-16);
    assert.deepEqual(pRows(moderate), [[4, 2], [5, 2], [6, 2]]);
    const small = readDocument(fixture('two-pairs'));
    assert.equal(small.spearman.rho, -1);
    assert.equal(small.spearman.student, null);
    assert.equal(small.spearman.limits, null);
    assert.deepEqual(small.spearman.exact, [1, .5, 1]);
    assert.deepEqual(pRows(small), [[7, 2], [8, 2], [9, 2]]);
    const empty = readDocument(fixture('detached-empty'));
    assert.equal(empty.spearman.reason, 'InsufficientPairs');
    assert.equal(empty.spearman.pairs.length, 0);
    assert.equal(primary(empty).values[3].value, 0n);
    const constant = readDocument(fixture('detached-constant'));
    assert.equal(constant.spearman.reason, 'ConstantRanks');
    for (const field of ['rho', 'student', 'exact', 'limits', 'firstSource', 'secondSource']) {
        assert.equal(constant.spearman[field], null, field);
    }
    assert.equal(constant.spearman.pairs[0].first.worksheetRow, 0);
    assert.equal(constant.spearman.pairs[0].first.valueBits, '8000000000000000');
    assert.equal(constant.spearman.pairs[1].first.valueBits, '0000000000000000');
    assert.deepEqual(pRows(constant), []);
});

test('Spearman managed witness rejects forged calculation, confidence, p roles and physical identities', () => {
    const chained = (r, index) => r.spearman.pairs[index];
    const cases = [
        ['missing-witness', root => delete root.spearman],
        ['incorrect-method', root => { root.spearman.method = 'pearson'; }],
        ['wrong-alpha', root => { root.spearman.alpha = '3FA999999999999A'; }],
        ['wrong-df', root => { root.spearman.df = 3; }],
        ['wrong-count', root => { root.spearman.candidateCount++; }],
        ['missing-pair', root => root.spearman.pairs.splice(1, 1)],
        ['duplicate-ordinal', root => { chained(root, 1).ordinal = 1; }],
        ['reordered-pairs', root => root.spearman.pairs.reverse()],
        ['forged-source-selection', root => { root.spearman.secondSource.address = encode('K21:K30'); }],
        ['wrong-sheet', root => { root.spearman.secondSource.worksheetId = encode('unselected'); }],
        ['wrong-role', root => { chained(root, 0).first.worksheetColumn = 11; }],
        ['wrong-relative-row', root => { chained(root, 0).second.selectedRow = 3; }],
        ['both-cells-wrong-row', root => {
            const pair = chained(root, 0);
            for (const role of ['first', 'second']) {
                pair[role].worksheetRow = 23;
                pair[role].selectedRow = 4;
            }
        }],
        ['overlapping-exclusion', root => Object.assign(root.spearman.excluded[0], { ordinal: 1, row: 21 })],
        ['invalid-ordinal-negative-zero', root => { chained(root, 0).ordinal = -1; }],
        ['nonfinite-measurement', root => { chained(root, 0).first.value = '7FF0000000000000'; }],
        ['wrong-rank-source', root => { chained(root, 0).first.value = '4059000000000000'; }],
        ['forged-rho', root => { root.spearman.rho = 'BFE0000000000000'; }],
        ['forged-limit', root => { root.spearman.limits[0] = '3FE999999999999A'; }],
        ['forged-report-interval', root => { root.artifacts[0].table.values[7].data = encode('-0.9 to 0.9'); }],
        ['forged-report-p', root => { root.artifacts[0].table.values[9].data = '3FE0000000000000'; }],
        ['forged-report-exact', root => { root.artifacts[0].table.values[15].data = '3FE0000000000000'; }],
        ['missing-p-role', root => root.artifacts[0].table.pvalueCells.shift()],
        ['forged-descriptive', root => { root.artifacts[1].table.values[10].data = '405EC00000000000'; }],
    ];
    for (const [name, mutate] of cases) {
        const source = fixture('tied-overlap'), document = JSON.parse(source);
        mutate(document);
        const changed = JSON.stringify(document);
        assert.notEqual(changed, source, name);
        assert.throws(() => readDocument(changed), TypeError, name);
        if (captureFolder) {
            mkdirSync(captureFolder, { recursive: true });
            writeFileSync(join(captureFolder, 'rejected-' + name + '.json'), changed, 'utf8');
        }
    }
});

test('Spearman JavaScript reader rejects the actual negative captures from managed tests when supplied', () => {
    // Always exercise the route with an owned mutation, then optionally replay the
    // managed side's saved negative cases for cross-reader diagnostic receipts.
    const independent = JSON.parse(fixture('moderate-untied'));
    independent.spearman.exact = ['3FE0000000000000', '3FE0000000000000', '3FF0000000000000'];
    assert.throws(() => readDocument(JSON.stringify(independent)), TypeError, 'moderate case cannot regain a secondary branch');
    const folder = process.env.BESH_SPEARMAN_CAPTURE;
    if (!folder) return;
    const captured = readdirSync(folder).filter(name => /^rejected-spearman-.+.json$/.test(name));
    assert.ok(captured.length > 0);
    for (const name of captured) assert.throws(() => readDocument(readFileSync(join(folder, name), 'utf8')), TypeError, name);
});
