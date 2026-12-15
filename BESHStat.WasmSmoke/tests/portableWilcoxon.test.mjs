import assert from 'node:assert/strict';
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { readDocument } from '../wwwroot/js/portableOutputContracts.mjs';

const encode = value => Buffer.from(value, 'utf16le').toString('base64');
const bits = n => { const buffer = Buffer.alloc(8); buffer.writeDoubleBE(n); return buffer.toString('hex').toUpperCase(); };
const scalar = value => value === null ? { kind: 'null', data: null } : typeof value === 'string'
    ? { kind: 'string', data: encode(value) } : typeof value === 'bigint'
        ? { kind: 'int32', data: value.toString() } : { kind: 'double', data: bits(value) };
const role = row => ({ row, column: 2 });
const filename = (folder, name) => join(folder, name + '.json');
const table = (id, rows, pvalueCells, caption = '') => ({
    id: encode(id), kind: 'table', caption: encode(caption), diagnostic: null, reference: null,
    table: { rows: rows.length, columns: 2, values: rows.flat().map(scalar), titleRows: 0, headerTopRows: 1,
        headerLeftColumns: 0, footerRows: 0, isResultTable: true, pvalueColumns: [], pvalueCells }
});

function diagnostic(code) {
    return { id: encode('warning-' + code), caption: encode(''), kind: 'diagnostic', table: null, reference: null,
        diagnostic: { code: encode(code), message: encode(code), fieldPath: encode('wilcoxon'), severity: 1 } };
}

function producer(zero = false) {
    const values = zero ? [-0, 0, 0, 0] : [1, 2, 3, 4, 5, 6];
    const pair = (first, index) => {
        const source = value => ({ value: bits(value), selectedRow: index + 1, selectedColumn: 1, worksheetRow: 0, worksheetColumn: 0 });
        return { ordinal: index + 1, originalOrdinal: null, first: source(first), second: source(0), difference: bits(first) };
    };
    const rank = zero ? 0 : 21, z = zero ? null : 10 / Math.sqrt(22.75), normalP = zero ? 1 : .036031686218233584;
    const shift = zero ? 0 : 3.5, lower = zero ? null : 1, upper = zero ? null : 6, attained = zero ? null : .96875;
    const method = zero ? 'None' : 'Exact', nullableBits = value => value === null ? null : bits(value);
    const primary = [['Wilcoxon Signed Rank Test', ''], ['Number of admitted data pairs', BigInt(values.length)],
        ['Number of nonzero differences', zero ? 0n : 6n], ['Sum of ranks (positive differences)', rank], ['Z score', z],
        ['Two sided p-value (ties and continuity corrected)', normalP], ['Exact Two sided p-value', zero ? null : 2 / 64]];
    if (!zero) primary.push(['Exact Low-side p-value', 1], ['Exact Upper-side p-value', 1 / 64]);
    const artifacts = [
        table('table-wilcoxon-signed-rank', primary, (zero ? [5] : [5, 6, 7, 8]).map(role), 'First measurement: X | Second measurement: Y'),
        table('table-1', [['Hodges-Lehmann estimate of shift', ''], ['Shift estimate', shift], ['Nominal confidence level', .95],
            ['Interval lower limit', lower], ['Interval upper limit', upper], ['Attained confidence level', attained], ['Interval method', method]], [])
    ];
    if (zero) artifacts.push(diagnostic('WILCOXON_NO_NONZERO_DIFFERENCES'), diagnostic('WILCOXON_SHIFT_INTERVAL_UNAVAILABLE'));
    return {
        schema: 'beshstat.output.document', version: 3, textEncoding: 'utf16le-base64', artifacts,
        wilcoxon: {
            version: 1, method: 'wilcoxon-signed-midranks', alpha: bits(.05), headerMode: 2, unexpectedCells: 0,
            firstName: encode('X'), secondName: encode('Y'), firstSource: null, secondSource: null, pairs: values.map(pair),
            candidateCount: values.length, excluded: [], status: zero ? 'NoNonzeroDifferences' : 'Available', nonzero: zero ? 0 : 6,
            positive: zero ? 0 : 6, negative: 0, w: bits(rank), z: nullableBits(z), normalP: bits(normalP),
            exactCounts: zero ? null : ['2', '64', '1', '64'], shift: bits(shift),
            lower: nullableBits(lower), upper: nullableBits(upper), attained: nullableBits(attained), intervalMethod: method,
            shiftReason: zero ? 'TiesOrZeros' : 'None', signP: null, includeSignTest: false, includeDescriptive: false, descriptive: null
        }
    };
}

function capture(name, payload) {
    const folder = process.env.BESHSTAT_WILCOXON_JS_CAPTURES;
    if (!folder) return;
    mkdirSync(folder, { recursive: true });
    writeFileSync(filename(folder, name), payload);
}

test('Wilcoxon JavaScript producer preserves the exact positive tail and signed-zero unavailable inference', () => {
    for (const [name, zero] of [['positive', false], ['zero', true]]) {
        const payload = JSON.stringify(producer(zero)), result = readDocument(payload);
        assert.equal(result.filter(artifact => artifact.kind === 'table').length, 2);
        const observed = result.wilcoxon;
        if (zero) {
            assert.equal(observed.status, 'NoNonzeroDifferences');
            assert.equal(observed.z, null);
            assert.equal(observed.exact, null);
            assert.equal(observed.normalP, 1);
            assert.ok(Object.is(observed.pairs[0].difference, -0));
        } else {
            assert.deepEqual(observed.exactCounts, [2n, 64n, 1n, 64n]);
            assert.deepEqual([observed.shift.lower, observed.shift.upper, observed.shift.attained], [1, 6, .96875]);
        }
        capture('accepted-' + name, payload);
    }
});

test('Wilcoxon JavaScript reader rejects forged witnesses and contradictory table roles', () => {
    const cases = [
        ['missing-witness', root => delete root.wilcoxon],
        ['old-document-version', root => { root.version = 1; }],
        ['wrong-method', root => { root.wilcoxon.method = 'spearman-midranks'; }],
        ['wrong-alpha', root => { root.wilcoxon.alpha = bits(.10); }],
        ['foreign-witness', root => { root.spearman = {}; }],
        ['wrong-label', root => { root.wilcoxon.firstName = encode('Y'); }],
        ['wrong-n', root => { root.wilcoxon.candidateCount++; }],
        ['wrong-nonzero', root => { root.wilcoxon.nonzero--; }],
        ['wrong-sign', root => { root.wilcoxon.positive--; }],
        ['reordered-pairs', root => { root.wilcoxon.pairs.reverse(); }],
        ['wrong-difference', root => { root.wilcoxon.pairs[0].difference = bits(-1); }],
        ['forged-physical-source', root => { root.wilcoxon.pairs[0].first.worksheetRow = 20; }],
        ['nonfinite-measurement', root => { root.wilcoxon.pairs[0].first.value = bits(Infinity); }],
        ['wrong-rank-sum', root => { root.wilcoxon.w = bits(20); root.artifacts[0].table.values[7].data = bits(20); }],
        ['forged-p', root => { root.wilcoxon.normalP = bits(.02109797172477839); root.artifacts[0].table.values[11].data = root.wilcoxon.normalP; }],
        ['wrong-exact-total', root => { root.wilcoxon.exactCounts[3] = '63'; }],
        ['wrong-exact-tail', root => { root.wilcoxon.exactCounts[2] = '0'; }],
        ['wrong-exact-cell', root => { root.artifacts[0].table.values[13].data = bits(.125); }],
        ['wrong-interval-method', root => { root.wilcoxon.intervalMethod = 'NormalApproximation'; }],
        ['forged-Walsh-endpoint', root => { root.wilcoxon.lower = bits(1.5); root.artifacts[1].table.values[7].data = root.wilcoxon.lower; }],
        ['wrong-attained-confidence', root => { root.wilcoxon.attained = bits(.95); }],
        ['missing-sign', root => { root.wilcoxon.includeSignTest = true; }],
        ['missing-descriptive', root => { root.wilcoxon.includeDescriptive = true; }],
        ['extra-p-role', root => root.artifacts[1].table.pvalueCells.push(role(3))],
        ['signed-zero-mismatch', root => { root.wilcoxon.pairs[0].difference = bits(0); }, true],
        ['blank-statistic-p-role', root => root.artifacts[0].table.pvalueCells.push(role(4)), true]
    ];
    for (const [name, mutate, zero] of cases) {
        const root = producer(zero);
        mutate(root);
        const changed = JSON.stringify(root);
        assert.throws(() => readDocument(changed), TypeError, name);
        capture('rejected-' + name, changed);
    }
});

test('Wilcoxon JavaScript reader replays managed producer documents and rejected mutations when supplied', () => {
    const directory = process.env.BESHSTAT_WILCOXON_MANAGED_CAPTURES;
    if (!directory) {
        assert.equal(readDocument(JSON.stringify(producer())).wilcoxon.nonzero, 6);
        return;
    }
    const files = readdirSync(directory);
    const managed = name => readFileSync(join(directory, name + '-document.json'), 'utf8');
    const expected = [
        ['missing', 4, 4, [21, 24, 25, 26], 'TiesOrZeros'], ['offset', 4, 4, [22, 23, 24, 25], 'TiesOrZeros'],
        ['whole', 2, 2, [2, 5], 'InsufficientPairs'], ['tied', 9, 7, [21, 22, 23, 24, 25, 26, 27, 28, 29], 'TiesOrZeros']
    ];
    for (const [name, n, m, rows, reason] of expected) {
        const witness = readDocument(managed(name)).wilcoxon;
        assert.equal(witness.pairs.length, n);
        assert.equal(witness.nonzero, m);
        assert.equal(witness.shift.reason, reason);
        assert.deepEqual(witness.pairs.map(row => row.first.worksheetRow), rows);
    }
    const cap = readDocument(managed('exact-60')).wilcoxon;
    assert.deepEqual(cap.exactCounts, [2n, 1n << 60n, 1n, 1n << 60n]);
    const above = readDocument(managed('approximate-61')).wilcoxon;
    assert.equal(above.exact, null);
    assert.deepEqual([above.shift.lower, above.shift.upper, above.shift.method], [26, 36, 'NormalApproximation']);
    const swapped = readDocument(managed('reflected')).wilcoxon;
    assert.deepEqual(swapped.exact, [2 / 64, 1 / 64, 1]);
    assert.deepEqual([swapped.shift.lower, swapped.shift.upper], [-6, -1]);
    const rejected = files.filter(name => /^rejected-.+\.json$/.test(name));
    assert.ok(rejected.length > 0);
    for (const name of rejected) assert.throws(() => readDocument(readFileSync(join(directory, name), 'utf8')), TypeError, name);
});
