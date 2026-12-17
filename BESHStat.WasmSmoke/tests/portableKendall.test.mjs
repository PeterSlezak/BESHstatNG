import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { readDocument } from '../wwwroot/js/portableOutputContracts.mjs';

const encode = value => Buffer.from(value, 'utf16le').toString('base64');
const bits = value => {
    const bytes = Buffer.alloc(8);
    bytes.writeDoubleBE(value);
    return bytes.toString('hex').toUpperCase();
};
const blank = { kind: 'null', data: null };
const str = value => ({ kind: 'string', data: encode(value) });
const double = value => ({ kind: 'double', data: bits(value) });
const title = "Kendall's tau-b correlation coefficient";
const ci = 'Approximate 95% Confidence Interval';

function independentFixture() {
    const tau = 2 / Math.sqrt(6), exact = [4 / 6, 1, 2 / 6], limits = [tau - 1.959963984540054 * Math.sqrt(4 / 27), 1];
    const names = ['X', 'Y'], samples = [[1, 1, 2], [1, 2, 3]];
    const observation = (role, i) => ({ selectedRow: i + 1, selectedColumn: role + 1,
        worksheetRow: 0, worksheetColumn: 0, value: bits(samples[role][i]) });
    const pairs = samples[0].map((_, i) => ({ ordinal: i + 1, originalOrdinal: null, first: observation(0, i), second: observation(1, i) }));
    const values = [str(title), str(''), str(''), str('Number of valid data pairs'), { kind: 'int32', data: '3' }, blank,
        str('Tau-b'), double(tau), blank, str(ci), ...limits.map(double), str('Two-sided p-value (approx.)'), blank, blank,
        str('Low-side p-value (approx.)'), blank, blank, str('Upper-side p-value (approx.)'), blank, blank,
        str('Exact Two sided p-value'), double(exact[0]), blank, str('Exact Low-side p-value'), double(exact[1]), blank,
        str('Exact Upper-side p-value'), double(exact[2]), blank];
    const table = { rows: 10, columns: 3, values, titleRows: 0, headerTopRows: 1, headerLeftColumns: 0, footerRows: 0,
        isResultTable: true, pvalueColumns: [], pvalueCells: [7, 8, 9].map(row => ({ row, column: 2 })) };
    return {
        schema: 'beshstat.output.document', version: 3, textEncoding: 'utf16le-base64',
        artifacts: [{ id: encode('table-kendall-rank-correlation'), kind: 'table', caption: '', table, diagnostic: null, reference: null }],
        kendall: { version: 1, method: 'kendall-tau-b', input: { firstName: encode(names[0]), secondName: encode(names[1]),
            firstSource: null, secondSource: null, pairs, excluded: [], candidateCount: 3 }, alpha: bits(.05), reason: 'None',
        tau: bits(tau), exact: exact.map(bits), limits: limits.map(bits), confidenceLabel: encode(ci), includeDescriptive: false }
    };
}

test('Kendall reader accepts independently encoded tied values with typed interval endpoints', () => {
    const json = JSON.stringify(independentFixture());
    const report = readDocument(json);
    assert.equal(report.kendall.tau, 2 / Math.sqrt(6));
    assert.deepEqual(report.kendall.exact, [4 / 6, 1, 2 / 6]);
    assert.equal(report.kendall.normal, null);
    assert.equal(report[0].table.values[11].value, 1);
    const directory = process.env.BESHSTAT_KENDALL_JS_CAPTURES;
    if (directory) {
        mkdirSync(directory, { recursive: true });
        writeFileSync(join(directory, 'independent-document.json'), json);
    }
});

const mutations = {
    'wrong-method': root => { root.kendall.method = 'spearman-midranks'; },
    'missing-witness': root => { delete root.kendall; root.version = 2; },
    'forged-source': root => { root.kendall.input.pairs[0].first.worksheetRow = 76; },
    'wrong-count': root => { root.kendall.input.candidateCount++; },
    'nonfinite-pair': root => { root.kendall.input.pairs[0].second.value = bits(Infinity); },
    'duplicated-row': root => { root.kendall.input.pairs[1].ordinal = 1; },
    'missing-row': root => { root.kendall.input.pairs.pop(); },
    'inconsistent-label': root => { root.artifacts[0].table.values[6] = str('Rho'); },
    'invalid-p': root => { root.kendall.exact[0] = bits(1.02); },
    'tied-normal': root => { root.kendall.normal = { lower: bits(.5) }; },
    'inconsistent-limit': root => { root.artifacts[0].table.values[11] = double(.8); },
    'wrong-role': root => { root.artifacts[0].table.pvalueCells[0].column = 3; }
};
for (const [label, mutate] of Object.entries(mutations)) {
    test(`Kendall reader rejects ${label}`, () => {
        const fixture = independentFixture();
        mutate(fixture);
        const json = JSON.stringify(fixture);
        assert.throws(() => readDocument(json), TypeError);
        const directory = process.env.BESHSTAT_KENDALL_JS_CAPTURES;
        if (directory) {
            mkdirSync(directory, { recursive: true });
            writeFileSync(join(directory, `${label}-rejected.json`), json);
        }
    });
}

if (process.env.BESHSTAT_KENDALL_OFFICE_CAPTURES) {
    for (const [fixture, tau, p] of [['tied', 8 / 13, 84 / 720], ['untied', 7 / 15, 196 / 720]]) {
        test(`Kendall reader accepts compiled ${fixture} Office capture`, () => {
            const json = readFileSync(join(process.env.BESHSTAT_KENDALL_OFFICE_CAPTURES, `${fixture}-document.json`), 'utf8');
            const report = readDocument(json);
            assert.equal(report.kendall.tau, tau);
            assert.equal(report.kendall.exact[0], p);
            assert.deepEqual(report.kendall.pairs.map(pair => pair.first.worksheetRow), [21, 22, 23, 24, 25, 26]);
        });
    }
}
