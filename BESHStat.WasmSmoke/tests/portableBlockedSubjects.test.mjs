import { readDocument } from '../wwwroot/js/portableOutputContracts.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const encode = value => Buffer.from(value, 'utf16le').toString('base64');
const bits = value => {
    const raw = Buffer.alloc(8);
    raw.writeDoubleBE(value);
    return raw.toString('hex').toUpperCase();
};

function document(method) {
    return {
        schema: 'beshstat.output.document', version: 3, textEncoding: 'utf16le-base64',
        artifacts: [{
            id: encode(method === 'friedman' ? 'table-blocked-friedman' : 'table-blocked-repeated-measures'),
            kind: 'table', caption: encode(''), diagnostic: null, reference: null,
            table: {
                rows: 1, columns: 1, titleRows: 0, headerTopRows: 0, headerLeftColumns: 0, footerRows: 0,
                isResultTable: true, pvalueColumns: [], pvalueCells: [], values: [{ kind: 'double', data: bits(0.25) }]
            }
        }],
        blockedSubjects: {
            method: method === 'friedman' ? 'nonparametric.friedman' : 'anova.oneway-repeated-measures', alpha: bits(.05),
            workbook: encode('Book'), worksheet: encode('Visits'), address: encode('G42:H43'), revision: encode('edit-1'),
            labels: ['Baseline', 'Follow-up'].map(encode), admitted: [0, 1],
            cells: [3, 5, 6, 9].map((value, i) => ({ row: 42 + (i >> 1), column: 7 + i % 2, value: bits(value) }))
        }
    };
}

for (const method of ['repeated', 'friedman']) {
    test(`blocked ${method} validates exact source and rejects contradictory admissions`, () => {
        const valid = document(method);
        const wire = JSON.stringify(valid);
        assert.deepEqual(readDocument(wire).blockedSubjects.admitted, [0, 1]);
        valid.blockedSubjects.cells[2].row = 42;
        const invalid = JSON.stringify(valid);
        assert.throws(() => readDocument(invalid), /source coordinate/);
        const directory = process.env.BESHSTAT_BLOCKED_JS_CAPTURES;
        if (directory) {
            mkdirSync(directory, { recursive: true });
            writeFileSync(join(directory, method + '-js.json'), wire);
            writeFileSync(join(directory, method + '-js-rejected.json'), invalid);
        }
    });

    test(`blocked ${method} reader validates managed reports and ordered physical rows`, () => {
        const directory = process.env.BESHSTAT_BLOCKED_MANAGED_CAPTURES;
        if (!directory) {
            assert.equal(readDocument(JSON.stringify(document(method))).blockedSubjects.cells[3].value, 9);
            return;
        }
        const actual = readDocument(readFileSync(join(directory, method + '-managed.json'), 'utf8'));
        const blocked = actual.blockedSubjects;
        assert.deepEqual(blocked.labels, ['Baseline', 'Week 4', 'Week 8']);
        assert.deepEqual(blocked.admitted, [0, 2, 3]);
        assert.deepEqual(blocked.admitted.map(i => blocked.cells[i * 3].row), [41, 43, 44]);
        assert.equal(actual.filter(item => item.kind === 'plot').length, method === 'friedman' ? 3 : 1);
        assert.throws(() => readDocument(readFileSync(join(directory, method + '-managed-rejected.json'), 'utf8')), /admission mismatch/);
    });
}

if (process.env.BESHSTAT_BLOCKED_OMNIBUS_CAPTURES) {
    for (const [file, method, stat, admitted] of [
        ['cochran-q', 'nonparametric.cochrans-q', 1.5, 6],
        ['skillings-mack', 'nonparametric.skillings-mack', 37 / 7, 5]
    ]) test(method + ' reads final compiled Office captures and rejects malformed evidence', () => {
        const path = join(process.env.BESHSTAT_BLOCKED_OMNIBUS_CAPTURES, file + '-workflow.json');
        const capture = JSON.parse(readFileSync(path, 'utf8'));
        const decoded = readDocument(capture.document);
        assert.equal(decoded.blockedSubjects.method, method);
        assert.equal(decoded.blockedSubjects.admitted.length, admitted);
        assert.ok(Math.abs(decoded.blockedSubjects.statistic - stat) < 1e-13);
        const replacements = [
            witness => { witness.method = 'nonparametric.friedman'; },
            witness => { witness.cells[1].row += 100; },
            witness => { witness.admitted[0] = 100; },
            witness => { witness.probability = bits(0); },
            witness => { witness.cells[0].value = bits(Infinity); }
        ];
        for (const change of replacements) {
            const altered = JSON.parse(capture.document);
            change(altered.blockedSubjects);
            assert.throws(() => readDocument(JSON.stringify(altered)));
        }
        const original = JSON.parse(capture.document);
        const reordered = Object.fromEntries(Object.entries(original).reverse());
        assert.deepEqual(readDocument(JSON.stringify(reordered)).blockedSubjects, decoded.blockedSubjects);
    });
}

if (process.env.BESHSTAT_BLOCKED_OMNIBUS_CAPTURES) {
    for (const [file, expected] of [['cochran-q-tail-40', 4.248354255291589e-18],
        ['skillings-mack-tail-40', 4.248354255291589e-18],
        ['cochran-q-tail-745', Number.MIN_VALUE], ['skillings-mack-tail-746', 0]]) {
        test(file + ' preserves the binary64 worksheet probability and role', () => {
            const path = join(process.env.BESHSTAT_BLOCKED_OMNIBUS_CAPTURES, file + '-workflow.json');
            const capture = JSON.parse(readFileSync(path, 'utf8'));
            const actual = readDocument(capture.document).blockedSubjects.probability;
            if (expected > Number.MIN_VALUE) assert.ok(Math.abs(actual / expected - 1) < 2e-12);
            else assert.equal(actual, expected);
            const forged = JSON.parse(capture.document);
            forged.blockedSubjects.probability = bits(expected === 0 ? 1 : 0);
            assert.throws(() => readDocument(JSON.stringify(forged)));
        });
    }
}
