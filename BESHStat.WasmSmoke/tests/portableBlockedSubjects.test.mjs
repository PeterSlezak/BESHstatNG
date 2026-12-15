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
