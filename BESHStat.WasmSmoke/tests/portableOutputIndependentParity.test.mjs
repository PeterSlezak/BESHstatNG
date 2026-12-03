import test from 'node:test';
import assert from 'node:assert/strict';
import { readDocument } from '../wwwroot/js/portableOutputContracts.mjs';

const text = value => Buffer.from(value, 'utf16le').toString('base64');
const envelope = artifacts => ({ schema: 'beshstat.output.document', version: 1, textEncoding: 'utf16le-base64', artifacts });
const table = id => ({
    id: text(id), kind: 'table', caption: '', diagnostic: null, reference: null,
    table: { rows: 0, columns: 0, values: [], titleRows: 0, headerTopRows: 0,
        headerLeftColumns: 0, footerRows: 0, isResultTable: true, pvalueColumns: [], pvalueCells: [] }
});

test('diagnostic caption remains empty under the owning Common union contract', () => {
    const artifact = { id: text('warning'), kind: 'diagnostic', caption: text('not an admitted diagnostic caption'),
        table: null, reference: null, diagnostic: { severity: 1, code: text('warning.code'), message: text('warning message'), fieldPath: '' } };
    assert.throws(() => readDocument(JSON.stringify(envelope([artifact]))));
});

test('semantic required text follows NET whitespace rather than ECMAScript trim', () => {
    // Existing Common constructors use String.IsNullOrWhiteSpace: U+0085 is
    // whitespace, while U+FEFF is a nonempty admitted code unit. No normalization.
    assert.equal(readDocument(JSON.stringify(envelope([table('\uFEFF')])))[0].id, '\uFEFF');
    assert.throws(() => readDocument(JSON.stringify(envelope([table('\u0085')]))));
    const warning = { id: text('warning'), kind: 'diagnostic', caption: '', table: null, reference: null,
        diagnostic: { severity: 1, code: text('\uFEFF'), message: text('\uFEFF'), fieldPath: '' } };
    assert.equal(readDocument(JSON.stringify(envelope([warning])))[0].diagnostic.code, '\uFEFF');
    warning.diagnostic.code = text('\u0085');
    assert.throws(() => readDocument(JSON.stringify(envelope([warning]))));
    const plot = { id: text('plot'), kind: 'plot', caption: '', table: null, diagnostic: null,
        reference: { key: text('\uFEFF'), purpose: text('\uFEFF'), description: '' } };
    assert.equal(readDocument(JSON.stringify(envelope([plot])))[0].reference.key, '\uFEFF');
    plot.reference.purpose = text('\u0085');
    assert.throws(() => readDocument(JSON.stringify(envelope([plot]))));
});

test('metadata arrays obey the aggregate Common transport budget', () => {
    const artifacts = Array.from({ length: 5 }, (_, i) => {
        const artifact = table(`metadata-${i}`);
        artifact.table.pvalueColumns = Array(80001).fill(0);
        return artifact;
    });
    // Each array is individually under100000 and the whole JSON is under1MiB,
    // but their400005 entries exceed the declared aggregate metadata budget.
    const json = JSON.stringify(envelope(artifacts));
    assert.ok(json.length < 1024 * 1024);
    assert.throws(() => readDocument(json));
});

test('ignored future metadata still obeys the bounded JSON node budget', () => {
    const root = envelope([]);
    root.futureMetadata = Array(1500000).fill(null);
    const json = JSON.stringify(root);
    assert.ok(json.length < 8388608);
    assert.throws(() => readDocument(json));
});
