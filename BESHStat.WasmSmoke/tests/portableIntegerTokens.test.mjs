import test from 'node:test';
import assert from 'node:assert/strict';
import { pathToFileURL } from 'node:url';
import { resolve } from 'node:path';
import { integerCases, fixtureText, mutateIntegerCase, integerReaders } from './helpers/portableIntegerCases.mjs';

// The optional test-only path permits a captured, unmodified pre-edit module pair
// to run the same prospective tests. Production modules have no environment switch.
const directory = process.env.BESH_INTEGER_READERS
    ? pathToFileURL(resolve(process.env.BESH_INTEGER_READERS) + '/').href
    : new URL('../wwwroot/js/', import.meta.url).href;
const base = await import(new URL('portableOutputContracts.mjs', directory));
const statistical = await import(new URL('portableStatisticalContracts.mjs', directory));
const readers = integerReaders(base, statistical);

for (const row of integerCases) {
    test(`exact structural integer ${row.id}`, () => {
        const reader = readers[row.readerMethod];
        assert.equal(typeof reader, 'function', row.readerMethod);
        const json = mutateIntegerCase(row); // Raw text mutation, never stringify a rounded Number.
        if (!row.expectedAccepted) {
            assert.throws(() => reader(json), undefined, row.path);
            return;
        }
        const decoded = reader(json);
        assert.ok(decoded !== null);
        if (row.expectedRewrite === 'fixture') assert.deepEqual(decoded, reader(fixtureText(row.fixture)), 'Ignored metadata/key spelling must not alter known semantics');
        if (row.id === 'signed-index-min') assert.equal(decoded[0].table.pvalueColumns[0], -2147483648);
        if (row.id === 'signed-index-max') assert.equal(decoded[0].table.pvalueColumns[0], 2147483647);
        if (row.id === 'unsigned-seed-min') assert.equal(decoded.fitted.seedText, '1');
        if (row.id === 'unsigned-seed-max') assert.equal(decoded.fitted.seedText, '4294967295');
        if (row.id === 'header-count-one-canonical') assert.equal(decoded[0].table.titleRows, 1);
    });
}

test('integer corpus retains all eighteen producer profiles and explicit raw spellings', () => {
    assert.equal(new Set(integerCases.map(row => row.schema)).size, 18);
    assert.equal(new Set(integerCases.map(row => row.id)).size, integerCases.length);
    for (const token of ['1.0000000000000001', '1.0', '1e0', '-0', '1e-400']) {
        assert.equal(integerCases.filter(row => row.path === '/version' && row.id.includes('-version-') && row.replace === '"version":' + token).length, 18);
    }
    const scalar = base.readDocument(fixtureText('scalar-types-en-US.json'))[0].table.values;
    assert.equal(scalar[24].bits, '387480E24462FA63');
    assert.equal(scalar[24].value, 9.640677063823476e-37);
    assert.equal(Object.is(scalar[18].value, -0), true);
    assert.equal(scalar[19].value, Number.MIN_VALUE);
    assert.equal(scalar[12].value, 18446744073709551615n);
});
