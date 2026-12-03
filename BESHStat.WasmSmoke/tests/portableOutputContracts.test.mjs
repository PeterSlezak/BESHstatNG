import test from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { readDocument, readPlot, readMcp, readDetrendedNormalPlot, readIntervals, readMetrics } from '../wwwroot/js/portableOutputContracts.mjs';
import { readCochranPlot, readGrubbs, readKolmogorovSmirnovPlot, readHistogram, readCategoricalHistogram, readKaplanMeier, readSpcPanel, readCorrespondence, readComponents, readViolinConnections, readPairedDifferences, readFriedmanPlot } from '../wwwroot/js/portableStatisticalContracts.mjs';

const directory = fileURLToPath(new URL('./fixtures/typed-output/', import.meta.url));
for (const name of readdirSync(directory).filter(n => n.endsWith('.json')).sort()) {
    test(`actual managed producer fixture ${name}`, () => {
        const json = readFileSync(directory + name, 'utf8');
        const root = JSON.parse(json);
        if (root.schema === 'beshstat.output.document') {
            const result = readDocument(json);
            assert.equal(result.length, root.artifacts.length);
            for (let i = 0; i < result.length; i++) {
                if (result[i].kind !== 'table') continue;
                result[i].table.values.forEach((v, j) => {
                    const source = root.artifacts[i].table.values[j];
                    assert.equal(v.kind, source.kind);
                    if (v.kind === 'double' || v.kind === 'single' || v.kind === 'decimal') assert.equal(v.bits, source.data);
                });
            }
        } else if (root.schema === 'beshstat.plot.mcp') {
            const result = readMcp(json);
            assert.deepEqual(result.estimateBits, root.mcp.estimates);
            assert.deepEqual(result.lowerBits, root.mcp.lower);
            assert.deepEqual(result.upperBits, root.mcp.upper);
        } else if (root.schema === 'beshstat.plot.normal-detrended') {
            const result = readDetrendedNormalPlot(json);
            assert.deepEqual(result.xBits, root.plot.x);
            assert.deepEqual(result.deltaBits, root.plot.delta);
            assert.deepEqual(result.sourceOrdinals, root.plot.sourceOrdinals);
        } else if (root.schema === 'beshstat.plot.scatter') {
            const result = readPlot(json);
            assert.equal(result.available, root.plot.available);
            assert.equal(result.series.length, root.plot.series.length);
        } else {
            const readers = { 'beshstat.plot.cochran': readCochranPlot, 'beshstat.plot.grubbs': readGrubbs,
                'beshstat.plot.ks': readKolmogorovSmirnovPlot, 'beshstat.plot.histogram': readHistogram,
                'beshstat.plot.categorical-histogram': readCategoricalHistogram, 'beshstat.plot.kaplan-meier': readKaplanMeier,
                'beshstat.plot.spc-panel': readSpcPanel, 'beshstat.result.intervals': readIntervals,
                'beshstat.result.metrics': readMetrics, 'beshstat.plot.correspondence': readCorrespondence,
                'beshstat.plot.components': readComponents, 'beshstat.plot.violin-connections': readViolinConnections,
                'beshstat.plot.paired-differences': readPairedDifferences, 'beshstat.plot.friedman': readFriedmanPlot };
            assert.equal(typeof readers[root.schema], 'function');
            const result = readers[root.schema](json);
            assert.ok(result && (Array.isArray(result) || Object.keys(result).length > 0));
        }
    });
}
test('scalar fixture retains finite IEEE values, signed zero, nonfinite tags and integer width', () => {
    const decoded = readDocument(readFileSync(directory + 'scalar-types-en-US.json', 'utf8'))[0].table.values;
    assert.equal(decoded[2].value, 'Žluťoučký 雪 "\\\n\0');
    assert.equal(decoded[12].value, 18446744073709551615n);
    assert.equal(Object.is(decoded[13].value, -0), true);
    assert.equal(Object.is(decoded[18].value, -0), true);
    assert.equal(decoded[19].value, Number.MIN_VALUE);
    assert.equal(decoded[24].value, 9.640677063823476e-37);
    assert.equal(decoded[22].value, Infinity);
    assert.equal(decoded[23].value, -Infinity);
    assert.equal(Number.isNaN(decoded[21].value), true);
    assert.equal(decoded[25].kind, 'decimal');
    assert.equal(decoded[25].bits.slice(24), '00040000');
});
test('version, shape, duplicate keys, type injection, bit encoding and resource limits fail closed', () => {
    const source = readFileSync(directory + 'scalar-types-en-US.json', 'utf8');
    const mutate = action => { const root = JSON.parse(source); action(root); return JSON.stringify(root); };
    for (const json of [source + '{}', '{', '{}', source.replace('"version":1', '"version":2'),
        source.replace('"version":1', '"version":1,"version":1'),
        source.replace('"version":1', '"version":1,"deep":' + '['.repeat(33) + '0' + ']'.repeat(33)),
        mutate(r => r.artifacts[0].table.rows++), mutate(r => r.artifacts[0].table.rows = 2147483647),
        mutate(r => r.artifacts[0].table.values[18].data = '800000000000000'),
        mutate(r => r.artifacts[0].table.values[18].kind = 'System.Double, System.Private.CoreLib'),
        mutate(r => r.artifacts[0].table.values[12].data = '18446744073709551616'),
        mutate(r => r.artifacts[0].table.values[25].data = '0'.repeat(24) + '001D0000'), ' '.repeat(8388609)]) {
        assert.throws(() => readDocument(json));
    }
    const extra = mutate(r => r.futureMetadata = { value: 7 });
    assert.equal(readDocument(extra).length, readDocument(source).length); // additive unknown metadata is ignored.
});
test('required own fields cannot be supplied by an ambient object prototype', () => {
    const source = JSON.parse(readFileSync(directory + 'scalar-types-en-US.json', 'utf8'));
    for (const key of ['schema', 'version', 'textEncoding', 'artifacts']) {
        const saved = Object.getOwnPropertyDescriptor(Object.prototype, key);
        try {
            Object.defineProperty(Object.prototype, key, { value: source[key], configurable: true, writable: true });
            const missing = { ...source }; delete missing[key];
            assert.throws(() => readDocument(JSON.stringify(missing)));
        } finally {
            if (saved) Object.defineProperty(Object.prototype, key, saved); else delete Object.prototype[key];
        }
    }
    const record = { id: '', label: '', diagnostic: '', available: false, estimate: '8000000000000000', lower: 'FFF0000000000000', upper: '7FF0000000000000', alpha: '7FF8000000000001', standardError: null };
    for (const key of Object.keys(record)) {
        const saved = Object.getOwnPropertyDescriptor(Object.prototype, key);
        try {
            Object.defineProperty(Object.prototype, key, { value: record[key], configurable: true, writable: true });
            const missing = { ...record }; delete missing[key];
            assert.throws(() => readIntervals(JSON.stringify({ schema: 'beshstat.result.intervals', version: 1, textEncoding: 'utf16le-base64', items: [missing] })));
        } finally {
            if (saved) Object.defineProperty(Object.prototype, key, saved); else delete Object.prototype[key];
        }
    }
    const root = JSON.parse(readFileSync(directory + 'scalar-types-en-US.json', 'utf8'));
    root.artifacts[0].table.futureMetadata = 'ignored';
    Object.defineProperty(root.artifacts[0].table, '__proto__', { value: { arbitrary: 'ambient' }, enumerable: true });
    const mapped = readDocument(JSON.stringify(root));
    assert.equal(Object.hasOwn(mapped[0].table, 'futureMetadata'), false);
    assert.equal(Object.hasOwn(mapped[0].table, '__proto__'), false);
});
