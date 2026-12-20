import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { readDocument } from './js/portableOutputContracts.mjs';

const encode = value => Buffer.from(value, 'utf16le').toString('base64');
const bits = value => {
    const bytes = Buffer.alloc(8);
    bytes.writeDoubleBE(value);
    return bytes.toString('hex').toUpperCase();
};

function document() {
    const matrix = (rows, columns, values) => ({ rows, columns, values: values.map(bits) });
    const curve = {
        schema: 'beshstat.plot.kaplan-meier', version: 1, textEncoding: 'utf16le-base64',
        data: {
            alpha: bits(.05),
            groupLabels: ['A', 'Á'].map(value => ({ value: encode(value) })),
            maximumTimeByGroup: [3, 1].map(bits), censoredCountByGroup: [2, 0],
            censorMarkerProbability: matrix(2, 2, [.5, 0, .5, 0]),
            censorMarkerTime: matrix(2, 2, [0, 0, 3, 0]),
            lowerConfidenceLimit: matrix(6, 2, [NaN, NaN, .1, NaN, .1, NaN, .1, NaN, .1, NaN, .1, NaN]),
            upperConfidenceLimit: matrix(6, 2, [NaN, NaN, .9, NaN, .9, NaN, .9, NaN, .9, NaN, .9, NaN]),
            survivalTime: [0, 0, 1, 1, 3, 3].map(bits),
            survivalProbability: matrix(6, 2, [1, 1, .5, 1, .5, 1, .5, 0, .5, 0, .5, 0])
        }
    };
    const data = {
        version: 1, kind: 'kaplan-meier', available: true, diagnostic: '', sources: [],
        payload: encode(JSON.stringify(curve)), geometry: encode(`1:1011:${encode('Prežitie')}:${encode('days')}`)
    };
    return {
        curve, data,
        wire: {
            schema: 'beshstat.output.document', version: 2, textEncoding: 'utf16le-base64',
            artifacts: [{
                id: encode('plot-kaplan-meier'), kind: 'plot', caption: encode('Survival'), table: null, diagnostic: null,
                reference: { key: encode('kaplan-meier'), purpose: encode('Curve'), description: '', data }
            }]
        }
    };
}

test('KM output retains exact zero-time steps, censor positions, UTF-16 labels and display intent', () => {
    const { wire } = document();
    const result = readDocument(JSON.stringify(wire))[0].reference.data.kaplanMeier;
    assert.deepEqual(result.groupLabels, ['A', 'Á']);
    assert.deepEqual(result.survivalTime, [0, 0, 1, 1, 3, 3]);
    assert.deepEqual(result.maximumTimeByGroup, [3, 1]);
    assert.deepEqual(result.censorMarkerProbability.values, [.5, 0, .5, 0]);
    assert.ok(Number.isNaN(result.lowerConfidenceLimit.values[0]));
    assert.deepEqual(result.presentation, { displayTitle: true, showLegend: false, confidenceIntervals: true,
        stratified: true, title: 'Prežitie', units: 'days' });
});

for (const [name, pattern, damage] of [
    ['presentation flags', /presentation/, ({ data }) => { data.geometry = encode('1:00120::'); }],
    ['decreasing steps', /step order/, ({ curve }) => { curve.data.survivalTime = [0, 0, 3, 3, 1, 1].map(bits); }],
    ['false terminal time', /terminal/, ({ curve }) => { curve.data.maximumTimeByGroup[0] = bits(2); }],
    ['censor past follow-up', /censor marker/, ({ curve }) => {
        curve.data.censoredCountByGroup[1] = 1;
        curve.data.censorMarkerTime.values[1] = bits(3);
    }],
    ['unknown identity', /plot identity/, ({ wire }) => { wire.artifacts[0].id = encode('plot-other'); }]
]) {
    test(`KM output refuses ${name}`, () => {
        const fixture = document();
        damage(fixture);
        fixture.data.payload = encode(JSON.stringify(fixture.curve));
        assert.throws(() => readDocument(JSON.stringify(fixture.wire)), pattern);
    });
}

const captures = process.env.BESHSTAT_SURVIVAL_CAPTURES;
if (captures) {
    for (const [name, stratified] of [['grouped-km', false], ['stratified-logrank', true]]) {
        test(`compiled ${name} capture carries both groups and the checked drawing semantics`, () => {
            const raw = readFileSync(join(captures, name + '.json'), 'utf8');
            const plot = readDocument(raw).find(item => item.id === 'plot-kaplan-meier').reference.data.kaplanMeier;
            assert.deepEqual(plot.groupLabels, ['A', 'B']);
            assert.deepEqual(plot.maximumTimeByGroup, [4, 4]);
            assert.deepEqual(plot.censoredCountByGroup, [2, 1]);
            assert.equal(plot.presentation.stratified, stratified);
        });
    }
}
