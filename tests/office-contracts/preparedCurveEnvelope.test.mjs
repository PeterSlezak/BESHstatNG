import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { readDocument } from './js/portableOutputContracts.mjs';

const text = value => Buffer.from(value, 'utf16le').toString('base64');
const acceptedFrames = readFileSync(new URL('./fixtures/chart-document/prepared-results.jsonl', import.meta.url), 'utf8')
    .trimEnd().split(/\r?\n/);

function document() {
    const id = 'plot-prepared-curve';
    const reference = 'cox-survival';
    const frame = JSON.parse(acceptedFrames[1]);
    Object.assign(frame, { documentId: text(id), index: 0, count: 1 });
    Object.assign(frame.chart, { id: text(id), artifactId: text(id), referenceKey: text(reference) });
    const plot = {
        id: text(id), caption: text('Survival'), kind: 'plot', table: null, diagnostic: null,
        reference: {
            key: text(reference), purpose: text('Survival'), description: text('Prepared numeric coordinates'),
            data: {
                version: 1, kind: 'prepared-xy', payload: text(JSON.stringify(frame)),
                geometry: '', available: true, diagnostic: frame.chart.diagnostic, sources: []
            }
        }
    };
    return { frame, plot, envelope: { schema: 'beshstat.output.document', version: 2, textEncoding: 'utf16le-base64',
        artifacts: [plot] } };
}

test('prepared curve envelopes retain exact repeated X positions and missing ordinates', () => {
    const { envelope } = document();
    const chart = readDocument(JSON.stringify(envelope))[0].reference.data.chart;
    const curve = chart.series.find(series => series.role === 'Survival' && series.groupLabel === '\u017d');
    const first = 5 / 6;
    const second = first * (4 / 5);
    assert.deepEqual(curve.points.filter(point => point.x === 0).map(point => point.y),
        [1, 1, first, first, second, second, second, second, second]);
    assert.ok(chart.series.find(series => series.role === 'UpperConfidence').points.some(point => point.y === null));
});

for (const [label, mutate] of [
    ['wrong artifact ID', (frame) => { frame.chart.artifactId = text('foreign'); }],
    ['wrong reference', (frame) => { frame.chart.referenceKey = text('foreign'); }],
    ['foreign document', (frame) => { frame.documentId = text('foreign'); }],
    ['invalid schema', (frame) => { frame.version = 2; }],
    ['disagreeing availability', (_frame, data) => { data.available = false; }],
    ['undeclared auxiliary data', (_frame, data) => { data.geometry = text('auxiliary'); }]
]) {
    test(`prepared curve envelope rejects ${label}`, () => {
        const { frame, plot, envelope } = document();
        const data = plot.reference.data;
        mutate(frame, data);
        data.payload = text(JSON.stringify(frame));
        assert.throws(() => readDocument(JSON.stringify(envelope)));
    });
}
