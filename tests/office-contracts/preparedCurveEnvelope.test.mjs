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

function contributionDocument() {
    const { frame, plot, envelope } = document();
    const id = 'mca-category-contribution-1';
    const categories = ['column-1-level-1', 'column-2-level-3'];
    const label = 'No';
    Object.assign(frame, { documentId: text(id), required: ['distribution-geometry'] });
    const chart = frame.chart;
    Object.assign(chart, {
        id: text(id), artifactId: text(id), referenceKey: text(id), kind: 'Categorical', showLegend: false, legend: [],
        xAxis: { ...chart.xAxis, scale: 'Categories', minimum: '', maximum: '', majorUnit: '',
            categories: categories.map(key => ({ key: text(key), text: text(label) })) },
        dependencies: [{ tableId: text('mca-category-axis-1'), firstRow: 3, lastRow: 4, firstColumn: 1, lastColumn: 7 }]
    });
    chart.series = [{
        ...chart.series[0], role: 'Unspecified', connection: 'CategoryColumns', marker: 'NoMarker',
        groupKey: '', groupLabel: '', colorKey: '', dashed: false, count: 2, x: [],
        y: ['3FD0000000000000', '3FE8000000000000'], categories: categories.map(text),
        labels: categories.map(() => '+' + text(label)), observations: categories.map(key => '+' + text(key)),
        rows: [], lower: [], upper: []
    }];
    plot.id = text(id);
    plot.reference.key = text(id);
    plot.reference.data.kind = 'prepared-categorical';
    plot.reference.data.payload = text(JSON.stringify(frame));
    return { envelope, frame, plot, categories };
}

test('prepared categorical envelope preserves contribution values and distinct repeated labels', () => {
    const { envelope, categories } = contributionDocument();
    const chart = readDocument(JSON.stringify(envelope))[0].reference.data.chart;
    assert.deepEqual(chart.xAxis.categories.map(label => label.text), ['No', 'No']);
    assert.deepEqual(chart.series[0].points.map(point => point.observationKey), categories);
    assert.deepEqual(chart.series[0].points.map(point => point.y), [0.25, 0.75]);
    assert.deepEqual(chart.dependencies, [{
        tableId: 'mca-category-axis-1', firstRow: 3, lastRow: 4, firstColumn: 1, lastColumn: 7
    }]);
});

test('prepared categorical envelope preserves unavailable contribution without a synthetic series', () => {
    const { envelope, frame, plot } = contributionDocument();
    const diagnostic = text('Second axis unavailable');
    frame.required = [];
    Object.assign(frame.chart, { availability: 'ScientificUnavailable', diagnostic,
        xAxis: null, yAxis: null, series: [], dependencies: [] });
    Object.assign(plot.reference.data, { available: false, diagnostic, payload: text(JSON.stringify(frame)) });
    const chart = readDocument(JSON.stringify(envelope))[0].reference.data.chart;
    assert.equal(chart.availability, 'ScientificUnavailable');
    assert.deepEqual(chart.series, []);
});

test('prepared categorical and XY envelopes each require their own geometry kind', () => {
    const category = contributionDocument();
    category.plot.reference.data.kind = 'prepared-xy';
    assert.throws(() => readDocument(JSON.stringify(category.envelope)), /Invalid prepared XY chart envelope/);
    const curve = document();
    curve.plot.reference.data.kind = 'prepared-categorical';
    assert.throws(() => readDocument(JSON.stringify(curve.envelope)), /Invalid prepared Categorical chart envelope/);
});
