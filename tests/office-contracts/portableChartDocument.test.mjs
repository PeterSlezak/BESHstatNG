import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { readChartDocument } from './js/portableChartDocument.mjs';

const literal = '=Číslo "žížala" 🧪 <script>';
const wire = name => {
    const fixture = readFileSync(new URL('./fixtures/chart-document/' + name + '.jsonl', import.meta.url), 'utf8');
    const capture = process.env.BESH_CHART_CAPTURE_PATH;
    if (capture) assert.equal(readFileSync(join(capture, name + '.jsonl'), 'utf8'), fixture.replaceAll('\r\n', '\n'));
    return fixture.trimEnd().split(/\r?\n/);
};
const encode = value => Buffer.from(value, 'utf16le').toString('base64');

test('managed Passing–Bablok and Kaplan–Meier frames preserve prepared meaning', () => {
    const doc = readChartDocument(wire('prepared-results'));
    assert.equal(doc.id, 'prepared-results');
    const [agreement, survival, scientific, legacy] = doc.charts;
    assert.equal(agreement.id, 'chart.plot-passing-bablok-fit');
    assert.equal(agreement.artifactId, 'plot-passing-bablok-fit');
    assert.equal(agreement.referenceKey, 'passing-bablok-fit');
    assert.equal(agreement.xAxis.title, 'Reference');
    assert.equal(agreement.yAxis.title, 'Test');
    assert.equal(agreement.xAxis.scale, 'Linear');
    assert.equal(agreement.showLegend, true);
    assert.deepEqual(agreement.legend.map(item => item.key), ['observations', 'fit', 'unity']);
    const [observed, fit, unity] = agreement.series;
    assert.deepEqual(agreement.series.map(item => item.role), ['Observation', 'Fit', 'Reference']);
    assert.equal(observed.color, 0x646464);
    assert.equal(observed.marker, 'Point');
    assert.equal(fit.connection, 'Straight');
    assert.equal(unity.dashed, true);
    assert.deepEqual(observed.points.map(point => [point.x, point.y, point.sourceRow]),
        [[1,5,18], [2,7,19], [3,9,20], [4,11,21], [5,13,22], [6,15,23], [7,17,24], [8,19,25]]);
    assert.equal(observed.points[0].label, 'Row 18 (columns 8, 9)');
    assert.equal(observed.points[0].observationKey, 'capture-2');
    assert.deepEqual(fit.points.map(point => [point.x, point.y, point.sourceRow]), [[1, 5, null], [8, 19, null]]);
    assert.deepEqual(unity.points.map(point => [point.x, point.y]), [[1, 1], [8, 8]]);

    assert.equal(survival.artifactId, 'plot-kaplan-meier');
    assert.equal(survival.series.reduce((count, item) => count + item.points.length, 0), 143);
    assert.equal(survival.series.filter(item => item.role === 'Censor').reduce((count, item) => count + item.points.length, 0), 5);
    assert.equal(survival.title, literal);
    assert.equal(survival.displayTitle, false);
    assert.equal(survival.showLegend, true);
    assert.deepEqual(survival.warnings, [{key: 'input.example', text: literal}]);
    assert.equal(survival.xAxis.units, 'weeks');
    assert.deepEqual([survival.yAxis.minimum, survival.yAxis.maximum, survival.yAxis.majorUnit], [0, 1, 0.2]);
    assert.deepEqual(survival.legend.map(item => item.key), ['group-0.curve', 'group-1.curve']);
    const curves = survival.series.filter(item => item.role === 'Survival');
    assert.deepEqual(new Set(curves.map(item => item.groupLabel)), new Set(['A', 'Ž']));
    const tied = curves.find(item => item.groupLabel === 'Ž');
    assert.equal(tied.connection, 'RightContinuousStep');
    assert.ok(tied.points.some((point, index) => index > 0 && point.x === tied.points[index - 1].x && point.y !== tied.points[index - 1].y));
    assert.deepEqual([tied.points.at(-1).x, tied.points.at(-1).y], [6, 0]);
    const censor = survival.series.find(item => item.role === 'Censor' && item.groupLabel === 'Ž');
    assert.equal(censor.marker, 'Plus');
    assert.equal(censor.connection, 'Disconnected');
    assert.deepEqual(censor.points.map(point => point.x), [0, 4, 5]);
    const upper = survival.series.find(item => item.role === 'UpperConfidence' && item.groupLabel === 'Ž');
    assert.equal(upper.points[0].y, null);
    assert.equal(upper.points.at(-1).y, null);
    assert.ok(upper.points.some(point => point.y !== null));
    assert.equal(scientific.availability, 'ScientificUnavailable');
    assert.equal(scientific.diagnostic, 'No drawable geometry');
    assert.equal(legacy.availability, 'ReferenceOnly');
    for (const chart of [scientific, legacy]) assert.deepEqual([chart.xAxis, chart.yAxis, chart.series], [null, null, []]);
});

test('named categories, original ratios, inert text and control thresholds retain distinct semantics', () => {
    const { charts: [ratios, scores, control] } = readChartDocument(wire('contract-examples'));
    assert.deepEqual(ratios.xAxis.categories,
        [{ key: 'last', text: 'Ž' }, { key: 'first', text: 'A' }, { key: 'middle', text: 'A' }]);
    assert.equal(ratios.yAxis.scale, 'Logarithmic');
    assert.equal(ratios.yAxis.units, 'ratio');
    assert.deepEqual(ratios.legend, [{ key: 'estimates', text: '' }]);
    assert.equal(ratios.series[1].role, 'Reference');
    assert.deepEqual(ratios.series[1].points.map(point => point.y), [1, 1, 1]);
    assert.deepEqual(ratios.series[0].points.map(point => [point.y, point.lower, point.upper]),
        [[0.5, 0.25, 0.75], [2, 1, 4], [1, null, null]]);
    assert.equal(ratios.series[0].points[0].label, '');
    assert.equal(ratios.series[0].points[1].label, null);
    assert.deepEqual(scores.series[0].points[0], {
        x: -0, y: Number.MIN_VALUE, categoryKey: null, label: literal, sourceRow: 101, observationKey: 'id-1', lower: null, upper: null
    });
    assert.equal(scores.series[0].groupKey, 'profile-a');
    assert.deepEqual(control.series.map(item => item.role), ['Observation', 'Centre', 'LowerControl', 'UpperControl']);
    assert.deepEqual(control.series[0].points.map(point => point.y), [0, null, 2]);
    assert.deepEqual(control.series.slice(1).map(item => item.points.map(point => point.y)), [[1, 1], [-2, -2], [4, 4]]);
});

test('rejects unsafe mutations, including duplicate raw names, numbers and oversized vectors', () => {
    const source = wire('contract-examples');
    const mutate = (edit, expected) => {
        const first = JSON.parse(source[0]);
        edit(first);
        assert.throws(() => readChartDocument([JSON.stringify(first), ...source.slice(1)]), expected);
    };
    mutate(page => page.version++, /Unsupported contract/);
    mutate(page => page.required.push('new-interpolation'), /chart.unsupported-semantics/);
    mutate(page => page.chart.kind = '3D', /chart.unsupported-semantics/);
    mutate(page => page.chart.legend[0].key = encode('absent'), /chart.invalid-binding/);
    mutate(page => page.chart.series[1].id = page.chart.series[0].id, /chart.duplicate-id/);
    mutate(page => page.chart.series[0].y.pop(), /chart.invalid-count/);
    mutate(page => page.chart.series[0].y[0] = '0000000000000000', /chart.log-domain/);
    mutate(page => page.chart.yAxis.majorUnit = 'BFF0000000000000', /chart.invalid-axis/);
    mutate(page => page.chart.series[0].upper[0] = '3FC0000000000000', /chart.invalid-interval/);
    mutate(page => page.chart.series[0].categories[0] = encode('absent'), /chart.invalid-category/);
    mutate(page => page.chart.series[0].observations = Array(100001).fill(''), /chart.resource-limit/);
    assert.throws(() => readChartDocument(source.toReversed()), /chart.invalid-pages/);
    assert.throws(() => readChartDocument(source.slice(0, 1)), /chart.invalid-pages/);
    const replace = text => [source[0].replace('"version":1', text), ...source.slice(1)];
    assert.throws(() => readChartDocument(replace('"version":1,"\\u0076ersion":1')), /[Dd]uplicate/);
    assert.throws(() => readChartDocument(replace('"version":1.0')), /[Nn]oncanonical/);
    assert.deepEqual(readChartDocument(replace('"version":1,"optional":{"size":1e999,"version":1.01}')),
        readChartDocument(source));
});

function controlMutation(edit) {
    const frames = wire('contract-examples');
    const page = JSON.parse(frames[2]);
    edit(page.chart);
    frames[2] = JSON.stringify(page);
    return readChartDocument(frames).charts[2];
}

function bitString(value) {
    if (value === null) return '';
    const bytes = Buffer.alloc(8);
    bytes.writeDoubleBE(value);
    return bytes.toString('hex').toUpperCase();
}

function points(series, x, y) {
    Object.assign(series, { count: x.length, x: x.map(bitString), y: y.map(bitString),
        labels: [], rows: [], observations: [], lower: [], upper: [] });
    return series;
}

test('requires a marker, visible label, interval cap or uninterrupted segment', () => {
    function measurement(edit) {
        return controlMutation(chart => {
            const first = chart.series[0], auxiliary = chart.series[1];
            chart.annotations = [];
            chart.series = [first];
            first.marker = 'NoMarker';
            first.labels = [];
            edit(first, chart, auxiliary);
        });
    }
    for (const edit of [
        () => {},
        series => points(series, [1], [0]),
        series => points(series, [1, 2], [null, null]),
        series => points(series, [1, 1], [0, 0]),
        (series, chart, other) => {
            points(series, [1], [0]);
            chart.series.push(points(other, [2], [1]));
        },
        series => { series.connection = 'RightContinuousStep'; points(series, [1, 2, 2], [0, null, 2]); },
        series => { points(series, [1], [0]); series.labels = ['+' + encode(' \u0085')]; }
    ]) assert.throws(() => measurement(edit), /chart.empty-geometry/);
    for (const edit of [
        series => { series.marker = 'Point'; },
        series => points(series, [1, 2], [0, 0]),
        series => { series.connection = 'RightContinuousStep'; points(series, [2, 2], [0, 1]); },
        (_series, chart, other) => { chart.series.push(other); },
        series => { points(series, [1], [0]); series.labels = ['+' + encode('visible')]; },
        series => { points(series, [1], [0]); series.upper = [bitString(1)]; },
        series => { points(series, [1], [0]); series.lower = series.upper = [bitString(0)]; },
        series => { series.connection = 'Disconnected'; series.marker = 'Point'; points(series, [1], [null]); series.upper = [bitString(1)]; }
    ]) assert.equal(measurement(edit).availability, 'Available');
    assert.throws(() => measurement(series => { points(series, [1], [null]); series.upper = [bitString(1)]; }), /chart.invalid-interval/);
});

test('pairs control bounds by role and ordinal group on the exact ordered grid', () => {
    assert.throws(() => controlMutation(chart => { chart.series[2].y[1] = '4014000000000000'; }), /chart.invalid-interval/);
    assert.throws(() => controlMutation(chart => {
        chart.series[2].y[1] = '4014000000000000';
        chart.series.reverse();
    }), /chart.invalid-interval/);
    assert.throws(() => controlMutation(chart => { chart.series[2].x[1] = bitString(2); }), /chart.invalid-interval/);
    assert.throws(() => controlMutation(chart => {
        chart.series.push({ ...chart.series[2], id: encode('duplicate-role') });
    }), /chart.invalid-interval/);
    for (const edit of [
        chart => { chart.series.reverse(); },
        chart => { chart.series[2].y[1] = chart.series[3].y[1]; },
        chart => { chart.series.splice(3, 1); },
        chart => { chart.series[2].y[1] = ''; },
        chart => {
            const lower = chart.series[2], upper = chart.series[3];
            chart.series.push({ ...lower, id: encode('low-a'), groupKey: '+' + encode('a'), y: [bitString(8), bitString(8)] },
                { ...upper, id: encode('high-a'), groupKey: '+' + encode('a'), y: [bitString(9), bitString(9)] });
        }
    ]) assert.equal(controlMutation(edit).availability, 'Available');

    const categorical = chart => {
        chart.kind = 'Categorical';
        chart.xAxis.scale = 'Categories';
        chart.xAxis.categories = ['z', 'a'].map(key => ({ key: encode(key), text: encode('same label') }));
        chart.series = chart.series.slice(2);
        for (const series of chart.series) {
            series.categories = ['z', 'a'].map(encode);
            series.x = [];
        }
    };
    assert.equal(controlMutation(categorical).availability, 'Available');
    assert.throws(() => controlMutation(chart => {
        categorical(chart);
        chart.series[0].categories.reverse();
    }), /chart.invalid-interval/);
});

test('distribution series require the declared geometry feature and share exact bin edges', () => {
    const page = JSON.parse(wire('prepared-results')[0]);
    page.count = 1;
    page.required = ['distribution-geometry'];
    const chart = page.chart;
    const bits = n => { const buf = Buffer.alloc(8); buf.writeDoubleBE(n); return buf.toString('hex').toUpperCase(); };
    chart.xAxis = { ...chart.xAxis, minimum: bits(0), maximum: bits(4), majorUnit: '' };
    chart.yAxis = { ...chart.yAxis, minimum: bits(-50), maximum: bits(50), majorUnit: '' };
    chart.series = [1, -1].map((sign, i) => ({
        ...chart.series[0], id: encode('group-' + i), name: encode('Ž'), role: 'MirroredHistogram',
        connection: 'HistogramBins', marker: 'NoMarker', groupKey: '+' + encode('group-' + i), groupLabel: '+' + encode('Ž'),
        count: 4, x: [0,2,2,4].map(bits), y: [50,50,50,50].map(n => bits(sign*n)), categories: [],
        labels: [], rows: [], observations: [], lower: [], upper: []
    }));
    chart.legend = [];
    chart.showLegend = false;
    const read = value => readChartDocument([JSON.stringify(value)]);
    const parsed = read(page).charts[0];
    assert.deepEqual(parsed.series.map(s => s.groupLabel), ['Ž','Ž']);
    assert.deepEqual(parsed.series[1].points.map(p => [p.x,p.y]), [[0,-50],[2,-50],[2,-50],[4,-50]]);
    assert.throws(() => read({ ...page, required: [] }), /chart.unsupported-semantics/);
    const wrong = structuredClone(page);
    wrong.chart.series[1].x[1] = wrong.chart.series[1].x[2] = bits(1);
    assert.throws(() => read(wrong), /chart.invalid-bins/);
    const broken = structuredClone(page);
    broken.chart.series[0].y[1] = '';
    assert.throws(() => read(broken), /chart.invalid-bins/);
});
