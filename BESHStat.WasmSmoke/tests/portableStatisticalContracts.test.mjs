import test from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { readCochranPlot, readGrubbs, readKolmogorovSmirnovPlot, readHistogram, readCategoricalHistogram, readKaplanMeier, readSpcPanel, readCorrespondence, readComponents, readViolinConnections, readPairedDifferences, readFriedmanPlot } from '../wwwroot/js/portableStatisticalContracts.mjs';

const directory = new URL('./fixtures/typed-output/', import.meta.url);
const load = name => readFileSync(new URL(name, directory), 'utf8');
// These reference views are independent of the production decoder. Original
// tokens are asserted as well: Number views alone cannot certify NaN payloads.
const string = value => value === null ? null : Buffer.from(value, 'base64').toString('utf16le');
function floating(value, width = 8) {
    if (value === null) return null;
    const bytes = Buffer.from(value, 'hex');
    return width === 8 ? bytes.readDoubleBE() : bytes.readFloatBE();
}
function plain(actual, raw, keys) { for (const key of keys) assert.deepEqual(actual[key], raw[key], key); }
function strings(actual, raw, keys) { for (const key of keys) assert.equal(actual[key], string(raw[key]), key); }
function floats(actual, raw, keys, width = 8) {
    for (const key of keys) { assert.equal(actual[key + 'Bits'], raw[key], key + 'Bits'); assert.equal(actual[key], floating(raw[key], width), key); }
}
function vectors(actual, raw, keys) {
    for (const key of keys) { assert.deepEqual(actual[key + 'Bits'], raw[key], key + 'Bits'); assert.deepEqual(actual[key], raw[key].map(value => floating(value)), key); }
}
function cell(actual, raw) {
    assert.equal(actual.kind, raw.kind);
    if (['double', 'single', 'decimal'].includes(raw.kind)) {
        assert.equal(actual.bits, raw.data);
        if (raw.kind !== 'decimal') assert.equal(actual.value, floating(raw.data, raw.kind === 'single' ? 4 : 8));
    } else if (raw.kind === 'string') assert.equal(actual.value, string(raw.data));
    else if (raw.kind === 'null') assert.equal(actual.value, null);
    else if (raw.kind === 'boolean') assert.equal(actual.value, raw.data === 'true');
    else assert.equal(actual.value, BigInt(raw.data));
}
function scatter(actual, raw) {
    strings(actual, raw, ['key', 'title', 'xTitle', 'yTitle', 'diagnostic']); plain(actual, raw, ['available', 'logarithmic']);
    floats(actual, raw, ['xmin', 'xmax', 'xmajor', 'ymin', 'ymax', 'ymajor']);
    assert.equal(actual.series.length, raw.series.length);
    actual.series.forEach((series, i) => {
        const row = raw.series[i]; strings(series, row, ['name']); vectors(series, row, ['x', 'y']);
        plain(series, row, ['markers', 'connect', 'color', 'dashed', 'emphasis']);
        assert.deepEqual(series.labels, row.labels.map(string));
    });
}
function cochran(actual, raw) {
    strings(actual, raw, ['diagnostic', 'title', 'criticalLabel', 'description']); floats(actual, raw, ['width', 'height']);
    assert.deepEqual(actual.labels, raw.labels.map(string)); assert.deepEqual(actual.scaleBits, raw.scale);
    assert.deepEqual(actual.scale, raw.scale === null ? null : raw.scale.map(value => floating(value)));
    assert.equal(actual.available, string(raw.diagnostic) === '');
    if (raw.result === null) { assert.equal(actual.result, null); return; }
    const result = actual.result, row = raw.result;
    strings(result, row, ['diagnostic', 'identity']); plain(result, row, ['unresolved']);
    floats(result, row, ['alpha', 'statistic', 'critical', 'probability', 'sumVariance', 'overallVariance', 'complement', 'criticalVariance', 'pooledVariance', 'varianceScale', 'scaledVarianceSum']);
    assert.equal(result.groups.length, row.groups.length);
    result.groups.forEach((group, i) => { strings(group, row.groups[i], ['id', 'label']); plain(group, row.groups[i], ['count', 'maximum', 'flagged']); floats(group, row.groups[i], ['variance', 'share']); });
    assert.equal(result.available, row.groups.length >= 2); assert.equal(result.groupCount, row.groups.length);
    assert.equal(result.replicates, row.groups.length ? row.groups[0].count : 0);
    assert.deepEqual(result.maximumIds, row.groups.filter(group => group.maximum).map(group => string(group.id)));
    assert.equal(result.reject, floating(row.statistic) > floating(row.critical));
}
function grubbs(actual, raw) {
    assert.equal(actual.sources.length, raw.sources.length);
    actual.sources.forEach((source, i) => {
        const row = raw.sources[i].data;
        if (row === null) assert.equal(source, null);
        else { plain(source, row, ['groupIndex', 'observationIndex', 'selectedRow', 'selectedColumn', 'worksheetRow', 'worksheetColumn']); strings(source, row, ['workbookId', 'worksheetId', 'worksheetName', 'address']); }
    });
    if (raw.result === null) assert.equal(actual.result, null);
    else {
        plain(actual.result, raw.result, ['n', 'considered', 'candidates', 'statisticAvailable', 'rejected', 'selectedIndex']);
        strings(actual.result, raw.result, ['legacyConclusion', 'selectedExtreme', 'identityDiagnostic', 'status']);
        floats(actual.result, raw.result, ['mean', 'sd', 'observed', 'critical', 'alpha']); vectors(actual.result, raw.result, ['values']);
    }
    scatter(actual.plot, JSON.parse(string(raw.plotJson)).plot);
    assert.equal(actual.available, actual.plot.available); assert.equal(actual.diagnostic, actual.plot.diagnostic);
}
function ksResult(actual, raw) {
    if (raw === null) { assert.equal(actual, null); return; }
    plain(actual, raw, ['n', 'ordinals', 'ties', 'reject', 'statisticAvailable', 'calibrationAvailable', 'decisionAvailable']);
    strings(actual, raw, ['nullIdentity', 'nullParameters', 'nullProvenance', 'calibrationMethod', 'diagnostic']);
    floats(actual, raw, ['alpha', 'dplus', 'dminus', 'd', 'pValue', 'mean', 'sd', 'uniformLower', 'uniformUpper']);
    vectors(actual, raw, ['original', 'sorted', 'cdf']);
    for (const key of ['positive', 'negative']) {
        if (raw[key] === null) assert.equal(actual[key], null);
        else { plain(actual[key], raw[key], ['global', 'ordinals']); strings(actual[key], raw[key], ['direction']); floats(actual[key], raw[key], ['x', 'empirical', 'reference']); }
    }
}
function ks(actual, raw) {
    plain(actual, raw, ['available']); strings(actual, raw, ['diagnostic', 'groupId', 'groupLabel', 'nullMode', 'calibrationLabel', 'title']);
    floats(actual, raw, ['xmin', 'xmax', 'pValue']); ksResult(actual.statistic, raw.statistic);
    if (raw.fitted === null) { assert.equal(actual.fitted, null); assert.equal(actual.fit, null); }
    else {
        const fit = actual.fitted, row = raw.fitted;
        plain(fit, row, ['n', 'statisticMode', 'b', 'statisticAvailable', 'calibrationAvailable', 'decisionAvailable', 'reject', 'exceedances', 'nearAlpha']);
        strings(fit, row, ['version', 'diagnostic', 'calibrationMethod', 'uncertaintyMethod', 'nullMode']);
        floats(fit, row, ['alpha', 'pValue', 'uncertaintyLower', 'uncertaintyUpper', 'resolution']);
        assert.equal(fit.seedText, row.seed); assert.equal(fit.seed, Number(row.seed));
        if (row.statisticMode === 'shared') assert.equal(fit.statistic, actual.statistic);
        else if (row.statisticMode === 'separate') { ksResult(fit.statistic, row.statistic); assert.notEqual(fit.statistic, actual.statistic); }
        else assert.equal(fit.statistic, null);
        assert.equal(actual.fit, fit.fit);
        if (row.fit === null) { assert.equal(fit.fit, null); assert.equal(fit.mean, null); assert.equal(fit.sd, null); }
        else { floats(fit.fit, row.fit, ['origin', 'scale', 'scaledMean', 'scaledSD', 'mean', 'sd']); assert.equal(fit.meanBits, row.fit.mean); assert.equal(fit.sdBits, row.fit.sd); }
    }
    assert.equal(actual.series.length, raw.series.length);
    actual.series.forEach((series, i) => {
        const row = raw.series[i]; strings(series, row, ['name']); plain(series, row, ['kind', 'color', 'dashed', 'visible', 'sourceOrdinals']);
        floats(series, row, ['weight'], 4); vectors(series, row, ['x', 'y', 'amounts']);
        assert.deepEqual(series.labels, row.labels.map(label => string(label.value)));
    });
    const inference = actual.fitted ?? actual.statistic;
    assert.equal(actual.calibrationAvailable, inference !== null && inference.calibrationAvailable);
    assert.equal(actual.decisionAvailable, inference !== null && inference.decisionAvailable);
    assert.equal(actual.reject, inference === null ? null : inference.reject);
}
function histogram(actual, raw) {
    plain(actual, raw, ['pretty']); strings(actual, raw, ['requestedRule', 'effectiveRule', 'diagnostic']); floats(actual, raw, ['width']); vectors(actual, raw, ['edges']);
    plain(actual.bins, raw.bins, ['rows', 'columns', 'titleRows', 'headerTopRows', 'headerLeftColumns', 'footerRows', 'isResultTable', 'pvalueColumns', 'pvalueCells']);
    assert.equal(actual.bins.values.length, raw.bins.values.length); actual.bins.values.forEach((value, i) => cell(value, raw.bins.values[i]));
}
function categorical(actual, raw) {
    plain(actual, raw, ['options', 'sourceCount', 'usableCount', 'excludedCount']); floats(actual, raw, ['width', 'minimum', 'maximum']); vectors(actual, raw, ['midpoints']);
    assert.equal(actual.series.length, raw.series.length);
    actual.series.forEach((series, i) => { const row = raw.series[i]; strings(series, row, ['name']); plain(series, row, ['sampleSize']); cell(series.groupValue, row.groupValue); vectors(series, row, ['counts', 'density', 'contribution', 'percent', 'plotValues']); });
    if (raw.partition === null) assert.equal(actual.partition, null); else histogram(actual.partition, raw.partition);
}
function kaplanMeier(actual, raw) {
    floats(actual, raw, ['alpha']); plain(actual, raw, ['censoredCountByGroup']);
    assert.deepEqual(actual.groupLabels, raw.groupLabels === null ? null : raw.groupLabels.map(label => string(label.value)));
    for (const key of ['maximumTimeByGroup', 'survivalTime']) {
        assert.deepEqual(actual[key + 'Bits'], raw[key]); assert.deepEqual(actual[key], raw[key] === null ? null : raw[key].map(value => floating(value)));
    }
    for (const key of ['censorMarkerProbability', 'censorMarkerTime', 'lowerConfidenceLimit', 'upperConfidenceLimit', 'survivalProbability']) {
        if (raw[key] === null) assert.equal(actual[key], null);
        else { plain(actual[key], raw[key], ['rows', 'columns']); vectors(actual[key], raw[key], ['values']); }
    }
    assert.equal(Object.hasOwn(actual, 'available'), false, 'Stored mutable facts do not certify drawable geometry');
}
function spcPanel(actual, raw) {
    plain(actual, raw, ['includesBands']); assert.equal(actual.series.length, raw.series.length);
    actual.series.forEach((series, i) => {
        const row = raw.series[i]; plain(series, row, ['role', 'lastValueOrdinal', 'showLimitLabel', 'hideLegend']); strings(series, row, ['name']);
        assert.deepEqual(series.valuesBits, row.values.map(value => value.bits));
        assert.deepEqual(series.values, row.values.map(value => floating(value.bits)));
    });
}
const textArray = raw => raw === null ? null : raw.map(wrapper => string(wrapper.value));
function multivariateMatrix(actual, raw) { plain(actual, raw, ['rows', 'columns']); vectors(actual, raw, ['values']); }
function semanticAxes(actual, raw) {
    assert.equal(actual.length, raw.length);
    actual.forEach((axis, i) => {
        const row = raw[i]; plain(axis, row, ['kind']); assert.equal(axis.items.length, row.items.length);
        axis.items.forEach((item, j) => { plain(item, row.items[j], ['index', 'position', 'rowId', 'state']); strings(item, row.items[j], ['name', 'key', 'label']); });
    });
}
function multivariateViews(actual, raw) {
    assert.equal(actual.length, raw.length);
    actual.forEach((view, i) => {
        const row = raw[i]; plain(view, row, ['kind', 'role', 'axis', 'row', 'minimumDimensions', 'rowAxis', 'columnAxis', 'rowShape', 'columnShape', 'displayRows', 'available']);
        floats(view, row, ['scaling']); strings(view, row, ['diagnostic']);
        if (row.values === null) { assert.equal(view.values, null); assert.equal(view.valuesBits, null); } else vectors(view, row, ['values']);
        assert.deepEqual(view.labels, textArray(row.labels)); assert.equal(view.series.length, row.series.length);
        view.series.forEach((series, j) => {
            const source = row.series[j]; plain(series, source, ['role', 'ordinalKind', 'axisKind', 'ordinals']); strings(series, source, ['name']); vectors(series, source, ['x', 'y']);
            assert.deepEqual(series.labels, textArray(source.labels)); assert.deepEqual(series.ids, source.ids === null ? null : source.ids.map(wrapper => wrapper.value));
        });
        if (row.axes === null) assert.equal(view.axes, null); else floats(view.axes, row.axes, ['xmin', 'xmax', 'xmajor', 'ymin', 'ymax', 'ymajor']);
        if (row.biplot === null) assert.equal(view.biplot, null); else vectors(view.biplot, row.biplot, ['scoreX', 'scoreY', 'loadingX', 'loadingY']);
    });
}
function correspondence(actual, raw) {
    plain(actual, raw, ['multiple', 'factors']); vectors(actual, raw, ['eigen']);
    for (const key of ['percents', 'rows', 'columns']) multivariateMatrix(actual[key], raw[key]);
    assert.deepEqual(actual.rowLabels, textArray(raw.rowLabels)); assert.deepEqual(actual.columnLabels, textArray(raw.columnLabels));
    semanticAxes(actual.axes, raw.axes); multivariateViews(actual.views, raw.views);
    assert.equal(Object.hasOwn(actual, 'model'), false, 'Display snapshots do not restore a fitted Core model');
}
function components(actual, raw) {
    plain(actual, raw, ['observations', 'variables', 'retained', 'ids']); vectors(actual, raw, ['eigen', 'individual', 'cumulative']);
    for (const key of ['scores', 'loadings']) multivariateMatrix(actual[key], raw[key]);
    for (const key of ['names', 'labels', 'groups']) assert.deepEqual(actual[key], textArray(raw[key]));
    semanticAxes(actual.axes, raw.axes); multivariateViews(actual.views, raw.views);
    assert.equal(Object.hasOwn(actual, 'model'), false, 'Display snapshots do not restore a fitted Core model');
}
function violin(actual, raw) {
    plain(actual, raw, ['sourceVersion']); assert.equal(actual.series.length, raw.series.length);
    actual.series.forEach((series, i) => {
        const row = raw.series[i]; plain(series, row, ['role']); strings(series, row, ['name']); assert.equal(series.points.length, row.points.length);
        series.points.forEach((point, j) => { const source = row.points[j]; plain(point, source, ['groupOrdinal', 'sourceObservationOrdinals', 'startsSegment']); strings(point, source, ['groupName', 'groupValueType', 'groupValueText']); floats(point, source, ['x', 'y']); });
    });
}
function distAxis(actual, raw) { if (raw === null) assert.equal(actual, null); else floats(actual, raw, ['min', 'max', 'scale']); }
function paired(actual, raw) {
    plain(actual, raw, ['available', 'sourceRows']); strings(actual, raw, ['label', 'diagnostic']); vectors(actual, raw, ['differences']); distAxis(actual.axis, raw.axis);
    if (raw.series === null) { assert.equal(actual.series, null); return; }
    const series = actual.series, source = raw.series; assert.deepEqual(series.labels, textArray(source.labels)); vectors(series, source, ['positions']); distAxis(series.axis, source.axis);
    assert.equal(series.groups.length, source.groups.length);
    series.groups.forEach((group, i) => {
        const row = source.groups[i]; plain(group, row, ['ordinal']); vectors(group, row, ['x']); floats(group, row, ['lowerWhisker', 'upperWhisker']);
        floats(group.segments, row.segments, ['blank', 'median', 'q3', 'q3Minus', 'medianMinus']);
        const aggregate = group.aggregate, a = row.aggregate; plain(aggregate, a, ['n', 'smallFlags', 'largeFlags', 'sortedToInput']);
        vectors(aggregate, a, ['raw', 'sorted', 'small', 'large']); floats(aggregate, a, ['q1', 'median', 'q3', 'iqr', 'mean', 'min', 'max']);
        const inverse = Array(a.n); a.sortedToInput.forEach((ordinal, j) => inverse[ordinal] = j); assert.deepEqual(aggregate.inputToSorted, inverse);
    });
}
function friedman(actual, raw) {
    plain(actual, raw, ['sourceVersion', 'available', 'treatmentCount', 'blockCount', 'noWithinBlockDiscrimination', 'hasTies', 'pValueDecisionDisagreement', 'sourceStatus']);
    strings(actual, raw, ['diagnostic', 'method', 'sourceIdentity']); floats(actual, raw, ['alpha', 'cd', 'domainMaximum']);
    assert.equal(actual.points.length, raw.points.length); assert.equal(actual.groups.length, raw.groups.length);
    actual.points.forEach((point, i) => { const row = raw.points[i]; plain(point, row, ['ordinal']); strings(point, row, ['label']); floats(point, row, ['meanRank', 'sumRank', 'normalizedX']); });
    actual.groups.forEach((group, i) => { const row = raw.groups[i]; plain(group, row, ['members', 'lane']); floats(group, row, ['leftRank', 'rightRank']); });
    assert.equal(Object.hasOwn(actual, 'nativeAvailable'), false, 'Transport does not run the native scene/layout owner');
}
const profiles = {
    'beshstat.plot.cochran': [readCochranPlot, (actual, raw) => cochran(actual, raw.plot)],
    'beshstat.plot.grubbs': [readGrubbs, grubbs],
    'beshstat.plot.ks': [readKolmogorovSmirnovPlot, (actual, raw) => ks(actual, raw.plot)],
    'beshstat.plot.histogram': [readHistogram, (actual, raw) => histogram(actual, raw.histogram)],
    'beshstat.plot.categorical-histogram': [readCategoricalHistogram, (actual, raw) => categorical(actual, raw.categoricalHistogram)],
    'beshstat.plot.kaplan-meier': [readKaplanMeier, (actual, raw) => kaplanMeier(actual, raw.data)],
    'beshstat.plot.spc-panel': [readSpcPanel, (actual, raw) => spcPanel(actual, raw.panel)],
    'beshstat.plot.correspondence': [readCorrespondence, (actual, raw) => correspondence(actual, raw.correspondence)],
    'beshstat.plot.components': [readComponents, (actual, raw) => components(actual, raw.components)],
    'beshstat.plot.violin-connections': [readViolinConnections, (actual, raw) => violin(actual, raw.spec)],
    'beshstat.plot.paired-differences': [readPairedDifferences, (actual, raw) => paired(actual, raw.data)],
    'beshstat.plot.friedman': [readFriedmanPlot, (actual, raw) => friedman(actual, raw.spec)]
};
for (const name of readdirSync(directory).filter(name => name.endsWith('.json')).sort()) {
    const json = load(name), wire = JSON.parse(json), profile = profiles[wire.schema];
    if (profile) test(`statistical stored fields and bits ${name}`, () => profile[1](profile[0](json), wire));
}
function negative(name, file, reader, mutate) {
    test(`statistical rejects ${name}`, () => { const raw = JSON.parse(load(file)); mutate(raw); assert.throws(() => reader(JSON.stringify(raw)), TypeError); });
}
negative('required explicit null field', 'ks-missing.json', readKolmogorovSmirnovPlot, w => delete w.plot.pValue);
negative('known field type', 'ks-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.available = 'true');
negative('stored D bits', 'ks-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.statistic.d = '0000000000000000');
negative('stable ordinal permutation', 'ks-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.statistic.ordinals[1] = w.plot.statistic.ordinals[0]);
negative('full witness block', 'ks-ties.json', readKolmogorovSmirnovPlot, w => w.plot.statistic.positive.ordinals = []);
negative('p bits width', 'ks-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.pValue = '0');
negative('shared fitted alias', 'ks-refitted-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.fitted.statisticMode = 'null');
negative('unsigned canonical seed', 'ks-refitted-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.fitted.seed = '01');
negative('unapproved replicate preset', 'ks-refitted-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.fitted.b = 2000);
negative('compensated stored mean', 'ks-refitted-large-offset.json', readKolmogorovSmirnovPlot, w => w.plot.fitted.fit.mean = '0000000000000000');
negative('calibration decision', 'ks-refitted-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.fitted.reject = !w.plot.fitted.reject);
negative('series ordering', 'ks-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.series[1].kind = 0);
negative('series weight', 'ks-ordinary.json', readKolmogorovSmirnovPlot, w => w.plot.series[0].weight = '7F800000');
negative('unavailable geometry', 'ks-invalid.json', readKolmogorovSmirnovPlot, w => w.plot.series = [{}]);
negative('Grubbs selection', 'grubbs-full-unique.json', readGrubbs, w => w.result.selectedIndex = null);
negative('Grubbs available source null', 'grubbs-full-unique.json', readGrubbs, w => w.sources[0].data = null);
negative('Grubbs source observation duplication', 'grubbs-full-unique.json', readGrubbs, w => w.sources[1].data.observationIndex = w.sources[0].data.observationIndex);
negative('Cochran available bounds', 'cochran-ordinary-plot.json', readCochranPlot, w => w.plot.width = '7FF0000000000000');
negative('Cochran duplicate identity', 'cochran-ordinary-plot.json', readCochranPlot, w => w.plot.result.groups[1].id = w.plot.result.groups[0].id);
negative('fitted adjacent own alpha bit mismatch', 'ks-refitted-ordinary.json', readKolmogorovSmirnovPlot, w => {
    w.plot.fitted.alpha = (BigInt('0x' + w.plot.fitted.alpha) + 1n).toString(16).padStart(16, '0').toUpperCase();
});
negative('Grubbs coherent negative stored observed', 'grubbs-full-unique.json', readGrubbs, w => {
    // Keep every constructor-derived flag coherent so the geometry domain guard
    // must reject this payload rather than an earlier flag-consistency check.
    w.result.observed = 'BFF0000000000000'; w.result.rejected = false; w.result.selectedIndex = null;
    w.result.identityDiagnostic = Buffer.from('No rejected outlier; the most extreme observation is not flagged.', 'utf16le').toString('base64');
    w.result.status = Buffer.from('No rejection', 'utf16le').toString('base64');
});
negative('Grubbs coherent empty candidates', 'grubbs-full-unique.json', readGrubbs, w => {
    w.result.candidates = []; w.result.selectedIndex = null;
    w.result.identityDiagnostic = Buffer.from('Equal maximum deviations leave observation identity ambiguous; legacy max-first conclusion is not proof of a unique outlier. No observation is uniquely flagged.', 'utf16le').toString('base64');
    w.result.status = Buffer.from('Ambiguous rejected identity', 'utf16le').toString('base64');
});
negative('Grubbs coherent zero critical', 'grubbs-full-unique.json', readGrubbs, w => w.result.critical = '0000000000000000');
negative('Cochran nonblank source ids', 'cochran-ordinary-plot.json', readCochranPlot, w => w.plot.result.groups[0].id = Buffer.from('\u0085', 'utf16le').toString('base64'));
negative('Cochran unequal counts', 'cochran-ordinary-plot.json', readCochranPlot, w => w.plot.result.groups[0].count++);
const histogramFile = readdirSync(directory).find(name => name.startsWith('histogram-'));
assert.ok(histogramFile, 'Real managed histogram fixtures are required');
negative('Histogram result annotation', histogramFile, readHistogram, w => w.histogram.bins.titleRows = 1);
negative('Histogram incomplete edges', histogramFile, readHistogram, w => w.histogram.edges.pop());
negative('Histogram unknown scalar discriminator', histogramFile, readHistogram, w => w.histogram.bins.values[0].kind = 'runtime-type');
const categoricalFile = readdirSync(directory).find(name => name.startsWith('categorical-histogram-'));
assert.ok(categoricalFile, 'Real managed categorical histogram fixtures are required');
negative('Categorical source count', categoricalFile, readCategoricalHistogram, w => w.categoricalHistogram.sourceCount++);
negative('Categorical sample count', categoricalFile, readCategoricalHistogram, w => w.categoricalHistogram.series[0].sampleSize++);
negative('Categorical option id', categoricalFile, readCategoricalHistogram, w => w.categoricalHistogram.options.plotType = 'runtime-type');
negative('Categorical incomplete vector', categoricalFile, readCategoricalHistogram, w => w.categoricalHistogram.series[0].counts.pop());
negative('KM required explicit missing property', 'kaplan-meier-missing-arrays.json', readKaplanMeier, w => delete w.data.upperConfidenceLimit);
negative('KM null label wrapper', 'kaplan-meier-independent-partial.json', readKaplanMeier, w => w.data.groupLabels[0] = null);
negative('KM bounded zero matrix dimension', 'kaplan-meier-independent-partial.json', readKaplanMeier, w => w.data.censorMarkerProbability.columns = 100001);
negative('KM rectangular value count', 'kaplan-meier-independent-partial.json', readKaplanMeier, w => w.data.survivalProbability.columns++);
negative('KM count width', 'kaplan-meier-independent-partial.json', readKaplanMeier, w => w.data.censoredCountByGroup[0] = 2147483648);
negative('KM noncanonical bits', 'kaplan-meier-independent-partial.json', readKaplanMeier, w => w.data.alpha = 'NaN');
negative('SPC first role', 'spc-panel-0-0.json', readSpcPanel, w => w.panel.series[0].role = 'control');
negative('SPC second statistic role', 'spc-panel-0-0.json', readSpcPanel, w => w.panel.series[1].role = 'statistic');
negative('SPC unknown role', 'spc-panel-0-0.json', readSpcPanel, w => w.panel.series[1].role = 'host-activate');
negative('SPC null value wrapper', 'spc-panel-0-0.json', readSpcPanel, w => w.panel.series[0].values[0] = null);
negative('SPC last finite ordinal', 'spc-panel-0-0.json', readSpcPanel, w => w.panel.series[0].lastValueOrdinal++);
negative('SPC optional value explicit property', 'spc-panel-0-0.json', readSpcPanel, w => delete w.panel.series[0].values[0].bits);
negative('CA explicit profile union', 'correspondence-owner193-numerical.json', readCorrespondence, w => w.components = {});
negative('CA bounded matrix dimensions', 'correspondence-owner193-numerical.json', readCorrespondence, w => w.correspondence.rows.rows = 100001);
negative('CA factor dimensions', 'correspondence-owner193-numerical.json', readCorrespondence, w => w.correspondence.factors++);
negative('CA semantic state token', 'correspondence-owner193-numerical.json', readCorrespondence, w => w.correspondence.axes[0].items[0].state = 'AssumedPhysicalRow');
negative('CA request dimensions', 'correspondence-owner193-numerical.json', readCorrespondence, w => w.correspondence.views[0].minimumDimensions++);
negative('CA map point matrix bits', 'correspondence-owner193-numerical.json', readCorrespondence, w => {
    const matrix = w.correspondence.columns;
    matrix.values[0] = (BigInt('0x' + matrix.values[0]) + 1n).toString(16).padStart(16, '0').toUpperCase();
});
negative('MCA hidden row ownership', 'correspondence-mca-5.json', readCorrespondence, w => {
    const view = w.correspondence.views.find(view => view.kind === 'Correspondence');
    assert.equal(view.available, true, 'Available MCA map fixture is required to exercise its owning display-row guard'); view.displayRows = true;
});
negative('CA leaf source semantic axis', 'correspondence-owner193-numerical.json', readCorrespondence, w => {
    const series = w.correspondence.views.find(view => view.kind === 'Correspondence').series[0];
    series.ordinalKind = 'InputOrdinalOneBased'; series.ordinals = series.ordinals.map((_, i) => i + 1); series.axisKind = 'LoadingVariables';
});
test('statistical coherent declared leaf sidecar control', () => {
    // Synthetic wire-sidecar control, not a new claim about the owning model's
    // physical source rows. It isolates the contradictory-axis negative above.
    const raw = JSON.parse(load('correspondence-owner193-numerical.json'));
    const source = raw.correspondence.views.find(view => view.kind === 'Correspondence').series[0];
    source.ordinalKind = 'InputOrdinalOneBased'; source.axisKind = 'Observations'; source.ordinals = source.ordinals.map((_, i) => i + 1);
    const result = readCorrespondence(JSON.stringify(raw));
    correspondence(result, raw.correspondence);
    const actual = result.views.find(view => view.kind === 'Correspondence').series[0];
    assert.equal(actual.axisKind, 'Observations'); assert.deepEqual(actual.ordinals, source.ordinals);
});
negative('PCA explicit null groups property', 'components-pca-11.json', readComponents, w => delete w.components.groups);
negative('PCA missing identity count', 'components-pca-11.json', readComponents, w => w.components.ids.pop());
negative('PCA retained dimensions', 'components-pca-11.json', readComponents, w => w.components.retained++);
negative('PCA coherent unavailable scree', 'components-pca-11.json', readComponents, w => {
    const view = w.components.views.find(view => view.kind === 'Scree'); view.available = false;
    view.diagnostic = Buffer.from('Unavailable', 'utf16le').toString('base64');
    view.series = []; view.values = null; view.labels = null; view.axes = null; view.biplot = null;
});
negative('PCA stored biplot variable dimensions', 'components-pca-11.json', readComponents, w => {
    const view = w.components.views.find(view => view.kind === 'Biplot' && view.available);
    assert.ok(view, 'Actual producer fixture must contain an available stored biplot');
    view.biplot.loadingX.pop(); view.biplot.loadingY.pop();
});
negative('PCA missing model ID wrapper property', 'components-pca-11.json', readComponents, w => {
    const series = w.components.views.find(view => view.series.some(series => series.ids !== null)).series.find(series => series.ids !== null);
    delete series.ids[0].value;
});
negative('Violin role token', 'violin-connections-selection-7.json', readViolinConnections, w => w.spec.series[0].role = 'host-activate');
negative('Violin role order', 'violin-connections-selection-7.json', readViolinConnections, w => w.spec.series.reverse());
negative('Violin source version', 'violin-connections-selection-7.json', readViolinConnections, w => w.spec.sourceVersion = 2);
negative('Violin explicit nullable Y', 'violin-connections-selection-7.json', readViolinConnections, w => delete w.spec.series[0].points[0].y);
negative('Violin nonfinite available anchor', 'violin-connections-selection-7.json', readViolinConnections, w => w.spec.series[0].points[0].y = '7FF0000000000000');
negative('Violin duplicate source ordinal', 'violin-connections-selection-7.json', readViolinConnections, w => w.spec.series[0].points[0].sourceObservationOrdinals.push(w.spec.series[0].points[0].sourceObservationOrdinals[0]));
negative('Violin group ordinal', 'violin-connections-selection-7.json', readViolinConnections, w => w.spec.series[0].points[1].groupOrdinal = 0);
negative('Violin next segment after missing anchor', 'violin-connections-unavailable-mean.json', readViolinConnections, w => { assert.equal(w.spec.series[0].points[1].y, null); w.spec.series[0].points[2].startsSegment = false; });
negative('Paired duplicate sorted permutation', 'paired-differences-actual-core.json', readPairedDifferences, w => w.data.series.groups[0].aggregate.sortedToInput[1] = w.data.series.groups[0].aggregate.sortedToInput[0]);
negative('Paired flag outlier agreement', 'paired-differences-actual-core.json', readPairedDifferences, w => w.data.series.groups[0].aggregate.smallFlags[0] = !w.data.series.groups[0].aggregate.smallFlags[0]);
negative('Paired Boolean flag token', 'paired-differences-actual-core.json', readPairedDifferences, w => w.data.series.groups[0].aggregate.smallFlags[0] = 'false');
negative('Paired physical source row count', 'paired-differences-actual-core.json', readPairedDifferences, w => w.data.sourceRows.pop());
negative('Paired one-group position bits', 'paired-differences-actual-core.json', readPairedDifferences, w => w.data.series.positions[0] = '4000000000000000');
negative('Paired stored label binding', 'paired-differences-actual-core.json', readPairedDifferences, w => w.data.series.labels[0].value = '');
negative('Paired finite stored mean', 'paired-differences-actual-core.json', readPairedDifferences, w => w.data.series.groups[0].aggregate.mean = '7FF8000000000031');
negative('Paired stored axis enclosure', 'paired-differences-actual-core.json', readPairedDifferences, w => w.data.axis.min = '3FF0000000000000');
negative('Paired unavailable geometry', 'paired-differences-nan.json', readPairedDifferences, w => w.data.axis = { min: '0000000000000000', max: '3FF0000000000000', scale: '3FF0000000000000' });
negative('Friedman wire status', 'friedman-ordinary.json', readFriedmanPlot, w => w.spec.sourceStatus = 8);
negative('Friedman source version', 'friedman-ordinary.json', readFriedmanPlot, w => w.spec.sourceVersion = 2);
negative('Friedman duplicate treatment identity', 'friedman-ordinary.json', readFriedmanPlot, w => w.spec.points[1].ordinal = w.spec.points[0].ordinal);
negative('Friedman normalized coordinate bit', 'friedman-ordinary.json', readFriedmanPlot, w => w.spec.points[0].normalizedX = (BigInt('0x' + w.spec.points[0].normalizedX) + 1n).toString(16).padStart(16, '0').toUpperCase());
negative('Friedman contiguous group membership', 'friedman-identical.json', readFriedmanPlot, w => { assert.ok(w.spec.groups.length > 0); w.spec.groups[0].members.reverse(); });
negative('Friedman published group lane', 'friedman-identical.json', readFriedmanPlot, w => { assert.ok(w.spec.groups.length > 0); w.spec.groups[0].lane++; });
negative('Friedman published group endpoint bits', 'friedman-identical.json', readFriedmanPlot, w => { const group = w.spec.groups[0]; assert.ok(group); group.leftRank = (BigInt('0x' + group.leftRank) + 1n).toString(16).padStart(16, '0').toUpperCase(); });
negative('Friedman deterministic tied point order', 'friedman-identical.json', readFriedmanPlot, w => { const points = w.spec.points; assert.equal(points[0].meanRank, points[1].meanRank); [points[0], points[1]] = [points[1], points[0]]; });
