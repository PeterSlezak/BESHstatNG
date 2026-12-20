// Passive readers for explicitly versioned stored statistical snapshots.
// No host registration, statistical computation, inference calibration or rendering.
import {
    decodeContractText, decodeContractBits, decodeContractScalar, parseContract, validateContract, validateContractFields, readPlot
} from './portableOutputContracts.mjs';

const valuesLimit = 100000;
const textLimit = 8388608;
const own = (value, key) => Object.hasOwn(value, key);
const int32 = value => Number.isInteger(value) && value >= -2147483648 && value <= 2147483647;
const uint32 = value => Number.isInteger(value) && value >= 0 && value <= 4294967295;
const finite = Number.isFinite;
const hasName = value => /[^\u0009-\u000D\u0020\u0085\u00A0\u1680\u2000-\u200A\u2028\u2029\u202F\u205F\u3000]/.test(value);

function record(value, fields, label) {
    validateContract(value !== null && typeof value === 'object' && !Array.isArray(value), `Invalid ${label}`);
    validateContractFields(value, Object.keys(fields));
    for (const [key, declared] of Object.entries(fields)) {
        validateContract(own(value, key), `Missing ${label}.${key}`);
        const nullable = declared.endsWith('?');
        const type = nullable ? declared.slice(0, -1) : declared;
        const item = value[key];
        if (nullable && item === null) continue;
        const valid = type === 'array' ? Array.isArray(item)
            : type === 'object' ? item !== null && typeof item === 'object' && !Array.isArray(item)
                : type === 'int32' ? int32(item)
                    : type === 'uint32' ? uint32(item)
                        : typeof item === type;
        validateContract(valid, `Invalid ${label}.${key}`);
    }
    return value;
}

function budget() {
    let values = 0, metadata = 0, text = 0;
    return {
        values(count) { validateContract(Number.isInteger(count) && count >= 0 && (values += count) <= valuesLimit, 'Statistical value budget'); },
        metadata(count) { validateContract(Number.isInteger(count) && count >= 0 && count <= valuesLimit && (metadata += count) <= valuesLimit * 4, 'Statistical metadata budget'); },
        text(count) { validateContract(Number.isInteger(count) && count >= 0 && (text += count) <= textLimit, 'Statistical semantic text budget'); }
    };
}

function text(value, limits) {
    validateContract(typeof value === 'string', 'Required encoded text');
    limits.text(value.length);
    return decodeContractText(value);
}
const optionalText = (value, limits) => value === null ? null : text(value, limits);
function number(target, key, bits, width = 8) {
    target[key] = decodeContractBits(bits, width);
    target[key + 'Bits'] = bits;
}
function optionalNumber(target, key, bits) {
    if (bits === null) { target[key] = null; target[key + 'Bits'] = null; }
    else number(target, key, bits);
}
function numbers(target, key, bits) {
    validateContract(Array.isArray(bits), 'Required bit array');
    target[key] = bits.map(value => decodeContractBits(value, 8));
    target[key + 'Bits'] = [...bits];
}
function integers(array, limits, label) {
    validateContract(Array.isArray(array) && array.every(int32), `Invalid ${label}`);
    limits.metadata(array.length);
    return [...array];
}
function envelope(json, schema, fields) {
    return record(parseContract(json, schema), {
        schema: 'string', version: 'int32', textEncoding: 'string', ...fields
    }, schema);
}

function scatter(json, limits) {
    // Reuse the base reader and its validated scatter contract; retain the raw
    // bits beside every Number view rather than recoding its JSON or inference.
    const raw = parseContract(json, 'beshstat.plot.scatter').plot;
    const decoded = readPlot(json);
    for (const key of ['xmin', 'xmax', 'xmajor', 'ymin', 'ymax', 'ymajor']) decoded[key + 'Bits'] = raw[key];
    decoded.series = decoded.series.map((series, index) => {
        limits.values(series.x.length);
        return { name: series.name, x: series.x, y: series.y, labels: series.labels,
            xBits: [...raw.series[index].x], yBits: [...raw.series[index].y],
            markers: series.markers, connect: series.connect, color: series.color,
            dashed: series.dashed, emphasis: series.emphasis };
    });
    return decoded;
}

const symmetryAxes = ['Upper distance to median', 'Lower distance to median'];
const symmetryUnavailable = [
    'Symmetry geometry requires at least two admitted observations.',
    'Symmetry geometry requires finite admitted observations.',
    'The median, distances or enclosing axes are not finitely representable.',
    'Symmetry geometry exceeds the 50,000-point limit. The complete result tables are retained.'
];
const medianDistance = (value, median) => value <= median ? median - value : value - median;

export function readSymmetryPlot(json) {
    const wire = envelope(json, 'beshstat.plot.symmetry', { plot: 'object' }).plot;
    record(wire, { group: 'int32', label: 'string', method: 'string', observations: 'array', ordinals: 'array',
        median: 'string?', sources: 'array', scatter: 'string' }, 'Symmetry plot');
    const limits = budget();
    validateContract(wire.group >= 0 && wire.group < 2147483647 && ['miao-gel-gastwirth', 'cabilio-masaro'].includes(wire.method),
        'Invalid symmetry group or method');
    limits.values(wire.observations.length);
    limits.metadata(wire.sources.length);
    const groupIndex = wire.group, groupId = 'group-' + (groupIndex + 1), groupLabel = text(wire.label, limits);
    const result = { groupIndex, groupId, groupLabel, method: wire.method, sortedOrdinals: integers(wire.ordinals, limits, 'symmetry ordinals') };
    numbers(result, 'observations', wire.observations);
    optionalNumber(result, 'median', wire.median);
    if (Object.hasOwn(wire, 'inference')) {
        const source = record(wire.inference, { statistic: 'string?', probability: 'string?' }, 'Symmetry inference');
        const inference = {};
        optionalNumber(inference, 'statistic', source.statistic);
        optionalNumber(inference, 'probability', source.probability);
        validateContract((inference.statistic === null) === (inference.probability === null)
            && (inference.statistic === null || (finite(inference.statistic)
                && finite(inference.probability) && inference.probability >= 0 && inference.probability <= 1)),
        'Symmetry inference requires a finite statistic and probability or a paired unavailable state');
        result.inference = inference;
    }
    result.plot = scatter(text(wire.scatter, limits), limits);
    const identities = new Set(), cells = new Set(), N = result.observations.length;
    result.sources = wire.sources.map(value => {
        record(value, { group: 'int32', observation: 'int32', selectedRow: 'int32', selectedColumn: 'int32',
            worksheetRow: 'int32', worksheetColumn: 'int32', workbookId: 'string', worksheetId: 'string',
            worksheetName: 'string', address: 'string' }, 'Symmetry source');
        const { group, observation, selectedRow, selectedColumn, worksheetRow, worksheetColumn } = value;
        validateContract(group === groupIndex && observation >= 0 && observation < N && !identities.has(observation)
            && selectedRow >= 0 && selectedRow <= 1048576 && selectedColumn >= 0 && selectedColumn <= 16384
            && worksheetRow >= 0 && worksheetRow <= 1048576 && worksheetColumn >= 0 && worksheetColumn <= 16384,
        'Invalid, duplicate or out-of-range symmetry source identity');
        identities.add(observation);
        const workbookId = text(value.workbookId, limits), worksheetId = text(value.worksheetId, limits);
        const worksheetName = text(value.worksheetName, limits), address = text(value.address, limits);
        validateSymmetrySelection(address, selectedRow, selectedColumn, worksheetRow, worksheetColumn);
        if (worksheetRow > 0 && worksheetColumn > 0) {
            const sheet = worksheetId.length ? 'id:' + worksheetId : 'name:' + worksheetName.toUpperCase();
            const location = JSON.stringify([workbookId, sheet, worksheetRow, worksheetColumn]);
            validateContract(!cells.has(location), 'Two symmetry observations have the same known worksheet cell');
            cells.add(location);
        }
        return { groupIndex, observationIndex: observation, selectedRow, selectedColumn, worksheetRow, worksheetColumn,
            workbookId, worksheetId, worksheetName, address };
    });
    validateSymmetryGeometry(result);
    result.available = result.plot.available;
    result.diagnostic = result.plot.diagnostic;
    return result;
}
function validateSymmetrySelection(address, selectedRow, selectedColumn, worksheetRow, worksheetColumn) {
    // Unknown host address strings stay opaque. A bare A1 range provides an
    // absolute offset that must agree with the captured relative coordinates.
    const match = /^(\$?[A-Za-z]{1,3})\$?([1-9][0-9]{0,6})(?::(\$?[A-Za-z]{1,3})\$?([1-9][0-9]{0,6}))?$/.exec(address);
    if (!match || match[0] !== address) return;
    const column = value => [...value.replace('$', '').toUpperCase()]
        .reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0);
    const firstColumn = column(match[1]), lastColumn = column(match[3] ?? match[1]);
    const firstRow = Number(match[2]), lastRow = Number(match[4] ?? match[2]);
    const fits = (relative, physical, first, last) => relative <= last - first + 1
        && (physical === 0 || (physical >= first && physical <= last && (relative === 0 || physical === first + relative - 1)));
    validateContract(lastColumn >= firstColumn && lastColumn <= 16384 && lastRow >= firstRow && lastRow <= 1048576
        && fits(selectedRow, worksheetRow, firstRow, lastRow) && fits(selectedColumn, worksheetColumn, firstColumn, lastColumn),
    'Stored symmetry source disagrees with its selected range');
}
function validateSymmetryGeometry(result) {
    const { plot, median, observations: sample, sortedOrdinals: sorted, groupId, groupLabel } = result;
    validateContract(plot.key === 'symmetry:' + groupId && plot.title === 'Symmetry plot - ' + groupLabel
        && plot.xTitle === symmetryAxes[0] && plot.yTitle === symmetryAxes[1] && !plot.logarithmic,
    'Invalid symmetry plot identity or axes');
    const pairs = Math.floor(sample.length / 2);
    const absent = sample.length < 2 ? symmetryUnavailable[0] : !sample.every(finite) ? symmetryUnavailable[1]
        : pairs + 2 > 50000 ? symmetryUnavailable[3] : '';
    if (absent !== '') {
        validateContract(!plot.available && plot.diagnostic === absent && sorted.length === 0 && median === null,
            'Invalid unavailable symmetry sample or geometry');
        return;
    }
    const seen = new Set();
    validateContract(sorted.length === sample.length && sorted.every((index, i) => {
        if (index < 0 || index >= sample.length || seen.has(index)) return false;
        seen.add(index);
        return i === 0 || sample[index] > sample[sorted[i - 1]] || (sample[index] === sample[sorted[i - 1]] && index > sorted[i - 1]);
    }), 'Invalid or reordered symmetry observation identity');
    const midpoint = sample.length % 2 === 0 ? (sample[sorted[pairs - 1]] + sample[sorted[pairs]]) / 2 : sample[sorted[pairs]];
    validateContract(finite(midpoint) ? median === midpoint : median === null, 'Symmetry median disagrees with sorted observations');
    if (!plot.available) {
        validateContract(plot.diagnostic === symmetryUnavailable[2], 'Invalid unavailable symmetry geometry');
        return;
    }
    validateContract(median !== null && plot.diagnostic === '' && plot.series.length === 2
        && plot.xminBits === '0000000000000000' && plot.yminBits === '0000000000000000'
        && plot.xmaxBits === plot.ymaxBits && plot.xmajorBits === plot.ymajorBits, 'Invalid stored symmetry axis bounds or series');
    const [observed, reference] = plot.series;
    const seriesRole = (series, name, markers) => series.name === name && series.markers === markers
        && series.connect !== markers && !series.emphasis && !series.dashed && series.color === 0 && series.labels.length === 0;
    validateContract(seriesRole(observed, 'Symmetry data', true) && seriesRole(reference, 'Identity reference (y = x)', false)
        && observed.x.length === pairs && reference.x.length === 2, 'Invalid symmetry series roles or pair count');
    for (let i = 0; i < pairs; i++) {
        const expectedX = medianDistance(sample[sorted[sample.length - 1 - i]], median);
        const expectedY = medianDistance(sample[sorted[i]], median);
        validateContract(Object.is(observed.x[i], expectedX) && Object.is(observed.y[i], expectedY),
            'Symmetry distances disagree with the original upper/lower observations');
    }
    const lowerDominates = observed.y[0] >= observed.x[0];
    const first = lowerDominates ? observed.y[0] : observed.x[0];
    const last = lowerDominates ? observed.y[pairs - 1] : medianDistance(sample[sorted[sample.length - 1 - pairs]], median);
    validateContract(Object.is(reference.x[0], first) && Object.is(reference.x[1], last)
        && reference.xBits.every((bits, i) => bits === reference.yBits[i]), 'Symmetry reference is not the stored identity line');
}

export function readCochranPlot(json) {
    const wire = envelope(json, 'beshstat.plot.cochran', { plot: 'object' }).plot;
    record(wire, { result: 'object?', labels: 'array', scale: 'array?', width: 'string', height: 'string',
        diagnostic: 'string', title: 'string?', criticalLabel: 'string?', description: 'string' }, 'Cochran plot');
    const limits = budget();
    limits.metadata(wire.labels.length);
    const plot = { labels: wire.labels.map(value => text(value, limits)),
        diagnostic: text(wire.diagnostic, limits), title: optionalText(wire.title, limits),
        criticalLabel: optionalText(wire.criticalLabel, limits), description: text(wire.description, limits),
        result: null, scale: null, scaleBits: wire.scale === null ? null : [...wire.scale] };
    number(plot, 'width', wire.width); number(plot, 'height', wire.height);
    plot.available = plot.diagnostic === '';
    if (wire.result !== null) {
        const source = record(wire.result, { alpha: 'string', diagnostic: 'string', identity: 'string',
            statistic: 'string', critical: 'string', probability: 'string', sumVariance: 'string', overallVariance: 'string',
            complement: 'string', criticalVariance: 'string', pooledVariance: 'string', varianceScale: 'string',
            scaledVarianceSum: 'string', unresolved: 'boolean', groups: 'array' }, 'Cochran result');
        limits.values(source.groups.length);
        const ids = new Set();
        const result = { diagnostic: text(source.diagnostic, limits), identity: text(source.identity, limits), unresolved: source.unresolved };
        for (const key of ['alpha', 'statistic', 'critical', 'probability', 'sumVariance', 'overallVariance', 'complement',
            'criticalVariance', 'pooledVariance', 'varianceScale', 'scaledVarianceSum']) number(result, key, source[key]);
        result.groups = source.groups.map(row => {
            record(row, { id: 'string', label: 'string', count: 'int32', variance: 'string', share: 'string', maximum: 'boolean', flagged: 'boolean' }, 'Cochran group');
            const id = text(row.id, limits);
            validateContract(row.count >= 0 && !ids.has(id), 'Cochran group count/identity'); ids.add(id);
            const group = { id, label: text(row.label, limits), count: row.count, maximum: row.maximum, flagged: row.flagged };
            number(group, 'variance', row.variance); number(group, 'share', row.share);
            return group;
        });
        // These mirror pure existing getters on the restored source, not a new test.
        result.available = result.groups.length >= 2;
        result.groupCount = result.groups.length;
        result.replicates = result.groups.length ? result.groups[0].count : 0;
        result.maximumIds = result.groups.filter(group => group.maximum).map(group => group.id);
        result.reject = result.statistic > result.critical;
        if (result.available) validateContract(result.groupCount <= 200 && finite(result.alpha) && result.alpha >= 0.000001 && result.alpha <= 0.5
            && result.groups.every(group => hasName(group.id) && group.count >= 2 && group.count === result.replicates)
            && result.replicates * result.groupCount <= 10000, 'Cochran source outside owning equal-replication domain');
        plot.result = result;
    }
    if (wire.scale !== null) {
        validateContract(wire.scale.length === 3, 'Cochran scale shape');
        plot.scale = wire.scale.map(value => decodeContractBits(value, 8));
    }
    validateContract((plot.result === null) === (plot.title === null) && (plot.result === null) === (plot.criticalLabel === null), 'Cochran source/caption presence');
    if (plot.available) {
        validateContract(plot.result !== null && plot.result.available && plot.labels.length === plot.result.groups.length && plot.scale !== null, 'Incomplete available Cochran geometry');
        const original = [...plot.result.groups.map(group => group.variance), plot.result.overallVariance, plot.result.criticalVariance];
        validateContract(original.every(value => finite(value) && value >= 0) && finite(plot.scale[0]) && plot.scale[0] === 0
            && finite(plot.scale[1]) && original.every(value => value <= plot.scale[1]) && finite(plot.scale[2]) && plot.scale[2] > 0
            && finite(plot.width) && finite(plot.height) && plot.width > 0 && plot.height > 0 && plot.width <= 6000 && plot.height <= 6000, 'Invalid available Cochran bounds');
    }
    return plot;
}

const grubbsUnavailable = 'Grubbs geometry unavailable: finite nonconstant sample, resolved statistic/critical value and valid alpha are required; legacy result policy is retained.';
export function readGrubbs(json) {
    const wire = envelope(json, 'beshstat.plot.grubbs', { result: 'object?', sources: 'array', plotJson: 'string' });
    const limits = budget(); limits.metadata(wire.sources.length);
    const sources = wire.sources.map(wrapper => {
        record(wrapper, { data: 'object?' }, 'Grubbs source wrapper');
        if (wrapper.data === null) return null;
        const data = record(wrapper.data, { groupIndex: 'int32', observationIndex: 'int32', selectedRow: 'int32', selectedColumn: 'int32',
            worksheetRow: 'int32', worksheetColumn: 'int32', workbookId: 'string', worksheetId: 'string', worksheetName: 'string', address: 'string' }, 'Grubbs source');
        return { groupIndex: data.groupIndex, observationIndex: data.observationIndex, selectedRow: data.selectedRow,
            selectedColumn: data.selectedColumn, worksheetRow: data.worksheetRow, worksheetColumn: data.worksheetColumn,
            workbookId: text(data.workbookId, limits), worksheetId: text(data.worksheetId, limits),
            worksheetName: text(data.worksheetName, limits), address: text(data.address, limits) };
    });
    let result = null;
    if (wire.result !== null) {
        const raw = record(wire.result, { n: 'int32', values: 'array', considered: 'array', candidates: 'array', mean: 'string', sd: 'string',
            observed: 'string', critical: 'string', alpha: 'string', legacyConclusion: 'string?', selectedExtreme: 'string?',
            statisticAvailable: 'boolean', rejected: 'boolean', selectedIndex: 'int32?', identityDiagnostic: 'string', status: 'string' }, 'Grubbs result');
        validateContract(raw.n >= 0 && raw.n === raw.values.length, 'Grubbs observation shape'); limits.values(raw.values.length);
        result = { n: raw.n, considered: integers(raw.considered, limits, 'considered indices'),
            candidates: integers(raw.candidates, limits, 'candidate indices'), legacyConclusion: optionalText(raw.legacyConclusion, limits),
            selectedExtreme: optionalText(raw.selectedExtreme, limits), statisticAvailable: raw.statisticAvailable, rejected: raw.rejected,
            selectedIndex: raw.selectedIndex, identityDiagnostic: text(raw.identityDiagnostic, limits), status: text(raw.status, limits) };
        numbers(result, 'values', raw.values);
        for (const key of ['mean', 'sd', 'observed', 'critical', 'alpha']) number(result, key, raw[key]);
        const candidates = new Set();
        validateContract(result.considered.length === raw.n && result.considered.every((value, i) => value === i)
            && result.candidates.every(value => { if (value < 0 || value >= raw.n || candidates.has(value)) return false; candidates.add(value); return true; }), 'Grubbs observation identity');
        const available = raw.n >= 3 && result.values.every(finite) && finite(result.mean) && finite(result.sd) && result.sd > 0
            && finite(result.observed) && finite(result.critical) && result.critical >= 0 && finite(result.alpha) && result.alpha > 0 && result.alpha < 1;
        const rejected = result.observed > result.critical;
        const selected = available && rejected && result.candidates.length === 1 ? result.candidates[0] : null;
        const diagnostic = !available ? grubbsUnavailable : rejected && result.candidates.length === 1 ? 'Unique rejected observation in original admitted order.'
            : result.candidates.length !== 1 ? 'Equal maximum deviations leave observation identity ambiguous; legacy max-first conclusion is not proof of a unique outlier. No observation is uniquely flagged.'
                : 'No rejected outlier; the most extreme observation is not flagged.';
        const status = !available ? 'Unavailable' : !rejected ? 'No rejection' : selected !== null ? 'Unique rejected observation' : 'Ambiguous rejected identity';
        validateContract(result.statisticAvailable === available && result.rejected === rejected && result.selectedIndex === selected
            && result.identityDiagnostic === diagnostic && result.status === status, 'Grubbs stored flags/status disagree with owner');
    }
    const plot = scatter(text(wire.plotJson, limits), limits);
    if (plot.available) {
        validateContract(result !== null && result.statisticAvailable, 'Available Grubbs plot has no result');
        validateContract(result.candidates.length > 0 && result.critical > 0 && result.observed >= 0, 'Invalid available Grubbs stored geometry domain');
        const indices = new Set(), groups = new Set();
        for (const source of sources) {
            validateContract(source !== null && source.groupIndex >= 0 && source.observationIndex >= 0 && source.observationIndex < result.n
                && source.selectedRow >= 0 && source.selectedColumn >= 0 && source.worksheetRow >= 0 && source.worksheetColumn >= 0
                && !indices.has(source.observationIndex), 'Invalid Grubbs source identity');
            indices.add(source.observationIndex); groups.add(source.groupIndex);
        }
        validateContract(groups.size <= 1, 'Mixed Grubbs source groups');
    }
    return { result, sources, plot, available: plot.available, diagnostic: plot.diagnostic };
}

const unit = value => finite(value) && value >= 0 && value <= 1;
// Used only to certify the owning constructors' stored derived fields. The
// original wire tokens remain authoritative and are returned beside the views.
function doubleBits(value) {
    const data = new DataView(new ArrayBuffer(8)); data.setFloat64(0, value, false);
    return [...new Uint8Array(data.buffer)].map(byte => byte.toString(16).padStart(2, '0')).join('').toUpperCase();
}
function ksWitness(raw, limits) {
    if (raw === null) return null;
    record(raw, { x: 'string', empirical: 'string', reference: 'string', direction: 'string?', ordinals: 'array', global: 'boolean' }, 'KS witness');
    const result = { direction: optionalText(raw.direction, limits), ordinals: integers(raw.ordinals, limits, 'KS witness ordinals'), global: raw.global };
    for (const key of ['x', 'empirical', 'reference']) number(result, key, raw[key]);
    return result;
}
function validateWitness(witness, direction, result) {
    const positive = direction === '+';
    validateContract(witness !== null && witness.ordinals.length > 0 && witness.ordinals.length <= result.n
        && witness.direction === direction && witness.global === (positive ? result.dplus >= result.dminus : result.dminus >= result.dplus)
        && finite(witness.x) && unit(witness.empirical) && unit(witness.reference), 'Invalid KS witness');
    const seen = new Set();
    for (const ordinal of witness.ordinals) {
        validateContract(ordinal >= 1 && ordinal <= result.n && !seen.has(ordinal) && result.original[ordinal - 1] === witness.x, 'Invalid KS tied-witness identity');
        seen.add(ordinal);
    }
    const first = result.sorted.findIndex(value => value === witness.x);
    validateContract(first >= 0, 'Missing KS witness tie block');
    let last = first;
    while (last + 1 < result.n && result.sorted[last + 1] === witness.x) last++;
    validateContract(last - first + 1 === witness.ordinals.length && witness.referenceBits === result.cdfBits[first], 'Incomplete KS witness block');
    for (let i = first; i <= last; i++) validateContract(seen.has(result.ordinals[i]), 'KS witness block identity');
    validateContract(doubleBits((positive ? last + 1 : first) / result.n) === witness.empiricalBits
        && doubleBits(positive ? witness.empirical - witness.reference : witness.reference - witness.empirical) === (positive ? result.dplusBits : result.dminusBits), 'Inconsistent KS witness rank/separation');
}
function ksResult(raw, limits) {
    if (raw === null) return null;
    record(raw, { original: 'array', sorted: 'array', cdf: 'array', ordinals: 'array', n: 'int32', alpha: 'string', dplus: 'string', dminus: 'string', d: 'string',
        ties: 'boolean', pValue: 'string?', reject: 'boolean?', statisticAvailable: 'boolean', calibrationAvailable: 'boolean', decisionAvailable: 'boolean',
        nullIdentity: 'string?', nullParameters: 'string?', nullProvenance: 'string?', mean: 'string?', sd: 'string?', uniformLower: 'string?', uniformUpper: 'string?',
        positive: 'object?', negative: 'object?', calibrationMethod: 'string?', diagnostic: 'string?' }, 'KS result');
    limits.values(raw.original.length + raw.sorted.length + raw.cdf.length);
    const result = { n: raw.n, ordinals: integers(raw.ordinals, limits, 'KS sorted ordinals'), ties: raw.ties, reject: raw.reject,
        statisticAvailable: raw.statisticAvailable, calibrationAvailable: raw.calibrationAvailable, decisionAvailable: raw.decisionAvailable };
    for (const key of ['original', 'sorted', 'cdf']) numbers(result, key, raw[key]);
    for (const key of ['alpha', 'dplus', 'dminus', 'd']) number(result, key, raw[key]);
    for (const key of ['pValue', 'mean', 'sd', 'uniformLower', 'uniformUpper']) optionalNumber(result, key, raw[key]);
    for (const key of ['nullIdentity', 'nullParameters', 'nullProvenance', 'calibrationMethod', 'diagnostic']) result[key] = optionalText(raw[key], limits);
    result.positive = ksWitness(raw.positive, limits); result.negative = ksWitness(raw.negative, limits);
    validateContract(result.n >= 0 && result.n === result.original.length, 'Invalid KS count');
    if (!result.statisticAvailable) {
        validateContract(result.positive === null && result.negative === null && result.sorted.length === 0 && result.cdf.length === 0
            && result.ordinals.length === 0 && result.pValue === null, 'Invalid unavailable KS snapshot');
    } else {
        validateContract(result.n >= 1 && result.n <= 10000 && result.sorted.length === result.n && result.cdf.length === result.n
            && result.ordinals.length === result.n && result.positive !== null && result.negative !== null
            && finite(result.alpha) && result.alpha > 0 && result.alpha < 1 && unit(result.dplus) && unit(result.dminus), 'Invalid available KS shape/probability');
        const seen = new Set(); let prior = -Infinity, priorCdf = 0, ties = false;
        for (let i = 0; i < result.n; i++) {
            const ordinal = result.ordinals[i], x = result.sorted[i], cdf = result.cdf[i];
            validateContract(ordinal >= 1 && ordinal <= result.n && !seen.has(ordinal) && result.sortedBits[i] === result.originalBits[ordinal - 1]
                && finite(x) && x >= prior && unit(cdf) && cdf >= priorCdf, 'Invalid KS ordered snapshot');
            if (i > 0 && x === prior) { ties = true; validateContract(ordinal > result.ordinals[i - 1], 'KS tie order'); }
            seen.add(ordinal); prior = x; priorCdf = cdf;
        }
        validateContract(ties === result.ties && (result.pValue === null || unit(result.pValue)), 'KS tie/calibration mismatch');
        validateWitness(result.positive, '+', result); validateWitness(result.negative, '-', result);
    }
    const available = result.positive !== null && result.negative !== null;
    const calibrated = available && result.pValue !== null;
    validateContract(result.statisticAvailable === available && result.calibrationAvailable === calibrated
        && result.decisionAvailable === calibrated && result.reject === (result.pValue === null ? null : result.pValue <= result.alpha), 'Inconsistent KS derived flags');
    // Both supported managed runtimes preserve a NaN operand. Their signed-zero
    // Math.Max choice can differ; retain that original token rather than rewrite it.
    const maximum = Math.max(result.dplus, result.dminus);
    validateContract(Number.isNaN(maximum) ? Number.isNaN(result.d) && [result.dplusBits, result.dminusBits].includes(result.dBits)
        : maximum === 0 ? result.d === 0 && [result.dplusBits, result.dminusBits].includes(result.dBits)
            : doubleBits(maximum) === result.dBits, 'Inconsistent KS maximum');
    return result;
}

function fittedKs(raw, root, limits) {
    if (raw === null) return null;
    record(raw, { n: 'int32', statisticMode: 'string', statistic: 'object?', fit: 'object?', b: 'int32', seed: 'string', version: 'string', alpha: 'string',
        diagnostic: 'string?', statisticAvailable: 'boolean', calibrationAvailable: 'boolean', decisionAvailable: 'boolean', pValue: 'string?', reject: 'boolean?',
        exceedances: 'int32?', uncertaintyLower: 'string?', uncertaintyUpper: 'string?', nearAlpha: 'boolean', resolution: 'string',
        calibrationMethod: 'string', uncertaintyMethod: 'string', nullMode: 'string' }, 'Fitted KS result');
    validateContract(raw.n >= 0 && (raw.b === 1999 || raw.b === 9999) && /^[1-9][0-9]{0,9}$/.test(raw.seed)
        && Number(raw.seed) <= 4294967295, 'Fitted KS options/count');
    let statistic;
    if (raw.statisticMode === 'shared') { validateContract(root !== null && raw.statistic === null, 'Invalid shared KS reference'); statistic = root; }
    else if (raw.statisticMode === 'separate') { validateContract(raw.statistic !== null, 'Missing separate KS reference'); statistic = ksResult(raw.statistic, limits); }
    else { validateContract(raw.statisticMode === 'null' && raw.statistic === null, 'Unknown KS reference mode'); statistic = null; }
    validateContract(statistic === null || statistic.n === raw.n, 'Fitted KS sample count');
    const result = { n: raw.n, statisticMode: raw.statisticMode, statistic, fit: null, b: raw.b, seed: Number(raw.seed), seedText: raw.seed,
        statisticAvailable: raw.statisticAvailable, calibrationAvailable: raw.calibrationAvailable, decisionAvailable: raw.decisionAvailable,
        reject: raw.reject, exceedances: raw.exceedances, nearAlpha: raw.nearAlpha, diagnostic: optionalText(raw.diagnostic, limits) };
    for (const key of ['version', 'calibrationMethod', 'uncertaintyMethod', 'nullMode']) result[key] = text(raw[key], limits);
    for (const key of ['alpha', 'resolution']) number(result, key, raw[key]);
    validateContract(statistic === null || statistic.alphaBits === result.alphaBits, 'Fitted KS alpha must match its own statistic');
    for (const key of ['pValue', 'uncertaintyLower', 'uncertaintyUpper']) optionalNumber(result, key, raw[key]);
    if (raw.fit !== null) {
        record(raw.fit, { origin: 'string', scale: 'string', scaledMean: 'string', scaledSD: 'string', mean: 'string', sd: 'string' }, 'KS compensated fit');
        result.fit = {};
        for (const key of ['origin', 'scale', 'scaledMean', 'scaledSD', 'mean', 'sd']) number(result.fit, key, raw.fit[key]);
        const fit = result.fit;
        validateContract(Object.keys(raw.fit).filter(key => ['origin', 'scale', 'scaledMean', 'scaledSD', 'mean', 'sd'].includes(key)).every(key => finite(fit[key]))
            && fit.scale > 0 && fit.scaledSD > 0 && fit.sd > 0
            && doubleBits(fit.origin + fit.scale * fit.scaledMean) === fit.meanBits && doubleBits(fit.scale * fit.scaledSD) === fit.sdBits, 'Inconsistent compensated normal fit');
    }
    const calibrated = raw.calibrationAvailable;
    if (calibrated) {
        validateContract(result.n >= 5 && result.n <= 10000 && finite(result.alpha) && result.alpha > 0 && result.alpha < 1
            && statistic !== null && statistic.statisticAvailable && result.fit !== null && result.exceedances !== null && result.exceedances >= 0
            && result.exceedances <= result.b && result.pValue !== null && result.uncertaintyLower !== null && result.uncertaintyUpper !== null
            && unit(result.pValue) && unit(result.uncertaintyLower) && unit(result.uncertaintyUpper) && result.uncertaintyLower <= result.uncertaintyUpper, 'Incomplete stored fitted KS calibration');
    } else validateContract(result.pValue === null && result.reject === null && result.exceedances === null && result.uncertaintyLower === null
        && result.uncertaintyUpper === null && !result.nearAlpha, 'Unavailable fitted KS contains calibration');
    const method = statistic !== null && statistic.ties ? calibrated
        ? 'Approximate refitted-normal Monte Carlo (continuous reference; ties); inclusive exceedance; plus-one p'
        : 'Unavailable refitted-normal Monte Carlo (ties)' : 'Refitted normal parametric Monte Carlo; inclusive exceedance; plus-one p';
    validateContract(result.statisticAvailable === (statistic !== null && statistic.statisticAvailable) && result.decisionAvailable === calibrated
        && result.reject === (calibrated ? result.pValue <= result.alpha : null)
        && result.nearAlpha === (calibrated && result.uncertaintyLower <= result.alpha && result.alpha <= result.uncertaintyUpper)
        && result.version === 'KS63-Xorshift32-13-17-5-BoxMuller-1' && result.resolutionBits === doubleBits(1 / (result.b + 1))
        && result.calibrationMethod === method && result.uncertaintyMethod === '95% Wilson score interval for binomial exceedance probability b/B'
        && result.nullMode === 'Fitted normal (mean and unbiased sample SD estimated)', 'Inconsistent fitted KS derived metadata');
    result.mean = result.fit === null ? null : result.fit.mean; result.sd = result.fit === null ? null : result.fit.sd;
    result.meanBits = result.fit === null ? null : result.fit.meanBits; result.sdBits = result.fit === null ? null : result.fit.sdBits;
    return result;
}

export function readKolmogorovSmirnovPlot(json) {
    const raw = envelope(json, 'beshstat.plot.ks', { plot: 'object' }).plot;
    record(raw, { available: 'boolean', diagnostic: 'string?', groupId: 'string?', groupLabel: 'string?', nullMode: 'string?', calibrationLabel: 'string?',
        pValue: 'string?', title: 'string?', xmin: 'string', xmax: 'string', statistic: 'object?', fitted: 'object?', series: 'array' }, 'KS plot');
    const limits = budget();
    const plot = { available: raw.available, statistic: ksResult(raw.statistic, limits) };
    for (const key of ['diagnostic', 'groupId', 'groupLabel', 'nullMode', 'calibrationLabel', 'title']) plot[key] = optionalText(raw[key], limits);
    for (const key of ['xmin', 'xmax']) number(plot, key, raw[key]);
    optionalNumber(plot, 'pValue', raw.pValue);
    plot.fitted = fittedKs(raw.fitted, plot.statistic, limits); plot.fit = plot.fitted === null ? null : plot.fitted.fit;
    validateContract(raw.series.length <= 4 && (plot.available || raw.series.length === 0), 'KS geometry availability');
    plot.series = raw.series.map(item => {
        record(item, { name: 'string?', kind: 'int32', color: 'int32', dashed: 'boolean', weight: 'string', x: 'array', y: 'array', amounts: 'array',
            labels: 'array', sourceOrdinals: 'array', visible: 'boolean' }, 'KS series');
        limits.values(item.x.length + item.amounts.length); limits.metadata(item.labels.length);
        const series = { name: optionalText(item.name, limits), kind: item.kind, color: item.color, dashed: item.dashed, visible: item.visible,
            labels: item.labels.map(wrapper => { record(wrapper, { value: 'string?' }, 'KS label'); return optionalText(wrapper.value, limits); }),
            sourceOrdinals: integers(item.sourceOrdinals, limits, 'KS series ordinals') };
        for (const key of ['x', 'y', 'amounts']) numbers(series, key, item[key]);
        number(series, 'weight', item.weight, 4); return series;
    });
    if (plot.available) {
        validateContract(plot.statistic !== null && plot.statistic.statisticAvailable && finite(plot.xmin) && finite(plot.xmax) && plot.xmin < plot.xmax
            && plot.series.length === 4 && plot.pValueBits === (plot.fitted === null ? plot.statistic.pValueBits : plot.fitted.pValueBits)
            && (plot.fitted === null || plot.fitted.statisticMode === 'shared'), 'Invalid available KS inference/geometry');
        let count = 0;
        plot.series.forEach((series, i) => {
            validateContract(series.kind === i && series.x.length > 0 && series.x.length === series.y.length
                && [series.amounts, series.labels, series.sourceOrdinals].every(array => array.length === 0 || array.length === series.x.length)
                && series.color >= 0 && series.color <= 0xFFFFFF && finite(series.weight) && series.weight > 0 && (count += series.x.length) <= 50000, 'Invalid KS series shape/style');
            let prior = -Infinity;
            for (let j = 0; j < series.x.length; j++) {
                const x = series.x[j];
                validateContract(finite(x) && x >= plot.xmin && x <= plot.xmax && x >= prior && unit(series.y[j]), 'Invalid KS series coordinates'); prior = x;
            }
        });
    }
    const inference = plot.fitted === null ? plot.statistic : plot.fitted;
    plot.calibrationAvailable = inference !== null && inference.calibrationAvailable;
    plot.decisionAvailable = inference !== null && inference.decisionAvailable;
    plot.reject = inference === null ? null : inference.reject;
    return plot;
}

function exactCell(raw, limits) {
    record(raw, { kind: 'string', data: 'string?' }, 'Histogram cell');
    if (raw.kind === 'string') limits.text(raw.data === null ? 0 : raw.data.length);
    return decodeContractScalar(raw);
}
function histogram(raw, limits) {
    record(raw, { bins: 'object', edges: 'array', width: 'string', pretty: 'boolean', requestedRule: 'string?', effectiveRule: 'string?', diagnostic: 'string?' }, 'Histogram');
    const table = record(raw.bins, { rows: 'int32', columns: 'int32', values: 'array', titleRows: 'int32', headerTopRows: 'int32',
        headerLeftColumns: 'int32', footerRows: 'int32', isResultTable: 'boolean', pvalueColumns: 'array', pvalueCells: 'array' }, 'Histogram bin table');
    validateContract(table.rows > 0 && table.rows <= valuesLimit && table.columns === 2 && table.values.length === table.rows * table.columns
        && raw.edges.length === table.rows + 1 && table.titleRows === 0 && table.headerTopRows === 0 && table.headerLeftColumns === 0 && table.footerRows === 0
        && !table.isResultTable && table.pvalueColumns.length === 0 && table.pvalueCells.length === 0, 'Histogram bin/edge shape or table annotations');
    limits.values(table.values.length + raw.edges.length);
    const result = { bins: { rows: table.rows, columns: table.columns, values: table.values.map(value => exactCell(value, limits)), titleRows: 0,
        headerTopRows: 0, headerLeftColumns: 0, footerRows: 0, isResultTable: false, pvalueColumns: [], pvalueCells: [] }, pretty: raw.pretty,
        requestedRule: optionalText(raw.requestedRule, limits), effectiveRule: optionalText(raw.effectiveRule, limits), diagnostic: optionalText(raw.diagnostic, limits) };
    numbers(result, 'edges', raw.edges); number(result, 'width', raw.width);
    return result;
}

export function readHistogram(json) {
    const raw = envelope(json, 'beshstat.plot.histogram', { histogram: 'object' });
    return histogram(raw.histogram, budget());
}

export function readCategoricalHistogram(json) {
    const raw = envelope(json, 'beshstat.plot.categorical-histogram', { categoricalHistogram: 'object' }).categoricalHistogram;
    record(raw, { midpoints: 'array', series: 'array', options: 'object', width: 'string', minimum: 'string', maximum: 'string',
        sourceCount: 'int32', usableCount: 'int32', excludedCount: 'int32', partition: 'object?' }, 'Categorical histogram');
    validateContract(raw.midpoints.length > 0 && raw.midpoints.length <= valuesLimit && raw.series.length > 0 && raw.series.length <= 1024
        && raw.sourceCount > 0 && raw.usableCount > 0 && raw.excludedCount >= 0 && raw.usableCount + raw.excludedCount === raw.sourceCount, 'Categorical histogram shape/count');
    const options = record(raw.options, { pretty: 'boolean', plotType: 'string', rule: 'string', orientation: 'string' }, 'Categorical histogram options');
    validateContract(['bars-with-legend', 'stacked-bar', 'different-sample-sizes', 'comparative'].includes(options.plotType)
        && ['sturges', 'doane', 'scott', 'freedman-diaconis'].includes(options.rule)
        && ['vertical', 'horizontal'].includes(options.orientation), 'Unknown categorical histogram option');
    const limits = budget(); limits.values(raw.midpoints.length); limits.metadata(raw.series.length);
    const result = { options: { pretty: options.pretty, plotType: options.plotType, rule: options.rule, orientation: options.orientation },
        sourceCount: raw.sourceCount, usableCount: raw.usableCount, excludedCount: raw.excludedCount };
    numbers(result, 'midpoints', raw.midpoints);
    for (const key of ['width', 'minimum', 'maximum']) number(result, key, raw[key]);
    let sampleTotal = 0;
    result.series = raw.series.map(item => {
        record(item, { name: 'string?', groupValue: 'object', sampleSize: 'int32', counts: 'array', density: 'array', contribution: 'array',
            percent: 'array', plotValues: 'array' }, 'Categorical histogram series');
        const keys = ['counts', 'density', 'contribution', 'percent', 'plotValues'];
        validateContract(item.sampleSize > 0 && keys.every(key => item[key].length === raw.midpoints.length), 'Categorical histogram series shape');
        limits.values(1 + 5 * raw.midpoints.length); sampleTotal += item.sampleSize;
        const series = { name: optionalText(item.name, limits), groupValue: exactCell(item.groupValue, limits), sampleSize: item.sampleSize };
        for (const key of keys) numbers(series, key, item[key]);
        return series;
    });
    validateContract(sampleTotal === raw.usableCount, 'Categorical histogram sample totals');
    result.partition = raw.partition === null ? null : histogram(raw.partition, limits);
    validateContract(result.partition === null || result.partition.bins.rows === result.midpoints.length, 'Categorical histogram partition count');
    return result;
}

function nullableVector(raw, limits) {
    if (raw === null) return { values: null, bits: null };
    validateContract(Array.isArray(raw), 'Invalid survival vector'); limits.values(raw.length);
    return { values: raw.map(value => decodeContractBits(value, 8)), bits: [...raw] };
}
function survivalMatrix(raw, limits) {
    if (raw === null) return null;
    record(raw, { rows: 'int32', columns: 'int32', values: 'array' }, 'Survival matrix');
    validateContract(raw.rows >= 0 && raw.columns >= 0 && raw.rows <= valuesLimit && raw.columns <= valuesLimit
        && raw.rows * raw.columns <= valuesLimit && raw.values.length === raw.rows * raw.columns, 'Survival matrix shape/budget');
    limits.values(raw.values.length);
    const result = { rows: raw.rows, columns: raw.columns }; numbers(result, 'values', raw.values); return result;
}

export function readKaplanMeier(json) {
    const raw = envelope(json, 'beshstat.plot.kaplan-meier', { data: 'object' }).data;
    record(raw, { alpha: 'string', groupLabels: 'array?', maximumTimeByGroup: 'array?', censoredCountByGroup: 'array?',
        censorMarkerProbability: 'object?', censorMarkerTime: 'object?', lowerConfidenceLimit: 'object?', upperConfidenceLimit: 'object?',
        survivalTime: 'array?', survivalProbability: 'object?' }, 'Kaplan-Meier stored payload');
    const limits = budget(); limits.values(1);
    const result = { groupLabels: null, censoredCountByGroup: null }; number(result, 'alpha', raw.alpha);
    if (raw.groupLabels !== null) {
        limits.metadata(raw.groupLabels.length);
        result.groupLabels = raw.groupLabels.map(wrapper => { record(wrapper, { value: 'string?' }, 'Survival label'); return optionalText(wrapper.value, limits); });
    }
    if (raw.censoredCountByGroup !== null) result.censoredCountByGroup = integers(raw.censoredCountByGroup, limits, 'Survival censored counts');
    for (const key of ['maximumTimeByGroup', 'survivalTime']) {
        const vector = nullableVector(raw[key], limits); result[key] = vector.values; result[key + 'Bits'] = vector.bits;
    }
    for (const key of ['censorMarkerProbability', 'censorMarkerTime', 'lowerConfidenceLimit', 'upperConfidenceLimit', 'survivalProbability']) result[key] = survivalMatrix(raw[key], limits);
    // The existing mutable container permits independent missing/empty shapes.
    // Transporting it does not certify that a phase consumer can draw it.
    return result;
}

export function readSpcPanel(json) {
    const raw = envelope(json, 'beshstat.plot.spc-panel', { panel: 'object' }).panel;
    record(raw, { includesBands: 'boolean', series: 'array' }, 'SPC panel');
    validateContract(raw.series.length > 0 && raw.series.length <= 1024, 'SPC series count');
    const limits = budget(), roles = new Set(['statistic', 'center', 'control', 'zone', 'specification', 'target', 'excluded', 'signal']);
    return { includesBands: raw.includesBands, series: raw.series.map((item, index) => {
        record(item, { role: 'string', name: 'string?', values: 'array', lastValueOrdinal: 'int32', showLimitLabel: 'boolean', hideLegend: 'boolean' }, 'SPC series');
        validateContract(roles.has(item.role) && ((index === 0) === (item.role === 'statistic')), 'SPC role/order'); limits.values(item.values.length);
        const valuesBits = item.values.map(wrapper => { record(wrapper, { bits: 'string?' }, 'SPC optional value'); return wrapper.bits; });
        const values = valuesBits.map(bits => bits === null ? null : decodeContractBits(bits, 8));
        let last = -1;
        for (let i = values.length - 1; i >= 0; i--) if (values[i] !== null && finite(values[i])) { last = i; break; }
        validateContract(item.lastValueOrdinal === last, 'SPC last-finite ordinal');
        return { role: item.role, name: optionalText(item.name, limits), values, valuesBits, lastValueOrdinal: item.lastValueOrdinal,
            showLimitLabel: item.showLimitLabel, hideLegend: item.hideLegend };
    }) };
}

const multiAxes = new Set(['Observations', 'ScoreObservations', 'InputVariables', 'LoadingVariables', 'RetainedComponents', 'Categories', 'VariableCategoryBlocks', 'CorrespondenceFactors', 'ContingencyRows', 'ContingencyColumns', 'EigenComponents', 'PresentationHeaders', 'ObservationIdentity', 'ObservationGrouping']);
const multiStates = new Set(['Known', 'Unavailable', 'Ambiguous']);
const multiRoles = new Set(['CoreEigenvalues', 'CoreScores', 'CoreLoadings', 'CoreBiplot', 'CoreCorrespondence', 'CoreContributions', 'CoreDendrogram']);
const multiKinds = new Set(['Scree', 'Scores2D', 'Loadings2D', 'Biplot', 'Scores3D', 'Loadings3D', 'Correspondence', 'Contribution', 'Dendrogram']);
const multiOrdinals = new Set(['ModelPositionZeroBased', 'ClusterSlotZeroBased', 'InputOrdinalOneBased']);
function token(value, allowed, label) { validateContract(allowed.has(value), `Unknown multivariate ${label}`); return value; }
function multiTexts(raw, limits) {
    if (raw === null) return null;
    validateContract(Array.isArray(raw), 'Multivariate labels'); limits.metadata(raw.length);
    return raw.map(wrapper => { record(wrapper, { value: 'string?' }, 'Multivariate text'); return optionalText(wrapper.value, limits); });
}
function multiMatrix(raw, limits) {
    validateContract(raw !== null, 'Required multivariate matrix'); return survivalMatrix(raw, limits);
}
function multiNumbers(target, key, raw, limits) {
    validateContract(Array.isArray(raw), 'Required multivariate vector'); limits.values(raw.length); numbers(target, key, raw);
}
function semanticAxes(raw, limits) {
    validateContract(Array.isArray(raw), 'Required semantic axes'); limits.metadata(raw.length);
    return raw.map(axis => {
        record(axis, { kind: 'string', items: 'array' }, 'Semantic axis'); limits.metadata(axis.items.length);
        return { kind: token(axis.kind, multiAxes, 'axis'), items: axis.items.map(item => {
            record(item, { index: 'int32', name: 'string?', position: 'int32?', rowId: 'int32?', key: 'string?', label: 'string?', state: 'string' }, 'Semantic axis item');
            return { index: item.index, name: optionalText(item.name, limits), position: item.position, rowId: item.rowId,
                key: optionalText(item.key, limits), label: optionalText(item.label, limits), state: token(item.state, multiStates, 'mapping state') };
        }) };
    });
}
function multiShape(raw) {
    if (raw === null) return null;
    record(raw, { rows: 'int32', columns: 'int32', available: 'boolean' }, 'Multivariate binding shape');
    validateContract(raw.rows >= 0 && raw.columns >= 0 && raw.rows <= valuesLimit && raw.columns <= valuesLimit && raw.rows * raw.columns <= valuesLimit, 'Multivariate shape budget');
    return { rows: raw.rows, columns: raw.columns, available: raw.available };
}
function multiSeries(raw, limits) {
    record(raw, { name: 'string?', x: 'array', y: 'array', labels: 'array?', ordinals: 'array', ids: 'array?', role: 'string', ordinalKind: 'string', axisKind: 'string?' }, 'Multivariate point series');
    const result = { name: optionalText(raw.name, limits), labels: multiTexts(raw.labels, limits), ordinals: integers(raw.ordinals, limits, 'Multivariate source ordinals'), ids: null,
        role: token(raw.role, multiRoles, 'data role'), ordinalKind: token(raw.ordinalKind, multiOrdinals, 'ordinal kind'), axisKind: raw.axisKind === null ? null : token(raw.axisKind, multiAxes, 'source axis') };
    multiNumbers(result, 'x', raw.x, limits); multiNumbers(result, 'y', raw.y, limits);
    if (raw.ids !== null) {
        limits.metadata(raw.ids.length); result.ids = raw.ids.map(wrapper => { record(wrapper, { value: 'int32?' }, 'Multivariate model ID'); return wrapper.value; });
    }
    validateContract(result.x.length === result.y.length && result.ordinals.length === result.x.length
        && (result.labels === null || result.labels.length === result.x.length) && (result.ids === null || result.ids.length === result.x.length)
        && ((result.ordinalKind === 'ClusterSlotZeroBased') === (result.axisKind === null)), 'Multivariate point shape/source-axis presence');
    validateContract(result.ordinalKind !== 'InputOrdinalOneBased' || result.axisKind === 'Observations', 'Multivariate leaf source axis');
    return result;
}
function multiViews(raw, limits) {
    validateContract(Array.isArray(raw) && raw.length <= 1024, 'Multivariate view count'); limits.metadata(raw.length);
    return raw.map(item => {
        record(item, { kind: 'string', role: 'string', scaling: 'string', axis: 'int32', row: 'boolean', minimumDimensions: 'int32', rowAxis: 'string', columnAxis: 'string',
            rowShape: 'object?', columnShape: 'object?', displayRows: 'boolean', diagnostic: 'string', available: 'boolean', series: 'array', values: 'array?', labels: 'array?',
            axes: 'object?', biplot: 'object?' }, 'Multivariate view');
        validateContract(item.axis >= 0 && item.axis <= valuesLimit, 'Multivariate request axis'); limits.metadata(item.series.length);
        const view = { kind: token(item.kind, multiKinds, 'plot kind'), role: token(item.role, multiRoles, 'data role'), axis: item.axis, row: item.row,
            minimumDimensions: item.minimumDimensions, rowAxis: token(item.rowAxis, multiAxes, 'row axis'), columnAxis: token(item.columnAxis, multiAxes, 'column axis'),
            rowShape: multiShape(item.rowShape), columnShape: multiShape(item.columnShape), displayRows: item.displayRows,
            diagnostic: text(item.diagnostic, limits), available: item.available, series: item.series.map(series => multiSeries(series, limits)),
            values: null, valuesBits: null, labels: multiTexts(item.labels, limits), axes: null, biplot: null };
        number(view, 'scaling', item.scaling);
        const minimum = ['Scores3D', 'Loadings3D'].includes(view.kind) ? 3 : ['Scores2D', 'Loadings2D', 'Biplot', 'Correspondence'].includes(view.kind) ? 2
            : view.kind === 'Contribution' ? view.axis + 1 : 1;
        validateContract(view.minimumDimensions === minimum && view.available === (view.diagnostic === ''), 'Inconsistent multivariate view flags');
        if (item.values !== null) multiNumbers(view, 'values', item.values, limits);
        if (item.axes !== null) {
            record(item.axes, { xmin: 'string', xmax: 'string', xmajor: 'string', ymin: 'string', ymax: 'string', ymajor: 'string' }, 'Multivariate numeric axes');
            view.axes = {}; for (const key of ['xmin', 'xmax', 'xmajor', 'ymin', 'ymax', 'ymajor']) number(view.axes, key, item.axes[key]);
        }
        if (item.biplot !== null) {
            record(item.biplot, { scoreX: 'array', scoreY: 'array', loadingX: 'array', loadingY: 'array' }, 'Stored biplot'); view.biplot = {};
            for (const key of ['scoreX', 'scoreY', 'loadingX', 'loadingY']) multiNumbers(view.biplot, key, item.biplot[key], limits);
            validateContract(view.biplot.scoreX.length === view.biplot.scoreY.length && view.biplot.loadingX.length === view.biplot.loadingY.length, 'Stored biplot shape');
        }
        validateContract(view.available || (view.series.length === 0 && view.values === null && view.labels === null && view.axes === null && view.biplot === null), 'Unavailable multivariate view has geometry');
        return view;
    });
}
function matchMatrixSeries(series, matrix) {
    validateContract(matrix.columns >= 2 && series.x.length === matrix.rows && series.y.length === matrix.rows, 'Correspondence point/matrix shape');
    for (let i = 0; i < matrix.rows; i++) validateContract(series.xBits[i] === matrix.valuesBits[i * matrix.columns]
        && series.yBits[i] === matrix.valuesBits[i * matrix.columns + 1], 'Correspondence point/matrix bits');
}

export function readCorrespondence(json) {
    const envelopeData = envelope(json, 'beshstat.plot.correspondence', { correspondence: 'object?', components: 'object?' });
    validateContract(envelopeData.correspondence !== null && envelopeData.components === null, 'Correspondence profile union');
    const raw = record(envelopeData.correspondence, { multiple: 'boolean', factors: 'int32', eigen: 'array', percents: 'object', rows: 'object', columns: 'object',
        rowLabels: 'array', columnLabels: 'array', axes: 'array', views: 'array' }, 'Correspondence display snapshot');
    const limits = budget();
    const result = { multiple: raw.multiple, factors: raw.factors, percents: multiMatrix(raw.percents, limits), rows: multiMatrix(raw.rows, limits),
        columns: multiMatrix(raw.columns, limits), rowLabels: multiTexts(raw.rowLabels, limits), columnLabels: multiTexts(raw.columnLabels, limits) };
    multiNumbers(result, 'eigen', raw.eigen, limits);
    validateContract(result.factors >= 1 && result.eigen.length === result.factors && result.percents.rows === result.factors && result.percents.columns === 2
        && result.rows.columns === result.factors && result.columns.columns === result.factors && (result.multiple || result.rowLabels.length === result.rows.rows)
        && result.columnLabels.length === result.columns.rows, 'Correspondence display shape');
    result.axes = semanticAxes(raw.axes, limits); result.views = multiViews(raw.views, limits);
    for (const view of result.views) {
        validateContract(['Correspondence', 'Contribution'].includes(view.kind) && (!view.available || result.factors >= view.minimumDimensions), 'Correspondence view kind/dimensions');
        if (view.available && view.kind === 'Correspondence') {
            validateContract(view.series.length === 2 && view.axes !== null && view.biplot === null && view.values === null && view.labels === null
                && view.displayRows !== result.multiple, 'Correspondence map facts');
            matchMatrixSeries(view.series[0], result.columns); matchMatrixSeries(view.series[1], result.rows);
        } else if (view.available) {
            const count = view.row ? result.rows.rows : result.columns.rows;
            validateContract(view.values !== null && view.values.length === count && view.labels !== null && view.labels.length === count
                && view.series.length === 0 && view.axes === null && view.biplot === null, 'Correspondence contribution facts');
        }
    }
    return result;
}

export function readComponents(json) {
    const envelopeData = envelope(json, 'beshstat.plot.components', { correspondence: 'object?', components: 'object?' });
    validateContract(envelopeData.components !== null && envelopeData.correspondence === null, 'Component profile union');
    const raw = record(envelopeData.components, { observations: 'int32', variables: 'int32', retained: 'int32', scores: 'object', loadings: 'object',
        eigen: 'array', individual: 'array', cumulative: 'array', ids: 'array?', names: 'array?', labels: 'array?', groups: 'array?', axes: 'array', views: 'array' }, 'Component display snapshot');
    const limits = budget();
    const result = { observations: raw.observations, variables: raw.variables, retained: raw.retained, scores: multiMatrix(raw.scores, limits), loadings: multiMatrix(raw.loadings, limits),
        ids: raw.ids === null ? null : integers(raw.ids, limits, 'Model row IDs'), names: multiTexts(raw.names, limits), labels: multiTexts(raw.labels, limits), groups: multiTexts(raw.groups, limits) };
    for (const key of ['eigen', 'individual', 'cumulative']) multiNumbers(result, key, raw[key], limits);
    validateContract(result.observations >= 1 && result.variables >= 1 && result.retained >= 1 && result.retained <= result.variables
        && result.scores.rows === result.observations && result.scores.columns === result.retained && result.loadings.rows === result.variables && result.loadings.columns === result.retained
        && result.eigen.length === result.variables && result.individual.length === result.eigen.length && result.cumulative.length === result.eigen.length
        && result.ids !== null && result.ids.length === result.observations && result.names !== null && result.names.length === result.variables
        && result.labels !== null && result.labels.length === result.observations && (result.groups === null || result.groups.length === result.observations), 'Component display shape');
    result.axes = semanticAxes(raw.axes, limits); result.views = multiViews(raw.views, limits);
    for (const view of result.views) {
        validateContract(!['Correspondence', 'Contribution', 'Dendrogram'].includes(view.kind) && view.available === (result.retained >= view.minimumDimensions), 'Component view kind/availability');
        if (view.available && view.kind === 'Biplot') validateContract(view.biplot !== null && view.axes !== null && view.biplot.scoreX.length === result.observations
            && view.biplot.loadingX.length === result.variables, 'Stored component biplot dimensions');
    }
    return result;
}

export function readViolinConnections(json) {
    const raw = envelope(json, 'beshstat.plot.violin-connections', { spec: 'object' }).spec;
    record(raw, { sourceVersion: 'int32', series: 'array' }, 'Violin connection specification');
    validateContract(raw.sourceVersion === 1 && raw.series.length <= 3, 'Violin version/series count');
    const limits = budget(), roles = ['mean', 'minimum', 'maximum']; let priorRole = -1;
    return { sourceVersion: raw.sourceVersion, series: raw.series.map(item => {
        record(item, { role: 'string', name: 'string?', points: 'array' }, 'Violin connection series');
        const role = roles.indexOf(item.role);
        validateContract(role > priorRole, 'Violin role/order'); priorRole = role; limits.values(item.points.length);
        let priorMissing = true;
        return { role: item.role, name: optionalText(item.name, limits), points: item.points.map((point, index) => {
            record(point, { groupOrdinal: 'int32', groupName: 'string?', groupValueType: 'string?', groupValueText: 'string?',
                sourceObservationOrdinals: 'array?', x: 'string', y: 'string?', startsSegment: 'boolean' }, 'Violin connection point');
            const result = { groupOrdinal: point.groupOrdinal, groupName: optionalText(point.groupName, limits), groupValueType: optionalText(point.groupValueType, limits),
                groupValueText: optionalText(point.groupValueText, limits), sourceObservationOrdinals: point.sourceObservationOrdinals === null ? null
                    : integers(point.sourceObservationOrdinals, limits, 'Violin source observation ordinals'), startsSegment: point.startsSegment };
            number(result, 'x', point.x); optionalNumber(result, 'y', point.y);
            validateContract(result.groupOrdinal === index && finite(result.x) && (result.y === null || finite(result.y)), 'Violin group identity/coordinate');
            if (result.sourceObservationOrdinals !== null) validateContract(result.sourceObservationOrdinals.every(value => value >= 0)
                && new Set(result.sourceObservationOrdinals).size === result.sourceObservationOrdinals.length, 'Violin source ordinal identity');
            validateContract(result.startsSegment === (index === 0 || result.y === null || priorMissing), 'Violin nullable anchor segment break');
            priorMissing = result.y === null; return result;
        }) };
    }) };
}
function distributionAxis(raw) {
    if (raw === null) return null;
    record(raw, { min: 'string', max: 'string', scale: 'string' }, 'Distribution axis');
    const axis = {}; for (const key of ['min', 'max', 'scale']) number(axis, key, raw[key]); return axis;
}
function validateDistributionAxis(axis, minimum, maximum) {
    validateContract(axis !== null && finite(axis.min) && finite(axis.max) && finite(axis.scale) && axis.scale > 0 && axis.min < axis.max
        && axis.min <= minimum && axis.max >= maximum, 'Stored distribution axis');
}
function booleans(raw, limits) {
    validateContract(Array.isArray(raw) && raw.every(value => typeof value === 'boolean'), 'Boolean metadata vector'); limits.metadata(raw.length); return [...raw];
}
function boxSeries(raw, limits) {
    record(raw, { groups: 'array', labels: 'array?', positions: 'array', axis: 'object' }, 'Stored box series'); limits.metadata(raw.groups.length);
    const series = { labels: multiTexts(raw.labels, limits), axis: distributionAxis(raw.axis) }; multiNumbers(series, 'positions', raw.positions, limits);
    series.groups = raw.groups.map(item => {
        record(item, { ordinal: 'int32', x: 'array', lowerWhisker: 'string', upperWhisker: 'string', segments: 'object', aggregate: 'object' }, 'Stored box group');
        record(item.segments, { blank: 'string', median: 'string', q3: 'string', q3Minus: 'string', medianMinus: 'string' }, 'Stored box segments');
        const a = record(item.aggregate, { n: 'int32', raw: 'array', sorted: 'array', small: 'array', large: 'array', smallFlags: 'array', largeFlags: 'array', sortedToInput: 'array',
            q1: 'string', median: 'string', q3: 'string', iqr: 'string', mean: 'string', min: 'string', max: 'string' }, 'Stored box aggregate');
        const group = { ordinal: item.ordinal, segments: {}, aggregate: { n: a.n, smallFlags: booleans(a.smallFlags, limits), largeFlags: booleans(a.largeFlags, limits),
            sortedToInput: integers(a.sortedToInput, limits, 'Stored box sorted permutation') } };
        multiNumbers(group, 'x', item.x, limits); floatsOn(group, item, ['lowerWhisker', 'upperWhisker']);
        floatsOn(group.segments, item.segments, ['blank', 'median', 'q3', 'q3Minus', 'medianMinus']);
        for (const key of ['raw', 'sorted', 'small', 'large']) multiNumbers(group.aggregate, key, a[key], limits);
        floatsOn(group.aggregate, a, ['q1', 'median', 'q3', 'iqr', 'mean', 'min', 'max']); return group;
    });
    return series;
}
function floatsOn(target, raw, keys) { for (const key of keys) number(target, key, raw[key]); }

// Grouped boxes use the same stored series representation as paired boxes.
// Derived nonfinite statistics/axes remain data; the enclosing typed artifact
// states whether the geometry is available. Nothing is recomputed here.
export function readBox(json) {
    const raw = envelope(json, 'beshstat.plot.box', { series: 'object' }).series;
    const series = boxSeries(raw, budget());
    validateContract(series.groups.length > 0 && series.labels !== null && series.labels.length === series.groups.length
        && series.positions.length === series.groups.length, 'Grouped box axes/labels');
    series.groups.forEach((group, index) => {
        const a = group.aggregate, n = a.n;
        validateContract(raw.labels[index] !== null && group.ordinal === index && series.positionsBits[index] === doubleBits(index + 1)
            && n >= 1 && n <= valuesLimit && a.raw.length === n && a.sorted.length === n
            && a.smallFlags.length === n && a.largeFlags.length === n && a.sortedToInput.length === n && group.x.length === n, 'Grouped box observation shape');
        const seen = new Set(); let prior = -Infinity;
        for (let i = 0; i < n; i++) {
            const ordinal = a.sortedToInput[i], value = a.sorted[i];
            validateContract(ordinal >= 0 && ordinal < n && !seen.has(ordinal) && a.sortedBits[i] === a.rawBits[ordinal]
                && finite(value) && value >= prior && finite(group.x[i]), 'Grouped box sorted permutation/coordinates');
            seen.add(ordinal); prior = value;
        }
        for (const [flags, outliers] of [['smallFlags', 'small'], ['largeFlags', 'large']]) {
            const bits = a.sortedBits.filter((_, i) => a[flags][i]);
            validateContract(bits.length === a[outliers + 'Bits'].length && bits.every((value, i) => value === a[outliers + 'Bits'][i]), 'Grouped box outliers/flags');
        }
    });
    return series;
}

export function readPairedDifferences(json) {
    const raw = envelope(json, 'beshstat.plot.paired-differences', { data: 'object' }).data;
    record(raw, { differences: 'array', sourceRows: 'array?', label: 'string', available: 'boolean', diagnostic: 'string', axis: 'object?', series: 'object?' }, 'Paired difference payload');
    const limits = budget(), result = { sourceRows: raw.sourceRows === null ? null : integers(raw.sourceRows, limits, 'Paired source rows'), label: text(raw.label, limits),
        available: raw.available, diagnostic: text(raw.diagnostic, limits), axis: distributionAxis(raw.axis), series: null };
    multiNumbers(result, 'differences', raw.differences, limits);
    if (!result.available) { validateContract(raw.axis === null && raw.series === null, 'Unavailable paired geometry'); return result; }
    validateContract(result.differences.length > 0 && raw.series !== null && result.axis !== null
        && (result.sourceRows === null || result.sourceRows.length === result.differences.length), 'Incomplete available paired plot');
    const series = boxSeries(raw.series, limits); result.series = series;
    validateContract(series.groups.length === 1 && series.labels !== null && series.labels.length === 1 && raw.series.labels[0].value === raw.label
        && series.positions.length === 1 && series.positionsBits[0] === '3FF0000000000000', 'Paired one-group box shape');
    const group = series.groups[0], a = group.aggregate, n = result.differences.length;
    validateContract(group.ordinal === 0 && a.n === n && a.raw.length === n && a.sorted.length === n && a.smallFlags.length === n && a.largeFlags.length === n
        && a.sortedToInput.length === n && group.x.length === n && a.rawBits.every((bits, i) => bits === result.differencesBits[i]), 'Paired observation shapes');
    const seen = new Set(); let prior = -Infinity;
    a.inputToSorted = Array(n);
    for (let i = 0; i < n; i++) {
        const ordinal = a.sortedToInput[i], value = a.sorted[i];
        validateContract(ordinal >= 0 && ordinal < n && !seen.has(ordinal) && a.sortedBits[i] === a.rawBits[ordinal] && finite(value) && value >= prior && finite(group.x[i]), 'Paired sorted values/permutation/coordinates');
        seen.add(ordinal); prior = value; a.inputToSorted[ordinal] = i;
    }
    for (const [flags, outliers] of [['smallFlags', 'small'], ['largeFlags', 'large']]) {
        const bits = a.sortedBits.filter((_, i) => a[flags][i]);
        validateContract(bits.length === a[outliers + 'Bits'].length && bits.every((value, i) => value === a[outliers + 'Bits'][i]), 'Paired outlier flags/arrays');
    }
    validateContract(['q1', 'median', 'q3', 'iqr', 'mean', 'min', 'max'].every(key => finite(a[key])) && finite(group.lowerWhisker) && finite(group.upperWhisker)
        && ['blank', 'median', 'q3', 'q3Minus', 'medianMinus'].every(key => finite(group.segments[key])), 'Paired finite stored box geometry');
    validateDistributionAxis(result.axis, Math.min(0, a.min), Math.max(0, a.max)); validateDistributionAxis(series.axis, a.min, a.max);
    return result;
}

export function readFriedmanPlot(json) {
    const raw = envelope(json, 'beshstat.plot.friedman', { spec: 'object' }).spec;
    record(raw, { sourceVersion: 'int32', available: 'boolean', diagnostic: 'string?', method: 'string?', sourceIdentity: 'string?', alpha: 'string', cd: 'string?',
        treatmentCount: 'int32', blockCount: 'int32', domainMaximum: 'string', points: 'array', groups: 'array', noWithinBlockDiscrimination: 'boolean?', hasTies: 'boolean?',
        pValueDecisionDisagreement: 'boolean', sourceStatus: 'int32' }, 'Friedman published specification');
    validateContract(raw.sourceVersion === 1 && raw.sourceStatus >= 0 && raw.sourceStatus <= 7 && raw.treatmentCount >= 0 && raw.blockCount >= 0
        && raw.points.length <= 200 && raw.groups.length <= 1024, 'Friedman shape/version/status');
    const limits = budget(); limits.values(raw.points.length); limits.metadata(raw.groups.length);
    const result = { sourceVersion: raw.sourceVersion, available: raw.available, diagnostic: optionalText(raw.diagnostic, limits), method: optionalText(raw.method, limits),
        sourceIdentity: optionalText(raw.sourceIdentity, limits), treatmentCount: raw.treatmentCount, blockCount: raw.blockCount,
        noWithinBlockDiscrimination: raw.noWithinBlockDiscrimination, hasTies: raw.hasTies, pValueDecisionDisagreement: raw.pValueDecisionDisagreement, sourceStatus: raw.sourceStatus };
    floatsOn(result, raw, ['alpha', 'domainMaximum']); optionalNumber(result, 'cd', raw.cd);
    if (result.available) validateContract(result.sourceStatus === 0 && result.treatmentCount >= 3 && result.treatmentCount <= 200 && result.blockCount >= 2 && raw.points.length === result.treatmentCount
        && finite(result.alpha) && result.alpha > 0 && result.alpha < 1 && result.cd !== null && finite(result.cd) && result.cd > 0
        && finite(result.domainMaximum) && result.domainMaximum >= result.treatmentCount, 'Available Friedman fields');
    const byId = new Map(); let priorRank = -Infinity, priorSum = -Infinity, priorOrdinal = -1;
    result.points = raw.points.map((item, index) => {
        record(item, { ordinal: 'int32', label: 'string?', meanRank: 'string', sumRank: 'string', normalizedX: 'string' }, 'Friedman rank point');
        const point = { ordinal: item.ordinal, label: optionalText(item.label, limits) }; floatsOn(point, item, ['meanRank', 'sumRank', 'normalizedX']);
        validateContract(point.ordinal >= 1 && point.ordinal <= result.treatmentCount && !byId.has(point.ordinal) && finite(point.meanRank) && point.meanRank >= 1
            && point.meanRank <= result.treatmentCount && finite(point.sumRank) && finite(point.normalizedX) && point.normalizedX >= 0 && point.normalizedX <= 1
            && finite(result.domainMaximum) && result.domainMaximum > 1 && point.meanRank >= priorRank
            && doubleBits((point.meanRank - 1) / (result.domainMaximum - 1)) === point.normalizedXBits, 'Friedman rank coordinate/identity');
        if (point.meanRank === priorRank) validateContract(point.sumRank > priorSum || (point.sumRank === priorSum && point.ordinal >= priorOrdinal), 'Friedman tied rank order');
        byId.set(point.ordinal, index); priorRank = point.meanRank; priorSum = point.sumRank; priorOrdinal = point.ordinal; return point;
    });
    result.groups = raw.groups.map((item, index) => {
        record(item, { members: 'array', leftRank: 'string', rightRank: 'string', lane: 'int32' }, 'Friedman rank group');
        const group = { members: integers(item.members, limits, 'Friedman group members'), lane: item.lane }; floatsOn(group, item, ['leftRank', 'rightRank']);
        validateContract(group.members.length >= 2 && group.members.length <= result.points.length && group.lane === index && byId.has(group.members[0]), 'Friedman group shape/lane');
        const start = byId.get(group.members[0]);
        validateContract(start + group.members.length <= result.points.length && group.members.every((id, i) => result.points[start + i].ordinal === id)
            && group.leftRankBits === result.points[start].meanRankBits && group.rightRankBits === result.points[start + group.members.length - 1].meanRankBits, 'Friedman group stored rank binding');
        return group;
    });
    return result;
}
