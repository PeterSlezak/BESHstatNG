// Opt-in data reader. This module does not register commands or load a host/runtime.
// Passive ESM imports share the existing statistical decoders. Their reverse
// imports use function bindings only; no decoder runs during module loading.
import { readCategoricalHistogram, readBox, readCochranPlot, readFriedmanPlot, readGrubbs, readKaplanMeier, readKolmogorovSmirnovPlot, readPairedDifferences, readSymmetryPlot } from './portableStatisticalContracts.mjs';
import { validateOutlierAnnotations } from './portableOutlierAnnotations.mjs';
import { validatePairedTTestOutput } from './portablePairedTTest.mjs';
import { validateSpearmanOutput } from './portableSpearman.mjs';
import { validateKendallOutput } from './portableKendall.mjs';
import { validateTheilSenOutput } from './portableTheilSen.mjs';
import { validateWilcoxonOutput } from './portableWilcoxon.mjs';
import { validateBlockedSubjects, validateFriedmanGeometry } from './portableBlockedSubjects.mjs';
import { readChartDocument } from './portableChartDocument.mjs';
const limit = 8388608;
// Raw numeric spelling belongs to its parsed container, not to the rounded Number.
// Weak references keep ignored future metadata from becoming a retained side graph.
const invalidIntegerTokens = new WeakMap();
function requireValue(ok, message) { if (!ok) throw new TypeError(message); }
function fields(value, names) {
    requireValue(value !== null && typeof value === 'object' && !Array.isArray(value) && names.every(k => Object.hasOwn(value, k)), 'Missing required record fields');
    for (const key of names) {
        canonicalIntegerMember(value, key);
        if (Array.isArray(value[key])) integerArray(value[key], 1);
    }
}
function canonicalIntegerMember(owner, key) {
    if (typeof owner[key] === 'number') {
        requireValue(!invalidIntegerTokens.get(owner)?.has(key) && Number.isInteger(owner[key]) && owner[key] >= -2147483648 && owner[key] <= 2147483647, 'Noncanonical structural integer');
    }
}
function integerArray(array, depth) {
    requireValue(depth <= 32 && array.length <= 1500000, 'Structural array limit');
    for (let index = 0; index < array.length; index++) {
        canonicalIntegerMember(array, index);
        if (Array.isArray(array[index])) integerArray(array[index], depth + 1);
        // Object members are checked only against their owning declared fields.
        // Unknown metadata inside a known record must retain its number policy.
    }
}
const hasText = value => /[^\u0009-\u000D\u0020\u0085\u00A0\u1680\u2000-\u200A\u2028\u2029\u202F\u205F\u3000]/.test(value);
function text(value) {
    requireValue(typeof value === 'string' && value.length <= limit, 'Invalid encoded text');
    const bytes = atob(value);
    requireValue(bytes.length % 2 === 0 && btoa(bytes) === value, 'Invalid UTF-16 encoding');
    let result = '';
    for (let i = 0; i < bytes.length; i += 2) result += String.fromCharCode(bytes.charCodeAt(i) | bytes.charCodeAt(i + 1) << 8);
    return result;
}
function readSurvivalArtifact(payload, geometry) {
    const fields = geometry.split(':');
    requireValue(fields.length === 4 && fields[0] === '1' && /^[01]{4}$/.test(fields[1]),
        'Invalid Kaplan-Meier presentation');
    const [displayTitle, showLegend, confidenceIntervals, stratified] = Array.from(fields[1], bit => bit === '1');
    const title = text(fields[2]), units = text(fields[3]);
    const plot = readKaplanMeier(payload);
    const { alpha, groupLabels, survivalTime, maximumTimeByGroup, censoredCountByGroup,
        survivalProbability, lowerConfidenceLimit, upperConfidenceLimit, censorMarkerTime, censorMarkerProbability } = plot;
    const groups = groupLabels?.length;
    requireValue(alpha > 0 && alpha < 1 && groups > 0 && new Set(groupLabels).size === groups
        && groupLabels.every(label => typeof label === 'string' && hasText(label)) && survivalTime?.length > 0
        && survivalTime.length % 2 === 0 && maximumTimeByGroup?.length === groups
        && censoredCountByGroup?.length === groups && censoredCountByGroup.every(count => count >= 0),
    'Invalid Kaplan-Meier group or time axes');
    const observedTimes = new Set();
    for (let index = 0; index < survivalTime.length; index += 2) {
        const time = survivalTime[index];
        requireValue(Number.isFinite(time) && time >= 0 && time === survivalTime[index + 1]
            && (index === 0 || time >= survivalTime[index - 1]), 'Invalid Kaplan-Meier step order');
        observedTimes.add(time);
    }
    requireValue(maximumTimeByGroup.every(time => observedTimes.has(time)), 'Invalid Kaplan-Meier terminal times');
    const censorRows = censoredCountByGroup.reduce((largest, count) => Math.max(largest, count), 1);
    function shape(matrix, rows) { return matrix?.rows === rows && matrix.columns === groups; }
    requireValue([survivalProbability, lowerConfidenceLimit, upperConfidenceLimit].every(m => shape(m, survivalTime.length))
        && [censorMarkerTime, censorMarkerProbability].every(m => shape(m, censorRows)), 'Invalid Kaplan-Meier matrix shape');
    const probability = value => value >= 0 && value <= 1;
    requireValue(survivalProbability.values.every(probability), 'Invalid Kaplan-Meier survival probability');
    for (let group = 0; group < groups; group++) {
        for (let censor = 0; censor < censoredCountByGroup[group]; censor++) {
            const offset = censor * groups + group, time = censorMarkerTime.values[offset];
            requireValue(observedTimes.has(time) && time <= maximumTimeByGroup[group]
                && probability(censorMarkerProbability.values[offset]), 'Invalid Kaplan-Meier censor marker');
        }
    }
    return { ...plot, presentation: { title, units, displayTitle, showLegend, confidenceIntervals, stratified } };
}
function floating(bits, width) {
    requireValue(typeof bits === 'string' && new RegExp(`^[0-9A-F]{${width * 2}}$`).test(bits), 'Invalid float bits');
    const data = new DataView(new ArrayBuffer(width));
    for (let i = 0; i < width; i++) data.setUint8(i, parseInt(bits.slice(i * 2, i * 2 + 2), 16));
    return width === 8 ? data.getFloat64(0, false) : data.getFloat32(0, false);
}
export { text as decodeContractText, floating as decodeContractBits, object as parseContract, requireValue as validateContract, fields as validateContractFields, scalar as decodeContractScalar };
function scalar(cell) {
    fields(cell, ['kind', 'data']);
    requireValue(cell && typeof cell.kind === 'string' && Object.hasOwn(cell, 'data'), 'Missing cell');
    const { kind, data } = cell;
    if (kind === 'null') { requireValue(data === null, 'Invalid null'); return { kind, value: null }; }
    if (kind === 'string') return { kind, value: text(data) };
    if (kind === 'double' || kind === 'single') return { kind, bits: data, value: floating(data, kind === 'double' ? 8 : 4) };
    if (kind === 'boolean') { requireValue(data === 'true' || data === 'false', 'Invalid Boolean'); return { kind, value: data === 'true' }; }
    const integer = { sbyte: [-128n, 127n], byte: [0n, 255n], int16: [-32768n, 32767n], uint16: [0n, 65535n], int32: [-2147483648n, 2147483647n], uint32: [0n, 4294967295n], int64: [-(1n << 63n), (1n << 63n) - 1n], uint64: [0n, (1n << 64n) - 1n] };
    if (Object.hasOwn(integer, kind)) {
        requireValue(typeof data === 'string' && /^(0|-[1-9][0-9]*|[1-9][0-9]*)$/.test(data) && data.length <= 20, 'Invalid integer');
        const value = BigInt(data), [lo, hi] = integer[kind];
        requireValue(value >= lo && value <= hi, 'Integer range');
        return { kind, value }; // BigInt retains width/range without binary64 coercion.
    }
    if (kind === 'decimal') {
        requireValue(typeof data === 'string' && /^[0-9A-F]{32}$/.test(data), 'Invalid decimal bits');
        const flags = parseInt(data.slice(24), 16);
        requireValue((flags & 0x7f00ffff) === 0 && ((flags >>> 16) & 255) <= 28, 'Invalid decimal flags');
        return { kind, bits: data }; // Decimal is retained exactly; no approximate JS Number projection.
    }
    throw new TypeError('Unsupported scalar kind');
}
function object(json, schema, versions = [1]) {
    requireValue(typeof json === 'string' && json.length <= limit && new TextEncoder().encode(json).length <= limit, 'Payload limit');
    const invalidNumbers = checkStructure(json);
    const root = JSON.parse(json);
    const annotate = (owner, children) => {
        for (const [key, child] of children) {
            if (child === false) {
                if (!invalidIntegerTokens.has(owner)) invalidIntegerTokens.set(owner, new Set());
                invalidIntegerTokens.get(owner).add(key);
            } else annotate(owner[key], child);
        }
    };
    if (invalidNumbers !== null) annotate(root, invalidNumbers);
    fields(root, ['schema', 'version', 'textEncoding']);
    requireValue(root && root.schema === schema && versions.includes(root.version) && root.textEncoding === 'utf16le-base64', 'Unsupported contract');
    return root;
}
function checkStructure(json) {
    // Validate depth/duplicates and retain noncanonical numeric locations before
    // JSON.parse can round them. Only declared numeric fields consume these flags;
    // arbitrary ordinary metadata retains the full strict JSON number grammar.
    let i = 0, nodes = 0;
    const ws = () => { while (i < json.length && /[ \t\r\n]/.test(json[i])) i++; };
    const string = () => {
        const start = i++;
        while (i < json.length) {
            if (json[i++] === '"') return JSON.parse(json.slice(start, i));
            if (json[i - 1] === '\\') i++;
        }
        throw new TypeError('Unterminated string');
    };
    const value = depth => {
        requireValue(depth <= 32 && ++nodes <= 1500000, 'Depth/node limit'); ws();
        if (json[i] === '{') {
            i++; ws(); const seen = new Set(), children = [];
            if (json[i] === '}') { i++; return null; }
            while (true) {
                requireValue(json[i] === '"', 'Object key'); const key = string();
                requireValue(key !== '__type' && !seen.has(key), 'Duplicate key or CLR type hint'); seen.add(key); ws();
                requireValue(json[i++] === ':', 'Missing colon'); const child = value(depth + 1); ws();
                if (child !== null) children.push([key, child]);
                const next = json[i++]; if (next === '}') return children.length ? children : null;
                requireValue(next === ',', 'Object separator'); ws();
            }
        }
        if (json[i] === '[') {
            i++; ws(); if (json[i] === ']') { i++; return null; }
            const children = []; let index = 0;
            while (true) {
                const child = value(depth + 1); if (child !== null) children.push([index, child]); index++;
                ws(); const next = json[i++]; if (next === ']') return children.length ? children : null;
                requireValue(next === ',', 'Array separator');
            }
        }
        if (json[i] === '"') { string(); return null; }
        const token = /^(?:true|false|null|-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?)/.exec(json.slice(i));
        requireValue(token !== null, 'Invalid JSON value'); i += token[0].length;
        if (token[0] === 'true' || token[0] === 'false' || token[0] === 'null') return null;
        // All declared numeric JSON fields are Int32. Unsigned metadata and
        // scientific scalars already have their separate exact string grammars.
        const integer = /^(?:0|-[1-9][0-9]*|[1-9][0-9]*)$/.test(token[0]) ? Number(token[0]) : NaN;
        return Number.isInteger(integer) && integer >= -2147483648 && integer <= 2147483647 ? null : false;
    };
    const invalidNumbers = value(1); ws(); requireValue(i === json.length, 'Trailing JSON');
    return invalidNumbers;
}
export function readDocument(json) {
    const root = object(json, 'beshstat.output.document', [1, 2, 3]);
    fields(root, ['artifacts']);
    requireValue((root.version === 3) === (Object.hasOwn(root, 'outlierAnnotations') || Object.hasOwn(root, 'wilcoxon')
        || Object.hasOwn(root, 'blockedSubjects') || Object.hasOwn(root, 'kendall') || Object.hasOwn(root, 'theilSen')),
        'The method witness requires document version three');
    requireValue(Array.isArray(root.artifacts) && root.artifacts.length <= 1024, 'Artifact limit');
    let cells = 0, metadata = 0, typedPlots = 0;
    const ids = new Set();
    const artifacts = root.artifacts.map(a => {
        fields(a, ['id', 'kind', 'caption', 'table', 'diagnostic', 'reference']);
        const id = text(a.id), caption = text(a.caption);
        requireValue(hasText(id) && !ids.has(id), 'Artifact identity'); ids.add(id);
        if (a.kind === 'table') {
            const t = a.table;
            fields(t, ['rows', 'columns', 'values', 'titleRows', 'headerTopRows', 'headerLeftColumns', 'footerRows', 'isResultTable', 'pvalueColumns', 'pvalueCells']);
            requireValue(t && a.diagnostic === null && a.reference === null && Number.isInteger(t.rows) && Number.isInteger(t.columns) && t.rows >= 0 && t.columns >= 0 && t.rows <= 100000 && t.columns <= 100000 && Array.isArray(t.values) && t.rows * t.columns === t.values.length && (cells += t.values.length) <= 100000, 'Table shape/limit');
            for (const k of ['titleRows', 'headerTopRows', 'headerLeftColumns', 'footerRows']) requireValue(Number.isInteger(t[k]) && t[k] >= 0, 'Table metadata');
            requireValue(t.titleRows + t.headerTopRows + t.footerRows <= t.rows && t.headerLeftColumns <= t.columns && typeof t.isResultTable === 'boolean' && Array.isArray(t.pvalueColumns) && Array.isArray(t.pvalueCells) && t.pvalueColumns.length <= 100000 && t.pvalueCells.length <= 100000 && (metadata += t.pvalueColumns.length + t.pvalueCells.length) <= 400000, 'Table annotations');
            const int32 = n => Number.isInteger(n) && n >= -2147483648 && n <= 2147483647;
            requireValue(t.pvalueColumns.every(int32) && t.pvalueCells.every(p => { fields(p, ['row', 'column']); return int32(p.row) && int32(p.column); }), 'P-value annotations');
            return { id, caption, kind: a.kind, table: { rows: t.rows, columns: t.columns, titleRows: t.titleRows, headerTopRows: t.headerTopRows, headerLeftColumns: t.headerLeftColumns, footerRows: t.footerRows, isResultTable: t.isResultTable, pvalueColumns: [...t.pvalueColumns], pvalueCells: t.pvalueCells.map(p => ({ row: p.row, column: p.column })), values: t.values.map(scalar) } };
        }
        if (a.kind === 'diagnostic') {
            const d = a.diagnostic;
            fields(d, ['severity', 'code', 'message', 'fieldPath']);
            requireValue(d && caption === '' && a.table === null && a.reference === null && (d.severity === 1 || d.severity === 2), 'Diagnostic');
            const decoded = { severity: d.severity, code: text(d.code), message: text(d.message), fieldPath: text(d.fieldPath) };
            requireValue(hasText(decoded.code) && hasText(decoded.message), 'Empty diagnostic');
            return { id, caption, kind: a.kind, diagnostic: decoded };
        }
        if (a.kind === 'plot') {
            fields(a.reference, ['key', 'purpose', 'description']);
            requireValue(a.reference && a.table === null && a.diagnostic === null, 'Plot reference');
            const reference = { key: text(a.reference.key), purpose: text(a.reference.purpose), description: text(a.reference.description) };
            requireValue(hasText(reference.key) && hasText(reference.purpose), 'Empty plot reference');
            if (Object.hasOwn(a.reference, 'data') && a.reference.data !== null) {
                requireValue(root.version > 1, 'Typed plot data requires a typed document version');
                const raw = a.reference.data;
                fields(raw, ['version', 'kind', 'payload', 'geometry', 'available', 'diagnostic', 'sources']);
                requireValue(raw.version === 1 && typeof raw.kind === 'string' && typeof raw.available === 'boolean'
                    && Array.isArray(raw.sources) && raw.sources.length <= 100000 && (metadata += raw.sources.length) <= 400000, 'Typed plot data shape/version');
                const data = { version: raw.version, kind: raw.kind, payload: text(raw.payload), geometryPayload: text(raw.geometry),
                    available: raw.available, diagnostic: text(raw.diagnostic) };
                let ksGroup = -1;
                if (data.kind === 'box') {
                    data.boxPlot = readBox(data.payload);
                    const box = data.boxPlot, axis = box.axis;
                    // Representation checks of stored coordinates, not new box statistics.
                    const available = [axis.min, axis.max, axis.scale].every(Number.isFinite) && axis.min < axis.max && axis.scale > 0
                        && box.groups.every(g => [g.aggregate.q1, g.aggregate.median, g.aggregate.q3, g.aggregate.mean, g.lowerWhisker, g.upperWhisker].every(Number.isFinite));
                    requireValue(data.geometryPayload === '' && data.available === available && data.diagnostic === (available ? ''
                        : 'Box plot geometry is not representable; complete stored statistics and observations remain available.'), 'Invalid box geometry state');
                } else if (data.kind === 'comparison') {
                    data.comparisonData = readMcp(data.payload);
                    data.scatterGeometry = readPlot(data.geometryPayload);
                    validateComparisonCorrespondence(data.comparisonData, data.scatterGeometry, data.available);
                } else if (data.kind === 'prepared-xy' || data.kind === 'prepared-categorical') {
                    const document = readChartDocument([data.payload]);
                    const [chart] = document.charts;
                    const kind = data.kind === 'prepared-xy' ? 'XY' : 'Categorical';
                    requireValue(document.id === id && document.charts.length === 1 && chart.id === id &&
                        chart.artifactId === id && chart.referenceKey === reference.key && chart.kind === kind &&
                        data.available === (chart.availability === 'Available') && data.diagnostic === chart.diagnostic &&
                        data.geometryPayload === '' && raw.sources.length === 0, 'Invalid prepared ' + kind + ' chart envelope');
                    data.chart = chart;
                } else if (data.kind === 'prepared-distribution') {
                    const chartDocument = readChartDocument([data.payload]);
                    const [chart] = chartDocument.charts;
                    requireValue(chartDocument.id === id && chartDocument.charts.length === 1 && chart.id === id &&
                        chart.artifactId === id && chart.referenceKey === reference.key && chart.availability === 'Available' &&
                        data.available && data.diagnostic === '' && raw.sources.length === 0 &&
                        ['histogram', 'categorical-histogram', 'category-frequencies', 'mann-whitney-comparative-histogram', 'violin-plot', 'grouped-box'].includes(reference.key),
                        'Invalid distribution plot identity');
                    data.chart = chart;
                    if (['categorical-histogram', 'mann-whitney-comparative-histogram'].includes(reference.key)) {
                        const histogram = readCategoricalHistogram(data.geometryPayload);
                        const edges = histogram.partition?.edges ?? Array.from({ length: histogram.midpoints.length + 1 },
                            (_, i) => i === histogram.midpoints.length ? histogram.maximum : histogram.minimum + i * histogram.width);
                        const { plotType, orientation } = histogram.options;
                        const baseline = edges.slice(1).map(() => 0);
                        requireValue(chart.series.length === histogram.series.length, 'Distribution group count');
                        chart.series.forEach((s, group) => {
                            const expected = histogram.series[group];
                            const sign = plotType === 'comparative' && group === (orientation === 'horizontal' ? 0 : 1) ? -1 : 1;
                            requireValue(s.connection === 'HistogramBins' && s.points.length === 2 * expected.plotValues.length,
                                'Distribution bin alignment');
                            expected.plotValues.forEach((value, i) => {
                                const lower = plotType === 'stacked-bar' ? baseline[i] : null;
                                const height = lower === null ? sign * value : lower + value;
                                const a = s.points[i * 2], b = s.points[i * 2 + 1];
                                requireValue(a.x === edges[i] && b.x === edges[i + 1] && a.y === height &&
                                    b.y === height && a.lower === lower && b.lower === lower, 'Distribution bin value mismatch');
                                if (lower !== null) baseline[i] = height;
                            });
                        });
                        data.histogram = histogram;
                    } else if (reference.key === 'grouped-box') {
                        const box = readBox(data.geometryPayload);
                        requireValue(chart.xAxis.scale === 'GroupPositions' && box.labels.length === chart.xAxis.categories.length &&
                            box.labels.every((label, index) => label === chart.xAxis.categories[index].text), 'Prepared box group mismatch');
                        data.boxPlot = box;
                    } else requireValue(data.geometryPayload === '', 'Unexpected distribution auxiliary data');
                } else if (data.kind === 'kaplan-meier') {
                    requireValue(id === 'plot-kaplan-meier' && reference.key === 'kaplan-meier'
                        && data.available && data.diagnostic === '' && raw.sources.length === 0,
                    'Inconsistent Kaplan-Meier plot identity or availability');
                    data.kaplanMeier = readSurvivalArtifact(data.payload, data.geometryPayload);
                } else if (data.kind === 'regression-scatter') {
                    const plot = readPlot(data.payload);
                    data.scatterGeometry = plot;
                    requireValue(['regression-observed-fitted', 'regression-residual-fitted',
                        'regression-weighted-residual-fitted', 'regression-influence', 'regression-probability'].includes(plot.key)
                        && id === 'plot-' + plot.key && reference.key === plot.key && !plot.logarithmic
                        && data.geometryPayload === '' && plot.available === data.available && plot.diagnostic === data.diagnostic,
                    'Invalid regression plot identity or availability');
                    const markers = plot.series.filter(item => item.markers);
                    requireValue(markers.every(item => !item.connect && item.labels.length === item.x.length) &&
                        raw.sources.length === markers.reduce((count, item) => count + item.x.length, 0) &&
                        raw.sources.length <= 3000, 'Invalid regression point map');
                    const lines = plot.series.filter(item => !item.markers);
                    requireValue(lines.length === (plot.available && ['regression-residual-fitted', 'regression-weighted-residual-fitted'].includes(plot.key) ? 1 : 0),
                        'Invalid regression reference count');
                    if (lines.length) {
                        const line = lines[0];
                        requireValue(line === plot.series.at(-1) && line.name === 'Zero residual reference' && line.connect
                            && line.dashed && line.labels.length === 0 && line.x.length === 2 && line.x[0] === plot.xmin
                            && line.x[1] === plot.xmax && line.y.every(v => v === 0), 'Invalid zero-residual reference');
                    }
                } else if (data.kind === 'theil-sen-scatter') {
                    const plot = readPlot(data.payload);
                    data.scatterGeometry = plot;
                    requireValue(plot.key === 'theil-sen-fit' && id === 'plot-' + plot.key && reference.key === plot.key
                        && data.geometryPayload === '' && plot.available && data.available
                        && plot.diagnostic === '' && data.diagnostic === '' && raw.sources.length === 0,
                    'Inconsistent Theil-Sen plot identity or availability');
                } else if (data.kind === 'agreement-scatter') {
                    const plot = readPlot(data.payload);
                    data.scatterGeometry = plot;
                    requireValue(['passing-bablok-fit', 'deming-fit', 'bland-altman-limits', 'lin-concordance'].includes(plot.key)
                        && id === 'plot-' + plot.key && reference.key === plot.key
                        && data.geometryPayload === '' && plot.available === data.available
                        && plot.diagnostic === data.diagnostic && raw.sources.length === 0, 'Inconsistent agreement plot identity or availability');
                    if (plot.available && plot.key === 'bland-altman-limits') {
                        requireValue(!plot.logarithmic && plot.series.length >= 4 && plot.series.length <= 14
                            && new Set(plot.series.map(series => series.name)).size === plot.series.length
                            && plot.series[0].markers, 'Invalid Bland–Altman axes or series');
                        for (const series of plot.series) {
                            if (series.markers)
                                requireValue(!series.connect && ['Observed pairs', 'Subject means'].includes(series.name)
                                    && series.labels.length === series.x.length && series.labels.every(label => label?.trim())
                                    && new Set(series.labels).size === series.labels.length, 'Invalid Bland–Altman point sources');
                            else
                                requireValue(series.connect && series.x.length === 2 && series.labels.length === 0,
                                    'Invalid Bland–Altman reference series');
                        }
                    } else if (plot.available && plot.key === 'lin-concordance') {
                        const [observed, identity] = plot.series;
                        requireValue(plot.series.length === 2 && !plot.logarithmic
                            && plot.xmin === plot.ymin && plot.xmax === plot.ymax && plot.xmajor === plot.ymajor
                            && observed.name === 'Observed pairs' && observed.markers && !observed.connect
                            && observed.labels.length === observed.x.length && observed.labels.every(label => label?.trim())
                            && new Set(observed.labels).size === observed.labels.length
                            && identity.name === 'Identity reference (y = x)' && !identity.markers && identity.connect && identity.dashed
                            && identity.x.length === 2 && !identity.labels.length
                            && identity.x.every((x, i) => x === identity.y[i]), 'Invalid concordance scatter series');
                    } else if (plot.available) {
                        requireValue(!plot.logarithmic && plot.series.length === 3, 'Invalid agreement regression axes or series');
                        const [observations, fitted, identity] = plot.series;
                        requireValue(observations.markers && !observations.connect && observations.labels.length === observations.x.length
                            && new Set(observations.labels).size === observations.labels.length && observations.labels.every(label => label?.trim())
                            && !fitted.markers && fitted.connect && fitted.x.length === 2
                            && !identity.markers && identity.connect && identity.dashed && identity.x.length === 2
                            && fitted.x.every((x, i) => x === identity.x[i] && x === identity.y[i]),
                            'Invalid agreement regression observation, fit or identity series');
                    }
                } else if (data.kind === 'categorical-scatter') {
                    const plot = readPlot(data.payload);
                    data.scatterGeometry = plot;
                    const ratio = ['odds-ratio', 'risk-ratio'].includes(plot.key);
                    const ordinal = ['ordinal.tau-b', 'ordinal.tau-c', 'ordinal.gamma', 'ordinal.somers'].includes(plot.key);
                    requireValue((ratio || ordinal) && id === 'plot-' + plot.key && reference.key === plot.key
                        && data.geometryPayload === '' && plot.available === data.available
                        && plot.diagnostic === data.diagnostic && raw.sources.length === 0, 'Inconsistent categorical plot identity or availability');
                    if (plot.available) requireValue(plot.logarithmic === ratio && (!ordinal || (plot.xmin <= -1 && plot.xmax >= 1))
                        && plot.series.some(line => line.dashed && line.connect && line.x.length > 1
                            && line.x.every(value => value === (ratio ? 1 : 0))), 'Inconsistent categorical plot axis or null reference');
                } else if (data.kind === 'ks') {
                    data.ksPlot = readKolmogorovSmirnovPlot(data.payload);
                    requireValue(data.geometryPayload === '' && data.ksPlot.available === data.available
                        && data.ksPlot.diagnostic === data.diagnostic, 'Inconsistent KS geometry state');
                    const prefix = 'plot-ks-group-';
                    if (id.startsWith(prefix)) {
                        const ordinalText = id.slice(prefix.length), ordinal = Number(ordinalText);
                        requireValue(Number.isInteger(ordinal) && ordinal > 0 && ordinal <= 2147483647
                            && String(ordinal) === ordinalText && id === 'plot-ks-' + data.ksPlot.groupId, 'Inconsistent KS plot group identity');
                        ksGroup = ordinal - 1;
                    }
                } else if (data.kind === 'cochran') {
                    data.cochranPlot = readCochranPlot(data.payload);
                    requireValue(data.geometryPayload === '' && data.cochranPlot.available === data.available
                        && data.cochranPlot.diagnostic === data.diagnostic, 'Inconsistent Cochran geometry state');
                } else if (data.kind === 'friedman') {
                    data.friedmanPlot = readFriedmanPlot(data.payload);
                    requireValue(['plot-friedman-mean-rank', 'plot-friedman-critical-difference'].includes(id)
                        && reference.key === id.slice(5) && data.geometryPayload === ''
                        && raw.sources.length === 0, 'Inconsistent Friedman geometry state');
                    validateFriedmanGeometry(data.friedmanPlot, data.available, data.diagnostic);
                } else if (data.kind === 'symmetry') {
                    data.symmetryPlot = readSymmetryPlot(data.payload);
                    const symmetry = data.symmetryPlot;
                    requireValue(id === 'plot-symmetry-' + symmetry.groupId && data.geometryPayload === ''
                        && symmetry.available === data.available && symmetry.diagnostic === data.diagnostic && raw.sources.length === 0,
                    'Inconsistent symmetry geometry, source map or group identity');
                } else if (data.kind === 'paired-differences') {
                    data.pairedDifferences = readPairedDifferences(data.payload);
                    requireValue(id === 'plot-paired-differences' && data.geometryPayload === ''
                        && data.pairedDifferences.available === data.available
                        && data.pairedDifferences.diagnostic === data.diagnostic && raw.sources.length === 0,
                    'Inconsistent paired geometry or artifact identity');
                } else if (data.kind === 'grubbs') {
                    data.grubbsPlot = readGrubbs(data.payload);
                    const prefix = 'plot-grubbs-group-';
                    const ordinalText = id.slice(prefix.length), ordinal = Number(ordinalText);
                    const spec = data.grubbsPlot;
                    requireValue(id.startsWith(prefix) && Number.isInteger(ordinal) && ordinal > 0 && ordinal <= 2147483647
                        && String(ordinal) === ordinalText && spec.plot.key === 'grubbs:group-' + ordinalText
                        && data.geometryPayload === '' && spec.available === data.available && spec.diagnostic === data.diagnostic
                        && raw.sources.length === 0 && spec.result !== null, 'Inconsistent Grubbs geometry or group identity');
                    const admitted = new Set();
                    for (const source of spec.sources) {
                        requireValue(source !== null && source.groupIndex === ordinal - 1
                            && source.observationIndex >= 0 && source.observationIndex < spec.result.n
                            && source.selectedRow >= 0 && source.selectedColumn >= 0 && source.worksheetRow >= 0 && source.worksheetColumn >= 0
                            && !admitted.has(source.observationIndex), 'Invalid Grubbs document source identity');
                        admitted.add(source.observationIndex);
                    }
                } else throw new TypeError('Unknown supplementary plot data kind');
                const seen = new Set();
                data.sources = raw.sources.map(source => {
                    const coordinates = ['group', 'observation', 'selectedRow', 'selectedColumn', 'worksheetRow', 'worksheetColumn'];
                    fields(source, [...coordinates, 'workbookId', 'worksheetId', 'worksheetName', 'address']);
                    requireValue(coordinates.every(k => Number.isInteger(source[k]) && source[k] >= 0), 'Invalid plot source coordinates');
                    const identity = `${source.group}:${source.observation}`;
                    requireValue(!seen.has(identity), 'Ambiguous plot source identity'); seen.add(identity);
                    if (data.boxPlot) requireValue(source.group < data.boxPlot.groups.length
                        && source.observation < data.boxPlot.groups[source.group].aggregate.n, 'Plot source outside admitted box groups');
                    if (data.ksPlot) requireValue(source.group === ksGroup && source.observation < (data.ksPlot.statistic?.n ?? 0),
                        'Plot source outside the stored KS group or admitted sample');
                    return { groupIndex: source.group, observationIndex: source.observation,
                        selectedRow: source.selectedRow, selectedColumn: source.selectedColumn,
                        worksheetRow: source.worksheetRow, worksheetColumn: source.worksheetColumn,
                        workbookId: text(source.workbookId), worksheetId: text(source.worksheetId),
                        worksheetName: text(source.worksheetName), address: text(source.address) };
                });
                reference.data = data; typedPlots++;
            }
            return { id, caption, kind: a.kind, reference };
        }
        throw new TypeError('Unsupported artifact');
    });
    requireValue(root.version !== 2 || typedPlots > 0, 'Document version two requires typed plot data');
    validateOutlierAnnotations(artifacts, root.outlierAnnotations);
    validateSymmetryOutput(artifacts);
    validateRegressionDiagnosticOutput(artifacts);
    validateCochranOutput(artifacts);
    const paired = validatePairedTTestOutput(artifacts, root.pairedTTest, Object.hasOwn(root, 'outlierAnnotations'));
    if (paired !== null) Object.defineProperty(artifacts, 'pairedTTest', { value: paired });
    const spearman = validateSpearmanOutput(artifacts, root.spearman, paired !== null || Object.hasOwn(root, 'outlierAnnotations'));
    if (spearman !== null) Object.defineProperty(artifacts, 'spearman', { value: spearman });
    const wilcoxon = validateWilcoxonOutput(artifacts, root.wilcoxon, paired !== null || spearman !== null || Object.hasOwn(root, 'outlierAnnotations'));
    if (wilcoxon !== null) Object.defineProperty(artifacts, 'wilcoxon', { value: wilcoxon });
    const blockedSubjects = validateBlockedSubjects(artifacts, root.blockedSubjects,
        paired !== null || spearman !== null || wilcoxon !== null || Object.hasOwn(root, 'outlierAnnotations'));
    if (blockedSubjects !== null) Object.defineProperty(artifacts, 'blockedSubjects', { value: blockedSubjects });
    const hasOtherWitness = paired !== null || spearman !== null || wilcoxon !== null || blockedSubjects !== null
        || Object.hasOwn(root, 'outlierAnnotations');
    const kendall = validateKendallOutput(artifacts, root.kendall, hasOtherWitness || Object.hasOwn(root, 'theilSen'));
    if (kendall !== null) Object.defineProperty(artifacts, 'kendall', { value: kendall });
    const theilSen = validateTheilSenOutput(artifacts, root.theilSen, hasOtherWitness || kendall !== null);
    if (theilSen !== null) Object.defineProperty(artifacts, 'theilSen', { value: theilSen });
    validateCategoricalOutput(artifacts);
    validateAgreementOutput(artifacts);
    validateSampleSizeOutput(artifacts);
    return artifacts;
}

function validateRegressionDiagnosticOutput(artifacts) {
    const plots = artifacts.filter(item => item.reference?.data?.kind === 'regression-scatter');
    if (!plots.length) return;
    const table = artifacts.find(item => item.id === 'table-regression-diagnostic-rows')?.table;
    requireValue(table?.headerTopRows === 1 && table.titleRows === 0 && table.footerRows === 0 &&
        table.rows > 1 && table.columns >= 4, 'Regression plots require their fitted-observation table');
    const at = (row, column) => {
        const cell = table.values[row * table.columns + column];
        return cell?.kind === 'int32' ? Number(cell.value) : cell?.value;
    };
    const headers = table.values.slice(0, table.columns).map(cell => cell.value);
    requireValue(headers[0] === 'Source row' && headers[1] === 'Selected row' && headers[2] === 'Fit position'
        && headers.every(hasText) && new Set(headers).size === headers.length, 'Invalid fitted-observation table headings');
    const indexed = new Set();
    const observations = Array.from({ length: table.rows - 1 }, (_, index) => index + 1);
    for (const row of observations) {
        const physical = at(row, 0), selected = at(row, 1), fit = at(row, 2);
        requireValue([physical, selected, fit].every(Number.isInteger) && physical > 0 &&
            selected > (row > 1 ? at(row - 1, 1) : 0) && fit > 0 && fit < table.rows && !indexed.has(fit),
        'Invalid fitted-observation row identity');
        indexed.add(fit);
    }
    const probability = 'Class probability | ';
    for (const artifact of plots) {
        const { scatterGeometry: plot, sources } = artifact.reference.data;
        if (!plot.available) continue;
        const categories = plot.key === 'regression-probability';
        const x = headers.indexOf(categories ? 'Source row' : plot.key === 'regression-influence' ? 'Leverage' : 'Fitted response');
        const yCols = categories ? headers.map((header, i) => header.startsWith(probability) ? i : -1).filter(i => i >= 0)
            : [headers.indexOf(plot.key === 'regression-influence' ? 'Cook distance'
                : plot.key === 'regression-residual-fitted' ? 'Response residual'
                : plot.key === 'regression-weighted-residual-fitted' ? 'Weighted residual (√weight × response residual)' : 'Observed response')];
        const series = plot.series.filter(item => item.markers);
        requireValue(x >= 0 && yCols.length > 0 && yCols.every(col => col >= 0) && series.length > 0 &&
            (categories ? plot.ymin === 0 && plot.ymax === 1 : series.length === 1), 'Invalid regression axes or series');
        let group = 0, index = 0;
        for (const y of yCols) {
            const admitted = observations.filter(row => Number.isFinite(at(row, x)) && Number.isFinite(at(row, y)));
            if (!admitted.length) continue;
            const item = series[group];
            requireValue(item?.name === (categories ? headers[y].slice(probability.length) : headers[y])
                && item.x.length === admitted.length, 'Unexpected regression series or omission');
            for (const [i, row] of admitted.entries()) {
                const source = sources[index++];
                requireValue(source?.groupIndex === group && source.observationIndex === at(row, 2) - 1
                    && (source.worksheetRow || source.selectedRow) === at(row, 0) && source.selectedRow === at(row, 1)
                    && item.x[i] === at(row, x) && item.y[i] === at(row, y),
                'Plotted regression values do not match their source row');
            }
            group++;
        }
        requireValue(group === series.length && index === sources.length, 'Unexpected observations in regression plot');
    }
}

function validateSampleSizeOutput(artifacts) {
    if (!artifacts.some(artifact => artifact.id.startsWith('table-sample-size.'))) return;
    requireValue(artifacts.length === 2 && artifacts.every(({ kind }) => kind === 'table'),
        'Sample size output requires its two tables');
    const [inputs, results] = artifacts.map(item => item.table);
    requireValue([inputs, results].every(t => t.columns === 3 && !t.pvalueColumns.length && !t.pvalueCells.length)
        && inputs.rows >= 4 && results.rows >= 3, 'Unexpected scalar planning table shape or probability roles');
    const at = (table, row, column) => table.values[row * table.columns + column]?.value;
    const rowMatches = (table, row, label, value, unit) =>
        at(table, row, 0) === label && at(table, row, 1) === value && at(table, row, 2) === unit;
    const variant = at(inputs, 1, 1);
    const families = new Map([
        ['PairedTTest', 'paired-t-test'],
        ['UnpairedTTest', 'unpaired-t-test'], ['NonInferiorityUnpairedTTest', 'unpaired-t-test'],
        ['EquivalenceUnpairedTTest', 'unpaired-t-test'],
        ['SingleProportion', 'single-proportion'],
        ['IndependentProportions', 'independent-proportions'],
        ['NonInferiorityIndependentProportions', 'independent-proportions'],
        ['EquivalenceIndependentProportions', 'independent-proportions'],
        ['LogRankSampleSize', 'log-rank'],
        ['CoxEventCountBinaryCovariate', 'cox-regression'], ['CoxEventCountContinuousCovariate', 'cox-regression'],
        ['IccHypothesisTestSampleSize', 'icc'], ['BlandAltmanLoASampleSize', 'bland-altman']
    ]);
    const family = families.get(variant);
    requireValue(family && artifacts.every(({ id }, index) => id === `table-sample-size.${family}-${index}`),
        'The sizing tables disagree on their public family or variant');
    requireValue(rowMatches(inputs, 0, 'Parameter', 'Value', 'Unit') && rowMatches(results, 0, 'Result', 'Value', 'Unit')
        && rowMatches(inputs, 1, 'Variant', variant, 'Planning method') && rowMatches(results, 1, 'Variant', variant, 'Planning method'),
        'Invalid sizing table headings');
    if (['log-rank', 'cox-regression', 'icc', 'bland-altman'].includes(family)) {
        validateAdvancedSizing(inputs, results, family, variant);
        return;
    }
    const equivalence = variant.startsWith('Equivalence');
    const oneSided = equivalence || variant.startsWith('NonInferiority');
    const alpha = at(inputs, 2, 1), power = at(inputs, 3, 1);
    const inBounds = value => Number.isFinite(value) && value >= .001 && value <= .999;
    requireValue(inBounds(alpha) && inBounds(power)
        && (family !== 'unpaired-t-test' || !oneSided || alpha < .5)
        && rowMatches(inputs, 2, 'Alpha', alpha, oneSided ? 'One-sided' : 'Two-sided')
        && rowMatches(inputs, 3, equivalence ? 'Target power per component' : 'Target power', power, 'Probability'),
        'Invalid alpha or target-power row');
    const positive = n => n > 0;
    const openUnit = n => n > 0 && n < 1;
    const measurement = 'Measurement scale';
    const difference = ['Planned experimental minus control difference', measurement, n => oneSided || n !== 0];
    const margin = ['Absolute margin', measurement, positive];
    const ratio = ['Control / experimental allocation ratio', 'Control / experimental allocation ratio', positive];
    const sd = ['Standard deviation', measurement, positive];
    let fields;
    if (family === 'paired-t-test') fields = [['Expected mean paired difference', measurement, n => n !== 0],
        ['Standard deviation of paired differences', measurement, positive]];
    if (family === 'unpaired-t-test') fields = oneSided ? [difference, margin, sd, ratio] : [difference, sd, ratio];
    if (family === 'single-proportion') fields = [['Planned proportion', 'Fraction', openUnit], ['Null proportion', 'Fraction', openUnit]];
    if (family === 'independent-proportions') {
        fields = [['Planned control proportion', 'Fraction', openUnit], ['Planned experimental proportion', 'Fraction', openUnit]];
        if (oneSided) fields.push(['Absolute margin', 'Fraction', positive]);
        fields.push(ratio);
    }
    requireValue(inputs.rows === fields.length + 4 && fields.every(([label, unit, accepts], index) => {
        const value = at(inputs, index + 4, 1);
        return Number.isFinite(value) && accepts(value) && rowMatches(inputs, index + 4, label, value, unit);
    }), 'Invalid sizing parameter name, unit or value');
    const first = at(inputs, 4, 1), second = at(inputs, 5, 1);
    if (family === 'single-proportion') requireValue(first !== second, 'Planned and null proportions must differ');
    if (family === 'unpaired-t-test' && oneSided) {
        requireValue(first > -second && (!equivalence || first < second), 'Expected difference must lie inside the selected t margin');
    }
    if (family === 'independent-proportions') {
        const distance = second - first;
        const margin = at(inputs, 6, 1);
        requireValue(oneSided ? distance > -margin && openUnit(first - margin)
            && (!equivalence || (distance < margin && openUnit(second - margin))) : distance !== 0,
            'Invalid expected proportion difference or selected margin');
    }

    let row = 2;
    const count = (label, unit) => {
        const value = at(results, row, 1);
        requireValue(typeof value === 'bigint' && value > 0n && rowMatches(results, row, label, value, unit), 'Invalid sizing count or unit');
        row++;
        return value;
    };
    const counts = (prefix = '') => [
        count(prefix ? `${prefix} · control subjects` : 'Required control subjects', 'Control subjects'),
        count(prefix ? `${prefix} · experimental subjects` : 'Required experimental subjects', 'Experimental subjects')
    ];
    const definedT = ([control, experimental]) => {
        const allocation = at(inputs, inputs.rows - 1, 1);
        const total = control + experimental;
        requireValue(total > 2n && total <= 2147483647n
            && Number(control) === Math.floor(Number(experimental) * allocation),
        'Unpaired t sizing requires an estimable design and the reported control allocation');
    };
    const maximum = (lower, upper, final) => requireValue(final.every((value, i) =>
        value === (lower[i] >= upper[i] ? lower[i] : upper[i])), 'Equivalence counts must retain the larger component for each arm');
    let totals = [];
    let expectedBound;
    if (family === 'paired-t-test') requireValue(count('Required complete pairs', 'Pairs') >= 2n, 'Paired t sizing requires positive degrees of freedom');
    if (family === 'single-proportion') count('Required subjects', 'Subjects');
    if (family === 'unpaired-t-test') {
        let lower, upper;
        if (equivalence) {
            lower = counts('Lower bound');
            upper = counts('Upper bound');
            definedT(lower);
            definedT(upper);
        }
        const arms = counts();
        definedT(arms);
        if (equivalence) {
            maximum(lower, upper, arms);
            expectedBound = arms.every((value, i) => value === lower[i]) ? 'Lower bound' : 'Upper bound';
        }
        totals = [['Required total', arms]];
    }
    if (family === 'independent-proportions') {
        let lowerPlain, lowerCorrected, upperPlain, upperCorrected;
        if (equivalence) {
            lowerPlain = counts('Lower bound · Without continuity correction');
            lowerCorrected = counts('Lower bound · With continuity correction');
            upperPlain = counts('Upper bound · Without continuity correction');
            upperCorrected = counts('Upper bound · With continuity correction');
        }
        const plain = counts('Without continuity correction');
        const corrected = counts('With continuity correction');
        if (equivalence) {
            maximum(lowerPlain, upperPlain, plain);
            maximum(lowerCorrected, upperCorrected, corrected);
            expectedBound = lowerCorrected[0] + lowerCorrected[1] >= upperCorrected[0] + upperCorrected[1]
                ? 'Lower bound' : 'Upper bound';
        }
        totals = [['Total without continuity correction', plain], ['Total with continuity correction', corrected]];
    }
    if (equivalence) {
        requireValue(rowMatches(results, row, 'Driving bound', expectedBound, 'Component'),
            'Invalid equivalence component');
        row++;
    }
    for (const [label, [control, experimental]] of totals) {
        requireValue(count(label, 'Subjects') === control + experimental, 'Sizing total disagrees with the reported integer allocation');
    }
    requireValue(row === results.rows, 'Unexpected sizing result rows');
}

function validateAdvancedSizing(inputs, results, family, variant) {
    const cell = (table, row) => table.values[row * table.columns + 1];
    const validRow = (table, row, label, unit, kind, accepts) => {
        const entry = cell(table, row);
        requireValue(table.values[row * table.columns]?.value === label
            && table.values[row * table.columns + 2]?.value === unit && entry?.kind === kind
            && accepts(entry.value), 'Invalid advanced sizing row, value or unit');
        return entry.value;
    };
    const number = test => value => Number.isFinite(value) && test(value);
    const positive = number(value => value > 0);
    const fraction = number(value => value > 0 && value < 1);
    const zeroAllowed = number(value => value >= 0 && value < 1);
    const probability = number(value => value >= .001 && value <= .999);
    const precision = family === 'bland-altman';
    const survival = family === 'log-rank' || family === 'cox-regression';
    const alpha = validRow(inputs, 2, 'Alpha', precision ? 'Two-sided LoA precision confidence interval'
        : family === 'icc' ? 'One-sided' : 'Two-sided', 'double', probability);
    const power = precision ? null : validRow(inputs, 3, 'Target power', 'Probability', 'double', probability);
    if (survival) {
        const beta = 1 - power;
        const tail = alpha / 2;
        const gap = beta >= .5 ? (1 - beta) - tail : (.5 - tail) + (.5 - beta);
        let admissible = gap > 0;
        if (beta === 1 - tail) {
            // These bounded probabilities have ordinary decimal notation. Resolve the
            // rounded beta boundary on their shortest decimal representations.
            const parts = value => {
                const [whole, fraction = ''] = String(value).split('.');
                return { digits: BigInt(whole + fraction), scale: fraction.length };
            };
            const a = parts(alpha), b = parts(beta);
            const scale = Math.max(a.scale, b.scale);
            const scaled = part => part.digits * 10n ** BigInt(scale - part.scale);
            admissible = scaled(a) + 2n * scaled(b) < 2n * 10n ** BigInt(scale);
        }
        requireValue(admissible, 'Target power must exceed half of alpha');
    }
    let i = precision ? 3 : 4, r = 2;
    const parameter = (label, unit, test, kind = 'double') => validRow(inputs, i++, label, unit, kind, test);
    const optional = (label, unit, test) => cell(inputs, i)?.kind === 'null'
        ? parameter(label, unit, n => n === null, 'null') : parameter(label, unit, test);
    const result = (label, unit, test, kind = 'double') => validRow(results, r++, label, unit, kind, test);
    const count = (label, unit, min = 1n, max = 2147483647n) =>
        Number(result(label, unit, value => value >= min && value <= max, 'int32'));
    const matches = (label, unit, expected) => result(label, unit, n => n === expected);
    const unavailable = (label, unit) => result(label, unit, n => n === null, 'null');
    const scaleUnavailable = (label, unit) => result(label, unit, value => value === 'Unavailable at this numeric scale', 'string');
    const hazard = number(n => n > 0 && n !== 1);
    const hazardLabel = 'Hazard ratio (experimental / control)';
    const ratio = 'Control / experimental allocation ratio';
    if (family === 'log-rank') {
        parameter(hazardLabel, 'Hazard ratio', hazard);
        const pc = parameter('Planned control event proportion', 'Fraction', fraction);
        const pe = parameter('Planned experimental event proportion', 'Fraction', fraction);
        const kappa = parameter(ratio, ratio, positive);
        const events = count('Required events', 'Events');
        const control = count('Required control subjects', 'Control subjects');
        const experimental = count('Required experimental subjects', 'Experimental subjects');
        const total = count('Required total', 'Subjects');
        const shareC = kappa / (1 + kappa), shareE = 1 / (1 + kappa);
        const average = shareC * pc + shareE * pe;
        matches('Planned control allocation fraction', 'Planned fraction', shareC);
        matches('Planned experimental allocation fraction', 'Planned fraction', shareE);
        matches('Weighted planned event fraction', 'Fraction', average);
        const initial = count('Initial enrollment', 'Subjects');
        const initialExperimental = Math.ceil(initial / (1 + kappa));
        requireValue(initial === Math.ceil(events / average) && experimental >= initialExperimental
            && experimental <= initialExperimental + 3 && control === Math.ceil(experimental * kappa) && total === control + experimental,
        'Inconsistent log-rank enrollment or allocation');
    } else if (family === 'cox-regression') {
        const binary = variant === 'CoxEventCountBinaryCovariate';
        const hr = parameter(binary ? hazardLabel : 'Hazard ratio per unit', 'Hazard ratio', hazard);
        const scale = binary ? parameter(ratio, ratio, positive)
            : parameter('Covariate standard deviation', 'Measurement scale', positive);
        const r2 = optional('R squared with other covariates', 'Fraction', zeroAllowed) ?? 0;
        const eventFraction = optional('Overall event proportion', 'Fraction', fraction);
        const events = count('Required events', 'Events');
        if (eventFraction === null) {
            unavailable('Estimated enrollment', 'Subjects');
            unavailable('Overall event proportion', 'Fraction');
        } else {
            requireValue(count('Estimated enrollment', 'Subjects') === Math.ceil(events / eventFraction), 'Inconsistent Cox enrollment');
            matches('Overall event proportion', 'Fraction', eventFraction);
        }
        const logHr = Math.log(hr);
        result('Log hazard ratio', 'Log hazard ratio',
            n => Number.isFinite(n) && Math.abs(n - logHr) <= 4 * Number.EPSILON * Math.abs(logHr));
        const variance = binary ? (scale / (1 + scale)) * (1 / (1 + scale)) : scale * scale;
        if (!binary && !positive(variance)) scaleUnavailable('Covariate variance before R² adjustment', 'Effective covariate variance');
        else matches('Covariate variance before R² adjustment', 'Effective covariate variance', variance);
        matches('R squared with other covariates', 'Fraction', r2);
    } else if (family === 'icc') {
        const nullIcc = parameter('Null ICC', 'Intraclass correlation', zeroAllowed);
        const alternative = parameter('Alternative ICC', 'Intraclass correlation', zeroAllowed);
        const measurements = parameter('Measurements per subject', 'Measurements per subject',
            n => n >= 2n, 'int32');
        requireValue(alternative > nullIcc, 'Alternative ICC must exceed null ICC');
        count('Required subjects', 'Subjects', 2n, 1000000n);
        result('Measurements per subject', 'Measurements per subject', n => n === measurements, 'int32');
        matches('Null ICC', 'Intraclass correlation', nullIcc);
        matches('Alternative ICC', 'Intraclass correlation', alternative);
        result('Achieved power', 'Probability', number(n => n <= 1 && n + 4e-15 >= power));
    } else {
        const sd = parameter('Standard deviation of paired differences', 'Measurement scale', positive);
        const halfWidth = parameter('Desired confidence interval half-width', 'Measurement scale', positive);
        const multiplier = parameter('Limits of agreement SD multiplier', 'LoA SD multiplier', positive);
        const pairs = count('Required complete pairs', 'Pairs', 3n, 1000000n);
        matches('Standard deviation of paired differences', 'Measurement scale', sd);
        matches('Desired confidence interval half-width', 'LoA CI half-width', halfWidth);
        if (cell(results, r)?.kind === 'string') {
            const shapeBound = Math.max(1 / Math.sqrt(pairs), multiplier / Math.sqrt(2 * (pairs - 1)));
            const unitsBound = (sd / Number.MIN_VALUE) * (1.25 * (1 - alpha)) * shapeBound;
            requireValue(unitsBound <= 0.500000000000001, 'Width is representable at this scale');
            scaleUnavailable('Achieved confidence interval half-width', 'LoA CI half-width');
        } else result('Achieved confidence interval half-width', 'LoA CI half-width', number(n => n > 0 && n <= halfWidth));
        matches('Alpha', 'Precision CI significance', alpha);
        matches('Limits of agreement SD multiplier', 'LoA SD multiplier', multiplier);
    }
    requireValue(i === inputs.rows && r === results.rows, 'Unexpected advanced sizing rows');
}

function validateAgreementOutput(artifacts) {
    const tables = artifacts.filter(artifact => artifact.kind === 'table');
    const agreement = tables.filter(table => table.id.startsWith('table-agreement.'));
    const plots = artifacts.filter(artifact => artifact.kind === 'plot');
    const agreementPlots = plots.filter(plot => ['passing-bablok-fit', 'deming-fit', 'bland-altman-limits', 'lin-concordance'].includes(plot.reference.key)
        || plot.reference.data?.kind === 'agreement-scatter');
    if (!agreement.length && !agreementPlots.length) return;
    requireValue(agreement.length === tables.length && agreement.length > 0, 'Agreement output requires one typed table family');
    const method = ['agreement.icc', 'agreement.passing-bablok', 'agreement.deming', 'agreement.bland-altman',
        'agreement.kappa', 'agreement.lin-concordance']
        .find(id => agreement[0].id === `table-${id}-0`);
    requireValue(method && agreement.every((table, i) => table.id === `table-${method}-${i}`), 'Invalid agreement method table identity');
    const at = (table, row, col) => table.values[row * table.columns + col];
    const value = (table, row, col) => at(table, row, col)?.value;
    for (const { table } of agreement) {
        const trend = method === 'agreement.bland-altman' && value(table, 0, 0) === 'Proportional Bias Check';
        let probabilityColumn = 0;
        if (method === 'agreement.kappa' && value(table, 0, 0) === 'Hypothesis Test') probabilityColumn = 2;
        if (method === 'agreement.lin-concordance' && value(table, 0, 0) === 'Approximate Hypothesis Test') probabilityColumn = 3;
        requireValue((probabilityColumn ? validProbability(table, probabilityColumn) : !table.pvalueColumns.length) && (trend
            ? table.pvalueCells.length === 1 && table.rows >= 6 && table.columns === 3 && value(table, 5, 0) === 'Two-sided p-value'
                && table.pvalueCells[0].row === 4 && table.pvalueCells[0].column === 1
            : !table.pvalueCells.length) && table.values.every(cell => !['double', 'single'].includes(cell.kind) || Number.isFinite(cell.value)),
            'Invalid agreement measurements or p-value roles');
    }
    const plotKey = { 'agreement.passing-bablok': 'passing-bablok-fit', 'agreement.deming': 'deming-fit',
        'agreement.bland-altman': 'bland-altman-limits', 'agreement.lin-concordance': 'lin-concordance' }[method];
    requireValue(plots.length === agreementPlots.length && agreementPlots.length <= 1
        && (!agreementPlots.length || (plotKey === agreementPlots[0].reference.key && agreementPlots[0].reference.data?.kind === 'agreement-scatter')),
        'Plot does not belong to this agreement method');
    if (method === 'agreement.passing-bablok') {
        requireValue(agreement.length === 2 || agreement.length === 3, 'Missing Passing-Bablok coefficient table');
        const coefficients = agreement[1].table;
        requireValue(coefficients.rows === agreement.length + 2 && coefficients.columns === 6
            && value(coefficients, 2, 0) === 'Slope' && value(coefficients, 3, 0) === 'Intercept', 'Invalid Passing-Bablok coefficient rows');
        validateAgreementInterval(coefficients, 2, 5, true);
        validateAgreementInterval(coefficients, 3, 5, true);
        const plot = agreementPlots[0]?.reference.data?.scatterGeometry;
        if (plot?.available) {
            const info = agreement[0].table, [observations, fit] = plot.series;
            const slope = value(coefficients, 2, 1), intercept = value(coefficients, 3, 1);
            requireValue(info.rows === 4 && info.columns === 2 && value(info, 1, 1) === plot.yTitle
                && value(info, 2, 1) === plot.xTitle && at(info, 3, 1).kind === 'int32'
                && value(info, 3, 1) === BigInt(observations.x.length)
                && Number.isFinite(slope) && Number.isFinite(intercept), 'Passing-Bablok plot contradicts the stored fit or observation roles');
            requireValue(fit.x[0] === Math.min(...observations.x) && fit.x[1] === Math.max(...observations.x)
                && fit.x.every((x, i) => fit.y[i] === intercept + slope * x), 'Passing-Bablok lines contradict the stored fit');
        }
    } else if (method === 'agreement.deming' || method === 'agreement.bland-altman') {
        const deming = method === 'agreement.deming';
        requireValue(agreement.length >= 2, 'Missing agreement estimate table');
        const table = agreement[1].table;
        const names = deming ? ['Slope', 'Intercept'] :
            ['Bias (test relative to reference)', 'Lower limit of agreement', 'Upper limit of agreement'];
        requireValue(table.columns === 7 && table.rows === (deming ? 4 : 7), 'Invalid agreement estimate table');
        names.forEach((name, i) => {
            requireValue(value(table, i + 2, 0) === name && at(table, i + 2, 1).kind === 'double', 'Invalid agreement estimate rows');
            validateAgreementInterval(table, i + 2, 6);
        });
        const plot = agreementPlots[0]?.reference.data?.scatterGeometry;
        if (!deming) {
            const summary = agreement[0].table;
            const summaryRows = Array.from({ length: summary.rows }, (_, row) => row);
            const repeated = summaryRows.some(row => value(summary, row, 0) === 'Model used'
                && value(summary, row, 1) === 'Repeated Bland–Altman');
            const modes = summaryRows.filter(row => value(summary, row, 0) === 'Proportional-bias trend')
                .map(row => value(summary, row, 1));
            const tablesWithTitle = title => agreement.map(item => item.table).filter(table => value(table, 0, 0) === title);
            const tests = tablesWithTitle('Proportional Bias Check');
            const descriptions = tablesWithTitle('Proportional bias (descriptive)');
            const anchors = tablesWithTitle('Proportional-bias line');
            requireValue(tests.length <= 1 && descriptions.length <= 1 && anchors.length <= 1
                && (!repeated || !tests.length), 'Contradictory Bland–Altman trend inference');
            for (const descriptive of descriptions) requireValue(descriptive.rows === 3 && descriptive.columns === 2
                && value(descriptive, 1, 0) === 'Slope' && value(descriptive, 2, 0) === 'Inference'
                && value(descriptive, 2, 1) === 'Unavailable for this repeated design.'
                && (['null', 'double'].includes(at(descriptive, 1, 1).kind) || value(descriptive, 1, 1) === 'Unavailable'),
                'Invalid descriptive Bland–Altman trend');
            if (modes.length) {
                requireValue(modes.length === 1, 'Duplicate Bland–Altman trend option');
                const mode = modes[0];
                requireValue(mode === 'Off' && !tests.length && !descriptions.length && !anchors.length
                        && !plot?.series?.some(series => series.name === 'Proportional-bias trend')
                    || mode === 'Descriptive' && repeated && descriptions.length === 1
                    || mode === 'Inferential' && !repeated && tests.length === 1 && !descriptions.length,
                    'Contradictory Bland–Altman trend option');
            }
        }
        if (plot?.available) {
            const observations = plot.series.filter(series => series.markers);
            const points = agreement[agreement.length - 1].table;
            requireValue(points.rows === 2 + observations.reduce((n, series) => n + series.x.length, 0)
                && points.columns === (deming ? 5 : 4)
                && value(points, 0, 0) === (deming ? 'Fitted values and residuals' : 'Plotted observations'),
                'Missing agreement point-source table');
            let row = 2;
            for (const series of observations) {
                const label = deming ? 0 : 1;
                const level = series.name === 'Subject means' ? 'Subject mean' : 'Observed pair';
                for (let i = 0; i < series.x.length; i++, row++) {
                    requireValue((deming || value(points, row, 0) === level)
                        && value(points, row, label) === series.labels[i] && at(points, row, label + 1).kind === 'double'
                        && at(points, row, label + 2).kind === 'double' && value(points, row, label + 1) === series.x[i]
                        && value(points, row, label + 2) === series.y[i], 'Agreement plot contradicts its stored point sources');
                }
            }
        }
        if (plot?.available && deming) {
            const [observed, fitted] = plot.series;
            const slope = value(table, 2, 1), intercept = value(table, 3, 1);
            const summary = agreement[0].table;
            requireValue(summary.rows >= 4 && summary.columns === 2 && value(summary, 1, 1) === plot.xTitle
                && value(summary, 2, 1) === plot.yTitle && at(summary, 3, 1).kind === 'int32'
                && value(summary, 3, 1) === BigInt(observed.x.length), 'Deming plot contradicts the captured roles or pair count');
            requireValue(fitted.x[0] === Math.min(...observed.x) && fitted.x[1] === Math.max(...observed.x)
                && fitted.x.every((x, i) => fitted.y[i] === intercept + slope * x), 'Deming plot contradicts the stored fit');
        } else if (plot?.available) {
            const aliases = ['Bias', 'Lower limit of agreement', 'Upper limit of agreement'];
            const domain = plot.series[1].x;
            const first = plot.series[0];
            const minimum = Math.min(...first.x), maximum = Math.max(...first.x);
            const constant = minimum === maximum;
            requireValue(domain[0] === minimum - (constant ? .5 : 0) && domain[1] === maximum + (constant ? .5 : 0),
                'Bland–Altman lines contradict the plotted domain');
            const allowed = new Set([...aliases, 'Observed pairs', 'Subject means', 'Proportional-bias trend', 'Lower decision limit', 'Upper decision limit']);
            const matches = (line, estimate) => line.x.every((x, i) => x === domain[i])
                && line.y.every(y => y === estimate);
            names.forEach((name, i) => {
                const line = plot.series[i + 1];
                requireValue(line.name === aliases[i] && matches(line, value(table, i + 2, 1)),
                    'Bland–Altman lines contradict the stored estimates');
                for (const [column, side] of [[2, 'lower'], [3, 'upper']]) {
                    const label = name + ' CI ' + side;
                    allowed.add(label);
                    const bounds = plot.series.filter(series => series.name === label);
                    const bound = value(table, i + 2, column);
                    requireValue(at(table, i + 2, column).kind === 'null' ? bounds.length === 0
                        : bounds.length === 1 && matches(bounds[0], bound), 'Bland–Altman confidence lines contradict the stored bounds');
                }
            });
            requireValue(plot.series.every(series => allowed.has(series.name)
                && (!series.connect || series.x.every((x, i) => x === domain[i]))), 'Invalid Bland–Altman line identity or domain');
            const trend = plot.series.find(series => series.name === 'Proportional-bias trend');
            const anchor = agreement.map(a => a.table).find(table => value(table, 0, 0) === 'Proportional-bias line');
            if (anchor) {
                requireValue(anchor.rows === 4 && anchor.columns === 2
                    && [['Mean horizontal coordinate', 'Mean difference'], ['Anchor horizontal coordinate', 'Fitted difference at anchor']]
                        .some(labels => labels.every((name, i) => value(anchor, i + 1, 0) === name))
                    && value(anchor, 3, 0) === 'Slope'
                    && [1, 2, 3].every(row => at(anchor, row, 1).kind === 'double'), 'Invalid Bland–Altman trend coefficients');
                const expected = domain.map(x => value(anchor, 2, 1) + value(anchor, 3, 1) * (x - value(anchor, 1, 1)));
                requireValue(expected.every(Number.isFinite) ? trend && trend.y.every((y, i) => y === expected[i]) : !trend,
                    'Bland–Altman trend contradicts the stored coefficients');
            } else requireValue(!trend, 'Bland–Altman trend requires stored coefficients');
            const margins = agreement.map(a => a.table).find(table =>
                ['Allowable-bias assessment', 'Bland–Altman decision limits'].includes(value(table, 0, 0)));
            for (const side of ['Lower', 'Upper']) {
                const line = plot.series.find(series => series.name === side + ' decision limit');
                if (!margins) {
                    requireValue(!line, 'Bland–Altman decision lines require stored decision limits');
                    continue;
                }
                const row = Array.from({ length: margins.rows - 1 }, (_, i) => i + 1)
                    .find(i => value(margins, i, 0) === side + ' acceptable limit');
                requireValue(line && row && margins.columns >= 2 && at(margins, row, 1).kind === 'double'
                    && matches(line, value(margins, row, 1)), 'Bland–Altman decision lines contradict the stored limits');
            }
        }
    } else if (method === 'agreement.kappa') {
        validateKappa();
    } else if (method === 'agreement.lin-concordance') {
        validateConcordance(agreementPlots[0]?.reference.data?.scatterGeometry);
    } else {
        requireValue(agreement.length === 1, 'Invalid ICC table family');
        const table = agreement[0].table;
        requireValue(table.columns === 5 && [2, 4].includes(table.rows)
            && value(table, 0, 0) === 'Intraclass correlation coefficient' && typeof value(table, 1, 0) === 'string'
            && value(table, 1, 0).startsWith('ICC('), 'Invalid ICC coefficient rows');
        validateAgreementInterval(table, 1, 4);
        if (table.rows === 4) {
            requireValue(value(table, 2, 0) === 'Repeatability coefficient'
                && value(table, 3, 0) === 'SEM (standard error of measurement)'
                && at(table, 3, 2).kind === 'null' && at(table, 3, 3).kind === 'null', 'Invalid ICC supplement rows');
            validateAgreementInterval(table, 2, 4);
        }
    }

    function validProbability(table, column) {
        if (table.rows !== 3 || table.columns !== 3 || value(table, 1, column - 1) !== 'Two-sided p-value') return false;
        const probability = at(table, 2, column - 1);
        const statistic = at(table, 2, column - 2);
        if (probability.kind === 'null') return !table.pvalueColumns.length;
        // A genuine doubled normal tail can round to zero at this binary64 boundary.
        return probability.kind === 'double' && statistic.kind === 'double' && probability.value >= 0 && probability.value <= 1
            && ((probability.value === 0) === (Math.abs(statistic.value) >= 38.5034026479314))
            && table.pvalueColumns.length === 1 && table.pvalueColumns[0] === column;
    }

    function validateFittedAgreementInterval(summary) {
        validateAgreementInterval(summary, 2, 6);
        const error = at(summary, 2, 4);
        requireValue((at(summary, 2, 2).kind === 'null' || at(summary, 2, 6).kind === 'null')
            && (error.kind === 'null' || error.kind === 'double' && error.value >= 0),
            'Contradictory agreement interval availability or standard error');
    }

    function validateKappa() {
        requireValue(agreement.length >= 4 && agreement.length <= 6, 'Invalid Kappa table family');
        const [info, summary, test, square, weights] = agreement.map(item => item.table);
        requireValue(info.rows === 9 && info.columns === 2 && value(info, 0, 0) === 'Weighted Kappa Agreement'
            && at(info, 3, 1).kind === 'int32' && at(info, 4, 1).kind === 'int32'
            && summary.rows === 7 && summary.columns === 7 && value(summary, 2, 0) === 'Kappa'
            && value(test, 0, 0) === 'Hypothesis Test', 'Invalid Kappa output tables');
        validateFittedAgreementInterval(summary);
        const levels = Number(value(info, 3, 1)), count = Number(value(info, 4, 1)), weighting = value(info, 6, 1);
        if (value(info, 7, 1) === 'Analytical' && value(summary, 2, 4) === 0)
            requireValue([0, 1].every(column => at(test, 2, column).kind === 'null'),
                'Kappa analytical Wald inference requires positive variance');
        const choices = ['Unweighted', 'Linear', 'Quadratic', 'CicchettiAllison', 'FleissCohen'];
        const validShape = table => table && table.rows === levels + 2 && table.columns === levels + 1;
        requireValue(levels >= 2 && levels <= 100 && count >= 2 && choices.includes(weighting)
            && validShape(square) && value(square, 0, 0) === 'Confusion Matrix', 'Invalid Kappa category square');
        const showWeights = levels <= 10;
        const requiredTables = showWeights ? 5 : 4;
        requireValue(agreement.length >= requiredTables && agreement.length <= requiredTables + 1
            && (agreement.length === requiredTables || value(agreement.at(-1).table, 0, 0) === 'Notes'),
            'Unexpected Kappa table order or count');
        if (showWeights) requireValue(validShape(weights) && value(weights, 0, 0) === 'Weight Matrix', 'Invalid Kappa weight matrix');
        const labels = new Set(), rowTotals = Array(levels).fill(0), columnTotals = Array(levels).fill(0);
        const weight = (row, column) => {
            if (weighting === 'Unweighted') return row === column ? 1 : 0;
            const distance = Math.abs(row - column) / (levels - 1);
            return 1 - (weighting === 'Linear' || weighting === 'CicchettiAllison' ? distance : distance * distance);
        };
        let observed = 0, weightedObserved = 0;
        for (let row = 0; row < levels; row++) {
            const label = value(square, row + 2, 0);
            requireValue(typeof label === 'string' && label.trim() && !labels.has(label)
                && value(square, 1, row + 1) === label
                && (!showWeights || (value(weights, 1, row + 1) === label && value(weights, row + 2, 0) === label)),
                'Conflicting Kappa category order');
            labels.add(label);
            for (let column = 0; column < levels; column++) {
                const cell = at(square, row + 2, column + 1), amount = cell.value, w = weight(row, column);
                requireValue(cell.kind === 'double' && Number.isInteger(amount) && amount >= 0 && amount <= count
                    && (!showWeights || (at(weights, row + 2, column + 1).kind === 'double'
                        && value(weights, row + 2, column + 1) === w)), 'Invalid Kappa cell or weight');
                rowTotals[row] += amount;
                columnTotals[column] += amount;
                if (row === column) observed += amount;
                weightedObserved += w * amount;
            }
        }
        requireValue(rowTotals.reduce((sum, total) => sum + total, 0) === count, 'Kappa counts contradict the sample size');
        let expected = 0, weightedExpected = 0;
        for (let row = 0; row < levels; row++) {
            expected += rowTotals[row] * columnTotals[row];
            for (let column = 0; column < levels; column++) weightedExpected += weight(row, column) * rowTotals[row] * columnTotals[column];
        }
        observed /= count;
        weightedObserved /= count;
        expected /= count * count;
        weightedExpected /= count * count;
        const expectedValues = [(weightedObserved - weightedExpected) / (1 - weightedExpected), observed,
            expected, weightedObserved, weightedExpected];
        requireValue(expectedValues.every((target, i) => at(summary, i + 2, 1).kind === 'double'
            && Math.abs(value(summary, i + 2, 1) - target) <= (i === 0 ? 1e-9 : 1e-11)),
            'Kappa statistics contradict the stored category square');
    }

    function validateConcordance(plot) {
        requireValue(agreement.length >= 4 && agreement.length <= 6, 'Invalid concordance table family');
        const [info, summary, , test] = agreement.map(item => item.table);
        requireValue(info.rows === 8 && info.columns === 2 && value(info, 0, 0) === 'Lin Concordance Correlation Coefficient'
            && at(info, 3, 1).kind === 'int32' && value(info, 3, 1) >= 3n && summary.rows === 5 && summary.columns === 7
            && ['Lin CCC', 'Pearson r', 'Bias-correction factor'].every((name, i) => value(summary, i + 2, 0) === name)
            && value(test, 0, 0) === 'Approximate Hypothesis Test', 'Invalid concordance tables');
        validateFittedAgreementInterval(summary);
        const fisherAvailable = [1, 2].some(column => at(test, 2, column).kind !== 'null');
        if (at(summary, 2, 1).kind === 'null' || (typeof value(summary, 2, 6) === 'string'
            && value(summary, 2, 6).includes('undefined at exact concordance')))
            requireValue(!fisherAvailable, 'Contradictory concordance inference availability');
        if (at(summary, 2, 1).kind !== 'null') {
            requireValue([3, 4].every(row => at(summary, row, 1).kind === 'double')
                && Math.abs(value(summary, 2, 1) - value(summary, 3, 1) * value(summary, 4, 1)) <= 1e-11,
                'Concordance contradicts its precision and accuracy components');
        }
        if (!plot?.available) return;
        const [observed, identity] = plot.series, points = agreement[agreement.length - 1].table;
        const coefficient = value(summary, 2, 1);
        if (fisherAvailable && Math.abs(coefficient) === 1)
            requireValue(!observed.x.every((x, i) => x === coefficient * observed.y[i]),
                'Fisher inference is unavailable for exact concordance');
        const extent = [...observed.x, ...observed.y].reduce(([lo, hi], point) =>
            [Math.min(lo, point), Math.max(hi, point)], [Infinity, -Infinity]);
        requireValue(value(info, 1, 1) === plot.xTitle && value(info, 2, 1) === plot.yTitle
            && value(info, 3, 1) === BigInt(observed.x.length) && points.rows === observed.x.length + 2 && points.columns === 3
            && value(points, 0, 0) === 'Plotted measurement pairs' && identity.x.every((x, i) => x === extent[i]),
            'Concordance plot contradicts the captured extent or identities');
        requireValue(observed.x.every((x, i) => value(points, i + 2, 0) === observed.labels[i]
            && value(points, i + 2, 1) === x && value(points, i + 2, 2) === observed.y[i]),
            'Concordance plot contradicts the captured worksheet points');
    }

    function validateAgreementInterval(table, row, status, allowUnbounded = false) {
        const point = at(table, row, 1), lower = at(table, row, 2), upper = at(table, row, 3);
        requireValue(point.kind === 'double' || point.kind === 'null', 'Invalid agreement estimate type');
        const reason = value(table, row, status);
        const unboundedAbove = reason === 'The upper confidence limit is unbounded.';
        const unboundedBelow = reason === 'The lower confidence limit is unbounded.';
        if (unboundedAbove || unboundedBelow) {
            requireValue(allowUnbounded && point.kind === 'double' && (
                (unboundedAbove && lower.kind === 'double' && upper.kind === 'null')
                || (unboundedBelow && lower.kind === 'null' && upper.kind === 'double')
            ), 'Invalid agreement confidence limits');
            return;
        }
        if (lower.kind === 'null' && upper.kind === 'null') {
            requireValue(at(table, row, status).kind === 'string' && value(table, row, status).trim(), 'Missing reason for an unavailable agreement interval');
        } else {
            requireValue(point.kind === 'double' && lower.kind === 'double' && upper.kind === 'double'
                && lower.value <= upper.value, 'Invalid agreement confidence limits');
        }
    }
}

function validateCategoricalOutput(artifacts) {
    const tables = artifacts.filter(artifact => artifact.kind === 'table');
    const categorical = tables.filter(table => table.id.startsWith('table-contingency.'));
    const plots = artifacts.filter(artifact => artifact.kind === 'plot' && artifact.reference.data?.kind === 'categorical-scatter');
    if (!categorical.length && !plots.length) return;
    requireValue(categorical.length > 0 && categorical.length === tables.length, 'Categorical output requires one typed table family');
    const method = ['contingency.two-by-two', 'contingency.proportions', 'contingency.rxc', 'contingency.mantel-haenszel']
        .find(id => categorical[0].id === `table-${id}-0`);
    requireValue(method && categorical.every((table, i) => table.id === `table-${method}-${i}`), 'Invalid categorical method table identity');
    for (const plot of plots) {
        const owner = plot.reference.key.startsWith('ordinal.') ? 'contingency.rxc' : 'contingency.two-by-two';
        requireValue(method === owner, 'Categorical plot belongs to a different analysis');
    }
}

function validateSymmetryOutput(artifacts) {
    const plots = artifacts.filter(artifact => artifact.kind === 'plot' && (artifact.id.startsWith('plot-symmetry-')
        || artifact.reference.key === 'symmetry' || artifact.reference.data?.kind === 'symmetry'));
    const table = artifacts.find(artifact => artifact.id === 'table-0' && artifact.kind === 'table')?.table;
    if (!table || table.rows < 2 || table.columns < 2) {
        requireValue(plots.length === 0, 'Missing primary symmetry result table');
        return;
    }
    const matchesText = (index, expected) => table.values[index]?.kind === 'string' && table.values[index].value === expected;
    const caption = table.values[1].kind === 'string' ? table.values[1].value : null;
    const namedMethod = ['Miao-Gel-Gastwirth', 'Cabilio-Masaro'].includes(caption);
    if (plots.length === 0 && !namedMethod && !matchesText(table.columns, 'Asymetry test')) return;
    const groupCount = table.columns - 1;
    requireValue(table.rows === 4 && table.titleRows === 0 && table.footerRows === 0 && table.isResultTable
        && table.headerTopRows === 2 && table.headerLeftColumns === 1 && namedMethod
        && matchesText(table.columns, 'Asymetry test') && matchesText(2 * table.columns, 'Test Statistic')
        && matchesText(3 * table.columns, 'Two-sided P-value') && table.pvalueColumns.length === 0
        && table.pvalueCells.length === groupCount, 'Invalid symmetry result table or p-value roles');
    requireValue(plots.length === 0 || plots.length === groupCount,
        'The symmetry report must retain one plot reference for each admitted group');
    const warnings = new Map();
    for (const artifact of artifacts) {
        const warning = artifact.diagnostic;
        if (warning?.severity !== 1) continue;
        if (!warnings.has(warning.fieldPath)) warnings.set(warning.fieldPath, new Set());
        warnings.get(warning.fieldPath).add(warning.code);
    }
    const results = [];
    for (let group = 0; group < groupCount; group++) {
        const { row, column } = table.pvalueCells[group];
        requireValue(row === 2 && column === group + 1 && table.values[table.columns + column].kind === 'string',
            'Invalid symmetry group heading or p-value role');
        const statistic = table.values[2 * table.columns + column], probability = table.values[3 * table.columns + column];
        const unavailable = statistic.kind === 'null' && probability.kind === 'null';
        requireValue(unavailable || (statistic.kind === 'double' && Number.isFinite(statistic.value)
            && probability.kind === 'double' && Number.isFinite(probability.value)
            && probability.value >= 0 && probability.value <= 1), 'Invalid symmetry inference cell types or domain');
        const status = warnings.get('groups[' + group + ']');
        requireValue(unavailable === (status?.has('ASSUMPTION_INFERENCE_UNAVAILABLE') ?? false),
            'Symmetry unavailable cells and their diagnostic disagree');
        if (status?.has('ASSUMPTION_SYMMETRY_ZERO_DISPERSION')) {
            requireValue(!unavailable && statistic.bits === '0000000000000000' && probability.value === 1,
                'The symmetry zero-dispersion convention requires statistic zero and probability one');
        }
        results.push({ statisticBits: unavailable ? null : statistic.bits, probabilityBits: unavailable ? null : probability.bits });
    }
    for (const artifact of plots) {
        const prefix = 'plot-symmetry-group-';
        const ordinal = Number(artifact.id.slice(prefix.length));
        requireValue(Number.isInteger(ordinal) && ordinal > 0 && ordinal <= groupCount && artifact.id === prefix + ordinal
            && artifact.reference.key === 'symmetry' && matchesText(table.columns + ordinal, artifact.caption),
        'Invalid symmetry plot reference group identity');
        if (!artifact.reference.data) continue;
        const spec = artifact.reference.data.symmetryPlot;
        requireValue(spec && spec.groupIndex === ordinal - 1, 'Invalid stored symmetry plot group identity');
        const method = spec.method === 'miao-gel-gastwirth' ? 'Miao-Gel-Gastwirth' : 'Cabilio-Masaro';
        requireValue(artifact.reference.key === 'symmetry' && artifact.caption === spec.groupLabel
            && spec.groupIndex < groupCount && caption === method
            && matchesText(table.columns + 1 + spec.groupIndex, spec.groupLabel),
        'Symmetry plot method or group disagrees with the primary result table');
        const stored = spec.inference, actual = results[spec.groupIndex];
        requireValue(stored && stored.statisticBits === actual.statisticBits && stored.probabilityBits === actual.probabilityBits,
            'Missing or inconsistent stored symmetry group inference');
    }
}

function validateCochranOutput(artifacts) {
    const ranked = artifacts.filter(artifact => artifact.reference?.data?.cochranPlot
        && (artifact.id === 'plot-cochran' || artifact.reference.key === 'cochran-variance'));
    if (ranked.length === 0) return;
    requireValue(ranked.length === 1 && ranked[0].id === 'plot-cochran' && ranked[0].reference.key === 'cochran-variance',
        'Invalid Cochran report plot identity');
    const result = ranked[0].reference.data.cochranPlot.result;
    requireValue(result !== null, 'Missing stored Cochran report result');
    const tables = artifacts.filter(artifact => artifact.kind === 'table').map(artifact => artifact.table);
    const matchesText = (cell, value) => cell?.kind === 'string' && cell.value === value;
    const tagged = (kind, value) => ({ kind, value });
    const textCell = value => tagged('string', value);
    const boolCell = value => tagged('boolean', value);
    const intCell = value => tagged('int32', BigInt(value));
    const blank = tagged('null', null);
    const numberCell = key => Number.isFinite(result[key]) ? tagged('double', result[key + 'Bits']) : blank;
    const availableCount = value => result.available ? intCell(value) : blank;
    const groupTitle = 'Cochran group [identity]';
    const compareTable = (expected, footer, probability) => {
        const matching = tables.filter(table => matchesText(table.values[0], expected[0][0].value));
        requireValue(matching.length === 1, 'Missing or repeated table for the stored Cochran result');
        const table = matching[0];
        requireValue(table.columns === expected[0].length && table.rows === expected.length + footer
            && table.titleRows === 0 && table.headerTopRows === 1 && table.headerLeftColumns === 0
            && table.footerRows === footer && table.isResultTable && table.pvalueColumns.length === 0
            && table.pvalueCells.length === Number(probability) && (!probability
                || (table.pvalueCells[0].row === 10 && table.pvalueCells[0].column === 2)),
        'Cochran report layout or p-value role disagrees with the stored result');
        requireValue(expected.flat().every((wanted, index) => {
            const supplied = table.values[index];
            return wanted.kind === supplied.kind && wanted.value === (wanted.kind === 'double' ? supplied.bits : supplied.value);
        }), 'Cochran table value or flag disagrees with the stored result');
    };
    const calibration = key => textCell(!result.available ? 'Unavailable'
        : result.groupCount === 2 || result[key] >= 0.5 ? 'ExactDisjointTail' : 'ConservativeUpperBound');
    const summary = [
        ['Cochran C variance-outlier test', textCell('Value')],
        ['Procedure', textCell('Classical equal-replication upper-tail C; F/beta union calibration')],
        ['Available', boolCell(result.available)], ['Diagnostic', textCell(result.diagnostic)],
        ['Groups k', availableCount(result.groupCount)], ['Replication n', availableCount(result.replicates)],
        ['Per-group df', availableCount(result.replicates - 1)], ['Alpha', tagged('double', result.alphaBits)],
        ['C', numberCell('statistic')], ['C critical', numberCell('critical')], ['p (upper bound)', numberCell('probability')],
        ['Tail calibration', calibration('statistic')], ['Critical calibration', calibration('critical')],
        ['Strict C > critical', result.available ? boolCell(result.reject) : blank],
        ['Numerical boundary unresolved', boolCell(result.unresolved)], ['Sum of sample variances', numberCell('sumVariance')],
        ['Pooled within-group variance', numberCell('pooledVariance')], ['Overall sample variance (N-1)', numberCell('overallVariance')],
        ['Critical variance (Ccrit * sum)', numberCell('criticalVariance')]
    ].map(([label, cell]) => [textCell(label), cell]);
    compareTable(summary, 3, true);
    if (!result.available) {
        requireValue(!tables.some(table => matchesText(table.values[0], groupTitle)), 'Unavailable Cochran inference cannot supply a group flags table');
        return;
    }
    const groupHeader = [groupTitle, 'n', 'df', 'Sample variance', 'Variance share', 'Observed maximum', 'Flagged maximum'].map(textCell);
    const groupRows = result.groups.map(row => [textCell((row.label || '(blank)') + ' [' + row.id + ']'), intCell(row.count),
        intCell(row.count - 1), tagged('double', row.varianceBits), tagged('double', row.shareBits), boolCell(row.maximum), boolCell(row.flagged)]);
    compareTable([groupHeader, ...groupRows], 0, false);
}

// Representation correspondence only: no statistical fit, interval calibration,
// decision from a bound, or axis-scaling algorithm runs at this boundary.
function coordinateBits(value) {
    const data = new DataView(new ArrayBuffer(8)); data.setFloat64(0, value, false);
    return Array.from({ length: 8 }, (_, i) => data.getUint8(i).toString(16).padStart(2, '0')).join('').toUpperCase();
}
function storedComparisonRole(procedure, label) {
    if ((procedure ?? '').toLowerCase() !== 'dunnett') return 'estimate';
    // The label's categorical status is copied from the owning result. Bind it
    // without re-deriving a rejection from numeric endpoints or rounded strings.
    if (label.endsWith('; Numerically unresolved at decision boundary; stored strict decision: Reject difference = 0')
        || label.endsWith('; Numerically unresolved at decision boundary; stored strict decision: Do not reject difference = 0')) return 'diamond: numerically unresolved';
    if (label.endsWith('; Reject difference = 0')) return 'square: reject';
    if (label.endsWith('; Do not reject difference = 0; not equivalence')) return 'circle: do not reject';
    throw new TypeError('Missing stored Dunnett decision role');
}
function comparisonAxisTitle(procedure) {
    const name = (procedure ?? '').toLowerCase();
    if (name === 'dunnett') return 'Treatment minus control';
    if (name === 'hsu mcb (highest)' || name === 'hsu mcb (lowest)') return 'Mean minus best of other means';
    if (["fisher's lsd", 'bonferroni', 'tukey-kramer', 'games-howell'].includes(name)) return 'Difference of means (first group minus second)';
    return 'Difference of means';
}
function validateComparisonSeries(series, name, xBits, y, markers, connect, dashed, labels) {
    const same = (a, b) => a.length === b.length && a.every((v, i) => v === b[i]);
    requireValue(series && series.name === name && series.markers === markers && series.connect === connect
        && series.dashed === dashed && series.emphasis === false && same(series.labels, labels)
        && same(series.xBits, xBits) && same(series.yBits, y.map(coordinateBits)),
    'Comparison geometry contradicts stored comparison data or roles');
}
function validateComparisonCorrespondence(data, plot, available) {
    requireValue(plot.available === available && plot.key === (data.procedure ?? ''), 'Inconsistent comparison geometry identity or state');
    // Unavailable geometry is separately declared and has no partial series.
    // A native-only diagnostic on the outer artifact need not equal its reason.
    if (!available) return;
    const count = data.estimates.length;
    requireValue(plot.series.length >= 2 && !plot.logarithmic
        && plot.xTitle === comparisonAxisTitle(data.procedure) && plot.yTitle === 'Ordered comparisons',
    'Inconsistent comparison geometry layout or axes');
    validateComparisonSeries(plot.series[0], 'Null/reference = 0', ['0000000000000000', '0000000000000000'], [.5, count + .5], false, true, true, []);
    let nextSeries = 1;
    for (let i = 0; i < count; i++) {
        const label = data.labels[i] ?? '', y = count - i;
        const lower = data.lower[i], upper = data.upper[i];
        const endpoints = [data.lowerBits[i], data.upperBits[i]].filter((_, index) =>
            Number.isFinite(index === 0 ? lower : upper));
        requireValue(endpoints.length !== 2 || lower <= upper, 'Inconsistent comparison interval geometry');
        if (endpoints.length) validateComparisonSeries(plot.series[nextSeries++], 'Stored interval: ' + label,
            endpoints, endpoints.map(() => y), false, true, false, []);
        if (Number.isFinite(data.estimates[i])) validateComparisonSeries(plot.series[nextSeries++],
            storedComparisonRole(data.procedure, label), [data.estimateBits[i]], [y], true, false, false, [label]);
    }
    requireValue(nextSeries === plot.series.length, 'Unexpected comparison geometry');
}
export function readPlot(json) {
    const root = object(json, 'beshstat.plot.scatter'); fields(root, ['plot']); const p = root.plot;
    fields(p, ['key', 'title', 'xTitle', 'yTitle', 'diagnostic', 'available', 'logarithmic', 'series', 'xmin', 'xmax', 'xmajor', 'ymin', 'ymax', 'ymajor']);
    requireValue(p && Array.isArray(p.series) && p.series.length <= 1024 && typeof p.available === 'boolean' && typeof p.logarithmic === 'boolean', 'Invalid plot');
    const result = { key: text(p.key), title: text(p.title), xTitle: text(p.xTitle), yTitle: text(p.yTitle), diagnostic: text(p.diagnostic), available: p.available, logarithmic: p.logarithmic };
    for (const k of ['xmin', 'xmax', 'xmajor', 'ymin', 'ymax', 'ymajor']) { result[k] = floating(p[k], 8); result[k + 'Bits'] = p[k]; }
    let count = 0, metadata = 0;
    result.series = p.series.map(s => {
        fields(s, ['name', 'x', 'y', 'labels', 'markers', 'connect', 'color', 'dashed', 'emphasis']);
        requireValue(s && Array.isArray(s.x) && Array.isArray(s.y) && Array.isArray(s.labels) && s.x.length > 0 && s.x.length === s.y.length && (s.labels.length === 0 || s.labels.length === s.x.length) && (count += s.x.length) <= 100000 && (metadata += s.labels.length) <= 400000, 'Series shape/limit');
        requireValue(typeof s.markers === 'boolean' && typeof s.connect === 'boolean' && (s.markers || s.connect) && typeof s.dashed === 'boolean' && typeof s.emphasis === 'boolean' && Number.isInteger(s.color) && s.color >= 0 && s.color <= 0xffffff, 'Series style');
        const x = s.x.map(b => floating(b, 8)), y = s.y.map(b => floating(b, 8));
        requireValue(x.every(Number.isFinite) && y.every(Number.isFinite), 'Nonfinite geometry');
        return { name: text(s.name), x, y, xBits: [...s.x], yBits: [...s.y], labels: s.labels.map(text), markers: s.markers, connect: s.connect, color: s.color, dashed: s.dashed, emphasis: s.emphasis };
    });
    if (result.available) {
        requireValue(result.series.length > 0 && [result.xmin, result.xmax, result.xmajor, result.ymin, result.ymax, result.ymajor].every(Number.isFinite) && result.xmin < result.xmax && result.ymin < result.ymax && result.xmajor > 0 && result.ymajor > 0 && (!result.logarithmic || result.xmin > 0), 'Plot axes');
        requireValue(result.series.every(s => s.x.every(x => x >= result.xmin && x <= result.xmax && (!result.logarithmic || x > 0)) && s.y.every(y => y >= result.ymin && y <= result.ymax)), 'Clipped geometry');
    } else requireValue(result.series.length === 0, 'Unavailable geometry');
    return result;
}
export function readMcp(json) {
    const root = object(json, 'beshstat.plot.mcp'); fields(root, ['mcp']); const m = root.mcp;
    fields(m, ['procedure', 'alpha', 'labels', 'estimates', 'lower', 'upper']);
    requireValue(m && Array.isArray(m.labels) && Array.isArray(m.estimates) && Array.isArray(m.lower) && Array.isArray(m.upper) && m.labels.length > 0 && m.labels.length <= 100000 && m.labels.length === m.estimates.length && m.labels.length === m.lower.length && m.labels.length === m.upper.length, 'MCP shape/limit');
    return { procedure: m.procedure === null ? null : text(m.procedure), alpha: floating(m.alpha, 8), alphaBits: m.alpha,
        labels: m.labels.map(label => { fields(label, ['text']); return label.text === null ? null : text(label.text); }),
        estimates: m.estimates.map(b => floating(b, 8)), lower: m.lower.map(b => floating(b, 8)), upper: m.upper.map(b => floating(b, 8)),
        estimateBits: [...m.estimates], lowerBits: [...m.lower], upperBits: [...m.upper] };
}
export function readDetrendedNormalPlot(json) {
    const root = object(json, 'beshstat.plot.normal-detrended'); fields(root, ['plot']); const p = root.plot;
    fields(p, ['available', 'diagnostic', 'scoreMethod', 'lineMethod', 'chartTitle', 'xTitle', 'yTitle', 'sourceOrdinals', 'x', 'delta', 'zeroLineX', 'zeroLineY']);
    requireValue(p && typeof p.available === 'boolean' && ['x', 'delta', 'zeroLineX', 'zeroLineY', 'sourceOrdinals'].every(k => Array.isArray(p[k])) && p.x.length + p.zeroLineX.length <= 100000 && p.x.length === p.delta.length && p.x.length === p.sourceOrdinals.length && p.zeroLineX.length <= 2 && p.zeroLineY.length <= 2, 'Normal plot shape/limit');
    const result = { available: p.available, diagnostic: text(p.diagnostic), scoreMethod: text(p.scoreMethod), lineMethod: text(p.lineMethod), chartTitle: text(p.chartTitle), xTitle: text(p.xTitle), yTitle: text(p.yTitle), sourceOrdinals: [...p.sourceOrdinals] };
    for (const k of ['x', 'delta', 'zeroLineX', 'zeroLineY']) { result[k] = p[k].map(b => floating(b, 8)); result[k + 'Bits'] = [...p[k]]; }
    requireValue(result.chartTitle === 'Detrended Normal Q-Q Plot' && result.xTitle === 'Observed value (x)' && result.yTitle === 'Signed delta y - yRef(x) (normal-score units)', 'Normal plot captions');
    if (!p.available) requireValue(p.x.length === 0 && p.delta.length === 0 && p.zeroLineX.length === 0 && p.zeroLineY.length === 0 && p.sourceOrdinals.length === 0, 'Unavailable normal geometry');
    else {
        requireValue(p.x.length >= 2 && p.zeroLineX.length === 2 && p.zeroLineY.length === 2 && result.x[0] < result.x.at(-1) && ['Blom', 'Rankit', 'Van Der Waerden'].includes(result.scoreMethod) && ['SPSS', 'OLS', 'R'].includes(result.lineMethod), 'Normal plot policy');
        const seen = new Set();
        requireValue(result.x.every((v, i) => Number.isFinite(v) && (i === 0 || v >= result.x[i - 1])) && result.delta.every(Number.isFinite) && p.sourceOrdinals.every(n => { if (!Number.isInteger(n) || n < 0 || n >= p.x.length || seen.has(n)) return false; seen.add(n); return true; }), 'Normal point order');
        requireValue(p.zeroLineX[0] === p.x[0] && p.zeroLineX[1] === p.x.at(-1) && result.zeroLineY.every(v => v === 0), 'Normal reference');
    }
    return result;
}
export function readIntervals(json) {
    const root = object(json, 'beshstat.result.intervals');
    fields(root, ['items']);
    requireValue(Array.isArray(root.items) && root.items.length <= 1024, 'Interval count');
    return root.items.map(item => {
        if (item === null) return null;
        fields(item, ['id', 'label', 'diagnostic', 'available', 'estimate', 'lower', 'upper', 'alpha', 'standardError']);
        requireValue(item && typeof item.available === 'boolean' && Object.hasOwn(item, 'standardError'), 'Interval record');
        const result = { id: text(item.id), label: text(item.label), diagnostic: text(item.diagnostic), available: item.available };
        for (const key of ['estimate', 'lower', 'upper', 'alpha']) { result[key] = floating(item[key], 8); result[key + 'Bits'] = item[key]; }
        result.standardError = item.standardError === null ? null : floating(item.standardError, 8);
        result.standardErrorBits = item.standardError;
        return result;
    });
}
export function readMetrics(json) {
    const root = object(json, 'beshstat.result.metrics'); fields(root, ['metrics']);
    requireValue(Array.isArray(root.metrics) && root.metrics.length <= 1024, 'Metric count');
    return root.metrics.map(item => {
        fields(item, ['name', 'value', 'role', 'unit']);
        const name = text(item.name);
        requireValue(hasText(name) && (item.role === 0 || item.role === 1), 'Metric identity/role');
        return { name, value: floating(item.value, 8), valueBits: item.value, role: item.role, unit: text(item.unit) };
    });
}
