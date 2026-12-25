// Passive reader. The shared parser checks raw JSON spelling before JavaScript number coercion.
import { parseContract, validateContractFields as fields, decodeContractBits, decodeContractText } from './portableOutputContracts.mjs';

const schema = 'beshstat.output.chart-document';
const maxItems = 1024;
const maxPoints = 100000;
const availability = ['Available', 'ScientificUnavailable', 'TransportUnavailable', 'ReferenceOnly', 'UnsupportedProjection', 'InvalidData'];
const roles = ['Unspecified', 'Observation', 'Fit', 'Reference', 'Survival', 'Censor', 'LowerConfidence', 'UpperConfidence',
    'Centre', 'LowerControl', 'UpperControl'];
const connections = ['Disconnected', 'Straight', 'RightContinuousStep'];

function check(ok, code) {
    if (!ok) throw new TypeError(code);
}

function token(value, allowed) {
    check(allowed.includes(value), 'chart.unsupported-semantics');
    return value;
}

function id(value) {
    check(typeof value === 'string' && value.length <= 32767 && hasText(value), 'chart.invalid-id');
    return value;
}

function hasText(value) {
    return /[^\u0009-\u000D\u0020\u0085\u00A0\u1680\u2000-\u200A\u2028\u2029\u202F\u205F\u3000]/.test(value);
}

function items(value, maximum) {
    check(Array.isArray(value), 'chart.wire-invalid');
    check(value.length <= maximum, 'chart.resource-limit');
    return value;
}

function unique(keys) {
    const set = new Set(keys);
    check(set.size === keys.length, 'chart.duplicate-id');
    return set;
}

function labels(value, maximum = maxItems, allowRepeats = false) {
    const result = items(value, maximum).map(entry => {
        fields(entry, ['key', 'text']);
        return { key: id(decodeContractText(entry.key)), text: decodeContractText(entry.text) };
    });
    if (!allowRepeats) unique(result.map(entry => entry.key));
    return result;
}

function number(value) {
    if (value === '') return null;
    const decoded = decodeContractBits(value, 8);
    check(Number.isFinite(decoded), 'chart.invalid-coordinate');
    return decoded;
}

function numberOnAxis(value, axis) {
    if (value === null) return;
    check(axis.scale !== 'Logarithmic' || value > 0, 'chart.log-domain');
    check((axis.minimum === null || value >= axis.minimum) &&
        (axis.maximum === null || value <= axis.maximum), 'chart.axis-clipping');
}

function axis(value, categorical) {
    fields(value, ['scale', 'order', 'title', 'units', 'minimum', 'maximum', 'majorUnit', 'categories']);
    const scale = token(value.scale, ['Linear', 'Logarithmic', 'Categories']);
    const order = token(value.order, ['Forward', 'Reverse']);
    const minimum = number(value.minimum), maximum = number(value.maximum), majorUnit = number(value.majorUnit);
    const categories = labels(value.categories, maxPoints);
    check((scale === 'Categories') === categorical, 'chart.invalid-axis');
    check(categorical ? categories.length > 0 && minimum === null && maximum === null && majorUnit === null :
        categories.length === 0 && (minimum === null || maximum === null || minimum < maximum) &&
        (majorUnit === null || majorUnit > 0), 'chart.invalid-axis');
    const decoded = { scale, order, minimum, maximum, majorUnit, categories,
        title: decodeContractText(value.title), units: decodeContractText(value.units) };
    numberOnAxis(minimum, decoded);
    numberOnAxis(maximum, decoded);
    return decoded;
}

function optionalText(value) {
    if (value === '') return null;
    check(typeof value === 'string' && value.startsWith('+'), 'chart.wire-invalid');
    return decodeContractText(value.slice(1));
}

function metadata(value) {
    fields(value, ['id', 'artifactId', 'referenceKey', 'kind', 'availability', 'title', 'caption', 'purpose', 'description',
        'diagnostic', 'displayTitle', 'showLegend', 'xAxis', 'yAxis', 'series', 'legend', 'warnings', 'annotations', 'dependencies']);
    const output = {};
    for (const key of ['id', 'artifactId', 'referenceKey']) output[key] = id(decodeContractText(value[key]));
    for (const key of ['title', 'caption', 'purpose', 'description', 'diagnostic']) output[key] = decodeContractText(value[key]);
    output.kind = token(value.kind, ['Unspecified', 'XY', 'Categorical']);
    output.availability = token(value.availability, availability);
    for (const key of ['displayTitle', 'showLegend']) {
        check(typeof value[key] === 'boolean', 'chart.wire-invalid');
        output[key] = value[key];
    }
    output.legend = labels(value.legend);
    output.warnings = labels(value.warnings, maxItems, true);
    output.annotations = labels(value.annotations);
    output.dependencies = items(value.dependencies, maxItems).map(item => {
        fields(item, ['tableId', 'firstRow', 'firstColumn', 'lastRow', 'lastColumn']);
        const { firstRow, firstColumn, lastRow, lastColumn } = item;
        check([firstRow, firstColumn, lastRow, lastColumn].every(Number.isInteger) && firstRow > 0 && firstColumn > 0 &&
            lastRow >= firstRow && lastColumn >= firstColumn, 'chart.invalid-binding');
        return { tableId: id(decodeContractText(item.tableId)), firstRow, firstColumn, lastRow, lastColumn };
    });
    return output;
}

function readSeries(value, xAxis, yAxis, categoryKeys) {
    fields(value, ['id', 'name', 'role', 'connection', 'marker', 'groupKey', 'groupLabel', 'color', 'colorKey', 'dashed', 'emphasis',
        'count', 'x', 'y', 'categories', 'labels', 'rows', 'observations', 'lower', 'upper']);
    const role = token(value.role, roles);
    const connection = token(value.connection, connections);
    const marker = token(value.marker, ['NoMarker', 'Point', 'Plus']);
    const categorical = xAxis.scale === 'Categories';
    const connected = connection !== 'Disconnected', stepped = connection === 'RightContinuousStep';
    check(typeof value.dashed === 'boolean' && typeof value.emphasis === 'boolean', 'chart.wire-invalid');
    check((connected || marker !== 'NoMarker') && (connected || !value.dashed) &&
        (!stepped || !categorical) && (value.color === null || Number.isInteger(value.color) && value.color >= 0 && value.color <= 0xffffff) &&
        (role !== 'Survival' || stepped) && (role !== 'Censor' || !connected && marker !== 'NoMarker'), 'chart.invalid-series');
    const groupKey = optionalText(value.groupKey), groupLabel = optionalText(value.groupLabel), colorKey = optionalText(value.colorKey);
    check(groupLabel === null || groupKey !== null, 'chart.invalid-binding');
    if (groupKey !== null) id(groupKey);
    if (colorKey !== null) id(colorKey);
    const count = value.count;
    check(Number.isInteger(count) && count > 0 && items(value.y, maxPoints).length === count &&
        items(value.x, maxPoints).length === (categorical ? 0 : count) &&
        items(value.categories, maxPoints).length === (categorical ? count : 0), 'chart.invalid-count');
    for (const column of ['labels', 'rows', 'observations', 'lower', 'upper']) {
        const length = items(value[column], maxPoints).length;
        check(length === 0 || length === count, 'chart.invalid-count');
    }
    let previous = -Infinity;
    const points = value.y.map((bits, i) => {
        const x = categorical ? null : number(value.x[i]);
        const categoryKey = categorical ? decodeContractText(value.categories[i]) : null;
        const y = number(bits), label = optionalText(value.labels[i] ?? '');
        const sourceRow = (value.rows[i] ?? 0) === 0 ? null : value.rows[i];
        const observationKey = optionalText(value.observations[i] ?? '');
        const lower = number(value.lower[i] ?? ''), upper = number(value.upper[i] ?? '');
        check(!categorical || categoryKeys.has(categoryKey), 'chart.invalid-category');
        check(categorical || x !== null, 'chart.invalid-coordinate');
        check(sourceRow === null || Number.isInteger(sourceRow) && sourceRow > 0, 'chart.invalid-coordinate');
        check(y !== null || label === null, 'chart.invalid-coordinate');
        if (observationKey !== null) id(observationKey);
        numberOnAxis(x, xAxis);
        for (const ordinate of [y, lower, upper]) numberOnAxis(ordinate, yAxis);
        if (stepped) {
            check(x >= previous, 'chart.invalid-step-order');
            previous = x;
        }
        check(lower === null && upper === null ||
            y !== null && (lower === null || upper === null || lower <= upper), 'chart.invalid-interval');
        return { x, y, categoryKey, label, sourceRow, observationKey, lower, upper };
    });
    return { id: id(decodeContractText(value.id)), name: decodeContractText(value.name), role, connection, marker, groupKey, groupLabel,
        colorKey, color: value.color, dashed: value.dashed, emphasis: value.emphasis, points };
}

function checkBounds(series) {
    const groups = new Map(), lower = new Map(), upper = new Map(), controls = new Map();
    for (const item of series) {
        if (item.groupKey !== null) {
            check(!groups.has(item.groupKey) || groups.get(item.groupKey) === item.groupLabel, 'chart.invalid-binding');
            groups.set(item.groupKey, item.groupLabel);
        }
        if (item.role === 'LowerConfidence' || item.role === 'UpperConfidence') {
            const map = item.role === 'LowerConfidence' ? lower : upper;
            check(!map.has(item.groupKey), 'chart.invalid-interval');
            map.set(item.groupKey, item);
        } else if (item.role === 'LowerControl' || item.role === 'UpperControl') {
            let pair = controls.get(item.groupKey);
            if (!pair) {
                pair = { LowerControl: [], UpperControl: [] };
                controls.set(item.groupKey, pair);
            }
            pair[item.role].push(item);
        }
    }
    check(lower.size === upper.size, 'chart.invalid-interval');
    for (const [group, low] of lower) {
        checkBoundPair(low, upper.get(group));
    }
    for (const { LowerControl: lows, UpperControl: highs } of controls.values()) {
        if (lows.length === 0 || highs.length === 0) continue;
        check(lows.length === 1 && highs.length === 1, 'chart.invalid-interval');
        checkBoundPair(lows[0], highs[0]);
    }
}

function checkBoundPair(low, high) {
    check(high && low.connection === high.connection && low.points.length === high.points.length, 'chart.invalid-interval');
    for (const [index, a] of low.points.entries()) {
        const b = high.points[index];
        check(samePosition(a, b) && (a.y === null || b.y === null || a.y <= b.y), 'chart.invalid-interval');
    }
}

function samePosition(a, b) {
    return a.x === b.x && a.categoryKey === b.categoryKey;
}

function hasDrawableElement(series) {
    return series.points.some((point, index) => {
        if (point.y === null) return false;
        if (series.marker !== 'NoMarker' || point.label !== null && hasText(point.label) ||
            (point.lower ?? point.y) !== (point.upper ?? point.y)) return true;
        const preceding = series.points[index - 1];
        return series.connection !== 'Disconnected' && preceding !== undefined && preceding.y !== null &&
            (!samePosition(preceding, point) || preceding.y !== point.y);
    });
}

function readChart(value) {
    const result = metadata(value);
    const series = items(value.series, maxItems);
    if (result.availability !== 'Available') {
        check(value.xAxis === null && value.yAxis === null && series.length === 0 && !result.showLegend && result.legend.length === 0,
            'chart.partial-geometry');
        check(result.diagnostic.trim().length > 0, 'chart.missing-diagnostic');
        return { ...result, xAxis: null, yAxis: null, series: [] };
    }
    check(result.kind !== 'Unspecified', 'chart.unsupported-semantics');
    const xAxis = axis(value.xAxis, result.kind === 'Categorical'), yAxis = axis(value.yAxis, false);
    const categoryKeys = new Set(xAxis.categories.map(item => item.key));
    let total = 0;
    for (const item of series) {
        fields(item, ['count']);
        check(Number.isInteger(item.count) && item.count > 0, 'chart.invalid-count');
        total += item.count;
        check(total <= maxPoints, 'chart.resource-limit');
    }
    const decoded = series.map(item => readSeries(item, xAxis, yAxis, categoryKeys));
    const seriesIds = unique(decoded.map(item => item.id));
    check(decoded.some(hasDrawableElement), 'chart.empty-geometry');
    check(result.legend.every(entry => seriesIds.has(entry.key)), 'chart.invalid-binding');
    checkBounds(decoded);
    return { ...result, xAxis, yAxis, series: decoded };
}

export function readChartDocument(frames) {
    let count = -1, documentId, index = 0;
    const charts = [];
    for (const json of frames) {
        check(count === -1 || index < Math.max(1, count), 'chart.invalid-pages');
        const page = parseContract(json, schema);
        fields(page, ['documentId', 'index', 'count', 'required', 'chart']);
        check(items(page.required, maxPoints).length === 0, 'chart.unsupported-semantics');
        check(Number.isInteger(page.count) && page.count >= 0 && page.count <= maxItems, 'chart.resource-limit');
        const currentId = id(decodeContractText(page.documentId));
        if (count === -1) {
            count = page.count;
            documentId = currentId;
        }
        check(documentId === currentId && page.count === count && page.index === index &&
            (page.chart === null) === (count === 0), 'chart.invalid-pages');
        if (page.chart !== null) charts.push(readChart(page.chart));
        index++;
    }
    check(count >= 0 && index === Math.max(1, count), 'chart.invalid-pages');
    unique(charts.map(chart => chart.id));
    unique(charts.map(chart => chart.artifactId));
    return { id: documentId, charts };
}
