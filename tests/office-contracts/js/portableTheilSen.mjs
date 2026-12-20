import { decodeContractBits, decodeContractText, validateContract, validateContractFields } from './portableOutputContracts.mjs';
import { readRankInput, validateDescriptives } from './portableSpearman.mjs';

const tableId = 'table-theil-sen-simple-regression';
const key = 'theil-sen-fit';
const kind = 'theil-sen-scatter';
const plotTitle = 'Theil-Sen nonparametric regression plot';
const labels = ['Theil-Sen nonparametric linear regression', 'Number of data points', 'Number of X-ties',
    'Median slope', 'Intercept', 'Equation', 'Slope confidence lower', 'Slope confidence upper', 'Significance level', 'Valid slopes'];

export function validateTheilSenOutput(artifacts, witness, hasOtherWitness) {
    const tables = artifacts.filter(item => item.kind === 'table');
    const plots = artifacts.filter(item => item.kind === 'plot');
    if (witness === undefined) {
        validateContract(!tables.some(item => item.id === tableId || item.table.values[0]?.value === labels[0])
            && !plots.some(item => item.reference.key === key || item.reference.data?.kind === kind),
        'Theil-Sen output requires a completed model witness');
        return null;
    }
    validateContractFields(witness, ['version', 'method', 'input', 'alpha', 'xTies', 'slope', 'intercept',
        'equation', 'interval', 'plotState', 'includeDescriptive', 'descriptive']);
    const corrected = witness.version === 2;
    validateContract(!hasOtherWitness && [1, 2].includes(witness.version) && witness.method === 'theil-sen-separate-medians'
        && (corrected ? ['approximate', 'unavailable'].includes(witness.interval) : witness.interval === 'withheld')
        && typeof witness.includeDescriptive === 'boolean', 'Invalid Theil-Sen witness');
    const input = readRankInput(witness.input);
    const x = input.pairs.map(pair => pair.first.value), y = input.pairs.map(pair => pair.second.value);
    const groups = tieGroups(x);
    const tied = groups.reduce((total, count) => total + count * (count - 1) / 2, 0);
    const valid = x.length * (x.length - 1) / 2 - tied;
    const alpha = decodeContractBits(witness.alpha, 8), slope = finiteOrNull(witness.slope);
    const intercept = finiteOrNull(witness.intercept), equation = witness.equation === null ? null : decodeContractText(witness.equation);
    const pointFit = slope !== null && intercept !== null;
    validateContract(x.length >= 2 && x.length <= 2000 && tied === witness.xTies && valid >= 1
        && (corrected || pointFit) && (equation !== null) === pointFit && (pointFit || witness.plotState === 'unavailable')
        && alpha >= .001 && alpha <= .999, 'Invalid Theil-Sen pair counts or fitted values');
    const [confidenceLower, confidenceUpper] = readPair(witness.limits, witness.interval === 'approximate');
    if (confidenceLower !== null) {
        const n = x.length;
        validateContract(confidenceLower <= confidenceUpper && (slope === null || (confidenceLower <= slope && slope <= confidenceUpper))
            && n * (n - 1) * (2 * n + 5) > tieMoment(groups) + tieMoment(tieGroups(y)), 'Invalid Theil-Sen confidence limits');
    }
    const endpoints = readPair(witness.endpoints, corrected && ['included', 'table-only'].includes(witness.plotState));
    if (endpoints[0] !== null && endpoints[0] !== endpoints[1])
        validateContract((endpoints[1] > endpoints[0] ? 1 : -1) === Math.sign(slope), 'Theil-Sen fitted endpoints contradict the slope direction');
    validateContract(tables.length === (witness.includeDescriptive ? 2 : 1) && tables[0]?.id === tableId,
        'Unexpected Theil-Sen report order');
    const table = tables[0].table;
    validateContract(table.rows === labels.length && table.columns === 2 && table.titleRows === 1
        && table.headerLeftColumns === 1 && table.headerTopRows === 0 && table.footerRows === 0
        && table.pvalueColumns.length === 0 && table.pvalueCells.length === 0,
    'Invalid Theil-Sen report structure');
    const expected = [
        ['null', null], ['int32', BigInt(x.length)], ['int64', BigInt(tied)], optionalCell('double', witness.slope),
        optionalCell('double', witness.intercept), optionalCell('string', equation),
        optionalCell('double', witness.limits?.[0] ?? null), optionalCell('double', witness.limits?.[1] ?? null),
        ['double', witness.alpha], ['int64', BigInt(valid)]
    ];
    for (let i = 0; i < labels.length; i++) {
        const label = table.values[2 * i], cell = table.values[2 * i + 1];
        const [type, value] = expected[i];
        const expectedLabel = corrected && (i === 6 || i === 7)
            ? (i === 6 ? 'Approximate slope confidence lower' : 'Approximate slope confidence upper') : labels[i];
        validateContract(label.kind === 'string' && label.value === expectedLabel && cell.kind === type
            && (type === 'double' ? cell.bits === value : cell.value === value),
        'Theil-Sen report contradicts the completed model');
    }
    if (witness.includeDescriptive) {
        validateContract(tables[1].id === 'table-1', 'Unexpected Theil-Sen descriptive table');
        validateDescriptives(tables[1].table, witness.descriptive, [input.secondName, input.firstName], [y, x]);
    } else validateContract(witness.descriptive === null, 'Unexpected Theil-Sen descriptives');
    if (witness.plotState === 'included') {
        validateContract(plots.length === 1, 'Theil-Sen requires one fitted plot');
        validatePlot(plots[0], input, x, y, slope, intercept, corrected ? endpoints : null);
    } else validateContract(['table-only', 'unavailable'].includes(witness.plotState) && plots.length === 0,
        'Theil-Sen plot availability disagrees with the document');
    return Object.freeze({ ...input, alpha, slope, intercept, equation, xTies: tied, validSlopes: valid,
        confidenceLower, confidenceUpper });
}

function tieGroups(values) {
    const groups = new Map();
    for (const value of values) groups.set(value, (groups.get(value) ?? 0) + 1);
    return Array.from(groups.values());
}

function tieMoment(groups) {
    return groups.reduce((total, count) => total + count * (count - 1) * (2 * count + 5), 0);
}

function finiteOrNull(bits) {
    if (bits === null) return null;
    const value = decodeContractBits(bits, 8);
    validateContract(Number.isFinite(value), 'Theil-Sen numeric value must be finite');
    return value;
}

function readPair(bits, expected) {
    validateContract((bits !== undefined) === expected, 'Theil-Sen numeric availability disagrees');
    if (!expected) return [null, null];
    validateContract(Array.isArray(bits) && bits.length === 2 && bits.every(value => typeof value === 'string'),
        'Theil-Sen numeric pair is incomplete');
    return bits.map(finiteOrNull);
}

function optionalCell(type, value) {
    return [value === null ? 'null' : type, value];
}

function validatePlot(artifact, input, x, y, slope, intercept, endpoints) {
    const plot = artifact.reference.data?.scatterGeometry;
    validateContract(artifact.id === 'plot-' + key && artifact.reference.key === key && artifact.reference.data?.kind === kind
        && plot?.available && !plot.logarithmic && plot.key === key && plot.title === plotTitle
        && plot.xTitle === input.firstName && plot.yTitle === input.secondName && plot.series.length === 2,
    'Theil-Sen plot axes or identity disagree');
    const [observed, fitted] = plot.series;
    const labels = input.pairs.map(pair => pair.first.worksheetRow > 0 ? 'Row ' + pair.first.worksheetRow : 'Pair ' + pair.ordinal);
    validateContract(observed.name === 'Observed pairs' && observed.markers && !observed.connect && !observed.dashed
        && observed.x.length === x.length && x.every((value, i) => observed.x[i] === value && observed.y[i] === y[i] && observed.labels[i] === labels[i])
        && fitted.name === 'Nonparametric Fit' && !fitted.markers && fitted.connect && !fitted.dashed
        && fitted.labels.length === 0 && fitted.x.length === 2 && fitted.x[0] === Math.min(...x) && fitted.x[1] === Math.max(...x)
        && fitted.x.every((value, i) => fitted.y[i] === (endpoints === null ? intercept + slope * value : endpoints[i])),
    'Theil-Sen plot disagrees with the admitted rows or fitted endpoints');
}
