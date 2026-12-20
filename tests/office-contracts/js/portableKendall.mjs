import { decodeContractBits, decodeContractText, validateContract, validateContractFields } from './portableOutputContracts.mjs';
import { readRankInput, validateDescriptives } from './portableSpearman.mjs';

const tableId = 'table-kendall-rank-correlation';
const heading = "Kendall's tau-b correlation coefficient";
const labels = ['Number of valid data pairs', 'Tau-b', null, 'Two-sided p-value (approx.)', 'Low-side p-value (approx.)',
    'Upper-side p-value (approx.)', 'Exact Two sided p-value', 'Exact Low-side p-value', 'Exact Upper-side p-value'];
const subtractiveTailZ = 3.7190164854556804;

export function validateKendallOutput(artifacts, witness, hasOtherWitness) {
    const tables = artifacts.filter(item => item.kind === 'table');
    const primary = tables.find(item => item.id === tableId);
    if (witness === undefined) {
        validateContract(!primary && !tables.some(item => item.table.values[0]?.value === heading),
            'Kendall output requires a completed Kendall result');
        return null;
    }
    validateContractFields(witness, ['version', 'method', 'input', 'alpha', 'reason', 'confidenceLabel', 'includeDescriptive']);
    validateContract(primary && !hasOtherWitness && [1, 2].includes(witness.version) && witness.method === 'kendall-tau-b'
        && typeof witness.includeDescriptive === 'boolean' && !artifacts.some(item => item.kind === 'plot'), 'Invalid Kendall analysis or artifacts');
    const input = readRankInput(witness.input);
    const x = input.pairs.map(pair => pair.first.value), y = input.pairs.map(pair => pair.second.value);
    const n = x.length, alpha = decodeContractBits(witness.alpha, 8);
    const corrected = witness.version === 2;
    const [reason, hasTies] = domain(x, y, corrected);
    const tau = witness.tau == null ? null : decodeContractBits(witness.tau, 8);
    validateContract(alpha >= .001 && alpha <= .999 && reason === witness.reason && (tau !== null) === (reason === 'None')
        && (tau === null || (Number.isFinite(tau) && Math.abs(tau) <= 1)), 'Invalid Kendall alpha, coefficient or availability');

    const normal = readNormal(witness.normal ?? null, n, tau, hasTies, corrected);
    const exact = readExact(witness.exact ?? null, n, tau, hasTies, corrected);
    const limits = readLimits(witness.limits ?? null, tau);
    const confidenceLabel = decodeContractText(witness.confidenceLabel);
    const level = /^Approximate (.+)% Confidence Interval$/.exec(confidenceLabel);
    validateContract(level && Math.abs(displayNumber(level[1]) - 100 * (1 - alpha)) <= 1e-10,
        'Kendall confidence level disagrees with alpha');
    validatePrimary(primary.table, witness, confidenceLabel, n);

    const hasDescriptives = witness.descriptive != null;
    const skippedDescriptives = artifacts.some(item => item.kind === 'diagnostic'
        && item.diagnostic.severity === 1 && item.diagnostic.code === 'KENDALL_DESCRIPTIVE_UNAVAILABLE');
    validateContract(tables.length === (hasDescriptives ? 2 : 1) && tables[0] === primary
        && (!hasDescriptives || (witness.includeDescriptive && tables[1].id === 'table-1'))
        && skippedDescriptives === (witness.includeDescriptive && !hasDescriptives), 'Kendall descriptive selection or artifacts disagree');
    if (hasDescriptives) validateDescriptives(tables[1].table, witness.descriptive, [input.firstName, input.secondName], [x, y]);
    return Object.freeze({ ...input, method: witness.method, alpha, reason, tau, normal, exact, limits });
}

// Recheck the native numeric-domain guard without calculating tau or any probability.
function domain(x, y, corrected) {
    if (x.length < 2) return ['InsufficientPairs', false];
    const left = axis(x), right = axis(y), hasTies = left.ties > 0 || right.ties > 0;
    if (left.distinct.length < 2 || right.distinct.length < 2) return ['ConstantMeasurement', hasTies];
    if (corrected) return [x.length <= 5000 ? 'None' : 'PairRange', hasTies];
    const pairs = x.length * (x.length - 1) / 2;
    if (pairs > 2000000 || (pairs - left.ties) * (pairs - right.ties) > 2147483647) return ['PairRange', hasTies];
    if (!finiteRange(left.distinct) || !finiteRange(right.distinct) || minimumGap(left.distinct) * minimumGap(right.distinct) === 0)
        return ['NumericScale', hasTies];
    return ['None', hasTies];
}

function axis(values) {
    const counts = new Map();
    let ties = 0;
    for (const value of values) {
        const previous = counts.get(value) ?? 0;
        ties += previous;
        counts.set(value, previous + 1);
    }
    return { ties, distinct: Array.from(counts.keys()).sort((a, b) => a - b) };
}

function finiteRange(sorted) {
    return Number.isFinite(sorted[sorted.length - 1] - sorted[0]);
}

function minimumGap(sorted) {
    let gap = Infinity;
    for (let i = 1; i < sorted.length; i++) gap = Math.min(gap, sorted[i] - sorted[i - 1]);
    return gap;
}

function probability(bits) {
    const value = decodeContractBits(bits, 8);
    validateContract(value >= 0 && value <= 1, 'Invalid Kendall probability');
    return value;
}

function readNormal(record, n, tau, hasTies, corrected) {
    if (tau === null || (!corrected && hasTies)) {
        validateContract(record === null, 'Kendall normal inference is unavailable');
        return null;
    }
    validateContractFields(record, ['lower']);
    const z = tau / Math.sqrt((4 * n + 10) / (9 * n * (n - 1)));
    const reliable = corrected || Math.abs(z) <= subtractiveTailZ;
    validateContract((record.twoSided != null) === reliable && (record.upper != null) === (reliable || z < 0),
        'Kendall normal tail availability disagrees');
    const twoSided = record.twoSided == null ? null : probability(record.twoSided);
    const lower = probability(record.lower), upper = record.upper == null ? null : probability(record.upper);
    validateContract((upper === null || Math.abs(lower + upper - 1) <= 2e-15)
        && (twoSided === null || tailsAgree(twoSided, 2 * Math.min(lower, upper), corrected)), 'Kendall normal tails disagree');
    return Object.freeze({ twoSided, lower, upper });
}

function tailsAgree(actual, expected, corrected) {
    return Math.abs(actual - expected) <= (corrected ? Math.max(Number.MIN_VALUE, expected * 4e-13) : 2e-15);
}

function readExact(record, n, tau, hasTies, corrected) {
    validateContract((record !== null) === (tau !== null && (n <= 10 || (corrected && n <= 29 && !hasTies))), 'Kendall exact inference availability disagrees');
    if (record === null) return null;
    validateContract(Array.isArray(record) && record.length === 3, 'Invalid Kendall exact inference fields');
    const values = record.map(probability), [p, lower, upper] = values;
    if (n > 10) {
        const expected = tau === 0 ? 1 : 2 * (tau < 0 ? lower : upper);
        validateContract(p > 0 && lower > 0 && upper > 0 && lower + upper >= 1 - 2e-15
            && tailsAgree(p, expected, true), 'Kendall exact inversion probabilities disagree');
        return Object.freeze(values);
    }
    let permutations = 1;
    for (let i = 2; i <= n; i++) permutations *= i;
    const masses = values.map(value => value * permutations);
    const counts = masses.map(Math.round);
    validateContract(counts.every((count, i) => count >= 1 && Math.abs(count - masses[i]) <= 1e-8)
        && counts[1] + counts[2] > permutations && p >= (tau < 0 ? lower : upper)
        && (tau !== 0 || p === 1), 'Kendall conditional permutation probabilities disagree');
    return Object.freeze(values);
}

function readLimits(record, tau) {
    validateContract((record !== null) === (tau !== null), 'Kendall confidence interval availability disagrees');
    if (record === null) return null;
    validateContract(Array.isArray(record) && record.length === 2, 'Invalid Kendall confidence interval bounds');
    const limits = record.map(bits => decodeContractBits(bits, 8)), [lower, upper] = limits;
    validateContract(lower >= -1 && lower <= tau && upper <= 1 && upper >= tau, 'Invalid Kendall confidence interval bounds');
    return Object.freeze(limits);
}

function displayNumber(value) {
    const text = value.replace(/[,\u066b]/g, '.').replaceAll('\u2212', '-').replace(/[\u061c\u200e\u200f]/g, '');
    validateContract(/^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:e[+-]?[0-9]+)?$/i.test(text), 'Invalid Kendall display number');
    return Number(text);
}

function validatePrimary(table, witness, label, n) {
    const rows = witness.exact == null ? 8 : 10;
    const [title, empty1, empty2, , count] = table.values;
    validateContract(table.rows === rows && table.columns === 3 && table.titleRows === 0 && table.footerRows === 0
        && table.headerTopRows === 1 && table.headerLeftColumns === 0 && table.isResultTable && table.pvalueColumns.length === 0
        && title.kind === 'string' && title.value === heading && [empty1, empty2].every(cell => cell.value === null || cell.value === '')
        && count.kind === 'int32' && count.value === BigInt(n), 'Kendall primary table layout disagrees');

    const normal = witness.normal, exact = witness.exact, limits = witness.limits;
    const secondColumn = [null, null, witness.tau, limits?.[0], normal?.twoSided, normal?.lower, normal?.upper,
        exact?.[0], exact?.[1], exact?.[2]];
    const pRows = [];
    for (let row = 1; row < rows; row++) {
        const [rowLabel, value, last] = table.values.slice(row * 3, row * 3 + 3);
        validateContract(rowLabel.kind === 'string' && rowLabel.value === (row === 3 ? label : labels[row - 1]), 'Kendall table labels disagree');
        if (row > 1) checkBinaryCell(value, secondColumn[row]);
        checkBinaryCell(last, row === 3 ? limits?.[1] : null);
        if (row >= 4 && secondColumn[row] != null) pRows.push(row);
    }
    validateContract(table.pvalueCells.length === pRows.length
        && table.pvalueCells.every((cell, i) => cell.row === pRows[i] && cell.column === 2), 'Kendall p-value cell roles disagree');
}

function checkBinaryCell(cell, bits) {
    validateContract(bits == null ? cell.kind === 'null' : cell.kind === 'double' && cell.bits === bits,
        'Kendall table values disagree with the completed result');
}
