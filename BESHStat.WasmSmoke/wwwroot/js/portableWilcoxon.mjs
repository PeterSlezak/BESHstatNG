import { decodeContractBits, decodeContractScalar, decodeContractText, validateContract, validateContractFields } from './portableOutputContracts.mjs';
import { checkPairedMembership, readPairedObservation, readPairedSelection } from './portablePairedTTest.mjs';

const tableId = 'table-wilcoxon-signed-rank';
const maximumPairs = 5000;
const maximumWalshValues = 8388608;
const primaryLabels = [
    'Wilcoxon Signed Rank Test', 'Number of admitted data pairs', 'Number of nonzero differences',
    'Sum of ranks (positive differences)', 'Z score', 'Two sided p-value (ties and continuity corrected)',
    'Exact Two sided p-value', 'Exact Low-side p-value', 'Exact Upper-side p-value'
];
const shiftLabels = [
    'Hodges-Lehmann estimate of shift', 'Shift estimate', 'Nominal confidence level',
    'Interval lower limit', 'Interval upper limit', 'Attained confidence level', 'Interval method'
];
const signLabels = ['Sign Test', 'Number of positive differences', 'Number of negative differences', 'Two sided p-value'];

function readPairs(witness) {
    validateContract(Array.isArray(witness.pairs) && witness.pairs.length > 0 && witness.pairs.length <= maximumPairs
        && Array.isArray(witness.excluded) && witness.excluded.length <= maximumPairs
        && witness.candidateCount === witness.pairs.length + witness.excluded.length && witness.candidateCount <= maximumPairs
        && (witness.firstSource === null) === (witness.secondSource === null), 'Invalid Wilcoxon pair partition');
    const attached = witness.firstSource !== null;
    const firstSource = attached ? readPairedSelection(witness.firstSource) : null;
    const secondSource = attached ? readPairedSelection(witness.secondSource) : null;
    let firstOverlap = 0, lastOverlap = 0;
    if (attached) {
        validateContract(['workbookId', 'worksheetId', 'revision', 'dialect', 'header'].every(key => firstSource[key] === secondSource[key])
            && ['workbookName', 'worksheetName'].every(key => firstSource[key].toUpperCase() === secondSource[key].toUpperCase())
            && firstSource.column !== secondSource.column && firstSource.rowCount + secondSource.rowCount <= 2 * maximumPairs
            && (witness.headerMode !== 0 || firstSource.header) && (witness.headerMode !== 1 || !firstSource.header),
        'Wilcoxon source owners, roles, header or cell budget disagree');
        firstOverlap = Math.max(firstSource.startRow + Number(firstSource.header), secondSource.startRow + Number(secondSource.header));
        lastOverlap = Math.min(firstSource.startRow + firstSource.rowCount - 1, secondSource.startRow + secondSource.rowCount - 1);
        validateContract(firstOverlap <= lastOverlap && witness.candidateCount === lastOverlap - firstOverlap + 1,
            'Wilcoxon source overlap disagrees with the candidate count');
    } else validateContract(witness.excluded.length === 0, 'Detached Wilcoxon pairs cannot claim worksheet exclusions');

    const firstSeen = new Set(), secondSeen = new Set(), admitted = new Set();
    let priorRow = 0;
    const pairs = witness.pairs.map((record, index) => {
        validateContractFields(record, ['ordinal', 'originalOrdinal', 'first', 'second', 'difference']);
        validateContract(record.ordinal === index + 1, 'Missing, duplicate or reordered Wilcoxon pair');
        const first = readPairedObservation(record.first, firstSeen), second = readPairedObservation(record.second, secondSeen);
        const difference = decodeContractBits(record.difference, 8);
        validateContract(Number.isFinite(difference) && Object.is(difference, first.value - second.value),
            'Wilcoxon differences must equal first minus second in binary64');
        if (attached) {
            const row = first.worksheetRow;
            validateContract(row > priorRow && row >= firstOverlap && row <= lastOverlap && second.worksheetRow === row
                && record.originalOrdinal === row - firstOverlap + 1, 'Wilcoxon physical row or aligned ordinal disagrees');
            checkPairedMembership(first, firstSource);
            checkPairedMembership(second, secondSource);
            priorRow = row;
            admitted.add(record.originalOrdinal);
        } else validateContract(record.originalOrdinal === null && first.worksheetRow === 0 && first.worksheetColumn === 0
            && second.worksheetRow === 0 && second.worksheetColumn === 0, 'A detached Wilcoxon pair cannot claim a physical worksheet identity');
        return Object.freeze({ ordinal: record.ordinal, originalOrdinal: record.originalOrdinal, first, second, difference });
    });
    let prior = 0;
    const excluded = witness.excluded.map(record => {
        validateContractFields(record, ['ordinal', 'row', 'reason']);
        validateContract(Number.isInteger(record.ordinal) && record.ordinal > prior && record.ordinal <= witness.candidateCount
            && record.row === firstOverlap + record.ordinal - 1 && !admitted.has(record.ordinal)
            && ['unexpected-observation', 'incomplete-pair'].includes(record.reason), 'Invalid excluded Wilcoxon pair');
        prior = record.ordinal;
        return Object.freeze({ ordinal: record.ordinal, row: record.row, reason: record.reason });
    });
    return { firstSource, secondSource, pairs: Object.freeze(pairs), excluded: Object.freeze(excluded) };
}

function deriveRanks(differences) {
    const ranked = differences.filter(value => value !== 0).sort((a, b) => Math.abs(a) - Math.abs(b));
    const ranks = [];
    let w = 0, squares = 0, positive = 0, tie = false;
    for (let start = 0; start < ranked.length;) {
        let end = start + 1;
        while (end < ranked.length && Math.abs(ranked[end]) === Math.abs(ranked[start])) end++;
        const rank = (start + end + 1) / 2;
        tie ||= end - start > 1;
        for (let i = start; i < end; i++) {
            ranks.push(rank * 2);
            squares += rank * rank;
            if (ranked[i] > 0) { w += rank; positive++; }
        }
        start = end;
    }
    const m = ranks.length;
    const displacement = w - m * (m + 1) / 4;
    const corrected = Math.max(0, Math.abs(displacement) - .5);
    const z = m === 0 ? null : corrected === 0 ? 0 : Math.sign(displacement) * corrected / Math.sqrt(squares / 4);
    return { ranks, w, z, positive, negative: m - positive, tie };
}

function conditionalCounts(ranks, w) {
    const total = 1n << BigInt(ranks.length);
    const totalRank = ranks.length * (ranks.length + 1);
    const counts = Array(totalRank + 1).fill(0n);
    counts[0] = 1n;
    let reachable = 0;
    for (const rank of ranks) {
        for (let sum = reachable; sum >= 0; sum--) counts[sum + rank] += counts[sum];
        reachable += rank;
    }
    const observed = 2 * w, distance = Math.abs(2 * observed - totalRank);
    let lower = 0n, upper = 0n, two = 0n;
    for (let sum = 0; sum <= totalRank; sum++) {
        if (sum <= observed) lower += counts[sum];
        if (sum >= observed) upper += counts[sum];
        if (Math.abs(2 * sum - totalRank) >= distance) two += counts[sum];
    }
    return { counts, totals: [two, lower, upper, total] };
}

// Corroborates the stored binary64 probability. These are the same Cephes
// polynomials as the shared normal CDF. The positive erfc tail avoids cancellation.
const erfT = [9.6049737398705162, 90.026019720384269, 2232.0053459468431, 7003.3251411280507, 55592.301301039493];
const erfU = [1, 33.561714164750313, 521.35794978015269, 4594.3238297098014, 22629.000061389095, 49267.394260863592];
const erfcP = [.00000000024619698147353052, .56418956483106886, 7.4632105644226989, 48.637197098568137, 196.5208329560771,
    526.44519499547732, 934.52852717195765, 1027.5518868951572, 557.53533536939938];
const erfcQ = [1, 13.228195115474499, 86.707214088598974, 354.93777888781989, 975.70850174320549,
    1823.9091668790973, 2246.3376081871097, 1656.6630919416134, 557.53534081772773];
const erfcR = [.56418958354775506, 1.275366707599781, 5.0190504225118051, 6.160210979930536, 7.4097426995044895, 2.9788666537210022];
const erfcS = [1, 2.2605286322011726, 9.3960352493800148, 12.048953980809666, 17.081445074756591, 9.6089680906328585, 3.3690764510008151];
function polynomial(x, coefficients) { return coefficients.reduce((value, coefficient) => value * x + coefficient, 0); }
function expectedNormalP(z) {
    const x = Math.abs(z) / Math.SQRT2;
    if (x < 1) return 1 - x * polynomial(x * x, erfT) / polynomial(x * x, erfU);
    if (x * x > 745) return 0;
    return Math.exp(-x * x) * polynomial(x, x < 8 ? erfcP : erfcR) / polynomial(x, x < 8 ? erfcQ : erfcS);
}

function expectedSignP(positive, negative) {
    const n = positive + negative, k = Math.min(positive, negative);
    if (n <= 1 || positive === negative) return 1;
    let term = 1n, sum = 1n;
    for (let i = 1; i <= k; i++) {
        term = term * BigInt(n - i + 1) / BigInt(i);
        sum += term;
    }
    const shift = Math.max(0, sum.toString(2).length - 53);
    const mantissa = Number(sum >> BigInt(shift));
    // Scale in two steps for representable extreme tails.
    return Math.min(1, (mantissa * 2 ** (shift - n + 513)) * 2 ** -512);
}

function finiteBits(bits) {
    if (bits === null) return null;
    const value = decodeContractBits(bits, 8);
    validateContract(Number.isFinite(value), 'Invalid nonfinite Wilcoxon inference');
    return value;
}

function nearProbability(actual, expected, tolerance) {
    return actual !== null && actual >= 0 && actual <= 1
        && Math.abs(actual - expected) <= Math.max(2 * Number.MIN_VALUE, tolerance * expected);
}

function midpoint(a, b) {
    const sum = a + b;
    return Number.isFinite(sum) ? sum / 2 : a / 2 + b / 2;
}

function checkShift(witness, values, rank, distribution, alpha) {
    const n = values.length, length = n * (n + 1) / 2, constant = values.every(value => value === values[0]);
    const estimate = finiteBits(witness.shift), lower = finiteBits(witness.lower), upper = finiteBits(witness.upper);
    const attained = finiteBits(witness.attained);
    let reason = 'None', method = 'None', cutoff = -1, expectedAttained = null;
    const withinBudget = constant || (length <= maximumWalshValues && witness.shiftReason !== 'WalshResourceLimit');
    if (!withinBudget) reason = 'WalshResourceLimit';
    else if (n < 4) reason = 'InsufficientPairs';
    else if (rank.tie || rank.ranks.length !== n) reason = 'TiesOrZeros';
    else if (distribution !== null) {
        const total = distribution.totals[3], maximumTail = BigInt(Math.floor(alpha / 2 * Number(total)));
        let cumulative = 0n;
        for (let k = 0; k < Math.floor(length / 2); k++) {
            if (cumulative + distribution.counts[2 * k] > maximumTail) break;
            cumulative += distribution.counts[2 * k];
            cutoff = k;
        }
        if (cutoff < 0) reason = 'UnattainableLevel';
        else {
            method = 'Exact';
            expectedAttained = 1 - 2 * Number(cumulative) / Number(total);
        }
    } else method = 'NormalApproximation';
    validateContract(witness.intervalMethod === method && witness.shiftReason === reason && attained === expectedAttained
        && (estimate !== null) === withinBudget && (lower !== null) === (method !== 'None')
        && (upper !== null) === (method !== 'None'), 'Inconsistent Wilcoxon shift availability');
    const minimum = Math.min(...values), maximum = Math.max(...values);
    if (estimate !== null) validateContract(estimate >= minimum && estimate <= maximum
        && (lower === null || (lower >= minimum && lower <= estimate && estimate <= upper && upper <= maximum)),
    'Wilcoxon shift or interval outside the Walsh domain');
    if (constant) validateContract(estimate === values[0], 'Wilcoxon constant shift disagrees');
    else if (withinBudget && n <= 60) {
        const walsh = [];
        for (let i = 0; i < n; i++) for (let j = i; j < n; j++) walsh.push(midpoint(values[i], values[j]));
        walsh.sort((a, b) => a - b);
        const middle = Math.floor(length / 2);
        const median = length % 2 === 0 ? midpoint(walsh[middle - 1], walsh[middle]) : walsh[middle];
        validateContract(estimate === median && (cutoff === -1
            || (lower === walsh[cutoff] && upper === walsh[length - cutoff - 1])), 'Wilcoxon Walsh order statistics disagree');
    }
    // For larger samples the managed reader recalculates the bounded Walsh
    // array. JavaScript corroborates domain, availability and ordered bounds.
    return { estimate, lower, upper, attained, method, reason };
}

function checkStructure(table, labels, pRows) {
    validateContract(table.rows === labels.length && table.columns === 2 && table.titleRows === 0 && table.footerRows === 0
        && table.headerTopRows === 1 && table.headerLeftColumns === 0 && table.isResultTable && table.pvalueColumns.length === 0
        && table.pvalueCells.length === pRows.length && pRows.every((row, i) => table.pvalueCells[i].row === row
            && table.pvalueCells[i].column === 2)
        && labels.every((label, index) => table.values[2 * index].kind === 'string' && table.values[2 * index].value === label)
        && (table.values[1].value === null || table.values[1].value === ''), 'Wilcoxon report labels, layout or p-value roles disagree');
}

function binaryCell(table, row, bits) {
    const cell = table.values[2 * row + 1];
    validateContract(bits === null ? cell.kind === 'null' : cell.kind === 'double' && cell.bits === bits,
        'Wilcoxon report cell does not match the stored binary64 inference');
}

function scalarCell(table, row, kind, value) {
    const cell = table.values[2 * row + 1];
    validateContract(cell.kind === kind && Object.is(cell.value, value), 'Wilcoxon report cell disagrees');
}

function checkDescriptive(table, stored, names, samples) {
    const shape = ['rows', 'columns', 'titleRows', 'headerTopRows', 'headerLeftColumns', 'footerRows', 'isResultTable'];
    validateContractFields(stored, [...shape, 'values', 'pvalueColumns', 'pvalueCells']);
    validateContract(shape.every(key => table[key] === stored[key]) && table.rows === 19 && table.columns === 4
        && table.titleRows === 1 && table.headerTopRows === 1 && table.headerLeftColumns === 0 && table.footerRows === 0
        && table.isResultTable && Array.isArray(stored.values) && stored.values.length === table.values.length
        && Array.isArray(stored.pvalueColumns) && stored.pvalueColumns.length === 0 && table.pvalueColumns.length === 0
        && Array.isArray(stored.pvalueCells) && stored.pvalueCells.length === table.pvalueCells.length,
    'Invalid Wilcoxon descriptive layout');
    for (let i = 0; i < table.values.length; i++) {
        const actual = table.values[i], expected = decodeContractScalar(stored.values[i]);
        validateContract(expected.kind === actual.kind && (actual.bits !== undefined ? actual.bits === expected.bits : actual.value === expected.value)
            && (actual.kind !== 'double' || Number.isFinite(actual.value)), 'Wilcoxon descriptive values disagree');
    }
    const value = (row, column) => table.values[4 * row + column].value;
    validateContract(value(0, 0) === 'Descriptive Statistics' && value(2, 0) === 'Valid Data'
        && value(14, 0) === 'Minimum' && value(15, 0) === 'Maximum' && value(18, 0) === 'Two-sided p-value', 'Invalid Wilcoxon descriptive labels');
    const pColumns = [];
    for (let column = 1; column <= 3; column++) {
        const sample = samples[column - 1];
        validateContract(value(1, column) === names[column - 1] && value(2, column) === BigInt(sample.length)
            && value(14, column) === Math.min(...sample) && value(15, column) === Math.max(...sample),
        'Wilcoxon descriptive measurements disagree with admitted pairs');
        const p = value(18, column);
        if (p !== null) {
            validateContract(typeof p === 'number' && p >= 0 && p <= 1, 'Invalid Wilcoxon descriptive probability');
            pColumns.push(column + 1);
        }
    }
    validateContract(table.pvalueCells.length === pColumns.length && pColumns.every((column, i) => {
        const address = stored.pvalueCells[i], actual = table.pvalueCells[i];
        validateContractFields(address, ['row', 'column']);
        return address.row === 17 && address.column === column && actual.row === 17 && actual.column === column;
    }), 'Wilcoxon descriptive p-value roles disagree');
}

export function validateWilcoxonOutput(artifacts, witness, hasOtherWitness) {
    const primary = artifacts.find(item => item.id === tableId);
    if (witness === undefined) {
        validateContract(primary === undefined, 'A Wilcoxon table requires its preparation witness');
        return null;
    }
    validateContractFields(witness, ['version', 'method', 'alpha', 'headerMode', 'unexpectedCells', 'firstName', 'secondName', 'firstSource', 'secondSource',
        'pairs', 'candidateCount', 'excluded', 'status', 'nonzero', 'positive', 'negative', 'w', 'z', 'normalP', 'exactCounts',
        'shift', 'lower', 'upper', 'attained', 'intervalMethod', 'shiftReason', 'signP', 'includeSignTest', 'includeDescriptive', 'descriptive']);
    validateContract(primary?.kind === 'table' && !hasOtherWitness && witness.version === 1 && witness.method === 'wilcoxon-signed-midranks'
        && typeof witness.includeSignTest === 'boolean' && typeof witness.includeDescriptive === 'boolean'
        && [0, 1, 2].includes(witness.headerMode) && [0, 1, 2].includes(witness.unexpectedCells)
        && !artifacts.some(item => item.kind === 'plot'), 'Invalid Wilcoxon preparation witness or artifacts');
    const alpha = finiteBits(witness.alpha);
    validateContract(alpha !== null && alpha >= .001 && alpha <= .999, 'Invalid Wilcoxon alpha');
    const firstName = decodeContractText(witness.firstName), secondName = decodeContractText(witness.secondName);
    validateContract(primary.caption === 'First measurement: ' + firstName + ' | Second measurement: ' + secondName,
        'Wilcoxon measurement labels disagree');
    const binding = readPairs(witness), differences = binding.pairs.map(pair => pair.difference);
    const rank = deriveRanks(differences), m = rank.ranks.length, w = finiteBits(witness.w), z = finiteBits(witness.z);
    const normalP = finiteBits(witness.normalP), signP = finiteBits(witness.signP);
    validateContract(witness.status === (m === 0 ? 'NoNonzeroDifferences' : 'Available')
        && witness.nonzero === m && witness.positive === rank.positive && witness.negative === rank.negative && w === rank.w && Object.is(z, rank.z)
        && nearProbability(normalP, expectedNormalP(rank.z ?? 0), 2e-12)
        && (witness.includeSignTest ? nearProbability(signP, expectedSignP(rank.positive, rank.negative), 1e-8) : signP === null),
    'Wilcoxon ranks, sign counts or probabilities disagree');
    const hasExact = m > 0 && m <= 60;
    validateContract((witness.exactCounts !== null) === hasExact, 'Wilcoxon exact availability disagrees with the nonzero count');
    const distribution = hasExact ? conditionalCounts(rank.ranks, w) : null;
    if (hasExact) {
        validateContract(Array.isArray(witness.exactCounts) && witness.exactCounts.length === 4
            && distribution.totals.every((count, i) => count.toString() === witness.exactCounts[i]),
        'Wilcoxon exact counts disagree with the labelled sign distribution');
    }
    const exact = hasExact ? distribution.totals.slice(0, 3).map(count => Number(count) / Number(distribution.totals[3])) : null;
    const shift = checkShift(witness, differences, rank, distribution, alpha);
    const tables = artifacts.filter(item => item.kind === 'table');
    validateContract((witness.descriptive !== null) === witness.includeDescriptive
        && tables.length === 2 + Number(witness.includeSignTest) + Number(witness.includeDescriptive)
        && tables.every((item, index) => item.id === (index === 0 ? tableId : 'table-' + index)),
    'Wilcoxon table order, identity or supplements disagree');
    const main = primary.table;
    checkStructure(main, primaryLabels.slice(0, hasExact ? 9 : 7), hasExact ? [5, 6, 7, 8] : [5]);
    scalarCell(main, 1, 'int32', BigInt(differences.length));
    scalarCell(main, 2, 'int32', BigInt(m));
    binaryCell(main, 3, witness.w);
    binaryCell(main, 4, witness.z);
    binaryCell(main, 5, witness.normalP);
    if (hasExact) exact.forEach((value, i) => scalarCell(main, 6 + i, 'double', value));
    else binaryCell(main, 6, null);
    const shiftTable = tables[1].table;
    checkStructure(shiftTable, shiftLabels, []);
    binaryCell(shiftTable, 1, witness.shift);
    scalarCell(shiftTable, 2, 'double', 1 - alpha);
    binaryCell(shiftTable, 3, witness.lower);
    binaryCell(shiftTable, 4, witness.upper);
    binaryCell(shiftTable, 5, witness.attained);
    scalarCell(shiftTable, 6, 'string', shift.method);
    if (witness.includeSignTest) {
        const signs = tables[2].table;
        checkStructure(signs, signLabels, [3]);
        scalarCell(signs, 1, 'double', rank.positive);
        scalarCell(signs, 2, 'double', rank.negative);
        binaryCell(signs, 3, witness.signP);
    }
    if (witness.includeDescriptive) checkDescriptive(tables.at(-1).table, witness.descriptive,
        [firstName, secondName, 'Difference: ' + firstName + ' - ' + secondName],
        [binding.pairs.map(pair => pair.first.value), binding.pairs.map(pair => pair.second.value), differences]);
    const warnings = new Set(artifacts.filter(item => item.kind === 'diagnostic' && item.diagnostic.severity === 1)
        .map(item => item.diagnostic.code));
    validateContract(warnings.has('WILCOXON_NO_NONZERO_DIFFERENCES') === (m === 0)
        && warnings.has('WILCOXON_EXACT_UNAVAILABLE') === (m > 60)
        && warnings.has('WILCOXON_SHIFT_INTERVAL_UNAVAILABLE') === (shift.method === 'None'),
    'Wilcoxon inference diagnostics disagree with availability');
    return Object.freeze({ method: witness.method, alpha, firstName, secondName, ...binding, candidateCount: witness.candidateCount,
        status: witness.status, nonzero: m, positive: rank.positive, negative: rank.negative, w, z, normalP, exact,
        exactCounts: distribution?.totals ?? null, shift: Object.freeze(shift), signP, includeSignTest: witness.includeSignTest,
        includeDescriptive: witness.includeDescriptive });
}
