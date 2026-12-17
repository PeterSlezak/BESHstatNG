import { decodeContractBits, decodeContractScalar, decodeContractText, validateContract, validateContractFields } from './portableOutputContracts.mjs';
import { checkPairedMembership, readPairedObservation, readPairedSelection } from './portablePairedTTest.mjs';

const tableId = 'table-spearman-rank-correlation';
const maximumPairs = 5000;
const labels = [
    'Number of valid data pairs', 'Rho', null, 'Two-sided p-value (approx.)', 'Low-side p-value (approx.)',
    'Upper-side p-value (approx.)', 'Exact Two sided p-value', 'Exact Low-side p-value', 'Exact Upper-side p-value'
];
const tableShape = ['rows', 'columns', 'titleRows', 'headerTopRows', 'headerLeftColumns', 'footerRows', 'isResultTable'];

function readSpearmanPairs(witness) {
    validateContract(Array.isArray(witness.pairs) && witness.pairs.length <= maximumPairs
        && Array.isArray(witness.excluded) && witness.excluded.length <= maximumPairs
        && witness.candidateCount === witness.pairs.length + witness.excluded.length && witness.candidateCount <= maximumPairs
        && (witness.firstSource === null) === (witness.secondSource === null), 'Invalid Spearman pair partition');
    const attached = witness.firstSource !== null;
    const firstSource = attached ? readPairedSelection(witness.firstSource) : null;
    const secondSource = attached ? readPairedSelection(witness.secondSource) : null;
    let firstOverlap = 0, lastOverlap = 0;
    if (attached) {
        validateContract(['workbookId', 'worksheetId', 'revision', 'dialect', 'header'].every(key => firstSource[key] === secondSource[key])
            && ['workbookName', 'worksheetName'].every(key => firstSource[key].toUpperCase() === secondSource[key].toUpperCase())
            && firstSource.column !== secondSource.column && firstSource.rowCount + secondSource.rowCount <= 2 * maximumPairs,
        'Spearman source owners, roles or cell budget disagree');
        firstOverlap = Math.max(firstSource.startRow + Number(firstSource.header), secondSource.startRow + Number(secondSource.header));
        lastOverlap = Math.min(firstSource.startRow + firstSource.rowCount - 1, secondSource.startRow + secondSource.rowCount - 1);
        validateContract(firstOverlap <= lastOverlap && witness.candidateCount === lastOverlap - firstOverlap + 1,
            'Spearman source overlap disagrees with the candidate count');
    } else validateContract(witness.excluded.length === 0, 'Detached Spearman pairs cannot claim worksheet exclusions');
    const firstSeen = new Set(), secondSeen = new Set(), admitted = new Set();
    let priorRow = 0;
    const pairs = witness.pairs.map((record, index) => {
        validateContractFields(record, ['ordinal', 'originalOrdinal', 'first', 'second']);
        validateContract(record.ordinal === index + 1, 'Missing, duplicate or reordered Spearman pair');
        const first = readPairedObservation(record.first, firstSeen), second = readPairedObservation(record.second, secondSeen);
        if (attached) {
            const row = first.worksheetRow;
            validateContract(row > priorRow && row >= firstOverlap && row <= lastOverlap && second.worksheetRow === row
                && record.originalOrdinal === row - firstOverlap + 1, 'Spearman physical row or aligned ordinal disagrees');
            checkPairedMembership(first, firstSource);
            checkPairedMembership(second, secondSource);
            priorRow = row;
            admitted.add(record.originalOrdinal);
        } else validateContract(record.originalOrdinal === null && first.worksheetRow === 0 && first.worksheetColumn === 0
            && second.worksheetRow === 0 && second.worksheetColumn === 0, 'A detached Spearman pair cannot claim a physical worksheet identity');
        return Object.freeze({ ordinal: record.ordinal, originalOrdinal: record.originalOrdinal, first, second });
    });
    let prior = 0;
    const excluded = witness.excluded.map(record => {
        validateContractFields(record, ['ordinal', 'row', 'reason']);
        validateContract(Number.isInteger(record.ordinal) && record.ordinal > prior && record.ordinal <= witness.candidateCount
            && record.row === firstOverlap + record.ordinal - 1 && !admitted.has(record.ordinal)
            && ['unexpected-observation', 'incomplete-pair'].includes(record.reason), 'Invalid excluded Spearman pair');
        prior = record.ordinal;
        return Object.freeze({ ordinal: record.ordinal, row: record.row, reason: record.reason });
    });
    return { firstSource, secondSource, pairs: Object.freeze(pairs), excluded: Object.freeze(excluded) };
}

export function readRankInput(input) {
    validateContractFields(input, ['firstName', 'secondName', 'firstSource', 'secondSource', 'pairs', 'candidateCount', 'excluded']);
    const firstName = decodeContractText(input.firstName), secondName = decodeContractText(input.secondName);
    return { firstName, secondName, ...readSpearmanPairs(input) };
}

function centeredMidranks(values) {
    const order = values.map((value, index) => ({ value, index })).sort((a, b) => a.value - b.value);
    const ranks = new Array(order.length);
    for (let start = 0; start < order.length;) {
        let end = start + 1;
        while (end < order.length && order[end].value === order[start].value) end++;
        const centered = (start + end - order.length) / 2;
        for (let index = start; index < end; index++) ranks[order[index].index] = centered;
        start = end;
    }
    return ranks;
}

function expectedRho(x, y) {
    if (x.length < 2) return null;
    const a = centeredMidranks(x), b = centeredMidranks(y);
    let dot = 0, aa = 0, bb = 0;
    for (let i = 0; i < a.length; i++) {
        dot += a[i] * b[i];
        aa += a[i] * a[i];
        bb += b[i] * b[i];
    }
    return aa === 0 || bb === 0 ? null : dot / Math.sqrt(aa * bb);
}

function readProbabilities(points) {
    if (points === null) return null;
    validateContract(Array.isArray(points) && points.length === 3, 'Spearman probability tails have an invalid shape');
    const values = points.map(value => decodeContractBits(value, 8));
    validateContract(values.every(value => Number.isFinite(value) && value >= 0 && value <= 1), 'Invalid Spearman probability');
    return Object.freeze(values);
}

function checkT(t, rho) {
    validateContract(Math.abs(t[1] + t[2] - 1) <= 1e-12 && Math.abs(t[0] - 2 * Math.min(t[1], t[2])) <= 1e-12
        && (rho <= 0 || t[1] >= t[2]) && (rho >= 0 || t[1] <= t[2])
        && (rho !== 1 || (t[0] === 0 && t[1] === 1 && t[2] === 0))
        && (rho !== -1 || (t[0] === 0 && t[1] === 0 && t[2] === 1))
        && (rho !== 0 || (t[0] === 1 && t[1] === .5 && t[2] === .5)), 'Inconsistent Spearman t probabilities');
}

function checkExact(exact, n, rho) {
    let permutations = 1;
    for (let i = 2; i <= n; i++) permutations *= i;
    const mass = exact.map(value => value * permutations);
    const counts = mass.map(Math.round);
    validateContract(counts.every((count, i) => count >= 1 && Math.abs(count - mass[i]) <= 1e-8)
        && counts[1] + counts[2] > permutations && (rho !== 0 || exact[0] === 1)
        && (rho <= 0 || exact[0] >= exact[2]) && (rho >= 0 || exact[0] >= exact[1]),
    'Inconsistent Spearman conditional permutation probabilities');
}

function displayNumber(value) {
    const text = value.replace(/[,٫]/g, '.').replaceAll('−', '-').replace(/[؜‎‏]/g, '');
    validateContract(/^[+-]?(?:[0-9]+(?:.[0-9]*)?|.[0-9]+)(?:e[+-]?[0-9]+)?$/i.test(text), 'Invalid Spearman display number');
    const numeric = Number(text);
    validateContract(Number.isFinite(numeric), 'Invalid Spearman display number');
    return numeric;
}

function checkBinaryCell(cell, bits) {
    validateContract(bits === null ? cell.kind === 'null' : cell.kind === 'double' && cell.bits === bits,
        'Spearman inference cells disagree with the stored binary64 values');
}

function readPrimary(table, witness, n, alpha, rho) {
    const rows = witness.exact === null ? 8 : 10;
    validateContract(table.rows === rows && table.columns === 2 && table.titleRows === 0 && table.footerRows === 0
        && table.headerTopRows === 1 && table.headerLeftColumns === 0 && table.isResultTable && table.pvalueColumns.length === 0
        && table.values[0].kind === 'string' && table.values[0].value === 'Spearman rank correlation coefficient'
        && (table.values[1].value === null || table.values[1].value === '')
        && table.values[3].kind === 'int32' && table.values[3].value === BigInt(n), 'Spearman primary report layout disagrees');
    const confidenceLabel = decodeContractText(witness.confidenceLabel);
    const level = /^Approximate Fisher (.+)% Confidence Interval$/.exec(confidenceLabel);
    validateContract(level !== null && Math.abs(displayNumber(level[1]) - 100 * (1 - alpha)) <= 1e-10,
        'Spearman confidence level disagrees with alpha');
    for (let row = 1; row < rows; row++) {
        const label = table.values[2 * row];
        validateContract(label.kind === 'string' && label.value === (row === 3 ? confidenceLabel : labels[row - 1]),
            'Spearman result labels disagree');
    }
    checkBinaryCell(table.values[5], witness.rho);
    let limits = null;
    if (witness.limits === null) {
        validateContract(table.values[7].kind === 'null', 'Unavailable Spearman confidence interval must be blank');
    } else {
        validateContract(Array.isArray(witness.limits) && witness.limits.length === 2
            && table.values[7].kind === 'string', 'Invalid Spearman confidence interval');
        limits = Object.freeze(witness.limits.map(value => decodeContractBits(value, 8)));
        const [lower, upper] = limits, interval = table.values[7].value.split(' to ');
        validateContract(limits.every(Number.isFinite) && lower >= -1 && upper <= 1 && lower <= rho && upper >= rho && lower < upper,
            'Invalid Spearman confidence interval bounds');
        validateContract(interval.length === 2 && interval.every((text, i) => Math.abs(displayNumber(text) - limits[i]) <=
            Math.max(1e-44, Math.abs(limits[i]) * 5e-7)), 'Displayed Spearman confidence limits disagree with the stored endpoints');
    }
    for (let row = 4; row < rows; row++) {
        const bits = row <= 6 ? witness.student?.[row - 4] : witness.exact?.[row - 7];
        checkBinaryCell(table.values[2 * row + 1], bits ?? null);
    }
    const pRows = [];
    for (let row = 4; row < rows; row++) if (table.values[2 * row + 1].kind !== 'null') pRows.push(row);
    validateContract(table.pvalueCells.length === pRows.length && pRows.every((row, i) => table.pvalueCells[i].row === row
        && table.pvalueCells[i].column === 2), 'Spearman p-value roles disagree');
    return limits;
}

export function validateDescriptives(table, stored, names, samples) {
    validateContractFields(stored, [...tableShape, 'values', 'pvalueColumns', 'pvalueCells']);
    validateContract(tableShape.every(key => table[key] === stored[key]) && table.rows === 19 && table.columns === 3
        && table.titleRows === 1 && table.headerTopRows === 1 && Array.isArray(stored.values)
        && stored.values.length === table.values.length && Array.isArray(stored.pvalueColumns)
        && stored.pvalueColumns.length === table.pvalueColumns.length && Array.isArray(stored.pvalueCells)
        && stored.pvalueCells.length === table.pvalueCells.length, 'Unexpected Spearman descriptive layout');
    for (let i = 0; i < table.values.length; i++) {
        const actual = table.values[i], expected = decodeContractScalar(stored.values[i]);
        validateContract(actual.kind === expected.kind && (actual.bits !== undefined ? actual.bits === expected.bits
            : actual.value === expected.value), 'Spearman descriptives disagree with the completed preparation');
    }
    validateContract(stored.pvalueColumns.every((column, i) => column === table.pvalueColumns[i]),
        'Spearman descriptive p-value columns disagree');
    for (let i = 0; i < table.pvalueCells.length; i++) {
        const address = stored.pvalueCells[i];
        validateContractFields(address, ['row', 'column']);
        validateContract(address.row === table.pvalueCells[i].row && address.column === table.pvalueCells[i].column,
            'Spearman descriptive p-value location disagrees');
    }
    const value = (row, column) => table.values[3 * row + column].value;
    validateContract(value(0, 0) === 'Descriptive Statistics' && value(2, 0) === 'Valid Data'
        && value(14, 0) === 'Minimum' && value(15, 0) === 'Maximum' && value(18, 0) === 'Two-sided p-value',
    'Unexpected Spearman descriptive labels');
    for (let column = 1; column <= 2; column++) {
        const source = samples[column - 1];
        validateContract(source.length > 0 && value(1, column) === names[column - 1] && value(2, column) === BigInt(source.length)
            && value(14, column) === Math.min(...source) && value(15, column) === Math.max(...source),
        'Spearman descriptives disagree with the admitted measurements');
        const mean = source.reduce((sum, item) => sum + item, 0) / source.length;
        if (Number.isFinite(mean)) {
            const scale = source.reduce((max, item) => Math.max(max, Math.abs(item)), 0), reported = value(3, column);
            validateContract(Number.isFinite(reported) && Math.abs(reported - mean) <= Math.max(1e-300, source.length * 1e-15 * scale),
                'Spearman descriptive mean disagrees with the admitted measurements');
        }
    }
}

export function validateSpearmanOutput(artifacts, witness, hasOtherWitness) {
    const primary = artifacts.find(item => item.id === tableId);
    if (witness === undefined) {
        validateContract(primary === undefined, 'A Spearman table requires its preparation witness');
        return null;
    }
    validateContractFields(witness, ['version', 'method', 'alpha', 'firstName', 'secondName', 'firstSource', 'secondSource', 'pairs',
        'candidateCount', 'excluded', 'reason', 'rho', 'df', 'student', 'exact', 'limits', 'confidenceLabel', 'includeDescriptive', 'descriptive']);
    validateContract(primary?.kind === 'table' && !hasOtherWitness && witness.version === 1 && witness.method === 'spearman-midranks'
        && typeof witness.includeDescriptive === 'boolean' && !artifacts.some(item => item.kind === 'plot'),
    'Invalid Spearman preparation witness or artifacts');
    const alpha = decodeContractBits(witness.alpha, 8);
    validateContract(Number.isFinite(alpha) && alpha >= .001 && alpha <= .999, 'Invalid Spearman alpha');
    const firstName = decodeContractText(witness.firstName), secondName = decodeContractText(witness.secondName);
    const binding = readSpearmanPairs(witness), n = binding.pairs.length;
    const x = binding.pairs.map(pair => pair.first.value), y = binding.pairs.map(pair => pair.second.value);
    const expected = expectedRho(x, y);
    const rho = witness.rho === null ? null : decodeContractBits(witness.rho, 8);
    const expectedReason = n < 2 ? 'InsufficientPairs' : expected === null ? 'ConstantRanks' : 'None';
    validateContract(witness.reason === expectedReason && (rho === null) === (expected === null),
        'Inconsistent Spearman coefficient availability');
    if (rho !== null) validateContract(Number.isFinite(rho) && Math.abs(rho) <= 1 && Math.abs(rho - expected) <= 8e-15
        && (Math.abs(rho) === 1) === (Math.abs(expected) === 1), 'Spearman coefficient disagrees with admitted midranks');
    const hasT = rho !== null && n >= 3, hasExact = rho !== null && n <= 10, hasLimits = rho !== null && n >= 4 && Math.abs(rho) < 1;
    validateContract(hasT === (witness.student !== null) && witness.df === (hasT ? n - 2 : null)
        && hasExact === (witness.exact !== null) && hasLimits === (witness.limits !== null), 'Inconsistent Spearman inference availability');
    const student = readProbabilities(witness.student), exact = readProbabilities(witness.exact);
    if (hasT) checkT(student, rho);
    if (hasExact) checkExact(exact, n, rho);
    const limits = readPrimary(primary.table, witness, n, alpha, rho);
    const warnings = new Set(artifacts.filter(item => item.kind === 'diagnostic' && item.diagnostic.severity === 1)
        .map(item => item.diagnostic.code));
    validateContract(warnings.has('SPEARMAN_RHO_UNAVAILABLE') === (rho === null)
        && warnings.has('SPEARMAN_T_UNAVAILABLE') === (rho !== null && !hasT)
        && warnings.has('SPEARMAN_EXACT_UNAVAILABLE') === (rho !== null && !hasExact)
        && warnings.has('SPEARMAN_FISHER_UNAVAILABLE') === (rho !== null && !hasLimits),
    'Spearman inference diagnostics disagree with availability');
    const tables = artifacts.filter(item => item.kind === 'table');
    validateContract(tables.length === (witness.descriptive === null ? 1 : 2) && tables[0].id === tableId
        && (tables.length !== 2 || (witness.includeDescriptive && tables[1].id === 'table-1'))
        && warnings.has('SPEARMAN_DESCRIPTIVE_UNAVAILABLE') === (witness.includeDescriptive && witness.descriptive === null),
    'Spearman descriptive selection or artifacts disagree');
    if (tables.length === 2) validateDescriptives(tables[1].table, witness.descriptive, [firstName, secondName], [x, y]);
    return Object.freeze({ method: witness.method, alpha, firstName, secondName, ...binding, candidateCount: witness.candidateCount,
        reason: witness.reason, df: witness.df, rho, student, exact, limits, includeDescriptive: witness.includeDescriptive });
}
