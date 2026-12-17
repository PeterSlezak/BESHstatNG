import { decodeContractBits, decodeContractText, validateContract, validateContractFields } from './portableOutputContracts.mjs';

const repeatedTable = 'table-blocked-repeated-measures';
const friedmanTable = 'table-blocked-friedman';
const cochranMethod = 'nonparametric.cochrans-q';
const skillingsMethod = 'nonparametric.skillings-mack';
const cochranTable = 'table-blocked-cochran-q';
const skillingsTable = 'table-blocked-skillings-mack';

function rangeLabelLength(group, index) {
    const members = [...group.members].sort((a, b) => a - b);
    const ranges = [];
    for (let first = 0; first < members.length;) {
        let last = first;
        while (last + 1 < members.length && members[last + 1] === members[last] + 1) last++;
        ranges.push(first === last ? String(members[first]) : members[first] + '–' + members[last]);
        first = last + 1;
    }
    return ('G' + (index + 1) + ' [' + ranges.join(',') + ']').length;
}

export function validateFriedmanGeometry(spec, available, diagnostic) {
    validateContract(spec.available && spec.treatmentCount <= 60 && available && diagnostic === (spec.diagnostic ?? ''),
        'Inconsistent Friedman geometry state');
    const labelLength = Math.max(...spec.points.map(point => point.label?.length ?? 0), ...spec.groups.map(rangeLabelLength));
    const width = 100 + Math.max(600, 40 * (spec.domainMaximum - 1)) + Math.max(320, 14 * labelLength + 20);
    const height = 350 + 26 * (spec.treatmentCount + spec.groups.length)
        + 20 * Math.ceil((spec.diagnostic?.length ?? 0) / Math.max(1, (width - 64) / 8));
    validateContract(width <= 6000 && height <= 6000, 'Friedman worksheet geometry exceeds its bounds');
}

export function validateBlockedSubjects(artifacts, witness, hasOtherWitness = false) {
    if ([cochranMethod, skillingsMethod].includes(witness?.method) ||
        artifacts.some(item => [cochranTable, skillingsTable, cochranTable + '-data', skillingsTable + '-data'].includes(item.id)))
        return validateBlockedOmnibus(artifacts, witness, hasOtherWitness);
    const rm = artifacts.find(item => item.id === repeatedTable);
    const friedman = artifacts.find(item => item.id === friedmanTable);
    const rankPlots = artifacts.filter(item => item.reference?.data?.kind === 'friedman');
    if (witness === undefined) {
        validateContract(!rm && !friedman && !rankPlots.length, 'A blocked result requires its preparation witness');
        return null;
    }
    validateContract(!hasOtherWitness && !!rm !== !!friedman && (rm ?? friedman).kind === 'table', 'Invalid blocked result artifacts');
    validateContractFields(witness, ['method', 'alpha', 'workbook', 'worksheet', 'address', 'revision', 'labels', 'admitted', 'cells']);
    validateContract(witness.method === (friedman ? 'nonparametric.friedman' : 'anova.oneway-repeated-measures'), 'Blocked result method mismatch');
    validateContract(witness.status === undefined && witness.statistic === undefined &&
        witness.probability === undefined, 'Unexpected blocked omnibus fields');
    const alpha = decodeContractBits(witness.alpha, 8);
    validateContract(alpha > 0 && alpha < 1 && Array.isArray(witness.labels) && witness.labels.length >= 2
        && Array.isArray(witness.cells) && witness.cells.length <= 100000 && witness.cells.length % witness.labels.length === 0
        && Array.isArray(witness.admitted) && witness.admitted.length > 0, 'Invalid blocked preparation shape');
    const [workbook, worksheet, address, revision] = ['workbook', 'worksheet', 'address', 'revision'].map(key => decodeContractText(witness[key]));
    const labels = witness.labels.map(decodeContractText);
    validateContract(labels.every(label => label.trim().length > 0), 'Invalid blocked treatment labels');
    const physical = worksheet !== '' && address !== '';
    const seen = new Set(), admitted = [];
    const cells = witness.cells.map((cell, index) => {
        validateContractFields(cell, ['row', 'column', 'value']);
        const key = cell.row + ':' + cell.column;
        validateContract(Number.isInteger(cell.row) && Number.isInteger(cell.column) && cell.row >= 0 && cell.column >= 0
            && (!physical || (cell.row > 0 && cell.column > 0 && !seen.has(key))), 'Invalid blocked source coordinate');
        if (physical) seen.add(key);
        const value = cell.value === null ? null : decodeContractBits(cell.value, 8);
        validateContract(value === null || Number.isFinite(value), 'Nonfinite admitted response');
        return { row: cell.row, column: cell.column, value, index };
    });
    for (let offset = 0; offset < cells.length; offset += labels.length) {
        if (cells.slice(offset, offset + labels.length).every(cell => cell.value !== null)) admitted.push(offset / labels.length);
    }
    validateContract(admitted.length === witness.admitted.length
        && admitted.every((index, ordinal) => index === witness.admitted[ordinal]), 'Blocked admission mismatch');
    const sums = Array(labels.length).fill(0);
    if (rankPlots.length) for (const block of admitted) {
        const sorted = cells.slice(block * labels.length, (block + 1) * labels.length)
            .map((cell, index) => ({ index, value: cell.value })).sort((a, b) => a.value - b.value);
        for (let first = 0; first < sorted.length;) {
            let last = first;
            while (last + 1 < sorted.length && sorted[last + 1].value === sorted[first].value) last++;
            for (let i = first; i <= last; i++) sums[sorted[i].index] += (first + last + 2) / 2;
            first = last + 1;
        }
    }
    for (const plot of rankPlots) {
        const spec = plot.reference.data.friedmanPlot;
        validateContract(friedman && spec.blockCount === admitted.length && spec.treatmentCount === labels.length
            && spec.alpha === alpha && spec.points.every(point => point.label ===
                labels[point.ordinal - 1].replaceAll('\r', '␍').replaceAll('\n', '␊').replaceAll('\t', '␉') + ' [' + point.ordinal + ']'
                && point.sumRank === sums[point.ordinal - 1] && point.meanRank === sums[point.ordinal - 1] / admitted.length),
        'Friedman chart and prepared blocks disagree');
    }
    for (const { table } of artifacts.filter(item => item.kind === 'table')) {
        for (const annotation of table.pvalueCells) {
            const row = table.titleRows + table.headerTopRows + annotation.row - 1;
            const column = table.headerLeftColumns + annotation.column - 1;
            const cell = table.values[row * table.columns + column];
            validateContract(cell?.kind === 'double' && cell.value >= 0 && cell.value <= 1, 'Invalid blocked probability');
        }
    }
    return { method: witness.method, alpha, workbook, worksheet, address, revision, labels, admitted, cells };
}

function validateBlockedOmnibus(artifacts, witness, hasOtherWitness) {
    validateContractFields(witness, ['method', 'alpha', 'workbook', 'worksheet', 'address', 'revision', 'labels', 'admitted', 'cells', 'status']);
    const cochran = witness.method === cochranMethod;
    const tableId = cochran ? cochranTable : skillingsTable;
    const tables = artifacts.filter(item => item.kind === 'table');
    validateContract(!hasOtherWitness && (cochran || witness.method === skillingsMethod) &&
        !artifacts.some(item => item.kind === 'plot') && tables.length === 2 &&
        tables[0].id === tableId && tables[1].id === tableId + '-data', 'Blocked omnibus method mismatch');
    const alpha = decodeContractBits(witness.alpha, 8);
    validateContract(alpha === .05 && Array.isArray(witness.labels) && witness.labels.length >= 2 &&
        witness.labels.length <= 64 && Array.isArray(witness.cells) && witness.cells.length <= 10000 &&
        witness.cells.length % witness.labels.length === 0 && Array.isArray(witness.admitted), 'Blocked omnibus input shape differs');
    const [workbook, worksheet, address, revision] = ['workbook', 'worksheet', 'address', 'revision'].map(key => decodeContractText(witness[key]));
    const labels = witness.labels.map(decodeContractText);
    const k = labels.length, n = witness.cells.length / k;
    validateContract(labels.every(label => label.trim()), 'Missing treatment label');
    const firstRow = witness.cells[0]?.row ?? 0, firstColumn = witness.cells[0]?.column ?? 0;
    if (address) {
        const match = /(?:^|!)\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(address);
        const column = value => [...value.toUpperCase()].reduce((sum, char) => 26 * sum + char.charCodeAt(0) - 64, 0);
        validateContract(match && column(match[1]) === firstColumn && column(match[3] ?? match[1]) - firstColumn + 1 === k &&
            (+match[2] === firstRow || +match[2] + 1 === firstRow) &&
            +(match[4] ?? match[2]) + 1 === firstRow + n, 'Blocked source bounds disagree');
    }
    const cells = witness.cells.map((cell, index) => {
        validateContractFields(cell, ['row', 'column', 'value']);
        validateContract(Number.isInteger(cell.row) && Number.isInteger(cell.column) && cell.row >= 0 && cell.column >= 0 &&
            cell.row === firstRow + Math.floor(index / k) && cell.column === firstColumn + index % k, 'Inconsistent blocked source coordinates');
        const value = cell.value === null ? null : decodeContractBits(cell.value, 8);
        validateContract(value === null || (Number.isFinite(value) && (!cochran || value === 0 || value === 1)),
            'Invalid blocked omnibus value');
        return { row: cell.row, column: cell.column, value, index };
    });
    const [primary, secondary] = tables.map(artifact => artifact.table);
    validateContract(primary.rows === 6 && primary.columns === 2 && primary.headerTopRows === 1 &&
        primary.headerLeftColumns === 0 && primary.titleRows === 0 && primary.pvalueColumns.length === 0 &&
        secondary.rows === (cochran ? k + 1 : n + 1) && secondary.columns === (cochran ? 3 : k + 1) &&
        secondary.headerTopRows === 1 && secondary.headerLeftColumns === 1 && secondary.titleRows === 0 &&
        secondary.pvalueCells.length === 0 && secondary.pvalueColumns.length === 0, 'Blocked omnibus table shape differs');
    const status = witness.status;
    const statistic = witness.statistic == null ? null : decodeContractBits(witness.statistic, 8);
    const probability = witness.probability == null ? null : decodeContractBits(witness.probability, 8);
    validateContract(['available', 'no-blocks', 'no-discordance', 'disconnected', 'unverified-tail', 'numerical-failure', 'invalid-response'].includes(status) &&
        (probability !== null) === (status === 'available') &&
        (statistic !== null) === ['available', 'unverified-tail'].includes(status) &&
        (statistic === null || Number.isFinite(statistic) && statistic >= 0) &&
        (probability === null || probability >= 0 && probability <= 1), 'Invalid blocked omnibus availability');
    const primaryLabels = [cochran ? "Cochran's Q Test" : 'Skillings-Mack', cochran ? 'Q' : 'Test Statistic',
        'Asymptotic p-value', 'Degrees of freedom', 'Analyzed blocks', 'Omitted blocks'];
    const check = (table, row, column, expected) => {
        validateContract(table.values[row * table.columns + column]?.value === expected, 'Blocked omnibus report contradicts the captured result');
    };
    primaryLabels.forEach((label, index) => check(primary, index, 0, label));
    check(primary, 0, 1, null);
    check(primary, 1, 1, statistic);
    check(primary, 2, 1, probability);
    check(primary, 3, 1, statistic === null ? null : BigInt(k - 1));
    validateContract(primary.pvalueCells.length === (probability === null ? 0 : 1) &&
        primary.pvalueCells.every(cell => cell.row === 2 && cell.column === 2), 'Blocked omnibus probability role differs');
    const admitted = [], totals = Array(k).fill(0);
    let discordant = false;
    for (let r = 0; r < n; r++) {
        const row = cells.slice(r * k, (r + 1) * k);
        const present = row.filter(cell => cell.value !== null).length;
        if (present >= (cochran ? k : 2)) {
            admitted.push(r);
            if (cochran) {
                const ones = row.reduce((sum, cell) => sum + cell.value, 0);
                if (ones > 0 && ones < k) discordant = true;
                row.forEach((cell, c) => { totals[c] += cell.value; });
            }
        }
        if (!cochran) {
            check(secondary, r + 1, 0, BigInt(firstRow + r));
            row.forEach((cell, c) => check(secondary, r + 1, c + 1, cell.value));
        }
    }
    validateContract(admitted.length === witness.admitted.length && admitted.every((v, i) => v === witness.admitted[i]) &&
        (status === 'no-blocks') === (admitted.length === 0) && (!cochran || status !== 'disconnected') &&
        (cochran || status !== 'no-discordance') &&
        (!cochran || !admitted.length || (status === 'no-discordance') === !discordant), 'Blocked omnibus admission differs');
    check(primary, 4, 1, BigInt(admitted.length));
    check(primary, 5, 1, BigInt(n - admitted.length));
    if (cochran) {
        ['Sample', "Percent of 1's", "Count of 1's"].forEach((value, c) => check(secondary, 0, c, value));
        totals.forEach((total, c) => {
            check(secondary, c + 1, 0, labels[c]);
            check(secondary, c + 1, 1, admitted.length ? 100 * total / admitted.length : null);
            check(secondary, c + 1, 2, BigInt(total));
        });
    } else {
        check(secondary, 0, 0, 'Analyzed table');
        labels.forEach((label, c) => check(secondary, 0, c + 1, label));
    }
    return { method: witness.method, alpha, workbook, worksheet, address, revision, labels, admitted, cells, status, statistic, probability };
}
