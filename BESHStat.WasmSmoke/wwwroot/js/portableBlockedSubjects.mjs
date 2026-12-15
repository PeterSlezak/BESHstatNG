import { decodeContractBits, decodeContractText, validateContract, validateContractFields } from './portableOutputContracts.mjs';

const repeatedTable = 'table-blocked-repeated-measures';
const friedmanTable = 'table-blocked-friedman';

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
