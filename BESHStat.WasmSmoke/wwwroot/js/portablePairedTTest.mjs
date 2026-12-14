import { decodeContractBits, decodeContractScalar, decodeContractText, validateContract, validateContractFields } from './portableOutputContracts.mjs';

const tableId = 'table-paired-t-test';
const plotId = 'plot-paired-differences';
const plotKey = 'paired-differences';
const purpose = 'Paired differences (0 = no difference)';
const labels = ['Number of valid data pairs', 'Mean of differences', 'Standard deviation', 'Standard error',
    'df', 't', 'Two-sided p-value'];
const maximumRows = 1048576;
const maximumColumns = 16384;
const maximumPairs = 5000;

function cellPosition(a1) {
    const parts = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$/.exec(a1);
    validateContract(parts !== null, 'Invalid paired selection address');
    let column = 0;
    for (const letter of parts[1].toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
    const row = Number(parts[2]);
    validateContract(row <= maximumRows && column <= maximumColumns, 'Paired selection exceeds worksheet bounds');
    return { row, column };
}

function sourceSelection(wire) {
    validateContractFields(wire, ['workbookId', 'workbookName', 'worksheetId', 'worksheetName', 'address', 'revision', 'selectionId',
        'startRow', 'column', 'rowCount', 'header', 'dialect']);
    const source = { startRow: wire.startRow, column: wire.column, rowCount: wire.rowCount, header: wire.header, dialect: wire.dialect };
    for (const key of ['workbookId', 'workbookName', 'worksheetId', 'worksheetName', 'address', 'revision', 'selectionId']) {
        source[key] = decodeContractText(wire[key]);
    }
    validateContract(source.workbookId.trim() && source.worksheetId.trim() && source.address.trim() && [1, 2].includes(source.dialect)
        && Number.isInteger(source.startRow) && Number.isInteger(source.column) && Number.isInteger(source.rowCount)
        && source.startRow > 0 && source.column > 0 && source.column <= maximumColumns && source.rowCount > 0
        && source.startRow + source.rowCount - 1 <= maximumRows && typeof source.header === 'boolean',
    'Invalid paired source identity or bounds');
    if (source.dialect !== 1) return Object.freeze(source);
    const address = source.address.trim(), split = address.lastIndexOf('!');
    if (split >= 0) {
        let name = address.slice(0, split);
        if (name.startsWith("'") && name.endsWith("'")) name = name.slice(1, -1).replaceAll("''", "'");
        else validateContract(!name.includes("'"), 'Invalid paired worksheet quoting');
        if (name.startsWith('[')) {
            const end = name.indexOf(']');
            validateContract(end > 1 && name.slice(1, end).toUpperCase() === source.workbookName.toUpperCase(), 'Paired address workbook disagrees');
            name = name.slice(end + 1);
        }
        validateContract(name.trim() && (source.worksheetName === '' ||
            name.toUpperCase() === source.worksheetName.trim().toUpperCase()), 'Paired address worksheet disagrees');
    }
    const ends = address.slice(split + 1).split(':');
    validateContract(ends.length <= 2, 'Invalid paired selection extent');
    const start = cellPosition(ends[0]), end = cellPosition(ends[ends.length - 1]);
    validateContract(start.row === source.startRow && start.column === source.column && end.column === source.column
        && end.row === source.startRow + source.rowCount - 1, 'Paired address and source bounds disagree');
    return Object.freeze(source);
}

function observation(wire, seen) {
    const coords = ['selectedRow', 'selectedColumn', 'worksheetRow', 'worksheetColumn'];
    validateContractFields(wire, [...coords, 'value']);
    validateContract(coords.every(name => Number.isInteger(wire[name]))
        && wire.selectedRow > 0 && wire.selectedRow <= maximumRows && wire.worksheetRow >= 0 && wire.worksheetRow <= maximumRows
        && wire.selectedColumn > 0 && wire.selectedColumn <= maximumColumns
        && wire.worksheetColumn >= 0 && wire.worksheetColumn <= maximumColumns, 'Invalid paired cell identity');
    const position = `${wire.selectedRow}:${wire.selectedColumn}`;
    validateContract(!seen.has(position), 'Duplicate paired cell identity');
    seen.add(position);
    const value = decodeContractBits(wire.value, 8);
    validateContract(Number.isFinite(value), 'An admitted paired measurement must be finite');
    return Object.freeze({ value, valueBits: wire.value, selectedRow: wire.selectedRow, selectedColumn: wire.selectedColumn,
        worksheetRow: wire.worksheetRow, worksheetColumn: wire.worksheetColumn });
}

function checkMembership(cell, source) {
    validateContract(cell.worksheetColumn === source.column && cell.selectedColumn === 1
        && cell.selectedRow === cell.worksheetRow - source.startRow + 1 && cell.selectedRow <= source.rowCount,
    'Paired role does not identify the selected physical cell');
}

export { sourceSelection as readPairedSelection, observation as readPairedObservation, checkMembership as checkPairedMembership };

function primaryTable(table, witness) {
    validateContract(table.rows === 8 && table.columns === 2 && table.titleRows === 0 && table.footerRows === 0
        && table.headerTopRows === 1 && table.headerLeftColumns === 0 && table.isResultTable && table.pvalueColumns.length === 0
        && table.pvalueCells.length === 1 && table.pvalueCells[0].row === 7 && table.pvalueCells[0].column === 2
        && table.values[0].kind === 'string' && table.values[0].value === 'Paired T-test'
        && (table.values[1].value === null || table.values[1].value === ''), 'Paired primary table layout or p-value role disagrees');
    validateContract(Array.isArray(witness.report) && witness.report.length === labels.length, 'Invalid paired report witness');
    for (let i = 0; i < labels.length; i++) {
        const label = table.values[2 + 2 * i], entry = table.values[3 + 2 * i];
        const stored = decodeContractScalar(witness.report[i]);
        validateContract(label.kind === 'string' && label.value === labels[i] && entry.kind === stored.kind
            && (entry.kind === 'double' ? entry.bits === stored.bits : entry.value === stored.value),
        'Paired primary test cells disagree with the stored inference');
        if (i === 0) {
            validateContract(entry.kind === 'int32' && entry.value === BigInt(witness.pairs.length), 'Paired report count disagrees');
        } else if (entry.kind !== 'null') {
            const number = entry.value;
            validateContract(entry.kind === 'double' && Number.isFinite(number)
                && ((i !== 2 && i !== 3) || number >= 0) && (i !== 4 || number === witness.pairs.length - 1)
                && (i !== 6 || (number >= 0 && number <= 1)), 'A stored paired inference cell is outside its domain');
        }
    }
}

export function validatePairedTTestOutput(artifacts, witness, hasOutlierWitness) {
    const primary = artifacts.find(item => item.id === tableId);
    const plots = artifacts.filter(item => item.kind === 'plot' && (item.id === plotId || item.reference.key === plotKey
        || item.reference.data?.kind === 'paired-differences'));
    if (witness === undefined) {
        validateContract(primary === undefined && plots.length === 0, 'A paired output requires its preparation witness');
        return null;
    }
    validateContractFields(witness, ['version', 'firstName', 'secondName', 'firstSource', 'secondSource', 'plotRequested',
        'pairs', 'report', 'candidateCount', 'excluded']);
    validateContract(primary?.kind === 'table' && !hasOutlierWitness && witness.version === 1 && typeof witness.plotRequested === 'boolean'
        && Array.isArray(witness.pairs) && witness.pairs.length > 0 && witness.pairs.length <= maximumPairs
        && Array.isArray(witness.excluded) && witness.excluded.length <= maximumPairs
        && witness.candidateCount === witness.pairs.length + witness.excluded.length && witness.candidateCount <= maximumPairs
        && (witness.firstSource === null) === (witness.secondSource === null), 'Invalid paired preparation witness');
    const known = witness.firstSource !== null;
    const firstSource = known ? sourceSelection(witness.firstSource) : null;
    const secondSource = known ? sourceSelection(witness.secondSource) : null;
    const firstName = decodeContractText(witness.firstName), secondName = decodeContractText(witness.secondName);
    let firstOverlap = 0, lastOverlap = 0;
    if (known) {
        validateContract(['workbookId', 'worksheetId', 'revision', 'dialect', 'header'].every(key => firstSource[key] === secondSource[key])
            && ['workbookName', 'worksheetName'].every(key => firstSource[key].toUpperCase() === secondSource[key].toUpperCase())
            && firstSource.column !== secondSource.column && firstSource.rowCount + secondSource.rowCount <= 2 * maximumPairs,
        'Paired worksheet owners, selected roles or cell budget disagree');
        firstOverlap = Math.max(firstSource.startRow + Number(firstSource.header), secondSource.startRow + Number(secondSource.header));
        lastOverlap = Math.min(firstSource.startRow + firstSource.rowCount - 1, secondSource.startRow + secondSource.rowCount - 1);
        validateContract(firstOverlap <= lastOverlap && witness.candidateCount === lastOverlap - firstOverlap + 1,
            'Paired source overlap and candidate count disagree');
    } else validateContract(witness.excluded.length === 0, 'A detached pairing cannot claim excluded worksheet pairs');
    const firstSeen = new Set(), secondSeen = new Set(), bytes = new DataView(new ArrayBuffer(8));
    let prior = 0;
    const pairs = witness.pairs.map((record, index) => {
        validateContractFields(record, ['ordinal', 'originalOrdinal', 'first', 'second', 'difference']);
        validateContract(record.ordinal === index + 1, 'Missing, duplicate or reordered admitted pair');
        const first = observation(record.first, firstSeen), second = observation(record.second, secondSeen);
        const difference = first.value - second.value;
        bytes.setFloat64(0, difference);
        const bits = Number.isFinite(difference) ? bytes.getBigUint64(0).toString(16).padStart(16, '0').toUpperCase() : null;
        validateContract(bits === record.difference, 'Stored difference does not match first minus second');
        const row = first.worksheetRow;
        if (known) {
            validateContract(row > prior && row >= firstOverlap && row <= lastOverlap && second.worksheetRow === row
                && record.originalOrdinal === row - firstOverlap + 1, 'Paired physical row or aligned ordinal disagrees');
            checkMembership(first, firstSource);
            checkMembership(second, secondSource);
            prior = row;
        } else validateContract(record.originalOrdinal === null, 'A detached pair cannot claim an aligned worksheet ordinal');
        return Object.freeze({ ordinal: record.ordinal, originalOrdinal: record.originalOrdinal, first, second,
            difference: bits === null ? null : difference, differenceBits: bits });
    });
    const admitted = new Set(pairs.map(pair => pair.originalOrdinal));
    let priorExcluded = 0;
    const excluded = witness.excluded.map(record => {
        validateContractFields(record, ['ordinal', 'row', 'reason']);
        validateContract(Number.isInteger(record.ordinal) && record.ordinal > priorExcluded && record.ordinal <= witness.candidateCount
            && record.row === firstOverlap + record.ordinal - 1 && !admitted.has(record.ordinal)
            && ['unexpected-observation', 'incomplete-pair'].includes(record.reason), 'Invalid excluded paired worksheet identity');
        priorExcluded = record.ordinal;
        return Object.freeze({ ordinal: record.ordinal, row: record.row, reason: record.reason });
    });
    primaryTable(primary.table, witness);
    validateContract(plots.length === Number(witness.plotRequested), 'Paired plot selection disagrees with the preparation');
    if (witness.plotRequested) {
        const plot = plots[0], reference = plot.reference;
        const label = 'Difference: ' + (firstName === secondName ? firstName + ' [first] - ' + secondName + ' [second]' : firstName + ' - ' + secondName);
        validateContract(plot.id === plotId && reference.key === plotKey && reference.purpose === purpose
            && plot.caption === label, 'Paired plot identity, labels or zero-reference role disagree');
        if (!reference.data) {
            validateContract(artifacts.some(item => item.kind === 'diagnostic' && item.diagnostic.code === 'plot.transport-unavailable'
                && item.diagnostic.fieldPath === plotId), 'A requested paired plot is missing without a transport diagnostic');
        } else {
            const geometry = reference.data.pairedDifferences;
            const mapped = pairs.every(pair => pair.first.worksheetRow > 0 && pair.first.worksheetRow === pair.second.worksheetRow);
            validateContract(geometry && geometry.label === label && geometry.differencesBits.length === pairs.length
                && (geometry.sourceRows !== null) === mapped && (!mapped || geometry.sourceRows.length === pairs.length)
                && pairs.every((pair, i) => (Number.isFinite(geometry.differences[i]) ? geometry.differencesBits[i] : null) === pair.differenceBits
                    && (!mapped || geometry.sourceRows[i] === pair.first.worksheetRow)),
            'Paired plot differences or rows disagree with the preparation');
        }
    }
    return Object.freeze({ firstName, secondName, firstSource, secondSource, plotRequested: witness.plotRequested,
        candidateCount: witness.candidateCount, pairs: Object.freeze(pairs), excluded: Object.freeze(excluded) });
}
