// Feature-scoped correspondence checks for outlier report tables. The stored
// witness supplies the scientific result; this boundary does not fit a sample.
import { decodeContractBits, decodeContractText, validateContract, validateContractFields } from './portableOutputContracts.mjs';

const title = 'Outlier row annotations';
const grubbsPrefix = 'plot-grubbs-';
const grubbsPurpose = 'Stored Grubbs result and observation geometry';
const maximumRosnerSteps = 10;
const headers = ['Group ID', 'Group', 'Method', 'Group decision', 'Reported rejections', 'Confirmed rows',
    'Candidate rows', 'Admitted ordinal', 'Raw value', 'Status', 'Workbook ID', 'Worksheet ID',
    'Worksheet', 'Worksheet row', 'Worksheet column', 'Cell', 'Step', 'Statistic', 'Critical'];
const confirmed = 'Confirmed outlier';
const ambiguous = 'Ambiguous candidate';
const provisional = 'Candidate, not flagged';
const decisionLabels = new Map([
    ['NotTested', 'Not tested'], ['Unavailable', 'Inference unavailable'], ['NoRejection', 'No rejection'], ['Rejected', 'Rejected']
]);
const requireOutlier = validateContract;
const fields = validateContractFields;

function finiteBits(bits) {
    const value = decodeContractBits(bits, 8);
    requireOutlier(Number.isFinite(value), 'An outlier witness requires a finite number');
    return value;
}
function textCell(cell, value) {
    return cell.kind === 'string' && cell.value === value;
}
function intCell(cell, minimum = 0) {
    requireOutlier(cell.kind === 'int32' && cell.value >= BigInt(minimum), 'An outlier annotation requires a bounded Int32 cell');
    return Number(cell.value);
}
function coordinate(cell, maximum) {
    if (cell.kind === 'null') return 0;
    const value = intCell(cell, 1);
    requireOutlier(value <= maximum, 'Outlier annotation lies outside the worksheet');
    return value;
}
function doubleCell(cell) {
    requireOutlier(cell.kind === 'double' && Number.isFinite(cell.value), 'An outlier annotation requires a finite binary64 cell');
    return cell.value;
}
function displayCell(row, column) {
    let name = '';
    for (let c = column; c > 0; c = Math.floor((c - 1) / 26)) {
        name = String.fromCharCode(65 + (c - 1) % 26) + name;
    }
    return row > 0 && column > 0 ? name + row : null;
}
function validateSourceSelection(source) {
    // Unknown host address strings remain opaque. A supplied bare Excel rectangle
    // gives a known offset, so its physical and selected-relative facts must agree.
    const address = /^(\$?[A-Za-z]{1,3})\$?([1-9][0-9]{0,6})(?::(\$?[A-Za-z]{1,3})\$?([1-9][0-9]{0,6}))?$/.exec(source.address);
    if (!address || address[0] !== source.address) return;
    const columnNumber = letters => [...letters.replace('$', '').toUpperCase()]
        .reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0);
    const firstColumn = columnNumber(address[1]), lastColumn = columnNumber(address[3] ?? address[1]);
    const firstRow = Number(address[2]), lastRow = Number(address[4] ?? address[2]);
    const fits = (relative, physical, first, last) => relative <= last - first + 1
        && (physical === 0 || (physical >= first && physical <= last && (relative === 0 || physical === first + relative - 1)));
    requireOutlier(lastColumn >= firstColumn && lastColumn <= 16384 && lastRow >= firstRow && lastRow <= 1048576
        && fits(source.selectedRow, source.worksheetRow, firstRow, lastRow)
        && fits(source.selectedColumn, source.worksheetColumn, firstColumn, lastColumn),
    'Stored outlier source disagrees with its selected range');
}
function origin(book, sheet, name, row, column) {
    return JSON.stringify([book ?? '', sheet ? 'id:' + sheet : 'name:' + (name ?? '').toUpperCase(), row, column]);
}
function readAnnotationRows(artifact) {
    const table = artifact.table;
    const data = table.values;
    requireOutlier(/^table-(0|[1-9]\d*)$/.test(artifact.id) && table.rows >= 3 && table.columns === headers.length
        && table.titleRows === 1 && table.headerTopRows === 1 && table.headerLeftColumns === 0 && table.footerRows === 0
        && table.isResultTable && table.pvalueColumns.length === 0 && table.pvalueCells.length === 0
        && textCell(data[0], title) && headers.every((header, i) => textCell(data[headers.length + i], header)
            && (i === 0 || data[i].kind === 'null')), 'Invalid outlier annotation table layout');
    const groups = new Map(), origins = new Set();
    for (let offset = 2 * headers.length; offset < data.length; offset += headers.length) {
        const row = data.slice(offset, offset + headers.length);
        requireOutlier([0, 1, 2, 3, 9].every(i => row[i].kind === 'string'), 'Missing outlier annotation text');
        const [id, label, method, decision] = row.slice(0, 4).map(cell => cell.value);
        const [rejected, confirmedCount, candidates] = row.slice(4, 7).map(cell => intCell(cell));
        const ordinal = Number(id.slice(6)), status = row[9].value;
        requireOutlier(/^group-[1-9]\d*$/.test(id) && Number.isInteger(ordinal) && ordinal <= 2147483647
            && ['Grubbs', 'Rosner', 'None'].includes(method) && [...decisionLabels.values()].includes(decision)
            && (method === 'None') === (decision === 'Not tested') && (decision === 'Rejected') === (rejected > 0)
            && confirmedCount <= rejected && rejected <= candidates && (method !== 'Grubbs' || rejected <= 1)
            && (method !== 'Rosner' || rejected <= maximumRosnerSteps)
            && (!['Not tested', 'Inference unavailable'].includes(decision) || candidates === 0),
        'Inconsistent outlier annotation decision or counts');
        const facts = { label, method, decision, rejected, confirmedCount, candidates, index: ordinal - 1 };
        if (!groups.has(id)) groups.set(id, { ...facts, rows: new Map(), hasSummary: false });
        const group = groups.get(id);
        requireOutlier(Object.keys(facts).every(key => group[key] === facts[key]), 'Conflicting outlier annotation group metadata');
        if (status === 'Group summary') {
            requireOutlier(!group.hasSummary && row[7].kind === 'null' && row[8].kind === 'null'
                && row.slice(10).every(cell => cell.kind === 'null'), 'Duplicate or malformed outlier group summary');
            group.hasSummary = true;
            continue;
        }
        const index = intCell(row[7], 1) - 1, step = intCell(row[16], 1);
        const statistic = doubleCell(row[17]), critical = doubleCell(row[18]);
        requireOutlier([confirmed, ambiguous, provisional].includes(status) && (status === provisional || decision === 'Rejected')
            && step <= (method === 'Grubbs' ? 1 : maximumRosnerSteps) && statistic >= 0 && critical >= 0
            && (method !== 'Grubbs' || (statistic > critical) === (decision === 'Rejected'))
            && !group.rows.has(index), 'Invalid, conflicting or duplicate outlier annotation row');
        doubleCell(row[8]);
        const sheetRow = coordinate(row[13], 1048576), sheetColumn = coordinate(row[14], 16384);
        const cell = displayCell(sheetRow, sheetColumn);
        requireOutlier(row.slice(10, 13).every(value => value.kind === 'string' || value.kind === 'null')
            && (cell === null ? row[15].kind === 'null' : textCell(row[15], cell)), 'Outlier Cell disagrees with worksheet coordinates');
        if (cell !== null) {
            const key = origin(row[10].value, row[11].value, row[12].value, sheetRow, sheetColumn);
            requireOutlier(!origins.has(key), 'Duplicate worksheet cell in outlier annotations');
            origins.add(key);
        }
        group.rows.set(index, row);
    }
    const method = groups.values().next().value.method;
    for (const group of groups.values()) {
        requireOutlier(group.method === method && group.index < groups.size && group.hasSummary && group.rows.size === group.candidates
            && [...group.rows.values()].filter(row => textCell(row[9], confirmed)).length === group.confirmedCount,
        'Outlier annotation groups, summaries or candidate counts disagree');
    }
    return { groups, method };
}
function expectedRow(group, index) {
    const row = group.rows.get(index);
    requireOutlier(row !== undefined, 'Missing stored outlier observation annotation');
    return row;
}
function validateBound(group, n) {
    requireOutlier(group.candidates <= n && [...group.rows.keys()].every(index => index < n), 'Outlier annotation ordinal is outside the stored sample');
}
function matchRow(row, value, status, step, statistic, critical) {
    requireOutlier(row[8].bits === value && textCell(row[9], status) && intCell(row[16]) === step
        && row[17].bits === statistic && row[18].bits === critical, 'Outlier annotation disagrees with stored value, flags or step');
}
function matchSource(row, source) {
    if (source === undefined) {
        requireOutlier(row.slice(10, 16).every(cell => cell.kind === 'null'), 'Unexpected outlier annotation source');
        return;
    }
    requireOutlier(textCell(row[10], source.workbookId) && textCell(row[11], source.worksheetId) && textCell(row[12], source.worksheetName)
        && coordinate(row[13], 1048576) === source.worksheetRow && coordinate(row[14], 16384) === source.worksheetColumn,
    'Outlier annotation disagrees with the stored source cell');
}
const sourceKey = (group, observation) => group + ':' + observation;
function recordSource(sources, origins, source) {
    requireOutlier(source && source.groupIndex >= 0 && source.observationIndex >= 0
        && source.selectedRow >= 0 && source.selectedRow <= 1048576 && source.selectedColumn >= 0 && source.selectedColumn <= 16384
        && source.worksheetRow >= 0 && source.worksheetRow <= 1048576 && source.worksheetColumn >= 0 && source.worksheetColumn <= 16384,
    'Invalid stored outlier source coordinates');
    validateSourceSelection(source);
    const key = sourceKey(source.groupIndex, source.observationIndex), prior = sources.get(key);
    requireOutlier(!prior || Object.keys(source).every(field => prior[field] === source[field]), 'Conflicting stored outlier source maps');
    if (!prior) sources.set(key, source);
    if (source.worksheetRow && source.worksheetColumn) {
        const location = origin(source.workbookId, source.worksheetId, source.worksheetName, source.worksheetRow, source.worksheetColumn);
        requireOutlier(!origins.has(location) || origins.get(location) === key, 'Duplicate worksheet cell in stored outlier sources');
        origins.set(location, key);
    }
}
function decodeSource(raw) {
    const ints = ['group', 'observation', 'selectedRow', 'selectedColumn', 'worksheetRow', 'worksheetColumn'];
    const strings = ['workbookId', 'worksheetId', 'worksheetName', 'address'];
    fields(raw, ints.concat(strings));
    requireOutlier(ints.every(key => Number.isInteger(raw[key]) && raw[key] >= 0), 'Invalid outlier witness source');
    const { group: groupIndex, observation: observationIndex, selectedRow, selectedColumn, worksheetRow, worksheetColumn } = raw;
    return { groupIndex, observationIndex, selectedRow, selectedColumn, worksheetRow, worksheetColumn,
        ...Object.fromEntries(strings.map(key => [key, decodeContractText(raw[key])])) };
}
function matchGrubbs(group, result, sources) {
    const candidates = result.statisticAvailable ? result.candidates : [];
    const decision = !result.statisticAvailable ? 'Inference unavailable' : result.rejected ? 'Rejected' : 'No rejection';
    requireOutlier(group.decision === decision && group.rejected === Number(decision === 'Rejected') && group.rows.size === candidates.length,
        'Outlier annotation disagrees with the stored Grubbs decision or candidate set');
    validateBound(group, result.n);
    for (const index of candidates) {
        const row = expectedRow(group, index);
        const status = result.selectedIndex === index ? confirmed : result.rejected ? ambiguous : provisional;
        matchRow(row, result.valuesBits[index], status, 1, result.observedBits, result.criticalBits);
        const source = sources.get(sourceKey(group.index, index));
        if (source !== undefined) matchSource(row, source);
    }
}
function matchSingleWitness(group, fact, candidates) {
    requireOutlier(fact.steps.length === 0 && fact.termination === '', 'Unexpected outlier step or termination');
    if (['Not tested', 'Inference unavailable'].includes(group.decision)) {
        requireOutlier(fact.statistic === null && fact.critical === null && candidates.size === 0, 'Unexpected unavailable inference witness');
        return;
    }
    const statistic = finiteBits(fact.statistic), critical = finiteBits(fact.critical);
    const rejected = statistic > critical;
    requireOutlier((group.decision === 'Rejected') === rejected && candidates.size > 0, 'Incorrect Grubbs rejection witness');
    const status = !rejected ? provisional : candidates.size === 1 ? confirmed : ambiguous;
    for (const [index, candidate] of candidates) {
        matchRow(expectedRow(group, index), candidate.value, status, 1, fact.statistic, fact.critical);
    }
}
function validRosnerTermination(fact) {
    switch (fact.termination) {
    case 'Completed': return fact.n >= 15 && fact.steps.length === maximumRosnerSteps;
    case 'InsufficientSample': return fact.n < 15 && fact.steps.length === 0;
    case 'InvalidAlpha': case 'NonfiniteSample': return fact.steps.length === 0;
    case 'ExhaustedVariance': case 'NumericalFailure': return fact.n >= 15 && fact.steps.length < maximumRosnerSteps;
    default: return false;
    }
}
// Resolve only representational membership of the stored removal path.
function tiedRosnerMembership(fact, candidates, chosen) {
    const uncertain = new Set();
    const finalSets = fact.steps.slice(0, fact.rejected);
    let afterUnequalTie = false;
    for (const step of finalSets) {
        const value = candidates.get(step.chosen).number;
        if (step.candidates.some(index => candidates.get(index).number !== value)) afterUnequalTie = true;
        if (afterUnequalTie || step.candidates.some(index => (chosen.get(index) ?? Infinity) >= fact.rejected)) {
            for (const index of step.candidates) uncertain.add(index);
        }
    }
    let previous;
    do {
        previous = uncertain.size;
        for (const step of finalSets) {
            if (step.candidates.some(index => uncertain.has(index))) for (const index of step.candidates) uncertain.add(index);
        }
    } while (previous !== uncertain.size);
    return uncertain;
}
function matchRosnerWitness(group, fact, candidates) {
    requireOutlier(fact.statistic === null && fact.critical === null && fact.steps.length <= maximumRosnerSteps
        && fact.rejected <= fact.steps.length && (fact.steps.length === 0) === (group.decision === 'Inference unavailable')
        && validRosnerTermination(fact), 'Invalid Rosner inference or termination witness');
    const earliest = new Map(), chosen = new Map();
    let largest = 0;
    for (const [i, step] of fact.steps.entries()) {
        fields(step, ['chosen', 'remaining', 'candidates', 'statistic', 'critical']);
        requireOutlier(step.remaining === fact.n - i && step.remaining > 2 && Array.isArray(step.candidates)
            && step.candidates.length > 0 && step.candidates.length <= step.remaining && step.candidates[0] === step.chosen,
        'Invalid Rosner step or selected observation');
        const statistic = finiteBits(step.statistic), critical = finiteBits(step.critical);
        requireOutlier(statistic >= 0 && critical > 0, 'Invalid Rosner step statistic or threshold');
        if (statistic > critical) largest = i + 1;
        let prior = -1;
        for (const index of step.candidates) {
            requireOutlier(candidates.has(index) && index > prior && !chosen.has(index), 'Invalid Rosner step membership');
            if (!earliest.has(index)) earliest.set(index, i);
            prior = index;
        }
        chosen.set(step.chosen, i);
    }
    requireOutlier(largest === fact.rejected && candidates.size === earliest.size, 'Rosner final decisions and step membership disagree');
    const uncertain = tiedRosnerMembership(fact, candidates, chosen);
    for (const [index, candidate] of candidates) {
        const isConfirmed = chosen.has(index) && chosen.get(index) < fact.rejected && !uncertain.has(index);
        const status = isConfirmed ? confirmed : uncertain.has(index) ? ambiguous : provisional;
        const i = isConfirmed ? chosen.get(index) : earliest.get(index);
        const step = fact.steps[i];
        matchRow(expectedRow(group, index), candidate.value, status, i + 1, step.statistic, step.critical);
    }
}
function matchWitness(tableId, method, groups, witness, sources, origins) {
    fields(witness, ['version', 'tableId', 'method', 'groups']);
    requireOutlier(witness.version === 1 && witness.tableId === tableId && witness.method === method
        && method !== 'None' && Array.isArray(witness.groups) && witness.groups.length === groups.size, 'Invalid outlier annotation witness');
    const seen = new Set();
    for (const fact of witness.groups) {
        fields(fact, ['id', 'label', 'n', 'decision', 'rejected', 'termination', 'statistic', 'critical', 'candidates', 'steps']);
        const group = groups.get(fact.id);
        requireOutlier(group && !seen.has(fact.id) && decodeContractText(fact.label) === group.label && Number.isInteger(fact.n)
            && fact.n > 0 && fact.rejected === group.rejected && decisionLabels.get(fact.decision) === group.decision
            && Array.isArray(fact.candidates) && fact.candidates.length === group.rows.size && Array.isArray(fact.steps),
        'Outlier annotation group disagrees with its stored result');
        seen.add(fact.id);
        validateBound(group, fact.n);
        const candidates = new Map();
        for (const candidate of fact.candidates) {
            fields(candidate, ['index', 'value', 'source']);
            requireOutlier(Number.isInteger(candidate.index) && candidate.index >= 0 && candidate.index < fact.n
                && !candidates.has(candidate.index), 'Invalid or duplicate outlier witness candidate');
            candidates.set(candidate.index, { value: candidate.value, number: finiteBits(candidate.value) });
            const row = expectedRow(group, candidate.index);
            const source = candidate.source === null ? undefined : decodeSource(candidate.source);
            if (source) {
                requireOutlier(source.groupIndex === group.index && source.observationIndex === candidate.index,
                    'Outlier witness has a conflicting source identity');
                recordSource(sources, origins, source);
            }
            matchSource(row, source);
            const corroboration = sources.get(sourceKey(group.index, candidate.index));
            if (corroboration) matchSource(row, corroboration);
        }
        if (method === 'Rosner') matchRosnerWitness(group, fact, candidates);
        else matchSingleWitness(group, fact, candidates);
    }
}

export function validateOutlierAnnotations(artifacts, witness) {
    const plots = artifacts.filter(artifact => artifact.kind === 'plot' && artifact.id.startsWith(grubbsPrefix)
        && artifact.reference.key === 'grubbs' && artifact.reference.purpose === grubbsPurpose);
    if (witness !== undefined) fields(witness, ['tableId']);
    const tables = artifacts.filter(artifact => {
        if (artifact.kind !== 'table') return false;
        if (witness !== undefined) return artifact.id === witness.tableId;
        const { rows, columns, values } = artifact.table;
        return /^table-(0|[1-9]\d*)$/.test(artifact.id) && rows >= 2 && columns === headers.length
            && (textCell(values[0], title) || headers.every((header, i) => textCell(values[columns + i], header)));
    });
    requireOutlier(tables.length <= 1, 'Duplicate outlier annotation table');
    if (tables.length === 0) {
        requireOutlier(witness === undefined && plots.length === 0, 'Missing outlier annotation table');
        return;
    }
    const table = tables[0];
    const { groups, method } = readAnnotationRows(table);
    requireOutlier(plots.length === 0 || method === 'Grubbs', 'Outlier plot and annotation methods disagree');

    const sources = new Map(), origins = new Map();
    const boxData = artifacts.find(artifact => artifact.kind === 'plot' && artifact.id === 'plot-box'
        && artifact.reference.key === 'grouped-box' && artifact.reference.data?.kind === 'box')?.reference.data;
    if (boxData) {
        requireOutlier(boxData.boxPlot.groups.length === groups.size, 'Outlier box and annotation group counts disagree');
        for (const source of boxData.sources) recordSource(sources, origins, source);
        boxData.boxPlot.groups.forEach((box, g) => validateBound(groups.get('group-' + (g + 1)), box.aggregate.n));
    }
    for (const plot of plots) {
        const group = groups.get(plot.id.slice(grubbsPrefix.length));
        requireOutlier(group && group.label === plot.caption, 'Outlier plot and annotation group identities disagree');
        const grubbs = plot.reference.data?.grubbsPlot;
        if (!plot.reference.data) continue;
        requireOutlier(grubbs?.result, 'Missing Grubbs annotation witness');
        for (const source of grubbs.sources) recordSource(sources, origins, source);
        matchGrubbs(group, grubbs.result, sources);
    }
    if (witness !== undefined) {
        matchWitness(table.id, method, groups, witness, sources, origins);
    } else {
        requireOutlier(method !== 'Rosner', 'Rosner annotation witness is required');
        for (const group of groups.values()) {
            for (const [index, row] of group.rows) {
                const source = sources.get(sourceKey(group.index, index));
                if (source !== undefined) matchSource(row, source);
            }
        }
    }
}
