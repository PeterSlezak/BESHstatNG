import { readFileSync } from 'node:fs';

const fixtures = new URL('../fixtures/typed-output/', import.meta.url);
export const integerCases = JSON.parse(readFileSync(new URL('../fixtures/integer-tokens/cases.json', import.meta.url), 'utf8'));
export const fixtureText = name => readFileSync(new URL(name, fixtures), 'utf8');

export function mutateIntegerCase(row) {
    const original = fixtureText(row.fixture);
    const source = row.operation === 'nested-grubbs'
        ? Buffer.from(JSON.parse(original).plotJson, 'base64').toString('utf16le') : original;
    if (source.slice(row.offset, row.offset + row.find.length) !== row.find) throw new Error(`Raw token preimage mismatch: ${row.id}`);
    const changed = source.slice(0, row.offset) + row.replace + source.slice(row.offset + row.find.length);
    if (row.operation === 'splice') return changed;
    if (row.operation !== 'nested-grubbs') throw new Error(`Unknown raw mutation: ${row.operation}`);
    const encoded = JSON.parse(original).plotJson;
    const needle = `"plotJson":"${encoded}"`;
    if (!original.includes(needle)) throw new Error('Nested plot preimage missing');
    return original.replace(needle, `"plotJson":"${Buffer.from(changed, 'utf16le').toString('base64')}"`);
}

export function integerReaders(base, statistical) {
    return {
        ReadDocument: base.readDocument, ReadPlot: base.readPlot, ReadMcp: base.readMcp,
        ReadDetrendedNormalPlot: base.readDetrendedNormalPlot, ReadIntervals: base.readIntervals,
        ReadMetrics: base.readMetrics, ReadCochranPlot: statistical.readCochranPlot,
        ReadGrubbs: statistical.readGrubbs, ReadKolmogorovSmirnovPlot: statistical.readKolmogorovSmirnovPlot,
        ReadHistogram: statistical.readHistogram, ReadCategoricalHistogram: statistical.readCategoricalHistogram,
        ReadKaplanMeier: statistical.readKaplanMeier, ReadSpcPanel: statistical.readSpcPanel,
        ReadCorrespondence: statistical.readCorrespondence, ReadComponents: statistical.readComponents,
        ReadViolinConnections: statistical.readViolinConnections, ReadPairedDifferences: statistical.readPairedDifferences,
        ReadFriedmanPlot: statistical.readFriedmanPlot
    };
}
