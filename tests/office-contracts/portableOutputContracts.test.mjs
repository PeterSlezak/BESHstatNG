import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { readDocument, readPlot, readMcp, readDetrendedNormalPlot, readIntervals, readMetrics } from './js/portableOutputContracts.mjs';
import { readBox, readCochranPlot, readGrubbs, readKolmogorovSmirnovPlot, readHistogram, readCategoricalHistogram, readKaplanMeier, readSpcPanel, readCorrespondence, readComponents, readViolinConnections, readPairedDifferences, readFriedmanPlot, readSymmetryPlot } from './js/portableStatisticalContracts.mjs';

const directory = fileURLToPath(new URL('./fixtures/typed-output/', import.meta.url));
for (const name of readdirSync(directory).filter(n => n.endsWith('.json')).sort()) {
    test(`actual managed producer fixture ${name}`, () => {
        const json = readFileSync(directory + name, 'utf8');
        const root = JSON.parse(json);
        if (root.schema === 'beshstat.output.document') {
            const result = readDocument(json);
            assert.equal(result.length, root.artifacts.length);
            for (let i = 0; i < result.length; i++) {
                if (result[i].kind !== 'table') continue;
                result[i].table.values.forEach((v, j) => {
                    const source = root.artifacts[i].table.values[j];
                    assert.equal(v.kind, source.kind);
                    if (v.kind === 'double' || v.kind === 'single' || v.kind === 'decimal') assert.equal(v.bits, source.data);
                });
            }
        } else if (root.schema === 'beshstat.plot.mcp') {
            const result = readMcp(json);
            assert.deepEqual(result.estimateBits, root.mcp.estimates);
            assert.deepEqual(result.lowerBits, root.mcp.lower);
            assert.deepEqual(result.upperBits, root.mcp.upper);
        } else if (root.schema === 'beshstat.plot.normal-detrended') {
            const result = readDetrendedNormalPlot(json);
            assert.deepEqual(result.xBits, root.plot.x);
            assert.deepEqual(result.deltaBits, root.plot.delta);
            assert.deepEqual(result.sourceOrdinals, root.plot.sourceOrdinals);
        } else if (root.schema === 'beshstat.plot.scatter') {
            const result = readPlot(json);
            assert.equal(result.available, root.plot.available);
            assert.equal(result.series.length, root.plot.series.length);
        } else {
            const readers = { 'beshstat.plot.cochran': readCochranPlot, 'beshstat.plot.grubbs': readGrubbs, 'beshstat.plot.symmetry': readSymmetryPlot,
                'beshstat.plot.ks': readKolmogorovSmirnovPlot, 'beshstat.plot.histogram': readHistogram,
                'beshstat.plot.categorical-histogram': readCategoricalHistogram, 'beshstat.plot.kaplan-meier': readKaplanMeier,
                'beshstat.plot.spc-panel': readSpcPanel, 'beshstat.result.intervals': readIntervals,
                'beshstat.result.metrics': readMetrics, 'beshstat.plot.correspondence': readCorrespondence,
                'beshstat.plot.components': readComponents, 'beshstat.plot.violin-connections': readViolinConnections,
                'beshstat.plot.paired-differences': readPairedDifferences, 'beshstat.plot.friedman': readFriedmanPlot };
            assert.equal(typeof readers[root.schema], 'function');
            const result = readers[root.schema](json);
            assert.ok(result && (Array.isArray(result) || Object.keys(result).length > 0));
        }
    });
}
const ksText = value => Buffer.from(value, 'utf16le').toString('base64');

test('normality primary table keeps five probability positions per group across KS modes', () => {
    const models = [0, 1, 2].map(mode =>
        readDocument(readFileSync(directory + 'normality-mode-' + mode + '.json', 'utf8'))[0].table);
    const [table] = models;
    for (const model of models) assert.deepEqual(model, table);
    assert.equal(table.rows, 16);
    assert.equal(table.columns, 6);
    assert.deepEqual(table.pvalueCells, [2, 3, 4, 5, 6].flatMap(column =>
        [3, 6, 9, 12, 15].map(row => ({ row, column }))));
    const cell = (row, column) => table.values[row * table.columns + column];
    for (const row of [1, 2, 3]) {
        assert.equal(cell(row, 5).value, 'Unavailable: Shapiro–Wilk requires 4 to 4,999 observations.');
    }
    assert.equal(cell(11, 0).value, 'W′ statistic');
    assert.equal(cell(14, 0).value, 'W² statistic');
    for (const row of [11, 12, 14, 15]) {
        assert.equal(cell(row, 1).kind, 'double');
        assert.equal(cell(row, 5).kind, 'string');
    }
});


const pairedFixture = name => readFileSync(directory + 'paired-t-' + name + '.json', 'utf8');

test('Paired t managed documents retain two ordered sources and missing-row exclusions with or without a box', () => {
    for (const withPlot of [true, false]) {
        const document = readDocument(pairedFixture(withPlot ? 'result-with-plot' : 'result-without-plot'));
        const prepared = document.pairedTTest;
        assert.equal(prepared.firstSource.address, 'A20:A26');
        assert.equal(prepared.secondSource.address, 'K20:K26');
        assert.equal(prepared.candidateCount, 6);
        assert.deepEqual(prepared.pairs.map(pair => [pair.originalOrdinal, pair.first.worksheetRow, pair.second.worksheetRow, pair.difference]),
            [[1, 21, 21, 3], [4, 24, 24, -2], [5, 25, 25, 5], [6, 26, 26, 2]]);
        assert.deepEqual(prepared.excluded.map(pair => [pair.ordinal, pair.row, pair.reason]), [[2, 22, 'incomplete-pair'], [3, 23, 'incomplete-pair']]);
        const primary = document.find(item => item.id === 'table-paired-t-test');
        assert.deepEqual(primary.table.pvalueCells, [{ row: 7, column: 2 }]);
        assert.ok(Math.abs(primary.table.values[15].value - 0.2673671682073266) < 1e-12);
        const plot = document.find(item => item.id === 'plot-paired-differences');
        assert.equal(Boolean(plot), withPlot);
        if (plot) {
            const geometry = plot.reference.data.pairedDifferences;
            assert.deepEqual(geometry.sourceRows, [21, 24, 25, 26]);
            assert.deepEqual(geometry.differences, [3, -2, 5, 2]);
            assert.ok(geometry.axis.min <= 0 && geometry.axis.max >= 0);
        }
    }
    const detached = readDocument(pairedFixture('detached-undefined'));
    assert.equal(detached.pairedTTest.firstSource, null);
    assert.ok(Object.is(detached.pairedTTest.pairs[0].difference, -0));
    assert.equal(detached.find(item => item.id === 'table-paired-t-test').table.values[15].value, null);
    assert.equal(detached.find(item => item.id === 'plot-paired-differences').reference.data.pairedDifferences.sourceRows, null);
});

test('Paired t production reader rejects forged ordered cells, table roles, and stale plot geometry', () => {
    const base = pairedFixture('result-with-plot');
    const mutatePlot = mutate => doc => {
        const data = doc.artifacts.find(item => item.kind === 'plot').reference.data;
        const nested = JSON.parse(readUtf16(data.payload));
        mutate(nested.data);
        data.payload = ksText(JSON.stringify(nested));
    };
    const cases = [
        ['missing-witness', doc => delete doc.pairedTTest],
        ['duplicate-pair', doc => { doc.pairedTTest.pairs[1].ordinal = 1; }],
        ['reordered-pairs', doc => doc.pairedTTest.pairs.reverse()],
        ['missing-pair', doc => doc.pairedTTest.pairs.splice(1, 1)],
        ['wrong-relative-row', doc => { doc.pairedTTest.pairs[0].second.selectedRow = 4; }],
        ['wrong-role-column', doc => { doc.pairedTTest.pairs[0].first.worksheetColumn = 11; }],
        ['wrong-worksheet', doc => { doc.pairedTTest.secondSource.worksheetId = ksText('wrong-sheet'); }],
        ['wrong-selection-revision', doc => { doc.pairedTTest.secondSource.revision = ksText('unrelated selection'); }],
        ['missing-selection-address', doc => { doc.pairedTTest.firstSource.address = ''; }],
        ['invalid-selection-dialect', doc => { doc.pairedTTest.firstSource.dialect = 0; }],
        ['wrong-difference-sign', doc => { doc.pairedTTest.pairs[0].difference = 'C008000000000000'; }],
        ['nonfinite-measurement', doc => { doc.pairedTTest.pairs[0].first.value = '7FF0000000000000'; }],
        ['wrong-count', doc => { doc.pairedTTest.candidateCount = 8; }],
        ['excluded-admitted-pair', doc => { doc.pairedTTest.excluded[0].ordinal = 1; doc.pairedTTest.excluded[0].row = 21; }],
        ['forged-p-value', doc => { doc.artifacts[0].table.values[15].data = '3FE0000000000000'; }],
        ['forged-p-value-cell', doc => { doc.artifacts[0].table.pvalueCells[0].row = 6; }],
        ['missing-plot', doc => { doc.artifacts = doc.artifacts.filter(item => item.kind !== 'plot'); }],
        ['stale-plot-rows', mutatePlot(data => { data.sourceRows[0] = 22; })],
        ['plot-label', mutatePlot(data => { data.label = ksText('After - Before'); })],
        ['zero-reference-not-in-axis', mutatePlot(data => { data.axis.min = '3FF0000000000000'; })],
    ];
    for (const [name, mutate] of cases) {
        const wire = JSON.parse(base);
        mutate(wire);
        const changed = JSON.stringify(wire);
        const capture = process.env.BESH_PAIRED_JS_CAPTURE;
        if (capture) {
            mkdirSync(capture, { recursive: true });
            writeFileSync(join(capture, name + '.json'), changed, 'utf8');
        }
        assert.throws(() => readDocument(changed), TypeError, name);
    }
    const tableOnly = JSON.parse(pairedFixture('result-without-plot'));
    delete tableOnly.pairedTTest;
    assert.throws(() => readDocument(JSON.stringify(tableOnly)), TypeError, 'required paired witness on no-plot result');
});

const symmetryFixture = name => readFileSync(directory + 'symmetry-' + name + '.json', 'utf8');
const readUtf16 = value => Buffer.from(value, 'base64').toString('utf16le');
function rejectSymmetryVariants(reader, original, variants) {
    for (const [name, mutate] of variants) {
        const root = JSON.parse(original);
        mutate(root);
        const changed = JSON.stringify(root);
        const capture = process.env.BESH_SYMMETRY_JS_CAPTURE;
        if (capture) {
            mkdirSync(capture, { recursive: true });
            writeFileSync(join(capture, name + '.json'), changed, 'utf8');
        }
        assert.throws(() => reader(changed), TypeError, name);
    }
}

test('Symmetry snapshots bind upper and lower distances to the original gapped sources', () => {
    const source = symmetryFixture('odd-partial-source');
    const spec = readSymmetryPlot(source);
    assert.equal(spec.median, 4);
    assert.deepEqual(spec.observations, [20, 0, 10, 2, 4]);
    assert.deepEqual(spec.sortedOrdinals, [1, 3, 4, 2, 0]);
    assert.deepEqual(spec.sources.map(({ observationIndex, worksheetRow, worksheetColumn }) => [observationIndex, worksheetRow, worksheetColumn]),
        [[0, 8, 2], [1, 9, 2], [4, 0, 2]]);
    assert.equal(spec.plot.xTitle, 'Upper distance to median');
    assert.equal(spec.plot.yTitle, 'Lower distance to median');
    assert.deepEqual(spec.plot.series.map(series => [series.x, series.y, series.markers, series.connect]),
        [[[16, 6], [4, 2], true, false], [[16, 0], [16, 0], false, true]]);
    const nestedChange = action => root => {
        const scatter = JSON.parse(readUtf16(root.plot.scatter));
        action(scatter.plot);
        root.plot.scatter = ksText(JSON.stringify(scatter));
    };
    rejectSymmetryVariants(readSymmetryPlot, source, [
        ['duplicate-ordinal', root => { root.plot.ordinals[1] = root.plot.ordinals[0]; }],
        ['out-of-range-ordinal', root => { root.plot.ordinals[1] = 77; }],
        ['inconsistent-source-group', root => { root.plot.sources[0].group = 4; }],
        ['inconsistent-source-selection', root => { root.plot.sources[0].selectedRow = 2; }],
        ['inconsistent-source-range', root => { root.plot.sources[0].worksheetRow = 7; }],
        ['invalid-source-uppercase-bits', root => { root.plot.median = '401A00000000000a'; }],
        ['duplicate-known-source', root => {
            root.plot.sources[1].selectedRow = root.plot.sources[0].selectedRow;
            root.plot.sources[1].worksheetRow = root.plot.sources[0].worksheetRow;
        }],
        ['unknown-method', root => { root.plot.method = 'unsupported'; }],
        ['wrong-median', root => { root.plot.median = '4020000000000000'; }],
        ['axis-role-swap', nestedChange(plot => { [plot.xTitle, plot.yTitle] = [plot.yTitle, plot.xTitle]; })],
        ['wrong-distance', nestedChange(plot => { plot.series[0].x[0] = '402E000000000000'; })],
        ['wrong-diagonal', nestedChange(plot => { plot.series[1].x[1] = plot.series[1].y[1] = '3FF0000000000000'; })],
        ['wrong-marker-role', nestedChange(plot => { plot.series[0].connect = true; })],
        ['wrong-major-scale-identity', nestedChange(plot => { plot.xmajor = '3FF0000000000000'; })]
    ]);
});

test('Symmetry reads constant and unavailable geometry without inventing identities', () => {
    const constant = readSymmetryPlot(symmetryFixture('constant'));
    assert.equal(constant.available, true);
    assert.deepEqual(constant.plot.series[0].x, [0, 0]);
    assert.deepEqual(constant.plot.series[0].y, [0, 0]);
    const singleton = readSymmetryPlot(symmetryFixture('singleton'));
    assert.equal(singleton.available, false);
    assert.equal(singleton.median, null);
    assert.deepEqual(singleton.plot.series, []);
    assert.deepEqual(singleton.observations, [7]);
    const unrepresentable = readSymmetryPlot(symmetryFixture('unrepresentable'));
    assert.equal(unrepresentable.available, false);
    assert.equal(unrepresentable.median, 0);
    assert.deepEqual(unrepresentable.plot.series, []);
    const signed = symmetryFixture('signed-zero');
    const signedResult = readSymmetryPlot(signed);
    assert.ok(Object.is(signedResult.observations[1], -0));
    assert.deepEqual(signedResult.sortedOrdinals, [4, 1, 3, 2, 0]);
    rejectSymmetryVariants(readSymmetryPlot, signed, [
        ['same-value-ordinal-swap', root => { [root.plot.ordinals[1], root.plot.ordinals[2]] = [root.plot.ordinals[2], root.plot.ordinals[1]]; }]
    ]);
});

test('Symmetry document checks the matching method and stable group in the primary table', () => {
    const source = symmetryFixture('result-document');
    const decoded = readDocument(source);
    const plots = decoded.filter(artifact => artifact.kind === 'plot');
    assert.equal(plots.length, 2);
    assert.equal(plots[0].reference.data.symmetryPlot.available, true);
    assert.equal(plots[1].reference.data.symmetryPlot.available, false);
    assert.deepEqual(decoded[0].table.pvalueCells, [{ row: 2, column: 1 }, { row: 2, column: 2 }]);
    const stored = plots[0].reference.data.symmetryPlot.inference;
    assert.equal(stored.statisticBits, decoded[0].table.values[7].bits);
    assert.equal(stored.probabilityBits, decoded[0].table.values[10].bits);
    const defaultInference = plots[1].reference.data.symmetryPlot.inference;
    assert.equal(defaultInference.statistic, 0);
    assert.equal(defaultInference.probability, 1);
    const root = JSON.parse(source);
    const figure = root.artifacts.find(item => item.id === ksText('plot-symmetry-group-2'));
    const withoutGeometry = structuredClone(root);
    delete withoutGeometry.artifacts.find(item => item.id === figure.id).reference.data;
    assert.equal(readDocument(JSON.stringify(withoutGeometry)).filter(item => item.kind === 'plot').length, 2);
    rejectSymmetryVariants(readDocument, source, [
        ['document-wrong-method', root => { root.artifacts[0].table.values[1].data = ksText('Miao-Gel-Gastwirth'); }],
        ['document-group-label', root => { root.artifacts[0].table.values[4].data = ksText('Some other group'); }],
        ['document-wrong-ordinal', root => { root.artifacts.find(item => item.kind === 'plot').id = ksText('plot-symmetry-group-3'); }],
        ['document-outside-role', root => { root.artifacts.find(item => item.kind === 'plot').reference.key = ksText('some other reference'); }],
        ['document-missing-result-table', root => { root.artifacts.splice(0, 1); }],
        ['document-missing-group-reference', root => { root.artifacts = root.artifacts.filter(item => item.id !== figure.id); }],
        ['document-symmetry-statistic', root => { root.artifacts[0].table.values[7].data = '3FE0000000000000'; }],
        ['document-symmetry-probability', root => { root.artifacts[0].table.values[10].data = '3FE0000000000000'; }],
        ['document-symmetry-pvalue-row', root => { root.artifacts[0].table.pvalueCells[0].row = 1; }],
        ['document-symmetry-pvalue-removed', root => { root.artifacts[0].table.pvalueCells = []; }],
        ['document-symmetry-missing-inference', root => {
            const data = root.artifacts.find(item => item.kind === 'plot').reference.data;
            const spec = JSON.parse(readUtf16(data.payload));
            delete spec.plot.inference;
            data.payload = ksText(JSON.stringify(spec));
        }]
    ]);
    const tableOnly = structuredClone(root);
    tableOnly.artifacts = tableOnly.artifacts.filter(item => item.kind !== 'plot');
    tableOnly.version = 1;
    const noPlot = JSON.stringify(tableOnly);
    assert.ok(readDocument(noPlot).every(item => item.kind !== 'plot'));
    rejectSymmetryVariants(readDocument, noPlot, [
        ['table-only-symmetry-pvalue-column', root => { root.artifacts[0].table.pvalueCells[0].column = 2; }],
        ['table-only-symmetry-probability-bound', root => { root.artifacts[0].table.values[10].data = '4000000000000000'; }],
        ['table-only-symmetry-nonfinite', root => { root.artifacts[0].table.values[7].data = '7FF0000000000000'; }],
        ['table-only-symmetry-zero-convention', root => { root.artifacts[0].table.values[11].data = '3FE0000000000000'; }]
    ]);

    const mixed = symmetryFixture('unavailable-result-document');
    const unavailable = readDocument(mixed);
    assert.equal(unavailable[0].table.values[7].kind, 'null');
    assert.equal(unavailable[0].table.values[10].kind, 'null');
    const inference = unavailable.find(item => item.kind === 'plot').reference.data.symmetryPlot.inference;
    assert.equal(inference.statistic, null);
    assert.equal(inference.probability, null);
    assert.equal(unavailable[0].table.values[11].kind, 'double');
    rejectSymmetryVariants(readDocument, mixed, [
        ['unavailable-symmetry-forged-cell', root => { root.artifacts[0].table.values[7] = { kind: 'double', data: '0000000000000000' }; }]
    ]);
});


test('Named Cochran document checks stored C, probability, group flags and p-value placement', () => {
    const source = readFileSync(directory + 'homogeneity-cochran-office-current.json', 'utf8');
    const decoded = readDocument(source);
    const typed = decoded.find(artifact => artifact.id === 'plot-cochran').reference.data.cochranPlot.result;
    const table = title => decoded.find(artifact => artifact.kind === 'table' && artifact.table.values[0]?.value === title).table;
    const summaryTitle = 'Cochran C variance-outlier test', groupTitle = 'Cochran group [identity]';
    assert.equal(table(summaryTitle).values[17].bits, typed.statisticBits);
    assert.equal(table(summaryTitle).values[21].bits, typed.probabilityBits);
    assert.deepEqual(table(summaryTitle).pvalueCells, [{ row: 10, column: 2 }]);
    assert.equal(table(groupTitle).values[13].value, typed.groups[0].flagged);
    const invalidAlpha = readDocument(readFileSync(directory + 'cochran-invalid-alpha-direct.json', 'utf8'));
    const unavailable = invalidAlpha.find(artifact => artifact.id === 'plot-cochran').reference.data.cochranPlot.result;
    assert.equal(unavailable.available, false);
    assert.ok(Number.isNaN(unavailable.alpha));
    const diagnosticTable = invalidAlpha[0].table;
    assert.equal(diagnosticTable.values[15].bits, unavailable.alphaBits);
    assert.equal(diagnosticTable.values[17].kind, 'null');
    assert.equal(invalidAlpha.filter(artifact => artifact.kind === 'table').length, 1);
    const groupTable = root => root.artifacts.find(artifact => artifact.table?.values[0]?.data === ksText(groupTitle)).table;
    const summary = root => root.artifacts.find(artifact => artifact.table?.values[0]?.data === ksText(summaryTitle)).table;
    const mutateStored = mutate => doc => {
        const node = doc.artifacts.find(artifact => artifact.id === ksText('plot-cochran')).reference.data;
        const payload = JSON.parse(readUtf16(node.payload));
        mutate(payload.plot.result);
        node.payload = ksText(JSON.stringify(payload));
    };
    const forgedBits = '3FC0000000000000';
    rejectSymmetryVariants(readDocument, source, [
        ['cochran-table-c', root => { summary(root).values[17].data = forgedBits; }],
        ['cochran-table-p', root => { summary(root).values[21].data = forgedBits; }],
        ['cochran-table-group-flag', root => { groupTable(root).values[13].data = typed.groups[0].flagged ? 'false' : 'true'; }],
        ['cochran-table-p-role', root => { summary(root).pvalueCells = []; }],
        ['cochran-stored-c', mutateStored(result => { result.statistic = forgedBits; })],
        ['cochran-stored-p', mutateStored(result => { result.probability = forgedBits; })],
        ['cochran-stored-group-flag', mutateStored(result => { result.groups[0].flagged = !typed.groups[0].flagged; })]
    ]);
});

const outlierDocument = () => readFileSync(directory + 'outliers-grubbs-wide.json', 'utf8');

test('Outlier producer document retains flag, ordinate, typed value and gapped physical source', () => {
    const report = readDocument(outlierDocument());
    const plot = report.find(item => item.id === 'plot-grubbs-group-1').reference.data.grubbsPlot;
    assert.equal(plot.result.selectedIndex, 0);
    assert.deepEqual(plot.sources.map(source => source.worksheetRow), [9, 10, 12, 13, 14, 15]);
    const table = report.find(item => item.id === 'table-3').table;
    const location = table.values.findIndex(value => value.kind === 'string' && value.value === 'A9');
    assert.ok(location >= 15);
    assert.deepEqual(table.values[location - 8], { kind: 'int32', value: 1n });
    assert.deepEqual(table.values[location - 7], { kind: 'double', value: 100, bits: '4059000000000000' });
    assert.equal(table.values[location - 6].value, 'Confirmed outlier');
});

test('Outlier document rejects forged plot identities while retaining honest partial maps', () => {
    const mutate = action => {
        const document = JSON.parse(outlierDocument());
        const chart = document.artifacts.find(item => item.id === ksText('plot-grubbs-group-1'));
        const payload = JSON.parse(Buffer.from(chart.reference.data.payload, 'base64').toString('utf16le'));
        action(chart, payload);
        chart.reference.data.payload = ksText(JSON.stringify(payload));
        return readDocument(JSON.stringify(document));
    };
    assert.throws(() => mutate(chart => { chart.id = ksText('plot-grubbs-group-2'); }), /group identity/);
    assert.throws(() => mutate((chart, payload) => { payload.sources[0].data.groupIndex = 99; }), /Mixed Grubbs|source identity/);
    assert.throws(() => mutate((chart, payload) => { payload.sources[0].data.observationIndex = 99; }), /source identity/);
    assert.throws(() => mutate((chart, payload) => { payload.sources[1].data.observationIndex = 0; }), /source identity/);
    assert.throws(() => mutate((chart, payload) => { payload.result.selectedIndex = 1; }), /stored flags/);
    const partial = mutate((chart, payload) => { payload.sources = [payload.sources[0]]; });
    assert.equal(partial.find(item => item.id === 'plot-grubbs-group-1').reference.data.grubbsPlot.sources.length, 1);
});


const annotationTitle = 'Outlier row annotations';
const annotationWidth = 19;
const firstCandidate = 3 * annotationWidth;
const outlierFixture = filename => readFileSync(directory + 'outliers-' + filename + '.json', 'utf8');
const outlierCell = (kind, data) => ({ kind, data });
const outlierText = value => outlierCell('string', ksText(value));
const annotationTable = root => root.artifacts.find(item => item.kind === 'table'
    && item.table.values[0]?.data === ksText(annotationTitle)).table;
const decodedAnnotation = output => output.find(item => item.kind === 'table'
    && item.table.values[0]?.value === annotationTitle).table;
function rejectAnnotationChanges(source, names, mutate) {
    for (const name of names) {
        const document = JSON.parse(source);
        mutate(document, name);
        const changed = JSON.stringify(document);
        const capture = process.env.BESH_OUTLIER_JS_CAPTURE;
        if (capture) {
            mkdirSync(capture, { recursive: true });
            writeFileSync(join(capture, name + '.json'), changed, 'utf8');
        }
        assert.throws(() => readDocument(changed), /[Oo]utlier|Rosner/, name);
    }
}

test('Reviewed Grubbs annotations reject both A9-to-A12 mutations at document admission', () => {
    const source = outlierDocument();
    const before = decodedAnnotation(readDocument(source)).values[firstCandidate + 15];
    assert.equal(before.value, 'A9');
    rejectAnnotationChanges(source, ['grubbs-cell-only', 'grubbs-coherent-cell', 'grubbs-wrong-ordinal', 'grubbs-wrong-group',
        'grubbs-wrong-statistic', 'grubbs-wrong-critical', 'grubbs-bits', 'grubbs-count', 'grubbs-missing', 'grubbs-extra',
        'grubbs-duplicate', 'grubbs-method', 'grubbs-flag', 'grubbs-source-identity'], (root, name) => {
        const table = annotationTable(root), values = table.values;
        switch (name) {
        case 'grubbs-coherent-cell': values[firstCandidate + 13] = outlierCell('int32', '12');
            // Fall through and change the address as well.
        case 'grubbs-cell-only': values[firstCandidate + 15] = outlierText('A12'); break;
        case 'grubbs-wrong-ordinal': values[firstCandidate + 7] = outlierCell('int32', '99'); break;
        case 'grubbs-wrong-group': values[firstCandidate] = outlierText('group-2'); break;
        case 'grubbs-wrong-statistic': values[firstCandidate + 17] = outlierCell('double', '4000539DDEA4223E'); break;
        case 'grubbs-wrong-critical': values[firstCandidate + 18] = outlierCell('double', '3FFE31BF143B024C'); break;
        case 'grubbs-bits': values[firstCandidate + 8] = outlierCell('double', '4059000000000001'); break;
        case 'grubbs-count': values[2 * annotationWidth + 5] = outlierCell('int32', '0'); break;
        case 'grubbs-missing': values.splice(firstCandidate); table.rows--; break;
        case 'grubbs-extra': case 'grubbs-duplicate':
            values.push(...structuredClone(values.slice(firstCandidate)));
            if (name === 'grubbs-extra') values[4 * annotationWidth + 7] = outlierCell('int32', '2');
            table.rows++; break;
        case 'grubbs-method': values[firstCandidate + 2] = outlierText('Rosner'); break;
        case 'grubbs-flag': values[firstCandidate + 9] = outlierText('Candidate, not flagged'); break;
        case 'grubbs-source-identity': values[firstCandidate + 11] = outlierText('other sheet id'); break;
        }
    });
});

for (const [mode, cells] of [['wide', ['A9', 'A11']], ['long', ['K8', 'K10']]]) {
    test('Rosner ' + mode + ' Office document binds final membership, source and recorded steps', () => {
        const source = outlierFixture('rosner-office-' + mode), root = JSON.parse(source);
        const output = readDocument(source), data = decodedAnnotation(output).values;
        const witness = root.outlierAnnotations.groups[0];
        assert.equal(root.version, 3);
        assert.equal(witness.rejected, 2);
        assert.equal(witness.steps.length, 10);
        assert.equal(witness.steps[0].chosen, 1);
        assert.deepEqual([data[firstCandidate + 15].value, data[firstCandidate + annotationWidth + 15].value], cells);
        assert.equal(data[firstCandidate + annotationWidth + 9].value, 'Confirmed outlier');
        if (mode === 'wide') assert.ok(data[firstCandidate + annotationWidth + 17].value < data[firstCandidate + annotationWidth + 18].value);
        assert.equal(data[firstCandidate + 2 * annotationWidth + 9].value, 'Candidate, not flagged');
        assert.equal(root.outlierAnnotations.groups[1].decision, 'Unavailable');
        if (mode === 'long') {
            assert.equal(root.outlierAnnotations.groups[0].label, root.outlierAnnotations.groups[1].label);
            assert.notEqual(root.outlierAnnotations.groups[0].id, root.outlierAnnotations.groups[1].id);
        }
        const variants = ['cell-only', 'coherent-wrong-cell', 'late-flag', 'method', 'missing-witness', 'unavailable-status',
            'swap-equal-rows', 'wrong-relative', 'wrong-critical', 'source-group', 'membership', 'statistic-type'];
        rejectAnnotationChanges(source, variants.map(name => 'rosner-' + mode + '-' + name), (doc, id) => {
            const values = annotationTable(doc).values, group = doc.outlierAnnotations.groups[0], candidate = group.candidates[0];
            const name = id.slice(('rosner-' + mode + '-').length);
            switch (name) {
            case 'cell-only': values[firstCandidate + 15] = outlierText(cells[1]); break;
            case 'coherent-wrong-cell': {
                const row = mode === 'wide' ? 10 : 9;
                values[firstCandidate + 13] = outlierCell('int32', String(row));
                values[firstCandidate + 15] = outlierText(cells[0][0] + row);
                break;
            }
            case 'late-flag': values[firstCandidate + 2 * annotationWidth + 9] = outlierText('Confirmed outlier'); break;
            case 'method': doc.outlierAnnotations.method = 'Grubbs'; break;
            case 'missing-witness': delete doc.outlierAnnotations; doc.version = doc.artifacts.some(a => a.reference?.data) ? 2 : 1; break;
            case 'unavailable-status': doc.outlierAnnotations.groups[1].decision = 'NoRejection'; break;
            case 'swap-equal-rows': {
                const rows = [];
                for (let i = firstCandidate; i + annotationWidth <= values.length; i += annotationWidth) {
                    if (values[i + 8].kind === 'double' && values[i + 15].kind === 'string') rows.push(i);
                }
                const a = rows.find(i => rows.some(j => j > i && values[i + 8].data === values[j + 8].data));
                const b = rows.find(j => j > a && values[a + 8].data === values[j + 8].data);
                assert.ok(Number.isInteger(a) && Number.isInteger(b), 'Actual fixture must contain equal-valued separate candidate rows');
                const left = values.slice(a + 10, a + 16), right = values.slice(b + 10, b + 16);
                values.splice(a + 10, 6, ...right);
                values.splice(b + 10, 6, ...left);
                break;
            }
            case 'wrong-relative': candidate.source.selectedRow += 1; break;
            case 'wrong-critical': group.steps[0].critical = group.steps[1].critical; break;
            case 'source-group': candidate.source.group = 1; break;
            case 'membership': group.steps[0].candidates.push(99); break;
            case 'statistic-type': values[firstCandidate + 17] = outlierCell('double', '7FF0000000000000'); break;
            }
        });
    });
}

test('Outlier omitted geometry retains signed-zero bit identity and Rosner cutoff tie retains partial sources', () => {
    const source = outlierFixture('grubbs-omitted-signed-zero');
    const output = readDocument(source);
    assert.ok(!output.some(item => item.kind === 'plot'));
    const table = decodedAnnotation(output);
    assert.ok(Object.is(table.values[firstCandidate + 8].value, -0));
    assert.equal(table.values[firstCandidate + 15].kind, 'null');
    rejectAnnotationChanges(source, ['grubbs-signed-zero'], root => {
        annotationTable(root).values[firstCandidate + 8] = outlierCell('double', '0000000000000000');
    });
    const cutoff = outlierFixture('rosner-cutoff-tie');
    const tied = decodedAnnotation(readDocument(cutoff));
    assert.deepEqual(tied.values.slice(2 * annotationWidth + 4, 2 * annotationWidth + 7).map(cell => cell.value), [10n, 0n, 11n]);
    assert.equal(tied.values[firstCandidate + 9].value, 'Ambiguous candidate');
    assert.equal(tied.values[firstCandidate + 13].value, 15n);
    assert.equal(tied.values[firstCandidate + 14].kind, 'null');
    assert.equal(tied.values[firstCandidate + annotationWidth + 13].kind, 'null');
    rejectAnnotationChanges(cutoff, ['rosner-cutoff-forged-flag'], root => {
        const values = annotationTable(root).values;
        for (let i = 2 * annotationWidth; i < values.length; i += annotationWidth) values[i + 5] = outlierCell('int32', '1');
        values[firstCandidate + 9] = outlierText('Confirmed outlier');
    });
});

function ksDocument(name, id, groupId, sources) {
    const payload = JSON.parse(readFileSync(directory + 'ks-' + name + '.json', 'utf8'));
    payload.plot.groupId = ksText(groupId);
    return JSON.stringify({ schema: 'beshstat.output.document', version: 2, textEncoding: 'utf16le-base64',
        artifacts: [{ id: ksText(id), kind: 'plot', caption: ksText('B'), table: null, diagnostic: null,
            reference: { key: ksText('kolmogorov-smirnov'), purpose: ksText('ECDF'), description: '',
                data: { version: 1, kind: 'ks', payload: ksText(JSON.stringify(payload)), geometry: '',
                    available: payload.plot.available, diagnostic: payload.plot.diagnostic ?? '', sources } } }] });
}
function ksSource(group, observation, row = 19) {
    return { group, observation, selectedRow: row - 10, selectedColumn: 1, worksheetRow: row, worksheetColumn: 8,
        workbookId: ksText('book'), worksheetId: ksText('sheet'), worksheetName: ksText('Data'), address: ksText('H11:H29') };
}
for (const name of ['ordinary', 'refitted-ties']) {
    test('document binds ' + name + ' KS map to the embedded group and original sample', () => {
        const fixture = JSON.parse(readFileSync(directory + 'ks-' + name + '.json', 'utf8'));
        const n = fixture.plot.statistic.n;
        const read = sources => readDocument(ksDocument(name, 'plot-ks-group-2', 'group-2', sources))[0].reference.data;
        for (const [group, index] of [[1, n], [1, 999], [0, 0], [2, 0], [999, 0]])
            assert.throws(() => read([ksSource(group, index)]), /stored KS group or admitted sample/);
        assert.throws(() => read([ksSource(1, -1)]), /Invalid plot source coordinates/);
        assert.throws(() => read([ksSource(1, 0), ksSource(1, 0)]), /Ambiguous plot source identity/);
        const source = ksSource(1, n - 1);
        assert.deepEqual(read([]).sources, []);
        const partial = read([source]);
        assert.equal(partial.sources[0].worksheetRow, 19);
        assert.equal(partial.sources[0].observationIndex, n - 1);
        assert.deepEqual(partial.ksPlot.statistic.originalBits, fixture.plot.statistic.original);
    });
}
test('document distinguishes absent KS maps and unverifiable origins from bound unavailable geometry', () => {
    const read = (name, id, groupId, sources) => readDocument(ksDocument(name, id, groupId, sources))[0].reference.data;
    const unavailable = read('missing', 'plot-ks-group-2', 'group-2', []);
    assert.equal(unavailable.available, false);
    assert.deepEqual(unavailable.sources, []);
    assert.throws(() => read('missing', 'plot-ks-group-2', 'group-2', [ksSource(1, 0)]), /stored KS group or admitted sample/);
    assert.throws(() => read('ordinary', 'plot-ks-group-2', 'group-1', []), /Inconsistent KS plot group identity/);
    assert.throws(() => read('ordinary', 'plot-ks-group-02', 'group-02', []), /Inconsistent KS plot group identity/);
    assert.deepEqual(read('ordinary', 'historical-ks-chart', 'sample', []).sources, []);
    assert.throws(() => read('ordinary', 'historical-ks-chart', 'sample', [ksSource(1, 0)]), /stored KS group or admitted sample/);
});

test('scalar fixture retains finite IEEE values, signed zero, nonfinite tags and integer width', () => {
    const decoded = readDocument(readFileSync(directory + 'scalar-types-en-US.json', 'utf8'))[0].table.values;
    assert.equal(decoded[2].value, 'Žluťoučký 雪 "\\\n\0');
    assert.equal(decoded[12].value, 18446744073709551615n);
    assert.equal(Object.is(decoded[13].value, -0), true);
    assert.equal(Object.is(decoded[18].value, -0), true);
    assert.equal(decoded[19].value, Number.MIN_VALUE);
    assert.equal(decoded[24].value, 9.640677063823476e-37);
    assert.equal(decoded[22].value, Infinity);
    assert.equal(decoded[23].value, -Infinity);
    assert.equal(Number.isNaN(decoded[21].value), true);
    assert.equal(decoded[25].kind, 'decimal');
    assert.equal(decoded[25].bits.slice(24), '00040000');
});
test('version, shape, duplicate keys, type injection, bit encoding and resource limits fail closed', () => {
    const source = readFileSync(directory + 'scalar-types-en-US.json', 'utf8');
    const mutate = action => { const root = JSON.parse(source); action(root); return JSON.stringify(root); };
    for (const json of [source + '{}', '{', '{}', source.replace('"version":1', '"version":2'),
        source.replace('"version":1', '"version":1,"version":1'),
        source.replace('"version":1', '"version":1,"deep":' + '['.repeat(33) + '0' + ']'.repeat(33)),
        mutate(r => r.artifacts[0].table.rows++), mutate(r => r.artifacts[0].table.rows = 2147483647),
        mutate(r => r.artifacts[0].table.values[18].data = '800000000000000'),
        mutate(r => r.artifacts[0].table.values[18].kind = 'System.Double, System.Private.CoreLib'),
        mutate(r => r.artifacts[0].table.values[12].data = '18446744073709551616'),
        mutate(r => r.artifacts[0].table.values[25].data = '0'.repeat(24) + '001D0000'), ' '.repeat(8388609)]) {
        assert.throws(() => readDocument(json));
    }
    const extra = mutate(r => r.futureMetadata = { value: 7 });
    assert.equal(readDocument(extra).length, readDocument(source).length); // additive unknown metadata is ignored.
});
test('required own fields cannot be supplied by an ambient object prototype', () => {
    const source = JSON.parse(readFileSync(directory + 'scalar-types-en-US.json', 'utf8'));
    for (const key of ['schema', 'version', 'textEncoding', 'artifacts']) {
        const saved = Object.getOwnPropertyDescriptor(Object.prototype, key);
        try {
            Object.defineProperty(Object.prototype, key, { value: source[key], configurable: true, writable: true });
            const missing = { ...source }; delete missing[key];
            assert.throws(() => readDocument(JSON.stringify(missing)));
        } finally {
            if (saved) Object.defineProperty(Object.prototype, key, saved); else delete Object.prototype[key];
        }
    }
    const record = { id: '', label: '', diagnostic: '', available: false, estimate: '8000000000000000', lower: 'FFF0000000000000', upper: '7FF0000000000000', alpha: '7FF8000000000001', standardError: null };
    for (const key of Object.keys(record)) {
        const saved = Object.getOwnPropertyDescriptor(Object.prototype, key);
        try {
            Object.defineProperty(Object.prototype, key, { value: record[key], configurable: true, writable: true });
            const missing = { ...record }; delete missing[key];
            assert.throws(() => readIntervals(JSON.stringify({ schema: 'beshstat.result.intervals', version: 1, textEncoding: 'utf16le-base64', items: [missing] })));
        } finally {
            if (saved) Object.defineProperty(Object.prototype, key, saved); else delete Object.prototype[key];
        }
    }
    const root = JSON.parse(readFileSync(directory + 'scalar-types-en-US.json', 'utf8'));
    root.artifacts[0].table.futureMetadata = 'ignored';
    Object.defineProperty(root.artifacts[0].table, '__proto__', { value: { arbitrary: 'ambient' }, enumerable: true });
    const mapped = readDocument(JSON.stringify(root));
    assert.equal(Object.hasOwn(mapped[0].table, 'futureMetadata'), false);
    assert.equal(Object.hasOwn(mapped[0].table, '__proto__'), false);
});

// Prospective supplementary contracts. Existing immutable producer fixtures are
// reused as stored geometry inputs, never rewritten or treated as new science.
const encodeSupplementText = value => Buffer.from(value, 'utf16le').toString('base64');
const supplementBits = value => { const b = Buffer.alloc(8); b.writeDoubleBE(value); return b.toString('hex').toUpperCase(); };
const supplementEnvelope = (schema, fields) => ({ schema, version: 1, textEncoding: 'utf16le-base64', ...fields });
function supplementaryBox() {
    const paired = JSON.parse(readFileSync(directory + 'paired-differences-actual-core.json', 'utf8'));
    paired.data.series.labels[0].value = encodeSupplementText('Žltý 雪 😀\ud800');
    return supplementEnvelope('beshstat.plot.box', { series: paired.data.series });
}
function supplementaryDocument(kind = 'box') {
    let payload, geometry = '', available = true, diagnostic = '';
    if (kind === 'box') payload = JSON.stringify(supplementaryBox());
    if (kind === 'comparison') {
        payload = JSON.stringify(supplementEnvelope('beshstat.plot.mcp', { mcp: {
            procedure: encodeSupplementText("Fisher's LSD"), alpha: supplementBits(.05), labels: [{ text: encodeSupplementText('A vs B 雪') }],
            estimates: [supplementBits(-0)], lower: [supplementBits(-1)], upper: [supplementBits(1)] } }));
        const point = { name: encodeSupplementText('estimate'), x: [supplementBits(-0)], y: [supplementBits(1)], labels: [encodeSupplementText('A vs B 雪')],
            markers: true, connect: false, color: 39771, dashed: false, emphasis: false };
        const reference = { name: encodeSupplementText('Null/reference = 0'), x: [supplementBits(0), supplementBits(0)], y: [supplementBits(.5), supplementBits(1.5)], labels: [],
            markers: false, connect: true, color: 39771, dashed: true, emphasis: false };
        const interval = { name: encodeSupplementText('Stored interval: A vs B 雪'), x: [supplementBits(-1), supplementBits(1)], y: [supplementBits(1), supplementBits(1)], labels: [],
            markers: false, connect: true, color: 39771, dashed: false, emphasis: false };
        geometry = JSON.stringify(supplementEnvelope('beshstat.plot.scatter', { plot: {
            key: encodeSupplementText("Fisher's LSD"), title: encodeSupplementText('Stored CI'), xTitle: encodeSupplementText('Difference of means (first group minus second)'),
            yTitle: encodeSupplementText('Ordered comparisons'), diagnostic: '', available: true, logarithmic: false, series: [reference, interval, point],
            xmin: supplementBits(-2), xmax: supplementBits(2), xmajor: supplementBits(1), ymin: supplementBits(.2), ymax: supplementBits(2), ymajor: supplementBits(1) } }));
    }
    if (kind === 'cochran') {
        payload = readFileSync(directory + 'cochran-ordinary-plot.json', 'utf8');
        const plot = readCochranPlot(payload); available = plot.available; diagnostic = plot.diagnostic;
    }
    return { schema: 'beshstat.output.document', version: 2, textEncoding: 'utf16le-base64', artifacts: [{
        id: encodeSupplementText('plot-supplement'), kind: 'plot', caption: encodeSupplementText('Data; not a rendered chart'), table: null, diagnostic: null,
        reference: { key: encodeSupplementText('grouped'), purpose: encodeSupplementText('Stored supplementary data'), description: encodeSupplementText('Stored axes and original sources'),
            data: { version: 1, kind, payload: encodeSupplementText(payload), geometry: encodeSupplementText(geometry), available, diagnostic: encodeSupplementText(diagnostic), sources: [] } }
    }] };
}
const readSupplement = root => readDocument(JSON.stringify(root))[0].reference.data;

test('supplementary document v2 retains full box statistics geometry and UTF16 bits', () => {
    const root = supplementaryDocument(), wire = supplementaryBox().series;
    const decoded = readSupplement(root), box = decoded.boxPlot;
    assert.equal(decoded.version, 1); assert.equal(decoded.kind, 'box'); assert.equal(decoded.available, true);
    assert.equal(decoded.payload, Buffer.from(root.artifacts[0].reference.data.payload, 'base64').toString('utf16le'));
    assert.equal(decoded.geometryPayload, ''); assert.equal(box.labels[0], 'Žltý 雪 😀\ud800');
    assert.deepEqual(box.positionsBits, wire.positions); assert.equal(box.axis.minBits, wire.axis.min); assert.equal(box.axis.maxBits, wire.axis.max);
    const actual = box.groups[0], source = wire.groups[0];
    assert.deepEqual(actual.xBits, source.x); assert.deepEqual(actual.aggregate.rawBits, source.aggregate.raw);
    assert.deepEqual(actual.aggregate.sortedBits, source.aggregate.sorted); assert.deepEqual(actual.aggregate.sortedToInput, source.aggregate.sortedToInput);
    assert.deepEqual(actual.aggregate.largeBits, source.aggregate.large); assert.deepEqual(actual.aggregate.smallFlags, source.aggregate.smallFlags);
    assert.equal(actual.lowerWhiskerBits, source.lowerWhisker); assert.equal(actual.segments.medianBits, source.segments.median);
});

test('supplementary comparison preserves opposite partial bounds and estimates independently', () => {
    const readPartial = (side, estimate) => {
        const root = supplementaryDocument('comparison');
        const wire = root.artifacts[0].reference.data;
        const payload = JSON.parse(Buffer.from(wire.payload, 'base64').toString('utf16le'));
        const geometry = JSON.parse(Buffer.from(wire.geometry, 'base64').toString('utf16le'));
        payload.mcp.lower = [supplementBits(side === 'lower' ? 1 : NaN)];
        payload.mcp.upper = [supplementBits(side === 'upper' ? 1 : NaN)];
        payload.mcp.estimates = [supplementBits(estimate ? -0 : NaN)];
        geometry.plot.series[1].x = geometry.plot.series[1].y = [supplementBits(1)];
        if (!estimate) geometry.plot.series.pop();
        wire.payload = encodeSupplementText(JSON.stringify(payload));
        wire.geometry = encodeSupplementText(JSON.stringify(geometry));
        return readSupplement(root);
    };
    const lower = readPartial('lower', true), upper = readPartial('upper', true);
    assert.deepEqual(lower.scatterGeometry.series, upper.scatterGeometry.series);
    assert.deepEqual(lower.comparisonData.lower, [1]);
    assert.deepEqual(lower.comparisonData.upper, [NaN]);
    assert.deepEqual(upper.comparisonData.lower, [NaN]);
    assert.deepEqual(upper.comparisonData.upper, [1]);
    assert.equal(Object.is(lower.comparisonData.estimates[0], -0), true);
    assert.equal(readPartial('upper', false).scatterGeometry.series.length, 2);
    assert.throws(() => readPartial('none', true), /comparison geometry/i);
});

test('supplementary document v2 reuses exact MCP and scatter readers including signed zero', () => {
    const root = supplementaryDocument('comparison'), decoded = readSupplement(root);
    assert.equal(Object.is(decoded.comparisonData.estimates[0], -0), true);
    assert.equal(decoded.comparisonData.estimateBits[0], '8000000000000000');
    assert.equal(decoded.scatterGeometry.series[2].xBits[0], '8000000000000000');
    assert.equal(decoded.scatterGeometry.xmin, -2); assert.equal(decoded.scatterGeometry.yTitle, 'Ordered comparisons');
    assert.equal(decoded.scatterGeometry.series[2].labels[0], 'A vs B 雪');
    assert.equal(decoded.geometryPayload, Buffer.from(root.artifacts[0].reference.data.geometry, 'base64').toString('utf16le'));
});

test('supplementary document v2 reuses available and unavailable Cochran stored contracts', () => {
    const available = readSupplement(supplementaryDocument('cochran'));
    assert.equal(available.available, available.cochranPlot.available);
    assert.equal(available.diagnostic, available.cochranPlot.diagnostic);
    const root = supplementaryDocument('cochran'), payload = readFileSync(directory + 'cochran-unequal-plot.json', 'utf8');
    const expected = readCochranPlot(payload), data = root.artifacts[0].reference.data;
    data.payload = encodeSupplementText(payload); data.available = expected.available; data.diagnostic = encodeSupplementText(expected.diagnostic);
    assert.deepEqual(readSupplement(root).cochranPlot, expected);
});

test('supplementary contracts preserve old v1 presentation and reject v2 without typed data', () => {
    const source = readFileSync(directory + 'scalar-types-en-US.json', 'utf8');
    const old = JSON.parse(source), expected = readDocument(source);
    assert.deepEqual(readDocument(JSON.stringify(old)), expected);
    old.version = 2; assert.throws(() => readDocument(JSON.stringify(old)));
    const typed = supplementaryDocument(); typed.version = 1; assert.throws(() => readDocument(JSON.stringify(typed)));
    const opaque = supplementaryDocument(); opaque.version = 1; delete opaque.artifacts[0].reference.data;
    assert.equal(Object.hasOwn(readDocument(JSON.stringify(opaque))[0].reference, 'data'), false);
    opaque.artifacts[0].reference.data = null; assert.equal(readDocument(JSON.stringify(opaque)).length, 1);
});

test('supplementary version union availability and complete required fields fail safely', () => {
    const mutations = [r => r.version = 3, r => r.artifacts[0].reference.data.version = 2,
        r => r.artifacts[0].reference.data.kind = 'invented', r => r.artifacts[0].reference.data.available = false,
        r => r.artifacts[0].reference.data.geometry = encodeSupplementText('{}'), r => delete r.artifacts[0].reference.data.sources,
        r => r.artifacts[0].reference.data.payload = null, r => r.artifacts[0].reference.data.diagnostic = encodeSupplementText('invented')];
    for (const mutate of mutations) { const root = supplementaryDocument(); mutate(root); assert.throws(() => readDocument(JSON.stringify(root))); }
});

test('supplementary nested envelopes retain strict version integer duplicate and type-hint guards', () => {
    for (const mutate of [json => json.replace('"version":1', '"version":2'),
        json => json.replace('"version":1', '"version":1e0'), json => json.replace('"version":1', '"version":1,"version":1'),
        json => json.replace('"series":{', '"series":{"__type":"Injected",')]) {
        const root = supplementaryDocument(), data = root.artifacts[0].reference.data;
        data.payload = encodeSupplementText(mutate(Buffer.from(data.payload, 'base64').toString('utf16le')));
        assert.throws(() => readDocument(JSON.stringify(root)));
    }
    const root = supplementaryDocument();
    assert.throws(() => readDocument(JSON.stringify(root).replace('"version":2', '"version":2e0')));
});

test('supplementary physical sources preserve gapped rows and original compact ordinals', () => {
    const root = supplementaryDocument(), data = root.artifacts[0].reference.data;
    data.sources = [1000000, 1000002, 1000005].map((row, i) => ({ group: 0, observation: i, selectedRow: row - 999999, selectedColumn: 7,
        worksheetRow: row, worksheetColumn: 7, workbookId: encodeSupplementText('book'), worksheetId: encodeSupplementText('sheet'),
        worksheetName: encodeSupplementText('Žltý 雪'), address: encodeSupplementText('G1000000:G1000010') }));
    const decoded = readSupplement(root).sources;
    assert.deepEqual(decoded.map(s => s.worksheetRow), [1000000, 1000002, 1000005]);
    assert.deepEqual(decoded.map(s => s.observationIndex), [0, 1, 2]);
    assert.equal(decoded[0].worksheetName, 'Žltý 雪'); assert.equal(decoded[2].worksheetColumn, 7);
    for (const mutate of [r => r.sources[0].group = -1, r => r.sources[0].observation = 5000,
        r => r.sources[0].selectedRow = -1, r => r.sources[0].worksheetColumn = -1,
        r => r.sources[0].group = 4, r => r.sources.push(structuredClone(r.sources[0]))]) {
        const changed = structuredClone(root); mutate(changed.artifacts[0].reference.data); assert.throws(() => readDocument(JSON.stringify(changed)));
    }
    const json = JSON.stringify(root).replace('"worksheetRow":1000000', '"worksheetRow":1e6');
    assert.throws(() => readDocument(json));
});

test('supplementary box shape permutation and outlier correspondence are validated without recalculation', () => {
    for (const mutate of [s => s.groups[0].ordinal = 1, s => s.positions[0] = supplementBits(2), s => s.labels = [],
        s => s.groups[0].aggregate.sortedToInput[0] = 4, s => s.groups[0].aggregate.largeFlags[4] = false,
        s => s.groups[0].aggregate.n = 6, s => s.groups[0].aggregate.raw[0] = supplementBits(999)]) {
        const box = supplementaryBox(); mutate(box.series); assert.throws(() => readBox(JSON.stringify(box)));
    }
});

test('supplementary box unrepresentable geometry retains complete raw and derived bit payloads', () => {
    const root = supplementaryDocument(), box = supplementaryBox(), data = root.artifacts[0].reference.data;
    box.series.axis.min = 'FFF0000000000000'; box.series.groups[0].aggregate.mean = '7FF8000000000001';
    data.payload = encodeSupplementText(JSON.stringify(box)); data.available = false;
    data.diagnostic = encodeSupplementText('Box plot geometry is not representable; complete stored statistics and observations remain available.');
    const decoded = readSupplement(root);
    assert.equal(decoded.available, false); assert.equal(decoded.boxPlot.axis.min, -Infinity);
    assert.equal(decoded.boxPlot.groups[0].aggregate.meanBits, '7FF8000000000001');
    assert.deepEqual(decoded.boxPlot.groups[0].aggregate.rawBits, box.series.groups[0].aggregate.raw);
    data.available = true; assert.throws(() => readDocument(JSON.stringify(root)));
});

test('supplementary direct box reader stays v1 and permits ordinary unknown metadata only', () => {
    const box = supplementaryBox(); box.series.futureMetadata = { value: 1e30 };
    assert.equal(readBox(JSON.stringify(box)).groups.length, 1);
    box.version = 2; assert.throws(() => readBox(JSON.stringify(box)));
    const comparison = supplementaryDocument('comparison'); comparison.artifacts[0].reference.data.available = false;
    assert.throws(() => readDocument(JSON.stringify(comparison)));
});

const mutateSupplementGeometry = (root, mutate) => {
    const data = root.artifacts[0].reference.data;
    const geometry = JSON.parse(Buffer.from(data.geometry, 'base64').toString('utf16le'));
    mutate(geometry.plot);
    const json = JSON.stringify(geometry);
    assert.equal(readPlot(json).available, true, 'Mutated geometry is independently admissible; the document must bind its original data');
    data.geometry = encodeSupplementText(json);
};
for (const [name, mutate] of [
    ['interval lower endpoint', p => p.series[1].x[0] = supplementBits(-.75)],
    ['interval upper endpoint', p => p.series[1].x[1] = supplementBits(.75)],
    ['estimate marker', p => p.series[2].x[0] = supplementBits(-.5)],
    ['negative zero estimate bits', p => p.series[2].x[0] = supplementBits(0)],
    ['interval ordinate', p => p.series[1].y[0] = supplementBits(.75)],
    ['marker ordinate', p => p.series[2].y[0] = supplementBits(.75)],
    ['interval label identity', p => p.series[1].name = encodeSupplementText('Stored interval: other row')],
    ['marker label identity', p => p.series[2].labels[0] = encodeSupplementText('other row')],
    ['marker inference role', p => p.series[2].name = encodeSupplementText('square: reject')],
    ['reference values', p => p.series[0].x[0] = supplementBits(-.01)],
    ['comparison series order', p => [p.series[1], p.series[2]] = [p.series[2], p.series[1]]],
    ['procedure identity', p => p.key = encodeSupplementText('Other procedure')],
    ['axis meaning', p => p.xTitle = encodeSupplementText('Other measurement')],
    ['interval line role', p => p.series[1].dashed = true],
    ['estimate emphasis role', p => p.series[2].emphasis = true]
]) test(`supplementary comparison document rejects contradictory ${name}`, () => {
    const root = supplementaryDocument('comparison');
    assert.equal(readSupplement(root).comparisonData.estimateBits[0], '8000000000000000');
    mutateSupplementGeometry(root, mutate);
    assert.throws(() => readSupplement(root), /comparison/i);
});

test('supplementary comparison binds each Dunnett stored categorical decision without inferring from endpoints', () => {
    for (const [role, suffix] of [
        ['square: reject', '; Reject difference = 0'],
        ['circle: do not reject', '; Do not reject difference = 0; not equivalence'],
        ['diamond: numerically unresolved', '; Numerically unresolved at decision boundary; stored strict decision: Reject difference = 0'],
        ['diamond: numerically unresolved', '; Numerically unresolved at decision boundary; stored strict decision: Do not reject difference = 0']
    ]) {
        const root = supplementaryDocument('comparison'), data = root.artifacts[0].reference.data;
        const payload = JSON.parse(Buffer.from(data.payload, 'base64').toString('utf16le'));
        const geometry = JSON.parse(Buffer.from(data.geometry, 'base64').toString('utf16le'));
        const label = 'Treatment vs control' + suffix;
        payload.mcp.procedure = encodeSupplementText('Dunnett'); payload.mcp.labels[0].text = encodeSupplementText(label);
        geometry.plot.key = encodeSupplementText('Dunnett'); geometry.plot.xTitle = encodeSupplementText('Treatment minus control');
        geometry.plot.series[1].name = encodeSupplementText('Stored interval: ' + label);
        geometry.plot.series[2].name = encodeSupplementText(role); geometry.plot.series[2].labels[0] = encodeSupplementText(label);
        data.payload = encodeSupplementText(JSON.stringify(payload)); data.geometry = encodeSupplementText(JSON.stringify(geometry));
        assert.equal(readSupplement(root).scatterGeometry.series[2].name, role);
        mutateSupplementGeometry(root, p => p.series[2].name = encodeSupplementText('estimate'));
        assert.throws(() => readSupplement(root), /comparison/i);
    }
});

test('supplementary comparison preserves separately unavailable geometry and native-only diagnostics', () => {
    const root = supplementaryDocument('comparison'), data = root.artifacts[0].reference.data;
    const geometry = JSON.parse(Buffer.from(data.geometry, 'base64').toString('utf16le'));
    geometry.plot.available = false; geometry.plot.series = [];
    geometry.plot.diagnostic = encodeSupplementText('Existing scatter transport limit');
    data.available = false; data.geometry = encodeSupplementText(JSON.stringify(geometry));
    data.diagnostic = encodeSupplementText('Native chart height guard is independent');
    data.futureMetadata = { arbitrary: 'ordinary future metadata' };
    const decoded = readSupplement(root);
    assert.equal(decoded.available, false); assert.equal(decoded.comparisonData.estimateBits[0], '8000000000000000');
    assert.equal(decoded.scatterGeometry.diagnostic, 'Existing scatter transport limit');
    assert.equal(decoded.diagnostic, 'Native chart height guard is independent');
    assert.equal(Object.hasOwn(decoded, 'futureMetadata'), false);
});

test('supplementary box provenance permits absent and partial membership and rejects exact out-of-range boundaries', () => {
    const root = supplementaryDocument(), data = root.artifacts[0].reference.data;
    assert.equal(readSupplement(root).sources.length, 0);
    const n = supplementaryBox().series.groups[0].aggregate.n;
    data.sources = [{ group: 0, observation: n - 1, selectedRow: 100, selectedColumn: 2,
        worksheetRow: 1000000, worksheetColumn: 2, workbookId: encodeSupplementText('book'), worksheetId: encodeSupplementText('sheet'),
        worksheetName: encodeSupplementText('源'), address: encodeSupplementText('B1:B1000000') }];
    assert.equal(readSupplement(root).sources[0].observationIndex, n - 1);
    for (const [group, observation] of [[999, 0], [0, n]]) {
        const changed = structuredClone(root); Object.assign(changed.artifacts[0].reference.data.sources[0], { group, observation });
        assert.throws(() => readSupplement(changed));
    }
    for (const member of ['group', 'observation']) {
        const source = JSON.stringify(root), value = data.sources[0][member];
        assert.throws(() => readDocument(source.replace(`"${member}":${value}`, `"${member}":${value}e0`)));
    }
});
