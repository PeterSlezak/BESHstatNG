// Passive transport replay of a plan prepared by the actual managed Office pilot.
// This is a byte/type/placement check, not an independent statistical reference.
import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { createProductionWriter, validateProductionPlan } from "../../wwwroot/js/productionWriter.mjs";
import { readDocument, decodeContractText } from "../../../BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs";
import { pilotWorkbook } from "./pilotWorkbook.mjs";
const plan = JSON.parse(readFileSync(process.argv[2], "utf8"));
if (process.argv[4]) {
    const encoded = readFileSync(process.argv[4], "utf8"), raw = JSON.parse(encoded);
    const rawIdentity = JSON.stringify(raw), decoded = readDocument(encoded);
    assert.equal(decoded.length, raw.artifacts.length);
    const tables = decoded.filter(artifact => artifact.kind === "table");
    assert.equal(tables.length, plan.tables.length);
    for (let i = 0; i < decoded.length; i++) {
        const artifact = decoded[i], source = raw.artifacts[i];
        assert.equal(artifact.id, decodeContractText(source.id));
        assert.equal(artifact.caption, decodeContractText(source.caption));
        assert.equal(artifact.kind, source.kind);
        if (artifact.kind === "table") {
            for (const key of ["rows", "columns", "titleRows", "headerTopRows", "headerLeftColumns", "footerRows", "isResultTable", "pvalueColumns", "pvalueCells"]) assert.deepEqual(artifact.table[key], source.table[key]);
            const wire = plan.tables.find(table => table.artifactId === artifact.id);
            assert.equal(wire.rowCount, artifact.table.rows); assert.equal(wire.columnCount, artifact.table.columns);
            artifact.table.values.forEach((value, index) => {
                const original = source.table.values[index], projected = wire.cells[index].value;
                assert.equal(value.kind, original.kind);
                if (["double", "single", "decimal"].includes(value.kind)) assert.equal(value.bits, original.data);
                if (value.kind === "null") { assert.equal(value.value, null); assert.equal(projected.kind, "blank"); }
                else if (value.kind === "string") { assert.equal(value.value, decodeContractText(original.data)); assert.equal(projected.kind, "text"); assert.equal(projected.textValue, value.value); }
                else if (value.kind === "boolean") { assert.equal(projected.kind, "boolean"); assert.equal(projected.booleanValue, value.value); }
                else if (typeof value.value === "bigint") { assert.equal(projected.kind, "number"); assert.equal(BigInt(projected.numberValue), value.value); }
                else if (["double", "single"].includes(value.kind)) {
                    if (Number.isFinite(value.value)) { assert.equal(projected.kind, "number"); assert.ok(Object.is(projected.numberValue, value.value)); }
                    else { const error = JSON.parse(projected.textValue); assert.equal(projected.kind, "portable-error"); assert.equal(error.kind, 9); assert.equal(error.code, Number.isNaN(value.value) ? "number.nan" : value.value > 0 ? "number.positive-infinity" : "number.negative-infinity"); }
                } else assert.fail("Unexpected scalar type in actual supplementary capture");
            });
        }
        if (artifact.kind === "diagnostic") {
            assert.equal(artifact.diagnostic.severity, source.diagnostic.severity);
            for (const key of ["code", "message", "fieldPath"]) assert.equal(artifact.diagnostic[key], decodeContractText(source.diagnostic[key]));
        }
        if (artifact.kind === "plot") {
            const data = artifact.reference.data, original = source.reference.data;
            for (const key of ["key", "purpose", "description"]) assert.equal(artifact.reference[key], decodeContractText(source.reference[key]));
            if (!original) {
                assert.equal(data, undefined, "An unavailable transport must not claim a typed payload");
                assert.match(artifact.reference.description, /portable transport limits/);
                assert.ok(decoded.some(item => item.kind === "diagnostic" && item.diagnostic.code === "plot.transport-unavailable"
                    && item.diagnostic.fieldPath === artifact.id), "Logical plot references require their explicit transport-unavailable diagnostic");
                continue;
            }
            assert.ok(data, "An available stored transport must retain its typed payload");
            assert.equal(data.version, original.version); assert.equal(data.kind, original.kind); assert.equal(data.available, original.available);
            assert.equal(data.payload, decodeContractText(original.payload)); assert.equal(data.geometryPayload, decodeContractText(original.geometry)); assert.equal(data.diagnostic, decodeContractText(original.diagnostic));
            assert.deepEqual(data.sources, original.sources.map(item => ({ groupIndex: item.group, observationIndex: item.observation,
                selectedRow: item.selectedRow, selectedColumn: item.selectedColumn, worksheetRow: item.worksheetRow, worksheetColumn: item.worksheetColumn,
                workbookId: decodeContractText(item.workbookId), worksheetId: decodeContractText(item.worksheetId), worksheetName: decodeContractText(item.worksheetName), address: decodeContractText(item.address) })));
            const payload = JSON.parse(data.payload);
            if (data.kind === "box") {
                const series = payload.series, box = data.boxPlot;
                assert.deepEqual(box.labels, series.labels.map(label => decodeContractText(label.value))); assert.deepEqual(box.positionsBits, series.positions);
                for (const key of ["min", "max", "scale"]) assert.equal(box.axis[key + "Bits"], series.axis[key]);
                assert.equal(box.groups.length, series.groups.length);
                box.groups.forEach((group, index) => {
                    const old = series.groups[index]; assert.equal(group.ordinal, old.ordinal); assert.deepEqual(group.xBits, old.x);
                    for (const key of ["lowerWhisker", "upperWhisker"]) assert.equal(group[key + "Bits"], old[key]);
                    for (const key of ["blank", "median", "q3", "q3Minus", "medianMinus"]) assert.equal(group.segments[key + "Bits"], old.segments[key]);
                    for (const key of ["raw", "sorted", "small", "large"]) assert.deepEqual(group.aggregate[key + "Bits"], old.aggregate[key]);
                    for (const key of ["smallFlags", "largeFlags", "sortedToInput", "n"]) assert.deepEqual(group.aggregate[key], old.aggregate[key]);
                    for (const key of ["q1", "median", "q3", "iqr", "mean", "min", "max"]) assert.equal(group.aggregate[key + "Bits"], old.aggregate[key]);
                });
            } else if (data.kind === "comparison") {
                const mcp = data.comparisonData, geometry = data.scatterGeometry, stored = JSON.parse(data.geometryPayload).plot;
                assert.deepEqual(mcp.labels, payload.mcp.labels.map(label => label.text === null ? null : decodeContractText(label.text)));
                assert.deepEqual(mcp.estimateBits, payload.mcp.estimates); assert.deepEqual(mcp.lowerBits, payload.mcp.lower); assert.deepEqual(mcp.upperBits, payload.mcp.upper); assert.equal(mcp.alphaBits, payload.mcp.alpha);
                assert.equal(geometry.available, data.available);
                for (const key of ["key", "title", "xTitle", "yTitle", "diagnostic"]) assert.equal(geometry[key], decodeContractText(stored[key]));
                for (const key of ["xmin", "xmax", "xmajor", "ymin", "ymax", "ymajor"]) assert.equal(geometry[key + "Bits"], stored[key]);
                assert.equal(geometry.series.length, stored.series.length); geometry.series.forEach((item, index) => { assert.deepEqual(item.xBits, stored.series[index].x); assert.deepEqual(item.yBits, stored.series[index].y); assert.equal(item.name, decodeContractText(stored.series[index].name)); assert.deepEqual(item.labels, stored.series[index].labels.map(decodeContractText)); for (const key of ["markers", "connect", "color", "dashed", "emphasis"]) assert.equal(item[key], stored.series[index][key]); });
            } else if (data.kind === "cochran") {
                const cochran = data.cochranPlot, stored = payload.plot;
                assert.deepEqual(cochran.labels, stored.labels.map(decodeContractText));
                for (const key of ["width", "height"]) assert.equal(cochran[key + "Bits"], stored[key]);
                assert.deepEqual(cochran.scaleBits, stored.scale); assert.equal(cochran.available, data.available);
                if (stored.result !== null) {
                    for (const key of ["alpha", "statistic", "critical", "probability", "sumVariance", "overallVariance", "complement", "criticalVariance", "pooledVariance", "varianceScale", "scaledVarianceSum"]) assert.equal(cochran.result[key + "Bits"], stored.result[key]);
                    cochran.result.groups.forEach((group, index) => { for (const key of ["id", "label"]) assert.equal(group[key], decodeContractText(stored.result.groups[index][key])); for (const key of ["count", "maximum", "flagged"]) assert.equal(group[key], stored.result.groups[index][key]); for (const key of ["variance", "share"]) assert.equal(group[key + "Bits"], stored.result.groups[index][key]); });
                }
            } else assert.fail("Unknown complete plot payload kind");
        }
    }
    const typed = raw.artifacts.find(artifact => artifact.reference?.data);
    assert.equal(raw.version, typed ? 2 : 1);
    assert.throws(() => readDocument(JSON.stringify({ ...raw, version: 3 })), TypeError);
    if (typed) {
        for (const mutate of [
            bad => { bad.version = 1; },
            bad => { bad.artifacts.find(a => a.reference?.data).reference.data.version = 2; },
            bad => { bad.artifacts.find(a => a.reference?.data).reference.data.kind = "unsupported"; },
            bad => { bad.artifacts.find(a => a.reference?.data).reference.data.sources[0].group = -1; },
            bad => { const sources = bad.artifacts.find(a => a.reference?.data).reference.data.sources; sources.push(structuredClone(sources[0])); }
        ]) { const malformed = structuredClone(raw); mutate(malformed); assert.throws(() => readDocument(JSON.stringify(malformed)), TypeError); }
    }
    // Mutate the actual owning managed document, never a hand-built statistical truth.
    const reject = (name, mutate) => {
        const malformed = structuredClone(raw); mutate(malformed);
        const json = JSON.stringify(malformed);
        writeFileSync(join(dirname(process.argv[4]), `rejected-${name}.json`), json);
        assert.throws(() => readDocument(json), TypeError, name);
    };
    const comparison = raw.artifacts.find(a => a.reference?.data?.kind === "comparison" && a.reference.data.available);
    if (comparison) {
        reject("in-axis-interval-correspondence", bad => {
            const data = bad.artifacts.find(a => a.reference?.data?.kind === "comparison" && a.reference.data.available).reference.data;
            const geometry = JSON.parse(decodeContractText(data.geometry));
            geometry.plot.series[1].x[0] = "C004000000000000"; // -2.5 remains inside the accepted ordinary axis.
            data.geometry = Buffer.from(JSON.stringify(geometry), "utf16le").toString("base64");
        });
    }
    const box = raw.artifacts.find(a => a.reference?.data?.kind === "box" && a.reference.data.sources.length);
    if (box) {
        reject("box-group-membership", bad => { bad.artifacts.find(a => a.reference?.data?.kind === "box").reference.data.sources[0].group = 999; });
        reject("box-observation-membership", bad => { bad.artifacts.find(a => a.reference?.data?.kind === "box").reference.data.sources[0].observation = 999; });
        for (const partial of [[], box.reference.data.sources.slice(0, 1)]) {
            const valid = structuredClone(raw); valid.artifacts.find(a => a.reference?.data?.kind === "box").reference.data.sources = partial;
            assert.doesNotThrow(() => readDocument(JSON.stringify(valid)));
        }
    }
    assert.equal(JSON.stringify(raw), rawIdentity, "Generic decoding mutated the source graph");
    assert.equal(readFileSync(process.argv[4], "utf8"), encoded, "Prepared document bytes changed");
}
// Optional explicit native-error scalar probe uses the real managed scalar projector.
// This is separate from the unchanged same-prepared-document transport above it.
if (process.argv[3]) {
    const probe = JSON.parse(readFileSync(process.argv[3], "utf8"));
    assert.equal(probe.kind, "portable-error");
    const metadata = JSON.parse(probe.textValue);
    assert.deepEqual([metadata.original, metadata.nativeCode], ["#N/A", 2042]);
    const cell = plan.tables.flatMap(table => table.cells).find(value => value.value.kind === "portable-error");
    assert.ok(cell, "The explicit native-error probe requires an existing undefined scalar");
    cell.value = probe;
}
const capturedPlan = JSON.stringify(plan);
const x = pilotWorkbook(), writer = createProductionWriter(x.scope);
const pin = await writer.pinSource(x.state.snapshot());
assert.equal(pin.code, "workbook.ok");
const intent = { planIdentity: "supplementary-plan", targetIdentity: "supplementary-target", workbookIdentity: pin.sessionIdentity,
    worksheetIdentity: plan.target.destination ? null : "sheet-1", worksheetName: plan.target.worksheetName,
    destination: plan.target.destination, startRow: plan.target.startRow, startColumn: plan.target.startColumn,
    regions: plan.tables.map(table => ({ artifactId: table.artifactId, bounds: table.bounds, mayMutate: true })), reservations: [], guards: [] };
const before = structuredClone([...x.cells]);
const errorCell = plan.tables.flatMap(table => table.cells).find(cell => cell.value.kind === "portable-error");
if (errorCell) {
    assert.equal(plan.schemaVersion, 2, "Prepared error transport requires the explicit error union");
    for (const mutate of [
        bad => { bad.schemaVersion = 1; },
        bad => { bad.tables.flatMap(t => t.cells).find(c => c.value.kind === "portable-error").value.textValue = "malformed"; },
        bad => { bad.tables.flatMap(t => t.cells).find(c => c.value.kind === "portable-error").isSignificant = true; },
        bad => { const cell = bad.tables.flatMap(t => t.cells).find(c => c.value.kind === "portable-error"); const error = JSON.parse(cell.value.textValue); error.nativeCode = 1.5; cell.value.textValue = JSON.stringify(error); }
    ]) {
        const bad = structuredClone(plan); mutate(bad);
        assert.throws(() => validateProductionPlan(bad, intent), error => error.safeCode === "output.rejected");
    }
} else {
    assert.equal(process.argv[3] || "", "", "A finite prepared plan cannot receive the undefined-value probe");
    assert.ok(plan.tables.every(table => table.cells.every(cell => ["blank", "number", "text", "boolean"].includes(cell.value.kind))),
        "The finite path retains ordinary scalar kinds");
}
assert.equal(x.state.mutations, 0);
const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken);
assert.equal(inspection.code, "workbook.ok");
assert.equal(inspection.state, 0);
const result = await writer.execute(plan, intent, null);
assert.equal(result.code, "output.completed");
assert.deepEqual(result.confirmedWrittenIds, plan.tables.map(table => table.artifactId));
const sheet = plan.target.destination ? "new-1" : "sheet-1";
const output = new Set();
let count = 0;
for (const table of plan.tables) {
    assert.equal(table.autoFit, false);
    for (const cell of table.cells) {
        const key = `${sheet}:${table.bounds.startRow + cell.row}:${table.bounds.startColumn + cell.column}`;
        assert.equal(output.has(key), false, "Output tables overlap");
        output.add(key);
        const stored = x.cells.get(key);
        assert.ok(stored, "Expected output cell absent");
        const expected = cell.value.kind === "number" ? cell.value.numberValue : cell.value.kind === "boolean" ? cell.value.booleanValue : cell.value.kind === "text" ? cell.value.textValue : cell.value.kind === "portable-error" ? JSON.parse(cell.value.textValue).display : "";
        assert.ok(Object.is(stored.value, expected), "Typed output cell differs");
        assert.equal(stored.format, cell.numberFormat);
        if (cell.isPValue) assert.equal(cell.numberFormat, plan.pvalueNumberFormat);
        count++;
    }
}
for (const [key, value] of before) if (!output.has(key)) assert.deepEqual(x.cells.get(key), value, "Nonoutput cell changed");
for (const key of x.fonts.keys()) assert.ok(output.has(key), "Presentation touched an unapproved cell");
assert.ok(x.state.listenerCount() > 0, "A verified write must retain observation of the original source.");
await writer.dispose();
assert.equal(x.state.listenerCount(), 0);
assert.equal(JSON.stringify(plan), capturedPlan, "Prepared typed transport changed during writing");
process.stdout.write(JSON.stringify({ status: "PASS", tables: plan.tables.length, cells: count, destination: plan.target.destination }) + "\n");
