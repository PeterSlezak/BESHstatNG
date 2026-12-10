// Passive replay of the actual registered Office producer's box-only document.
// Typed fake-adapter signed zeros do not certify real Excel cell storage.
import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { createHash } from "node:crypto";
import { readDocument, decodeContractText } from "../../../BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs";
import { readBox } from "../../../BESHStat.WasmSmoke/wwwroot/js/portableStatisticalContracts.mjs";

const path = process.argv[2], directory = dirname(path), encoded = readFileSync(path, "utf8");
const raw = JSON.parse(encoded), original = JSON.stringify(raw), artifacts = readDocument(encoded);
assert.equal(artifacts.filter(item => item.kind === "table").length, 0);
const plots = artifacts.filter(item => item.kind === "plot"); assert.equal(plots.length, 1);
const data = plots[0].reference.data;
assert.ok(data, "The requested complete payload must be present"); assert.equal(data.kind, "box");
assert.equal(data.available, true, "Retain the existing selected-control axis/availability policy");
assert.equal(data.diagnostic, "");
const expected = Array.from({ length: 40 }, (_, i) => i % 2 === 0 ? "8000000000000000" : "0000000000000000");
const box = readBox(data.payload); assert.deepEqual(box, data.boxPlot);
assert.deepEqual(box.labels, ["constant zero ties"]); assert.equal(box.groups.length, 1);
const aggregate = box.groups[0].aggregate; assert.equal(aggregate.n, 40); assert.deepEqual(aggregate.rawBits, expected);
for (const name of ["blank", "median", "q3", "q3Minus", "medianMinus"]) assert.equal(box.groups[0].segments[name + "Bits"], "0000000000000000");
assert.deepEqual([...aggregate.sortedToInput].sort((a, b) => a - b), Array.from({ length: 40 }, (_, i) => i));
for (let i = 0; i < 40; i++) {
    assert.ok(Object.is(aggregate.raw[i], i % 2 === 0 ? -0 : 0), "The decoded binary64 zero sign changed");
    assert.equal(aggregate.sortedBits[i], aggregate.rawBits[aggregate.sortedToInput[i]], "Stored permutation changed a zero sign");
}
assert.equal(data.sources.length, 40);
assert.deepEqual([...data.sources.map(source => source.observationIndex)].sort((a, b) => a - b), Array.from({ length: 40 }, (_, i) => i));
for (const source of data.sources) {
    const i = source.observationIndex, gap = i >= 20 ? 1 : 0;
    assert.deepEqual([source.groupIndex, source.selectedRow, source.selectedColumn, source.worksheetRow, source.worksheetColumn], [0, i + 2 + gap, 1, i + 6 + gap, 2]);
    assert.deepEqual([source.workbookId, source.worksheetId, source.address], ["book-physical", "sheet-1", "B5:B46"]);
}
writeFileSync(join(directory, "prepared-box.json"), data.payload);

const rejections = [];
for (const [name, mutate] of [
    ["raw-zero-sign-mismatch", aggregate => { aggregate.raw[0] = "0000000000000000"; }],
    ["sorted-zero-sign-mismatch", aggregate => { aggregate.sorted[0] = aggregate.sorted[0] === "0000000000000000" ? "8000000000000000" : "0000000000000000"; }],
    ["cross-sign-permutation", aggregate => { const negative = aggregate.sortedToInput.findIndex(index => aggregate.raw[index] === "8000000000000000"); const positive = aggregate.sortedToInput.findIndex(index => aggregate.raw[index] === "0000000000000000"); [aggregate.sortedToInput[negative], aggregate.sortedToInput[positive]] = [aggregate.sortedToInput[positive], aggregate.sortedToInput[negative]]; }]
]) {
    const bad = structuredClone(raw), typed = bad.artifacts.find(item => item.reference?.data?.kind === "box").reference.data;
    const payload = JSON.parse(decodeContractText(typed.payload)); mutate(payload.series.groups[0].aggregate);
    const payloadText = JSON.stringify(payload); assert.throws(() => readBox(payloadText), TypeError, name);
    typed.payload = Buffer.from(payloadText, "utf16le").toString("base64"); const documentText = JSON.stringify(bad);
    assert.throws(() => readDocument(documentText), TypeError, name);
    writeFileSync(join(directory, `rejected-${name}-box.json`), payloadText);
    writeFileSync(join(directory, `rejected-${name}-document.json`), documentText);
    rejections.push({ name, boxRejected: true, documentRejected: true });
}
assert.equal(JSON.stringify(raw), original); assert.equal(readFileSync(path, "utf8"), encoded);
const receipt = { status: "PASS", documentSha256: createHash("sha256").update(encoded).digest("hex"), tables: 0, plots: 1,
    observations: 40, negativeZero: 20, positiveZero: 20, payloadAvailable: true, geometryAvailable: true,
    execution: "passive-production-readers", hostExecution: "NOT_RUN", rejections };
writeFileSync(join(directory, "passive-box-only-receipt.json"), JSON.stringify(receipt, null, 2) + "\n");
process.stdout.write(JSON.stringify(receipt) + "\n");
