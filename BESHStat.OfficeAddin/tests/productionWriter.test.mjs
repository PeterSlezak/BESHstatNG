import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createProductionWriter, validateProductionPlan, enableWriterTrace, getWriterTrace } from "../wwwroot/js/productionWriter.mjs";
import { createWorkbookTransport, create } from "../wwwroot/js/workbookAdapter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";
const fixture = JSON.parse(readFileSync(new URL("../../tests/office-contracts/fixtures/output-plans/mixed-zero.json", import.meta.url), "utf8"));
async function setup(destination = 0, options = {}) {
    const fake = pilotWorkbook(), writer = createProductionWriter(fake.scope, options);
    const pin = await writer.pinSource(fake.state.snapshot()); assert.equal(pin.code, "workbook.ok");
    const plan = structuredClone(fixture); plan.target.worksheetName = destination ? "Results" : "Input"; plan.target.destination = destination;
    for (const t of plan.tables) t.autoFit = false;
    const intent = { planIdentity: "plan", targetIdentity: "target", workbookIdentity: pin.sessionIdentity,
        worksheetIdentity: destination ? null : "sheet-1", worksheetName: plan.target.worksheetName, destination,
        startRow: plan.target.startRow, startColumn: plan.target.startColumn,
        regions: plan.tables.map(t => ({ artifactId: t.artifactId, bounds: t.bounds, mayMutate: true })), reservations: [], guards: [] };
    const inspect = () => writer.prepareOutput(plan, intent, pin.sourceToken);
    return { ...fake, writer, plan, intent, pin, inspect };
}
test("production empty current output commits and verifies exact values/formats/fonts without touching gaps", async () => {
    const x = await setup(); assert.equal((await x.inspect()).state, 0);
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.state, 0); assert.deepEqual(result.confirmedWrittenIds, x.intent.regions.map(r => r.artifactId));
    assert.equal(x.cells.has("sheet-1:8:3"), false); assert.equal(x.state.added, 0);
    await x.writer.dispose(); assert.equal(x.state.listenerCount(), 0);
});

for (const cells of [100005, 150001, 200000]) test("extended worksheet extract writes and verifies " + cells + " cells and preserves the first omitted cell", async () => {
    const x = await setup();
    const table = x.plan.tables[0], columns = cells === 150001 ? 1 : 5;
    const bounds = { startRow: x.intent.startRow, endRow: x.intent.startRow + cells / columns - 1,
        startColumn: x.intent.startColumn, endColumn: x.intent.startColumn + columns - 1 };
    const value = (row, column) => ({ kind: "number", numberValue: row * columns + column + 1, textValue: null, booleanValue: null });
    const body = Array.from({ length: cells }, (_, index) => {
        const row = Math.floor(index / columns), column = index % columns;
        return { row, column, value: value(row, column), role: "Body", numberFormat: "General",
            isPValue: false, isSignificant: false, strongEmphasis: false };
    });
    Object.assign(table, { bounds, rowCount: cells / columns, columnCount: columns, cells: body });
    Object.assign(x.plan, { tables: [table], tableCount: 1, usedBounds: bounds });
    x.intent.regions = [{ artifactId: table.artifactId, bounds, mayMutate: true }];
    x.state.setCell(bounds.endRow + 1, bounds.startColumn, "keep");
    const upload = async method => {
        const { cells: ignored, ...shape } = table;
        const header = { ...x.plan, tables: [{ ...shape }] };
        assert.equal(x.writer.beginOutputPlan(method, method, header, x.intent, x.pin.sourceToken, [], null, null).code, "workbook.ok");
        for (let offset = 0; offset < cells; offset += 500)
            assert.equal(x.writer.appendOutputPlan(method, 0, offset, body.slice(offset, offset + 500)).code, "workbook.ok");
        return x.writer.finishOutputPlan(method, method);
    };
    const boundedUpload = cells === 200000;
    const inspection = await (boundedUpload ? upload("prepare") : x.inspect());
    assert.equal(inspection.code, "workbook.ok");
    assert.equal(x.state.mutations, 0);
    const result = await (boundedUpload ? upload("write") : x.writer.execute(x.plan, x.intent, null));
    assert.equal(result.code, "output.completed");
    assert.deepEqual(result.confirmedWrittenIds, [table.artifactId]);
    assert.equal(x.cells.get(`sheet-1:${bounds.endRow + 1}:${bounds.startColumn}`).value, "keep");
    assert.equal(x.cells.get(`sheet-1:${bounds.endRow}:${bounds.endColumn}`).value, cells);
    await x.writer.dispose();
});

test("incomplete and stale output uploads cannot create a destination", async () => {
    const x = await setup(1);
    const header = () => ({ ...x.plan, tables: x.plan.tables.map(({ cells, ...shape }) => shape) });
    const begin = id => x.writer.beginOutputPlan(id, "prepare", header(), x.intent, x.pin.sourceToken, [], null, null);
    assert.equal(begin("missing").code, "workbook.ok");
    assert.equal(x.writer.finishOutputPlan("missing", "prepare").code, "output.rejected");
    assert.equal(begin("skipped").code, "workbook.ok");
    assert.equal(x.writer.appendOutputPlan("skipped", 0, 1, x.plan.tables[0].cells).code, "output.rejected");
    assert.equal(begin("cancelled").code, "workbook.ok");
    x.writer.clearOutput();
    assert.equal(x.writer.finishOutputPlan("cancelled", "prepare").code, "output.consent-stale");
    assert.equal(x.state.added, 0);
    assert.equal(x.state.mutations, 0);
    assert.equal((await x.inspect()).code, "workbook.ok");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    await x.writer.dispose();
});

for (const destination of [0, 1]) for (const kind of ["input", "output", "both"])
    test("worksheet truncation note preserves " + kind + " disclosure at destination " + destination, async () => {
        const x = await setup(destination);
        x.state.worksheetNotes = true;
        const text = kind === "input" ? "Input truncated. Read 23 of 28." :
            kind === "output" ? "Output truncated. Wrote 23 of 28." :
                "Input truncated. Read 23 of 28.\nOutput truncated. Wrote 23 of 28.";
        const bounds = x.plan.tables[0].bounds;
        const anchor = [destination ? "new-1" : "sheet-1", bounds.startRow, bounds.startColumn].join(":");
        const inspection = await x.writer.prepareOutput(x.plan, x.intent, x.pin.sourceToken, [], text);
        assert.equal(inspection.canSaveDisclosure, true);
        assert.equal(x.notes.size, 0);
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.equal(result.code, "output.completed");
        assert.equal(result.disclosureSaved, true);
        assert.equal(x.notes.get(anchor), text);
        assert.equal(x.notes.size, 1);
        assert.equal(x.cells.has(anchor), true);
        await x.writer.dispose();
        assert.equal(x.notes.get(anchor), text);
    });

test("worksheet disclosure preserves an existing note and reports the limitation before writing", async () => {
    const x = await setup();
    x.state.worksheetNotes = true;
    const bounds = x.plan.tables[0].bounds;
    const anchor = ["sheet-1", bounds.startRow, bounds.startColumn].join(":");
    x.notes.set(anchor, "A user note");
    const inspection = await x.writer.prepareOutput(x.plan, x.intent, x.pin.sourceToken, [], "Input truncated.");
    assert.equal(inspection.canSaveDisclosure, false);
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.completed");
    assert.equal(result.disclosureSaved, false);
    assert.equal(x.notes.get(anchor), "A user note");
    await x.writer.dispose();
});

test("verified output permits a second destination from the same source lease", async () => {
    const x = await setup();
    assert.equal((await x.inspect()).code, "workbook.ok");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    const prior = structuredClone([...x.cells.entries()]);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    const plan = { ...x.plan, target: { ...x.plan.target, destination: 1, worksheetName: "Elsewhere" } };
    const intent = { ...x.intent, destination: 1, worksheetName: "Elsewhere", worksheetIdentity: null,
        planIdentity: "second-plan", targetIdentity: "second-target" };
    assert.equal((await x.writer.prepareOutput(plan, intent, x.pin.sourceToken)).code, "workbook.ok");
    assert.equal((await x.writer.execute(plan, intent, null)).code, "output.completed");
    for (const [key, value] of prior) assert.deepEqual(x.cells.get(key), value);
    await x.writer.dispose();
});

async function beginCorrespondence(adapter) {
    const capture = await adapter.captureSelection(false);
    assert.equal(capture.code, "workbook.ok");
    const started = await adapter.beginCorrespondenceCapture(capture.reference, capture.handle);
    assert.equal(started.code, "workbook.ok");
    const begin = await adapter.beginRead("compact-ca", { maxChunkCells: capture.reference.columnCount }, capture.reference);
    assert.equal(begin.code, "workbook.ok");
    return capture;
}

async function finishCorrespondence(adapter, capture) {
    const tiles = [];
    for (let r = 0; r < capture.reference.rowCount; r++) {
        const reply = await adapter.readNext("compact-ca", true);
        assert.equal(reply.code, "workbook.ok");
        assert.equal(reply.rowOffset, r);
        assert.match(reply.correspondenceDigest, /^[a-f0-9]{64}$/);
        tiles.push({ startRow: capture.reference.startRow + r, startColumn: capture.reference.startColumn,
            rowCount: 1, columnCount: capture.reference.columnCount, digest: reply.correspondenceDigest });
    }
    assert.equal((await adapter.finishRead("compact-ca")).code, "workbook.ok");
    return tiles;
}

test("compact correspondence binds native values, formulas, signed zeros and formats across tiles", async () => {
    const x = pilotWorkbook();
    x.state.selected = { row: 12, col: 2, rows: 3, cols: 2 };
    const adapter = createWorkbookTransport(x.scope, { writer: createProductionWriter(x.scope) });
    x.state.setCell(12, 2, "Group 🔒");
    x.state.setCell(12, 3, "#N/A", "Error");
    x.state.setCell(13, 2, -0, "Double");
    x.state.setCell(13, 3, 10, "Double", "=5*2");
    x.state.setCell(14, 2, 1, "Integer");
    x.state.setCell(14, 3, 2, "Double");
    const capture = await beginCorrespondence(adapter);
    const tiles = await finishCorrespondence(adapter, capture);
    // Both Excel numeric subtypes carry the same numeric meaning.
    x.state.setCell(14, 2, 1, "Double");
    const pin = await adapter.pinCorrespondenceSource(capture.reference, capture.handle, tiles);
    assert.equal(pin.code, "workbook.ok");
    assert.equal((await adapter.checkSource(pin.sourceToken)).code, "workbook.ok");
    for (const [key, property, changed] of [
        ["sheet-1:13:2", "value", 0],
        ["sheet-1:13:3", "formula", "=1+9"],
        ["sheet-1:14:2", "format", "0.00"],
        ["sheet-1:12:3", "type", "String"],
        ["sheet-1:12:2", "value", ""]
    ]) {
        const cell = x.cells.get(key), before = cell[property];
        cell[property] = changed; // No change event, forcing an independent native comparison.
        assert.equal((await adapter.checkSource(pin.sourceToken)).code, "input.preview-stale");
        cell[property] = before;
    }
    assert.equal(x.state.mutations, 0);
    await adapter.dispose();
});

test("compact correspondence rejects altered or incomplete tile cover and reacquires the source", async () => {
    const x = pilotWorkbook();
    const adapter = createWorkbookTransport(x.scope, { writer: createProductionWriter(x.scope) });
    for (const mutation of [tiles => tiles.slice(1), tiles => [tiles[0], ...tiles], tiles => tiles.toReversed()]) {
        const capture = await beginCorrespondence(adapter), tiles = await finishCorrespondence(adapter, capture);
        assert.equal((await adapter.pinCorrespondenceSource(capture.reference, capture.handle, mutation(tiles))).code, "input.invalid-reference");
    }
    const stale = await beginCorrespondence(adapter), staleTiles = await finishCorrespondence(adapter, stale);
    x.state.setCell(2, 1, 200);
    assert.equal((await adapter.pinCorrespondenceSource(stale.reference, stale.handle, staleTiles)).code, "input.preview-stale");
    const current = await beginCorrespondence(adapter), currentTiles = await finishCorrespondence(adapter, current);
    assert.equal((await adapter.pinCorrespondenceSource(current.reference, current.handle, currentTiles)).code, "workbook.ok");
    assert.equal(x.state.mutations, 0);
    await adapter.dispose();
});

test("compact correspondence refuses oversized mixed formula tiles before hashing or fitting", async () => {
    const x = pilotWorkbook();
    x.state.selected = { row: 12, col: 2, rows: 1, cols: 32 };
    const text = "=" + "A".repeat(8191);
    for (let column = 2; column < 34; column++) x.state.setCell(12, column, 1, "Double", text);
    const adapter = createWorkbookTransport(x.scope, { writer: createProductionWriter(x.scope) });
    await beginCorrespondence(adapter);
    const refused = await adapter.readNext("compact-ca", true);
    assert.deepEqual(refused, { code: "input.estimated-bytes" });
    assert.equal(x.state.mutations, 0);
    await adapter.dispose();
});

test("compact correspondence rejects restored edits between tiles, cancellation and document replacement", async () => {
    const x = pilotWorkbook();
    const adapter = createWorkbookTransport(x.scope, { writer: createProductionWriter(x.scope) });
    await beginCorrespondence(adapter);
    assert.equal((await adapter.readNext("compact-ca", true)).code, "workbook.ok");
    x.state.setCell(1, 1, "Changed");
    x.state.emit("onChanged", { worksheetId: "sheet-1", address: "Input!$A$1" });
    x.state.setCell(1, 1, "Group 1");
    assert.equal((await adapter.readNext("compact-ca", true)).code, "input.preview-stale");

    await beginCorrespondence(adapter);
    assert.equal((await adapter.readNext("compact-ca", true)).code, "workbook.ok");
    adapter.cancel("compact-ca");
    adapter.invalidate();
    assert.equal((await adapter.finishRead("compact-ca")).code, "user.input-invalid");

    const old = await beginCorrespondence(adapter), oldTiles = await finishCorrespondence(adapter, old);
    x.state.document = { mode: "readWrite" };
    assert.equal((await adapter.pinCorrespondenceSource(old.reference, old.handle, oldTiles)).code, "user.document-changed");
    const fresh = await beginCorrespondence(adapter), freshTiles = await finishCorrespondence(adapter, fresh);
    assert.equal((await adapter.pinCorrespondenceSource(fresh.reference, fresh.handle, freshTiles)).code, "workbook.ok");
    assert.equal(x.state.mutations, 0);
    await adapter.dispose();
});

test("compact correspondence checks the source again after output inspection before writing", async () => {
    const x = pilotWorkbook();
    const adapter = createWorkbookTransport(x.scope, { writer: createProductionWriter(x.scope) });
    const capture = await beginCorrespondence(adapter), tiles = await finishCorrespondence(adapter, capture);
    const pin = await adapter.pinCorrespondenceSource(capture.reference, capture.handle, tiles);
    assert.equal(pin.code, "workbook.ok");
    const plan = structuredClone(fixture);
    plan.target.worksheetName = "Input";
    for (const table of plan.tables) table.autoFit = false;
    const intent = { planIdentity: "ca-prefix", targetIdentity: "target", workbookIdentity: pin.sessionIdentity,
        worksheetIdentity: "sheet-1", worksheetName: "Input", destination: 0,
        startRow: plan.target.startRow, startColumn: plan.target.startColumn,
        regions: plan.tables.map(table => ({ artifactId: table.artifactId, bounds: table.bounds, mayMutate: true })),
        reservations: [], guards: [] };
    assert.equal((await adapter.prepareOutput(plan, intent, pin.sourceToken, [])).code, "workbook.ok");
    const cell = x.cells.get("sheet-1:2:1"), formula = cell.formula;
    cell.formula = "=0+3";
    assert.equal((await adapter.write(plan, intent)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    cell.formula = formula;
    const fresh = await beginCorrespondence(adapter), freshTiles = await finishCorrespondence(adapter, fresh);
    const refreshed = await adapter.pinCorrespondenceSource(fresh.reference, fresh.handle, freshTiles);
    assert.equal(refreshed.code, "workbook.ok");
    intent.workbookIdentity = refreshed.sessionIdentity;
    assert.equal((await adapter.prepareOutput(plan, intent, refreshed.sourceToken, [])).code, "workbook.ok");
    assert.equal((await adapter.write(plan, intent)).code, "output.completed");
    assert.ok(x.state.mutations > 0);
    await adapter.dispose();
});

test("disjoint changes clear output consent and keep the result source; source edits retire it", async () => {
    const x = await setup();
    x.state.setCell(6, 3, 42, "Double", "=6*7");
    x.state.setCell(7, 3, "=looks-like-a-formula");
    const inspection = await x.inspect();
    assert.deepEqual(inspection.occupiedCells, [
        { address: "C6", value: "42", formula: "=6*7" },
        { address: "C7", value: "=looks-like-a-formula", formula: null }
    ]);
    x.state.emit("onChanged", { worksheetId: "sheet-1", address: "Input!$C$6:$C$7" });
    assert.equal((await x.writer.execute(x.plan, x.intent, { inspection, approved: true })).code, "output.consent-stale");
    assert.equal((await x.writer.checkSource(x.pin.sourceToken)).code, "workbook.ok");
    const fresh = await x.inspect();
    assert.equal((await x.writer.execute(x.plan, x.intent, { inspection: fresh, approved: false })).code, "output.cancelled");
    assert.equal(x.state.mutations, 0);
    x.state.emit("onChanged", { worksheetId: "sheet-1", address: "A2" });
    assert.notEqual((await x.writer.checkSource(x.pin.sourceToken)).code, "workbook.ok");
    await x.writer.dispose();
});

for (const { destination, occupied } of [{ destination: 0, occupied: false }, { destination: 0, occupied: true }, { destination: 1, occupied: false }])
test(`verified ${destination ? "new" : "existing"} sheet -> capture/resolve/pin independent source (occupied=${occupied})`, async () => {
    const x = await setup(destination);
    if (occupied && !destination) x.state.setCell(6, 3, "occupied");
    const inspection = await x.inspect(), staleEvent = x.state.queuedEvent("onAdded");
    const result = await x.writer.execute(x.plan, x.intent, inspection.state === 1 ? { inspection, approved: true } : null);
    assert.deepEqual([result.state, result.code, result.mutationMayHaveOccurred, result.confirmedWrittenIds.length], [0, "output.completed", true, x.plan.tables.length]);
    assert.equal(x.state.listenerCount(), 9);
    assert.equal((await x.writer.checkSource(x.pin.sourceToken)).code, "workbook.ok");
    const firstCells = structuredClone([...x.cells.entries()]);
    x.sheets.set("source-b", { id: "source-b", name: "Second source" }); x.state.sheetId = "source-b";
    for (let c = 1; c <= 3; c++) { x.state.setCell(1, c, `B ${c}`); for (let r = 2; r <= 4; r++) x.state.setCell(r, c, r * c); }
    const callbacks = [];
    assert.equal((await x.writer.beginCapture("second-owner", false, { invokeMethodAsync: async (...args) => { callbacks.push(args); } })).code, "workbook.ok");
    const captured = await x.writer.endCapture("second-owner", false);
    assert.equal(captured.code, "workbook.ok"); assert.equal(captured.reference.worksheetId, "source-b");
    const resolved = await x.writer.resolveReference(captured.reference, captured.handle);
    const pin = await x.writer.pinSource(x.state.snapshot(), null, resolved.handle);
    assert.equal(pin.code, "workbook.ok"); assert.notEqual(pin.sourceToken, x.pin.sourceToken);
    assert.equal(x.state.listenerCount(), 9); staleEvent();
    assert.equal((await x.writer.checkSource(pin.sourceToken)).code, "workbook.ok");
    assert.notEqual((await x.writer.checkSource(x.pin.sourceToken)).code, "workbook.ok");
    assert.equal((await x.writer.execute(x.plan, x.intent, { inspection, approved: true })).state, 2);
    x.intent = { ...x.intent, workbookIdentity: pin.sessionIdentity, worksheetIdentity: "source-b", worksheetName: "Second source", destination: 0,
        planIdentity: "second-plan", targetIdentity: "second-target" };
    x.plan.target = { ...x.plan.target, worksheetName: "Second source", destination: 0 };
    assert.equal((await x.writer.prepareOutput(x.plan, x.intent, pin.sourceToken)).state, 0);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    for (const [key, cell] of firstCells) assert.deepEqual(x.cells.get(key), cell);
    assert.equal(x.state.listenerCount(), 9); await x.writer.dispose();
});

for (const event of ["onAdded", "onChanged", "onActivated", "onSelectionChanged"]) for (const stage of ["mutation", "readback", "delayed"])
test(`${event} during ${stage} cannot downgrade verified completion or poison next source`, async () => {
    const x = await setup(1); await x.inspect();
    const queued = x.state.queuedEvent(event), at = x.state.syncs + (stage === "mutation" ? 3 : 4);
    x.state.hook = async n => { if (n === at && stage !== "delayed") x.state.emit(event); };
    // New-sheet execute has two inspection syncs plus one source sync before mutation.
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    x.state.hook = async () => {};
    const pin = await x.writer.pinSource(x.state.snapshot());
    await new Promise(resolve => setTimeout(() => { queued(); resolve(); }, 0));
    assert.equal((await x.writer.checkSource(pin.sourceToken)).code, "workbook.ok");
    x.state.emit(event);
    assert.notEqual((await x.writer.checkSource(pin.sourceToken)).code, "workbook.ok");
    await x.writer.dispose();
});

for (const destination of [0, 1]) test(`uncertain destination ${destination} blocks capture and all later writes, fresh pane requires settled operation`, async () => {
    const x = await setup(destination); await x.inspect(); x.state.rejectCommit = true;
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.deepEqual([result.state, result.code, result.mutationMayHaveOccurred, result.confirmedWrittenIds.length], [4, "output.mutation-uncertain", true, 0]);
    const mutations = x.state.mutations;
    x.writer.invalidate();
    assert.equal((await x.writer.captureSelection(false)).code, "output.mutation-uncertain");
    assert.equal((await x.writer.beginCapture("later", false, { invokeMethodAsync: async () => {} })).code, "output.mutation-uncertain");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, 2);
    assert.equal(x.state.mutations, mutations);
    await x.writer.dispose(); x.state.rejectCommit = false;
    const fresh = createProductionWriter(x.scope); assert.equal((await fresh.captureSelection(false)).code, "workbook.ok"); await fresh.dispose();
});

test("timed-out native mutation retains busy lease through settlement and never clears uncertainty", async () => {
    const x = await setup(1, { timeoutMs: 100 }); await x.inspect();
    let release; const gate = new Promise(resolve => { release = resolve; }), at = x.state.syncs + 3;
    x.state.hook = async n => { if (n === at) await gate; };
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.state, 4); assert.equal(result.code, "output.mutation-uncertain");
    assert.equal((await x.writer.captureSelection(false)).code, "host.busy");
    assert.equal((await x.writer.pinSource(x.state.snapshot())).code, "host.busy");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, 2);
    release(); await new Promise(resolve => setTimeout(resolve, 10));
    assert.equal((await x.writer.captureSelection(false)).code, "output.mutation-uncertain"); await x.writer.dispose();
});

test("timeout during listener cleanup preserves already verified Completed and blocks overlap until cleanup settles", async () => {
    const x = await setup(1, { timeoutMs: 100 }); await x.inspect();
    let release; const gate = new Promise(resolve => { release = resolve; }), at = x.state.syncs + 5;
    x.state.hook = async n => {
        if (n === at - 1) x.state.emit("onSelectionChanged");
        if (n === at) await gate;
    };
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.completed"); assert.equal(result.confirmedWrittenIds.length, x.plan.tables.length);
    assert.equal((await x.writer.captureSelection(false)).code, "host.busy");
    release(); await new Promise(resolve => setTimeout(resolve, 10));
    assert.equal((await x.writer.captureSelection(false)).code, "workbook.ok"); await x.writer.dispose();
});

test("native batch cleanup exception after verified readback cannot relabel Completed or retry cells", async () => {
    const x = await setup(1); await x.inspect(); const nativeRun = x.scope.Excel.run;
    x.scope.Excel.run = async (...args) => { const result = await nativeRun(...args); if (result?.code === "output.completed") throw new Error("PRIVATE CLEANUP"); return result; };
    const result = await x.writer.execute(x.plan, x.intent, null), mutations = x.state.mutations;
    assert.equal(result.code, "output.completed"); assert.equal(result.confirmedWrittenIds.length, x.plan.tables.length);
    assert.equal((await x.writer.captureSelection(false)).code, "workbook.ok");
    assert.equal((await x.writer.pinSource(x.state.snapshot())).code, "workbook.ok");
    assert.equal(x.state.listenerCount(), 9); assert.equal(x.state.mutations, mutations); await x.writer.dispose();
});

for (const category of ["worksheet", "values", "formulas", "number-format", "font-bold", "font-color", "font-name", "font-size", "alignment", "fill", "borders"])
test(`actual ${category} mismatch stays uncertain with redacted stage evidence`, async () => {
    const x = await setup(1); await x.inspect(); const at = x.state.syncs + 4;
    enableWriterTrace();
    x.state.hook = async n => {
        if (n !== at) return;
        const cell = x.cells.get("new-1:6:3"), font = x.fonts.get("new-1:6:3");
        if (category === "worksheet") x.sheets.get("new-1").name = "PRIVATE_SHEET";
        if (category === "values") cell.value = "PRIVATE_VALUE";
        if (category === "formulas") { cell.formula = "=PRIVATE_FORMULA"; cell.hasFormula = true; }
        if (category === "number-format") cell.format = "PRIVATE_FORMAT";
        if (category === "font-bold") font.bold = !font.bold;
        if (category === "font-color") font.color = "PRIVATE_COLOR";
        if (category === "font-name") font.name = "PRIVATE_FONT";
        if (category === "font-size") font.size = 13;
        if (category === "alignment") x.formats.get("new-1:6:3").horizontalAlignment = "Right";
        if (category === "fill") x.fills.get("new-1:6:3").pattern = "PRIVATE_PATTERN";
        if (category === "borders") x.borders.get("new-1:6:3:EdgeTop").style = "PRIVATE_STYLE";
    };
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.mutation-uncertain");
    const entries = getWriterTrace();
    assert.equal(entries.some(e => e.stage === `verify.${category}` && e.detail.startsWith("mismatch")), true);
    assert.equal(entries.at(-1).detail, "output.mutation-uncertain");
    assert.equal(JSON.stringify(entries).includes("PRIVATE"), false);
    assert.equal(entries.every(e => e.ms >= 0 && e.ms <= 60000), true);
    enableWriterTrace(false); await x.writer.dispose();
});

test("case-equivalent hex colors remain supported; unevidenced named colors and formats stay uncertain", async () => {
    for (const representation of ["hex-case", "named-color", "changed-format"]) {
        const x = await setup(1); await x.inspect(); const at = x.state.syncs + 4;
        x.state.hook = async n => { if (n === at) {
            if (representation === "hex-case") for (const font of x.fonts.values()) font.color = font.color.toLowerCase();
            if (representation === "named-color") x.fonts.get("new-1:6:3").color = "black";
            if (representation === "changed-format") x.cells.get("new-1:6:3").format = "0.000000";
        } };
        assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, representation === "hex-case" ? 0 : 4);
        await x.writer.dispose();
    }
});

test("trace opt-in is bounded, detached from returned snapshots and records native failure stage without secrets", async () => {
    enableWriterTrace(false); const x = await setup(1); await x.inspect(); assert.deepEqual(getWriterTrace(), []);
    enableWriterTrace(); const at = x.state.syncs + 3;
    x.state.hook = async n => { if (n === at) throw Object.assign(new Error("PRIVATE_NATIVE"), { code: "PRIVATE_CODE" }); };
    await x.writer.execute(x.plan, x.intent, null);
    assert.equal(getWriterTrace().some(e => e.stage === "mutation.sync.start"), true);
    assert.equal(getWriterTrace().some(e => e.stage === "mutation.sync.end"), false);
    assert.equal(getWriterTrace().some(e => e.detail === "native-exception"), true);
    for (let i = 0; i < 300; i++) await x.writer.captureSelection(false);
    const copy = getWriterTrace(); assert.equal(copy.length, 256); copy[0].stage = "PRIVATE";
    assert.equal(JSON.stringify(getWriterTrace()).includes("PRIVATE"), false); enableWriterTrace(false); await x.writer.dispose();
});
for (const destination of [0, 1]) test(`production destination ${destination} real algorithm`, async () => {
    const x = await setup(destination); assert.equal((await x.inspect()).code, "workbook.ok");
    assert.equal(x.state.added, 0); assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, 0);
    assert.equal(x.state.added, destination); await x.writer.dispose();
});
for (const approved of [false, true]) test(`occupied destination explicit ${approved ? "Yes" : "No"}`, async () => {
    const x = await setup(); x.state.setCell(6, 3, "occupied", "String", "=1");
    const inspection = await x.inspect(); assert.equal(inspection.state, 1); assert.equal(inspection.hasFormulas, true);
    const result = await x.writer.execute(x.plan, x.intent, { inspection, approved });
    assert.equal(result.state, approved ? 0 : 1); assert.equal(x.state.mutations > 0, approved);
    await x.writer.dispose();
});
for (const guard of ["protected", "bookProtected", "merged", "tables", "pivots"]) test(`target guard ${guard} rejects before mutation`, async () => {
    const x = await setup(); x.state[guard] = true;
    assert.notEqual((await x.inspect()).code, "workbook.ok"); assert.equal(x.state.mutations, 0); await x.writer.dispose();
});
for (const mode of ["readOnly", null]) test(`document mode ${mode} cannot claim writability`, async () => {
    const x = await setup(); x.state.document.mode = mode;
    assert.equal((await x.inspect()).code, "output.target-unwritable"); assert.equal(x.state.mutations, 0); await x.writer.dispose();
});
for (const event of ["onChanged", "onSelectionChanged", "onNameChanged", "onDeleted", "onAdded", "onActivated", "onProtectionChanged", "onFormatChanged", "workbook-activated"])
test(`sticky invalidation on ${event}, even if visible metadata returns`, async () => {
    const x = await setup(); await x.inspect(); x.state.emit(event);
    assert.notEqual((await x.writer.checkSource(x.pin.sourceToken)).code, "workbook.ok");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, 2); assert.equal(x.state.mutations, 0); await x.writer.dispose();
});
for (const change of ["document", "selection", "source-value", "source-formula", "same-name-replaced", "deleted", "renamed", "target-content"])
test(`last-boundary check catches ${change} without relying on an event`, async () => {
    const x = await setup(); await x.inspect();
    if (change === "document") x.state.document = {};
    if (change === "selection") x.state.selected.row++;
    if (change === "source-value") x.state.setCell(2, 1, 900);
    if (change === "source-formula") x.state.setCell(2, 1, 3, "Double", "=3");
    if (change === "same-name-replaced") { x.sheets.delete("sheet-1"); x.state.sheetId = "replacement"; x.sheets.set("replacement", { id: "replacement", name: "Input" }); }
    if (change === "deleted") x.sheets.delete("sheet-1");
    if (change === "renamed") x.sheets.get("sheet-1").name = "Renamed";
    if (change === "target-content") x.state.setCell(6, 3, "new content");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, 2); assert.equal(x.state.mutations, 0); await x.writer.dispose();
});
for (const defect of ["autofit", "off-grid", "overlap", "wrong-intent", "formula-kind", "nan", "bad-role", "duplicate-id", "too-many-cells"])
test(`wire defect ${defect} rejects before mutation`, async () => {
    const x = await setup(), t = x.plan.tables[0];
    if (defect === "autofit") t.autoFit = true;
    if (defect === "off-grid") t.bounds.endRow = 1048577;
    if (defect === "overlap") x.plan.tables[1].bounds = { ...t.bounds };
    if (defect === "wrong-intent") x.intent.startRow++;
    if (defect === "formula-kind") t.cells[0].value.kind = "formula";
    if (defect === "nan") t.cells[0].value = { kind: "number", numberValue: NaN };
    if (defect === "bad-role") t.cells[0].role = "arbitrary";
    if (defect === "duplicate-id") x.plan.tables[1].artifactId = t.artifactId;
    if (defect === "too-many-cells") t.cells = Array(10001).fill(t.cells[0]);
    assert.throws(() => validateProductionPlan(x.plan, x.intent)); assert.equal(x.state.mutations, 0); await x.writer.dispose();
});
test("name collision and invalid names never create a worksheet", async () => {
    for (const name of ["Input", "bad/name", "History", "'quoted", "x".repeat(32)]) {
        const x = await setup(1); x.plan.target.worksheetName = x.intent.worksheetName = name;
        assert.notEqual((await x.inspect()).code, "workbook.ok"); assert.equal(x.state.added, 0); await x.writer.dispose();
    }
});
test("missing/stale consent, changed plan and single use cannot authorize writes", async () => {
    for (const mode of ["missing", "stale", "changed-plan", "consumed"]) {
        const x = await setup(); x.state.setCell(6, 3, "occupied"); const inspection = await x.inspect();
        let consent = { inspection, approved: true };
        if (mode === "missing") consent = null;
        if (mode === "stale") consent.inspection.observationIdentity = "other";
        if (mode === "changed-plan") x.plan.tables[0].cells[0].numberFormat = "0.00";
        if (mode === "consumed") await x.writer.execute(x.plan, x.intent, { inspection, approved: false });
        assert.equal((await x.writer.execute(x.plan, x.intent, consent)).state, 2); assert.equal(x.state.mutations, 0); await x.writer.dispose();
    }
});
test("string output never becomes a formula", async () => {
    const x = await setup(); x.plan.tables[0].cells[0].value = { kind: "text", textValue: "=HYPERLINK(secret)", numberValue: null, booleanValue: null };
    await x.inspect(); assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, 0);
    const c = x.cells.get("sheet-1:6:3"); assert.equal(c.type, "String"); assert.equal(c.value, "=HYPERLINK(secret)");
    await x.writer.dispose();
});
test("mutation sync refusal is uncertain, never automatically retryable", async () => {
    const x = await setup(); await x.inspect(); x.state.rejectCommit = true;
    const result = await x.writer.execute(x.plan, x.intent, null); assert.equal(result.state, 4); assert.equal(result.mutationMayHaveOccurred, true);
    assert.equal((await x.writer.pinSource(x.state.snapshot())).code, "output.mutation-uncertain"); await x.writer.dispose();
});
test("production transport uses the installed writer and rejects a write without inspection", async () => {
    const x = await setup(); const transport = createWorkbookTransport(x.scope, { writer: x.writer });
    assert.equal((await transport.write(x.plan, x.intent, null)).state, 2); assert.equal(x.state.mutations, 0); await transport.dispose();
});
for (const offset of [1, 2, 3, 4, 5]) test(`native failure at execute sync ${offset} reports mutation truthfully`, async () => {
    const x = await setup(); await x.inspect(); const failAt = x.state.syncs + offset;
    x.state.hook = async n => { if (n === failAt) throw new Error("PRIVATE NATIVE FAILURE"); };
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.state, offset < 4 ? 2 : 4); assert.equal(result.mutationMayHaveOccurred, offset >= 4);
    assert.equal(JSON.stringify(result).includes("PRIVATE"), false); await x.writer.dispose();
});
test("late cancellation after committed sync preserves verified completion", async () => {
    const x = await setup(); await x.inspect(); const late = x.state.syncs + 5;
    x.state.hook = async n => { if (n === late) x.writer.invalidate(); };
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, 0); await x.writer.dispose();
});
test("cancel at last pre-mutation boundary queues no values or worksheet addition", async () => {
    const x = await setup(1); await x.inspect(); const cancelAt = x.state.syncs + 2;
    x.state.hook = async n => { if (n === cancelAt) x.writer.invalidate(); };
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, 2);
    assert.equal(x.state.mutations, 0); assert.equal(x.state.added, 0); await x.writer.dispose();
});
test("busy and disposed pin operations cannot publish a new binding", async () => {
    const x = pilotWorkbook(), writer = createProductionWriter(x.scope);
    let release; const gate = new Promise(resolve => { release = resolve; });
    x.state.hook = async n => { if (n === 1) await gate; };
    const pending = writer.pinSource(x.state.snapshot());
    await new Promise(resolve => setTimeout(resolve, 0));
    assert.equal((await writer.pinSource(x.state.snapshot())).code, "host.busy");
    const disposal = writer.dispose(); release(); await disposal;
    assert.notEqual((await pending).code, "workbook.ok"); assert.equal(x.state.mutations, 0);
});
test("production create factory installs the actual writer, no injected write port", async () => {
    const x = await setup(); await x.writer.dispose();
    const saved = { Office: globalThis.Office, Excel: globalThis.Excel };
    globalThis.Office = x.scope.Office; globalThis.Excel = x.scope.Excel;
    const adapter = create(false);
    try {
        const pin = await adapter.pinSource(x.state.snapshot()); assert.equal(pin.code, "workbook.ok");
        x.intent.workbookIdentity = pin.sessionIdentity;
        const inspected = await adapter.prepareOutput(x.plan, x.intent, pin.sourceToken); assert.equal(inspected.code, "workbook.ok");
        assert.equal((await adapter.write(x.plan, x.intent, null)).state, 0);
    } finally { await adapter.dispose(); globalThis.Office = saved.Office; globalThis.Excel = saved.Excel; }
});
test("missing API, bad source size, disjoint selection and spilled targets fail closed", async () => {
    for (const defect of ["api", "size", "disjoint", "spill"]) {
        const x = pilotWorkbook(), writer = createProductionWriter(x.scope);
        if (defect === "api") x.scope.Office.context.requirements.isSetSupported = () => false;
        const snapshot = x.state.snapshot(); if (defect === "size") snapshot.rowCount = 10001;
        if (defect === "disjoint") x.state.multiple = true;
        const pin = await writer.pinSource(snapshot);
        if (defect !== "spill") assert.notEqual(pin.code, "workbook.ok");
        else {
            await writer.dispose(); const y = await setup(); y.state.spill = true;
            assert.notEqual((await y.inspect()).code, "workbook.ok"); await y.writer.dispose();
        }
        assert.equal(x.state.mutations, 0); await writer.dispose();
    }
});
