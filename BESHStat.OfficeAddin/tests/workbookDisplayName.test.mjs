import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { createWorkbookTransport } from "../wwwroot/js/workbookAdapter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const name = "=Mária's Source 08.02.xlsx";

function fixture() {
    const book = pilotWorkbook();
    const writer = createProductionWriter(book.scope);
    const transport = createWorkbookTransport(book.scope, { writer });
    book.state.workbookName = name;
    return { ...book, writer, transport };
}

async function prefix(transport, reference, rowCount, id) {
    const start = "A" + reference.startRow;
    const end = "C" + (reference.startRow + rowCount - 1);
    const begin = await transport.beginRead(id, undefined, { ...reference, rowCount, address: start + ":" + end });
    assert.equal(begin.code, "workbook.ok");
    const tile = await transport.readNext(id);
    assert.equal(tile.code, "workbook.ok");
    assert.ok(tile.done);
    assert.equal((await transport.finishRead(id)).code, "workbook.ok");
    return { ...begin.metadata, rows: tile.rows };
}

test("captured and explicit source prefixes bind the exact display name separately from both worksheet and workbook identities", async () => {
    const { state, transport } = fixture();
    try {
        const selection = await transport.captureSelection(false);
        assert.equal(selection.code, "workbook.ok");
        const explicit = await transport.resolveReference(selection.reference, selection.handle);
        assert.equal(explicit.code, "workbook.ok");
        const a = await prefix(transport, explicit.reference, 3, "first");
        assert.deepEqual([a.worksheetId, a.worksheetName, a.address, a.startRow, a.startColumn, a.rowCount], ["sheet-1", "Input", "A1:C3", 1, 1, 3]);
        const b = await prefix(transport, selection.reference, 4, "second");
        const sources = [{ snapshot: a, handle: explicit.handle }, { snapshot: b, handle: selection.handle }];
        const pin = await transport.pinWorksheetPrefixes(sources);
        assert.equal(pin.code, "workbook.ok");
        assert.equal(pin.workbookDisplayName, name);
        assert.ok(pin.workbookIdentity && pin.sessionIdentity && pin.sourceToken);
        assert.notEqual(pin.workbookDisplayName, pin.workbookIdentity);
        assert.notEqual(pin.workbookDisplayName, pin.sourceToken);

        state.workbookName = "Upravený názov.xlsx";
        assert.equal((await transport.checkSource(pin.sourceToken)).code, "workbook.ok");
        assert.equal(pin.workbookDisplayName, name);
        const fresh = await transport.pinWorksheetPrefixes(sources);
        assert.equal(fresh.workbookDisplayName, state.workbookName);
        assert.equal(fresh.workbookIdentity, pin.workbookIdentity);
        assert.notEqual(fresh.sourceToken, pin.sourceToken);
        assert.equal((await transport.checkSource(pin.sourceToken)).code, "user.document-changed");

        state.document = { mode: "readWrite" };
        assert.equal((await transport.checkSource(fresh.sourceToken)).code, "user.document-changed");
        assert.equal((await transport.pinWorksheetPrefixes(sources)).code, "user.document-changed");
        const next = await transport.captureSelection(false);
        state.workbookName = "Different workbook.xlsx";
        const changed = await transport.pinWorksheetPrefixes([{ snapshot: state.snapshot(), handle: next.handle }]);
        assert.equal(changed.code, "workbook.ok");
        assert.equal(changed.workbookDisplayName, state.workbookName);
        assert.notEqual(changed.workbookIdentity, pin.workbookIdentity);
    } finally { await transport.dispose(); }
});

for (const [label, change] of [
    ["empty", state => { state.workbookName = ""; }],
    ["whitespace", state => { state.workbookName = " \t\u00a0"; }],
    ["missing", state => { state.workbookName = undefined; }],
    ["private path", state => { state.workbookName = "C:\\private\\Workbook.xlsx"; }],
    ["URL", state => { state.workbookName = "https://example.test/Workbook.xlsx?token=private"; }],
    ["unsupported requirement", state => { state.legendEntries = false; }],
    ["unsupported property", state => { state.workbookNameFault = "ApiNotFound"; }]
]) {
    test(`unavailable workbook display metadata admits verified input (${label})`, async () => {
        const { state, writer } = fixture();
        try {
            change(state);
            const pin = await writer.pinSource(state.snapshot());
            assert.equal(pin.code, "workbook.ok");
            assert.equal(pin.workbookDisplayName, null);
            assert.equal((await writer.checkSource(pin.sourceToken)).code, "workbook.ok");
        } finally { await writer.dispose(); }
    });
}

for (const [label, code, disrupt] of [
    ["permission failure", "host.operation-failed", (_writer, state) => { state.workbookNameFault = "AccessDenied"; }],
    ["stale workbook during metadata sync", "user.document-changed", (_writer, state) => {
        state.hookAfter = async sync => { if (sync === 3) state.document = { mode: "readWrite" }; };
    }],
    ["cancellation during metadata sync", "user.cancelled", (writer, state) => {
        state.hookAfter = async sync => { if (sync === 3) writer.invalidate(); };
    }]
]) {
    test(`metadata lookup cannot hide ${label}`, async () => {
        const { state, writer } = fixture();
        try {
            disrupt(writer, state);
            assert.deepEqual(await writer.pinSource(state.snapshot()), { code });
            assert.equal(state.mutations, 0);
        } finally { await writer.dispose(); }
    });
}

test("report publication writes a captured formula-like workbook name as exact text on each publication", async () => {
    const { state, writer, cells } = fixture();
    try {
        const pin = await writer.pinSource(state.snapshot());
        assert.equal(pin.code, "workbook.ok");
        const plan = JSON.parse(readFileSync(new URL("../../tests/office-contracts/fixtures/output-plans/mixed-zero.json", import.meta.url), "utf8"));
        plan.target.worksheetName = "Results";
        plan.target.destination = 1;
        for (const output of plan.tables) output.autoFit = false;
        const table = plan.tables[0];
        table.cells[0].value = { kind: "text", numberValue: null, textValue: pin.workbookDisplayName, booleanValue: null };
        const intent = { planIdentity: "plan", targetIdentity: "target", workbookIdentity: pin.sessionIdentity,
            worksheetIdentity: null, worksheetName: "Results", destination: 1,
            startRow: plan.target.startRow, startColumn: plan.target.startColumn,
            regions: plan.tables.map(t => ({ artifactId: t.artifactId, bounds: t.bounds, mayMutate: true })), reservations: [], guards: [] };
        for (const [index, sheet] of ["Results", "Results again"].entries()) {
            plan.target.worksheetName = intent.worksheetName = sheet;
            intent.targetIdentity = sheet;
            assert.equal((await writer.prepareOutput(plan, intent, pin.sourceToken)).code, "workbook.ok");
            assert.equal((await writer.execute(plan, intent, null)).code, "output.completed");
            const readback = cells.get(`new-${index + 1}:${table.bounds.startRow}:${table.bounds.startColumn}`);
            assert.equal(readback.value, name);
            assert.equal(readback.hasFormula, false);
            state.workbookName = "Never substitute a later name.xlsx";
        }
    } finally { await writer.dispose(); }
});
