import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { createWorkbookTransport } from "../wwwroot/js/workbookAdapter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const layout = JSON.parse(readFileSync(new URL("../../BESHStat.WasmSmoke/tests/fixtures/output-plans/mixed-zero.json", import.meta.url), "utf8"));

function open() {
    const host = pilotWorkbook();
    return { ...host, adapter: createWorkbookTransport(host.scope, { writer: createProductionWriter(host.scope) }) };
}

function bound(pin, destination = 0) {
    const worksheetName = destination ? "Planned sample" : "Input";
    const plan = structuredClone(layout);
    Object.assign(plan.target, { worksheetName, destination });
    for (const table of plan.tables) table.autoFit = false;
    const intent = { planIdentity: "scalar-plan", targetIdentity: "scalar-target", workbookIdentity: pin.sessionIdentity,
        worksheetIdentity: destination ? null : "sheet-1", worksheetName, destination,
        startRow: plan.target.startRow, startColumn: plan.target.startColumn,
        regions: plan.tables.map(table => ({ artifactId: table.artifactId, bounds: table.bounds, mayMutate: true })),
        reservations: [], guards: [] };
    return { plan, intent };
}

test("scalar workbook context is range-free and same-sheet selection changes leave verified output intact", async () => {
    const h = open();
    const context = await h.adapter.scalarWorkbookContext();
    assert.equal(context.code, "workbook.ok");
    assert.equal(h.state.runs, 0);
    assert.equal(h.state.syncs, 0);
    assert.equal((await h.adapter.scalarWorkbookContext()).documentIdentity, context.documentIdentity);
    const pin = await h.adapter.pinScalarPlacement(context.documentIdentity);
    assert.equal(pin.code, "workbook.ok");
    const { plan, intent } = bound(pin);
    assert.equal(h.state.mutations, 0);
    const inspection = await h.adapter.prepareOutput(plan, intent, pin.sourceToken);
    assert.equal(inspection.code, "workbook.ok");
    assert.equal(h.state.mutations, 0);
    h.state.selected = { row: 21, col: 45, rows: 1, cols: 1 };
    h.state.emit("onSelectionChanged");
    const written = await h.adapter.write(plan, intent, null);
    assert.equal(written.code, "output.completed");
    assert.deepEqual(written.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
    const mutations = h.state.mutations;
    assert.notEqual((await h.adapter.write(plan, intent, null)).code, "output.completed");
    assert.equal(h.state.mutations, mutations);
    await h.adapter.dispose();
});

test("scalar inspection rejects a switched workbook without an Excel read", async () => {
    const h = open();
    const context = await h.adapter.scalarWorkbookContext();
    h.state.document = { mode: "readWrite" };
    assert.notEqual((await h.adapter.scalarWorkbookContext()).documentIdentity, context.documentIdentity);
    assert.equal((await h.adapter.pinScalarPlacement(context.documentIdentity)).code, "user.document-changed");
    assert.equal(h.state.runs, 0);
    assert.equal(h.state.mutations, 0);
    await h.adapter.dispose();
});

for (const scenario of ["sheet changed", "occupied target changed", "new-sheet collision", "declined overwrite", "partial failure"])
test(`scalar writer checks ${scenario} at the actual write boundary`, async () => {
    const h = open();
    const context = await h.adapter.scalarWorkbookContext();
    const pin = await h.adapter.pinScalarPlacement(context.documentIdentity);
    assert.equal(pin.code, "workbook.ok");
    const { plan, intent } = bound(pin, scenario === "new-sheet collision" ? 1 : 0);
    const area = plan.tables[0].bounds;
    if (["occupied target changed", "declined overwrite"].includes(scenario))
        h.state.setCell(area.startRow, area.startColumn, "existing");
    const inspection = await h.adapter.prepareOutput(plan, intent, pin.sourceToken);
    assert.equal(inspection.code, "workbook.ok");
    assert.equal(h.state.mutations, 0);
    if (scenario === "sheet changed") {
        h.sheets.set("another", { id: "another", name: "Another" });
        h.state.sheetId = "another";
    }
    if (scenario === "occupied target changed") h.state.setCell(area.startRow, area.startColumn, "changed");
    if (scenario === "new-sheet collision") h.sheets.set("collision", { id: "collision", name: plan.target.worksheetName });
    if (scenario === "partial failure") h.state.rejectCommit = true;
    const consent = inspection.state === 1 ? { inspection, approved: scenario !== "declined overwrite" } : null;
    const result = await h.adapter.write(plan, intent, consent);
    assert.equal(result.code, scenario === "partial failure" ? "output.mutation-uncertain"
        : scenario === "declined overwrite" ? "output.cancelled"
        : scenario === "new-sheet collision" ? "output.sheet-name-collision" : "output.consent-stale");
    assert.equal(result.mutationMayHaveOccurred, scenario === "partial failure");
    if (scenario !== "partial failure") assert.equal(h.state.mutations, 0);
    await h.adapter.dispose();
});
