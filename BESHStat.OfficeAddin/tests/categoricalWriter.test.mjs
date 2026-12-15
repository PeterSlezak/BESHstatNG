import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { createWorkbookTransport } from "../wwwroot/js/workbookAdapter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const fixture = JSON.parse(readFileSync(new URL("../../BESHStat.WasmSmoke/tests/fixtures/output-plans/mixed-zero.json", import.meta.url), "utf8"));
const pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRr8AAAAASUVORK5CYII=";

function bind(pin, plots = []) {
    const plan = structuredClone(fixture);
    Object.assign(plan.target, { worksheetName: "Input", destination: 0 });
    for (const table of plan.tables) table.autoFit = false;
    const intent = { planIdentity: "categorical-plan", targetIdentity: "categorical-target", workbookIdentity: pin.sessionIdentity,
        worksheetIdentity: "sheet-1", worksheetName: "Input", destination: 0, startRow: plan.target.startRow,
        startColumn: plan.target.startColumn,
        regions: [...plan.tables, ...plots].map(item => ({ artifactId: item.artifactId, bounds: item.bounds, mayMutate: true })),
        reservations: [], guards: plots.map(plot => plot.bounds) };
    return { plan, intent };
}

test("direct categorical entry binds the workbook and can write over a selected empty cell after inspect", async () => {
    const host = pilotWorkbook();
    const adapter = createWorkbookTransport(host.scope, { writer: createProductionWriter(host.scope) });
    const planFixture = fixture.tables[0].bounds;
    host.state.selected = { row: planFixture.startRow, col: planFixture.startColumn, rows: 1, cols: 1 };
    const pin = await adapter.pinEnteredCategoricalSource();
    assert.equal(pin.code, "workbook.ok");
    assert.equal(pin.worksheetId, "sheet-1");
    assert.equal(pin.worksheetName, "Input");
    const { plan, intent } = bind(pin);
    assert.notEqual((await adapter.write(plan, intent, null)).code, "output.completed");
    assert.equal(host.state.mutations, 0);
    const inspection = await adapter.prepareOutput(plan, intent, pin.sourceToken);
    assert.equal(inspection.code, "workbook.ok");
    assert.equal(host.state.mutations, 0);
    const written = await adapter.write(plan, intent, null);
    assert.equal(written.code, "output.completed");
    assert.deepEqual(written.confirmedWrittenIds, plan.tables.map(table => table.artifactId));
    await adapter.dispose();
});

test("direct categorical consent expires if the active worksheet changes after inspection", async () => {
    const host = pilotWorkbook();
    const adapter = createWorkbookTransport(host.scope, { writer: createProductionWriter(host.scope) });
    const pin = await adapter.pinEnteredCategoricalSource();
    assert.equal(pin.code, "workbook.ok");
    const { plan, intent } = bind(pin);
    assert.equal((await adapter.prepareOutput(plan, intent, pin.sourceToken)).code, "workbook.ok");
    host.sheets.set("sheet-2", { id: "sheet-2", name: "Other" });
    host.state.sheetId = "sheet-2"; // No simulated event; live precommit must discover changed identity.
    const rejected = await adapter.write(plan, intent, null);
    assert.notEqual(rejected.code, "output.completed");
    assert.equal(host.state.mutations, 0);
    await adapter.dispose();
});

test("ordinal categorical output writes four separately inspected images in order", async () => {
    const host = pilotWorkbook();
    const renderCalls = [];
    const adapter = createWorkbookTransport(host.scope, { writer: createProductionWriter(host.scope,
        { renderPlot: async (_, plot) => { renderCalls.push(plot.artifactId); return pixel; } }) });
    const pin = await adapter.pinSource(host.state.snapshot());
    assert.equal(pin.code, "workbook.ok");
    const plots = ["tau-b", "tau-c", "gamma", "somers"].map((kind, index) => {
        const row = 28 + index * 21;
        return { artifactId: "plot-ordinal." + kind, caption: kind, description: "Original Wald confidence interval",
            width: 720, height: 230, svg: '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 720 230"><line x1="20" x2="20" y1="0" y2="20" stroke="#4a6481"/></svg>',
            bounds: { startRow: row, endRow: row + 19, startColumn: 3, endColumn: 18 } };
    });
    const { plan, intent } = bind(pin, plots);
    assert.equal((await adapter.prepareOutput(plan, intent, pin.sourceToken, plots)).code, "workbook.ok");
    assert.deepEqual(renderCalls, plots.map(plot => plot.artifactId));
    assert.deepEqual(host.images, []);
    const written = await adapter.write(plan, intent, null);
    assert.equal(written.code, "output.completed");
    assert.deepEqual(written.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
    assert.deepEqual(host.images.map(image => image.altTextTitle), ["tau-b", "tau-c", "gamma", "somers"]);
    assert.deepEqual(host.images.map(image => image.top), plots.map(plot => (plot.bounds.startRow - 1) * host.state.rowHeight));
    await adapter.dispose();
});
