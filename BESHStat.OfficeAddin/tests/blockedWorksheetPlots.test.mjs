import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { readDocument } from "../../tests/office-contracts/js/portableOutputContracts.mjs";
import { createProductionWriter, matchesNativeOutputValue } from "../wwwroot/js/productionWriter.mjs";
import { createWorkbookTransport } from "../wwwroot/js/workbookAdapter.mjs";
import { renderWorksheetPlot } from "../wwwroot/js/worksheetPlotImages.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const fixture = JSON.parse(readFileSync(new URL("../../tests/office-contracts/fixtures/output-plans/mixed-zero.json", import.meta.url), "utf8"));
const pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRr8AAAAASUVORK5CYII=";
const plotImage = {
    artifactId: "blocked-box", caption: "Treatment boxes", description: "Admitted subjects",
    width: 560, height: 350,
    svg: '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 560 350"><rect width="1" height="1" fill="#ffffff"/></svg>',
    bounds: { startRow: 15, startColumn: 3, endRow: 34, endColumn: 18 }
};

async function setupPlot(destination) {
    const fake = pilotWorkbook();
    const renderCalls = [];
    const writer = createProductionWriter(fake.scope, { renderPlot: async (_scope, plot) => { renderCalls.push(plot); return pixel; } });
    const pin = await writer.pinSource(fake.state.snapshot());
    assert.equal(pin.code, "workbook.ok");
    const plan = structuredClone(fixture);
    plan.target.worksheetName = destination ? "Results" : "Input";
    plan.target.destination = destination;
    for (const table of plan.tables) table.autoFit = false;
    const plots = [structuredClone(plotImage)];
    const intent = { planIdentity: "plan", targetIdentity: "target", workbookIdentity: pin.sessionIdentity,
        worksheetIdentity: destination ? null : "sheet-1", worksheetName: plan.target.worksheetName, destination,
        startRow: plan.target.startRow, startColumn: plan.target.startColumn,
        regions: [...plan.tables, ...plots].map(item => ({ artifactId: item.artifactId, bounds: item.bounds, mayMutate: true })),
        reservations: [], guards: plots.map(plot => plot.bounds) };
    return { ...fake, plan, intent, writer, plots, renderCalls, inspect: () => writer.prepareOutput(plan, intent, pin.sourceToken, plots) };
}

for (const destination of [0, 1]) test(`blocked plots inspect then place exact geometry on destination ${destination}`, async () => {
    const x = await setupPlot(destination);
    assert.equal((await x.inspect()).code, "workbook.ok");
    assert.deepEqual(x.renderCalls, x.plots);
    assert.equal(x.state.mutations, 0);
    assert.deepEqual(x.images, []);
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.completed");
    assert.deepEqual(result.confirmedWrittenIds, x.intent.regions.map(region => region.artifactId));
    const [image] = x.images;
    assert.equal(image.sheetId, destination === 1 ? "new-1" : "sheet-1");
    assert.equal(image.png, pixel);
    assert.equal(image.altTextTitle, plotImage.caption);
    assert.equal(image.altTextDescription, plotImage.description);
    assert.deepEqual([image.left, image.top, image.width, image.height], [120, 210, 480, 300]);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).state, 2);
    assert.equal(x.images.length, 1);
    await x.writer.dispose();
});

for (const defect of ["chart-content", "chart-collision", "chart-guard", "nonfinite-geometry", "unsupported"])
test(`blocked plot inspection refuses ${defect} before writing`, async () => {
    const x = await setupPlot(0);
    if (defect === "chart-content") x.state.setCell(15, 3, "occupied");
    if (defect === "chart-collision") x.images.push({ sheetId: "sheet-1", left: 121, top: 211, width: 30, height: 30 });
    if (defect === "chart-guard") x.intent.guards = [];
    if (defect === "nonfinite-geometry") x.plots[0].width = Infinity;
    if (defect === "unsupported") x.scope.Office.context.requirements.isSetSupported = () => false;
    assert.notEqual((await x.inspect()).code, "workbook.ok");
    assert.equal(x.state.mutations, 0);
    await x.writer.dispose();
});

test("changed plot geometry invalidates consent without mutating cells or images", async () => {
    const x = await setupPlot(0);
    x.state.setCell(6, 3, "occupied");
    const inspection = await x.inspect();
    assert.equal(inspection.state, 1);
    x.state.columnWidth = 48;
    const result = await x.writer.execute(x.plan, x.intent, { inspection, approved: true });
    assert.equal(result.code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    assert.deepEqual(x.images, []);
    await x.writer.dispose();
});

test("blocked plot readback failure keeps verified table IDs and reports partial write", async () => {
    const x = await setupPlot(1);
    assert.equal((await x.inspect()).code, "workbook.ok");
    x.state.plotReadbackMismatch = true;
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.mutation-uncertain");
    assert.equal(result.mutationMayHaveOccurred, true);
    assert.deepEqual(result.confirmedWrittenIds, x.plan.tables.map(table => table.artifactId));
    assert.equal(x.images.length, 1);
    await x.writer.dispose();
});

test("stylesheet, external image and executable SVG elements cannot enter the worksheet rasterizer", async () => {
    const ns = "http://www.w3.org/2000/svg";
    for (const child of [
        { localName: "script", attributes: [] },
        { localName: "g", attributes: [{ name: "onclick", value: "return false" }] },
        { localName: "path", attributes: [{ name: "d", value: "M 0 0 C 0 2 Infinity 2 2 0" }] },
        { localName: "path", attributes: [{ name: "d", value: "M 0 0 C 0 2 2 2 2 0 Z" }] },
        { localName: "path", attributes: [{ name: "fill-rule", value: "url(#other)" }] },
        { localName: "text", attributes: [{ name: "xml:space", value: "https://example.invalid" }] },
        { localName: "image", attributes: [{ name: "href", value: "https://example.invalid/plot.png" }] },
        { localName: "rect", attributes: [{ name: "style", value: "fill:url(https://example.invalid/)" }] }
    ]) {
        const scope = {
            DOMParser: class { parseFromString() { return { documentElement: { localName: "svg", namespaceURI: ns,
                getAttribute: () => "0 0 560 350", attributes: [], querySelectorAll: () => [{ ...child, namespaceURI: ns }] } }; } },
            Image: class { constructor() { assert.fail("Unsafe SVG reached the image decoder"); } },
            document: { createElement: () => { assert.fail("Unsafe SVG reached the canvas"); } }
        };
        await assert.rejects(() => renderWorksheetPlot(scope, plotImage), /unsupported content/);
    }
});

test("worksheet rasterizer accepts the bounded vector vocabulary", async () => {
    const ns = "http://www.w3.org/2000/svg";
    const nodes = [
        { localName: "path", attributes: [{ name: "d", value: "M 0 0 C 0 2 2 2 2 0" }] },
        { localName: "path", attributes: [{ name: "d", value: "M 0 0 L 1 1 L 1 0 Z" }, { name: "fill-rule", value: "nonzero" }] },
        { localName: "text", attributes: [{ name: "xml:space", value: "preserve" }] }
    ].map(node => ({ ...node, namespaceURI: ns, getAttribute: () => null }));
    const scope = {
        DOMParser: class { parseFromString() { return { documentElement: { localName: "svg", namespaceURI: ns,
            getAttribute: name => name === "viewBox" ? "0 0 560 350" : null, attributes: [], querySelectorAll: () => nodes } }; } },
        Image: class { constructor() { throw new Error("Reached local decoding"); } },
        document: { createElement: () => assert.fail("Image was not created first") }
    };
    await assert.rejects(() => renderWorksheetPlot(scope, plotImage), /Reached local decoding/);
});

test("production adapter accepts managed blocked table and plot plans with reciprocal occupied regions", async () => {
    const directory = process.env.BESHSTAT_BLOCKED_MANAGED_CAPTURES;
    const fixtures = directory ? ["anova.oneway-repeated-measures", "nonparametric.friedman"].map(id =>
        [id, JSON.parse(readFileSync(join(directory, id + "-workflow.json"), "utf8"))]) : [];
    if (!fixtures.length) {
        const x = await setupPlot(0);
        assert.equal((await x.inspect()).code, "workbook.ok");
        assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
        await x.writer.dispose();
        return;
    }
    for (const [id, { source, document, plan, intent, plots }] of fixtures) {
        const artifacts = readDocument(document);
        const witness = artifacts.blockedSubjects;
        assert.equal(witness.method, id);
        assert.equal(witness.alpha, .02);
        assert.deepEqual(witness.labels, ["Baseline", "Visit", "Visit"]);
        assert.deepEqual(witness.admitted, [0, 1, 3, 4, 6, 7]);
        assert.deepEqual(witness.cells.map(cell => [cell.row, cell.column, cell.value]),
            source.rows.slice(1).flatMap((row, r) => row.map((cell, c) =>
                [source.startRow + r + 1, source.startColumn + c, cell.kind === 1 ? cell.numberValue : null])));
        assert.deepEqual(artifacts.filter(artifact => artifact.kind === "table").map(artifact => artifact.id),
            plan.tables.map(table => table.artifactId));
        assert.deepEqual(artifacts.filter(artifact => artifact.reference?.data?.available).map(artifact => artifact.id),
            plots.map(plot => plot.artifactId));
        const invalid = JSON.parse(document);
        invalid.blockedSubjects.admitted.reverse();
        assert.throws(() => readDocument(JSON.stringify(invalid)), /Blocked admission mismatch/);
        const fake = pilotWorkbook();
        fake.cells.clear();
        fake.sheets.get(source.worksheetId).name = source.worksheetName;
        fake.state.selected = { row: source.startRow, col: source.startColumn, rows: source.rowCount, cols: source.columnCount };
        source.rows.forEach((row, r) => row.forEach((cell, c) => {
            const type = ["Empty", "Double", "String", "Boolean", "Error"][cell.kind];
            const value = cell.kind === 1 ? cell.numberValue : cell.kind === 3 ? cell.booleanValue : cell.kind === 0 ? "" : cell.textValue;
            fake.state.setCell(source.startRow + r, source.startColumn + c, value, type);
        }));
        const rendered = [];
        const adapter = createWorkbookTransport(fake.scope, { writer: createProductionWriter(fake.scope, {
            renderPlot: async (_scope, plot) => { rendered.push(plot); return pixel; }
        }) });
        const pin = await adapter.pinSource(fake.state.snapshot());
        assert.equal(pin.code, "workbook.ok");
        intent.workbookIdentity = pin.sessionIdentity;
        const inspection = await adapter.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(inspection.code, "workbook.ok");
        assert.deepEqual(rendered, plots);
        assert.equal(fake.state.mutations, 0);
        const reply = await adapter.write(plan, intent, null);
        assert.equal(reply.code, "output.completed");
        assert.deepEqual(reply.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
        assert.equal(fake.images.length, plots.length);
        for (const table of plan.tables) for (const cell of table.cells) {
            const native = fake.cells.get(`${intent.worksheetIdentity}:${table.bounds.startRow + cell.row}:${table.bounds.startColumn + cell.column}`);
            assert.ok(matchesNativeOutputValue(native.value, cell.value));
            assert.equal(native.format, cell.numberFormat);
        }
        await adapter.dispose();
    }
});
