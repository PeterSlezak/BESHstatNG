import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { readDocument } from "../../tests/office-contracts/js/portableOutputContracts.mjs";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const captures = process.env.BESHSTAT_REGRESSION_DIAGNOSTICS_CAPTURES;
const gaussianCaptures = process.env.BESHSTAT_GAUSSIAN_IDENTITY_CAPTURES;
const pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRr8AAAAASUVORK5CYII=";

const weightedLinearCapture = process.env.BESHSTAT_WEIGHTED_LINEAR_CAPTURE;
if (weightedLinearCapture) {
    test("weighted linear plot transport checks the weighted residual column and source identity", () => {
        const original = JSON.parse(readFileSync(weightedLinearCapture, "utf8"));
        const typed = readDocument(original);
        const id = "plot-regression-weighted-residual-fitted";
        const matching = typed.find(item => item.id === id);
        assert.equal(matching.reference.data.sources.length, 10);
        assert.equal(matching.reference.data.scatterGeometry.series[1].name, "Zero residual reference");
        const malformed = JSON.parse(original);
        const wireId = Buffer.from(id, "utf16le").toString("base64");
        const plot = malformed.artifacts.find(item => item.id === wireId);
        plot.reference.data.sources[0].worksheetRow += 20;
        assert.throws(() => readDocument(JSON.stringify(malformed)), /Plotted regression values/);
    });
}

const cohorts = [
    ...(captures ? ["linear", "poisson", "gee-ar", "multinomial", "ordinal"].map(kind => [kind, captures]) : []),
    ...(gaussianCaptures ? ["gaussian-unweighted", "gaussian-weighted"].map(kind => [kind, gaussianCaptures]) : [])
];
for (const [kind, folder] of cohorts) {
    const example = JSON.parse(readFileSync(join(folder, kind + ".json"), "utf8"));
    const scenarios = ["approve", "decline", "changed-prediction", "changed-geometry"];
    if (kind === "linear" || kind === "gaussian-weighted") scenarios.push("image-readback");
    if (kind === "gaussian-weighted") scenarios.push("changed-training");
    for (const scenario of scenarios) {
        test(`regression ${kind} combined writer ${scenario}`, async () => {
            const fake = pilotWorkbook();
            const { state, cells, sheets, images } = fake;
            cells.clear();
            const place = data => {
                state.sheetId = data.worksheetId;
                sheets.set(data.worksheetId, { id:data.worksheetId, name:data.worksheetName });
                for (const [r,row] of data.rows.entries()) for (const [c,cell] of row.entries()) {
                    cell.numberFormat = "General";
                    if (cell.kind === 0) continue;
                    state.setCell(data.startRow+r, data.startColumn+c,
                        cell.kind === 1 ? cell.numberValue : cell.textValue, cell.kind === 1 ? "Double" : "String");
                }
            };
            const { source, prediction, plan, intent, plots } = structuredClone(example);
            place(prediction); place(source);
            state.selected = { row:source.startRow, col:source.startColumn, rows:source.rowCount, cols:source.columnCount };
            const render = [];
            const writer = createProductionWriter(fake.scope, { renderPlot:async (_scope,plot) => { render.push(plot); return pixel; } });
            try {
                const pin = await writer.pinRegressionSources([{snapshot:source}, {snapshot:prediction}]);
                assert.equal(pin.code,"workbook.ok");
                const typed = readDocument(example.document);
                assert.equal(typed.filter(item=>item.kind==="plot" && item.reference.data.available).length, plots.length);
                intent.workbookIdentity = pin.sessionIdentity;
                const bounds = plan.tables[0].bounds;
                state.setCell(bounds.startRow,bounds.startColumn,"existing label");
                const inspection = await writer.prepareOutput(plan,intent,pin.sourceToken,plots);
                assert.equal(inspection.code,"workbook.ok");
                assert.equal(inspection.state,1);
                assert.equal(state.mutations,0);
                assert.deepEqual(render,plots);
                if (scenario === "changed-prediction") {
                    state.sheetId = prediction.worksheetId;
                    state.setCell(prediction.startRow+1,prediction.startColumn,1234);
                    state.sheetId = source.worksheetId;
                }
                if (scenario === "changed-geometry") state.columnWidth = 45;
                if (scenario === "changed-training") state.setCell(source.startRow+1,source.startColumn,1234);
                if (scenario === "image-readback") state.plotReadbackMismatch = true;
                const result = await writer.execute(plan,intent,{inspection,approved:scenario !== "decline"});
                if (scenario === "image-readback") {
                    assert.equal(result.code,"output.mutation-uncertain");
                    assert.equal(result.mutationMayHaveOccurred,true);
                    assert.deepEqual(result.confirmedWrittenIds,plan.tables.map(t=>t.artifactId));
                    assert.ok(images.length > 0);
                    return;
                }
                if (scenario !== "approve") {
                    assert.equal(result.code,scenario === "decline" ? "output.cancelled" : "output.consent-stale");
                    assert.equal(state.mutations,0);
                    assert.equal(images.length,0);
                    return;
                }
                assert.equal(result.code,"output.completed");
                assert.deepEqual(result.confirmedWrittenIds,intent.regions.map(region=>region.artifactId));
                assert.equal(images.length,plots.length);
                for (const [i,image] of images.entries()) {
                    assert.equal(image.png,pixel);
                    assert.equal(image.altTextDescription,plots[i].description);
                    assert.equal(image.top,(plots[i].bounds.startRow-1)*state.rowHeight);
                }
                for (const table of plan.tables) for (const cell of table.cells) {
                    const actual = cells.get(`sheet-1:${table.bounds.startRow+cell.row}:${table.bounds.startColumn+cell.column}`);
                    assert.equal(actual?.value ?? "",cell.value.numberValue ?? cell.value.booleanValue ?? cell.value.textValue ?? "");
                    assert.equal(actual?.hasFormula ?? false,false);
                    if (cell.isPValue) assert.equal(actual?.format,plan.pvalueNumberFormat);
                }
            } finally { await writer.dispose(); }
        });
    }
}
