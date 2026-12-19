import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { readDocument } from "../../BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const captures = process.env.BESHSTAT_GAMMA_GLM_CAPTURES;
const pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRr8AAAAASUVORK5CYII=";

function place(book, snapshot) {
    const { state, sheets } = book;
    state.sheetId = snapshot.worksheetId;
    sheets.set(snapshot.worksheetId, { id: snapshot.worksheetId, name: snapshot.worksheetName });
    for (const [r, row] of snapshot.rows.entries()) for (const [c, cell] of row.entries()) {
        cell.numberFormat ||= "General";
        if (cell.kind === 1 || cell.kind === 2)
            state.setCell(snapshot.startRow + r, snapshot.startColumn + c,
                cell.kind === 1 ? cell.numberValue : cell.textValue, cell.kind === 1 ? "Double" : "String");
    }
}

for (const [scenario, code] of captures ? [
    ["approve", "output.completed"],
    ["decline", "output.cancelled"],
    ["changed-training", "output.consent-stale"],
    ["changed-prediction", "output.consent-stale"],
    ["changed-destination", "output.consent-stale"],
    ["cancel-render", "user.cancelled"]
] : []) {
    test(`regression gamma-hand combined writer ${scenario}`, async context => {
        const { source, prediction, document, plan, intent, plots } =
            JSON.parse(readFileSync(join(captures, "gamma-hand.json"), "utf8"));
        const inspected = readDocument(document);
        assert.ok(inspected.some(item => item.id === "table-gamma-glm-coefficients"));
        assert.ok(inspected.some(item => item.id === "table-regression-new-predictions"));
        assert.equal(inspected.filter(item => item.kind === "plot" && item.reference.data.available).length, plots.length);
        assert.ok(plots.length >= 2);

        const book = pilotWorkbook();
        const { cells, state, images } = book;
        cells.clear();
        place(book, prediction);
        place(book, source);
        state.selected = { row:source.startRow, col:source.startColumn, rows:source.rowCount, cols:source.columnCount };
        const target = plan.tables[0].bounds;
        state.setCell(target.startRow, target.startColumn, "existing output");
        const rendered = [];
        const writer = createProductionWriter(book.scope, { renderPlot: async (_scope, plot) => {
            rendered.push(plot);
            if (scenario === "cancel-render") writer.invalidate();
            return pixel;
        } });
        try {
            const pin = await writer.pinRegressionSources([{ snapshot:source }, { snapshot:prediction }]);
            assert.equal(pin.code, "workbook.ok");
            intent.workbookIdentity = pin.sessionIdentity;
            const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
            assert.equal(state.mutations, 0);
            assert.equal(images.length, 0);
            if (scenario === "cancel-render") {
                assert.equal(inspection.code, code);
                context.diagnostic(JSON.stringify({ scenario, code: inspection.code, mutations: state.mutations, images: images.length }));
                return;
            }
            assert.equal(inspection.code, "workbook.ok");
            assert.equal(inspection.state, 1);
            assert.deepEqual(rendered, plots);

            if (scenario === "changed-training") state.setCell(source.startRow + 1, source.startColumn, "changed");
            if (scenario === "changed-prediction") {
                state.sheetId = prediction.worksheetId;
                state.setCell(prediction.startRow + 1, prediction.startColumn, "changed");
                state.sheetId = source.worksheetId;
            }
            if (scenario === "changed-destination") state.setCell(target.startRow, target.startColumn, "changed output");
            const result = await writer.execute(plan, intent, { inspection, approved:scenario !== "decline" });
            assert.equal(result.code, code);
            context.diagnostic(JSON.stringify({ scenario, code: result.code, mutations: state.mutations,
                images: images.length, confirmed: result.confirmedWrittenIds }));
            if (scenario !== "approve") {
                assert.equal(state.mutations, 0);
                assert.equal(images.length, 0);
                return;
            }
            assert.deepEqual(result.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
            for (const table of plan.tables) for (const cell of table.cells) {
                const key = `${intent.worksheetIdentity}:${table.bounds.startRow + cell.row}:${table.bounds.startColumn + cell.column}`;
                const actual = cells.get(key);
                const value = cell.value;
                assert.equal(actual?.value ?? "", value.numberValue ?? value.booleanValue ?? value.textValue ?? "", key);
                assert.equal(actual?.hasFormula ?? false, false, key);
                if (cell.isPValue) assert.equal(actual.format, plan.pvalueNumberFormat);
            }
            assert.equal(state.mutations, plan.tables.length + plots.length);
            assert.equal(images.length, plots.length);
            assert.deepEqual(images.map(image => image.altTextTitle), plots.map(plot => plot.caption));
            assert.ok(images.every(image => image.png === pixel && image.width > 0 && image.height > 0));
        } finally {
            await writer.dispose();
        }
    });
}
