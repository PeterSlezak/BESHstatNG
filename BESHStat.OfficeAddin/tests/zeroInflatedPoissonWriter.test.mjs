import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { readDocument } from "../../BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const captures = process.env.BESHSTAT_ZERO_INFLATED_POISSON_CAPTURES;
const pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRr8AAAAASUVORK5CYII=";
const refusals = {
    decline: "output.cancelled",
    "changed-training": "output.consent-stale",
    "changed-prediction": "output.consent-stale",
    "changed-target": "output.rejected",
    "changed-content": "output.consent-stale",
    "changed-geometry": "output.consent-stale"
};
const inspectionFailures = {
    "training-overlap": "output.target-invalid",
    "prediction-overlap": "output.target-invalid",
    "render-error": "output.rejected",
    "cancel-render": "user.cancelled"
};

function place(book, snapshot) {
    book.state.sheetId = snapshot.worksheetId;
    book.sheets.set(snapshot.worksheetId, { id: snapshot.worksheetId, name: snapshot.worksheetName });
    for (const [r, row] of snapshot.rows.entries()) for (const [c, cell] of row.entries()) {
        cell.numberFormat = "General";
        if (cell.kind === 0) continue;
        book.state.setCell(snapshot.startRow + r, snapshot.startColumn + c,
            cell.kind === 1 ? cell.numberValue : cell.textValue, cell.kind === 1 ? "Double" : "String");
    }
}

function translate(plan, intent, plots, rowDelta, columnDelta) {
    for (const target of [plan.target, intent]) {
        target.startRow += rowDelta;
        target.startColumn += columnDelta;
    }
    for (const bounds of [
        ...plan.tables.map(table => table.bounds), ...intent.regions.map(region => region.bounds),
        ...intent.guards, ...plots.map(plot => plot.bounds)
    ]) {
        bounds.startRow += rowDelta;
        bounds.endRow += rowDelta;
        bounds.startColumn += columnDelta;
        bounds.endColumn += columnDelta;
    }
}

function assertCells(book, plan, intent) {
    const text = [];
    let numbers = 0, blanks = 0, pValues = 0;
    for (const table of plan.tables) for (const cell of table.cells) {
        const key = `${intent.worksheetIdentity}:${table.bounds.startRow + cell.row}:${table.bounds.startColumn + cell.column}`;
        const actual = book.cells.get(key);
        const { kind, numberValue, booleanValue, textValue } = cell.value;
        assert.equal(actual?.value ?? "", numberValue ?? booleanValue ?? textValue ?? "", key);
        assert.equal(actual?.hasFormula ?? false, false, key);
        if (kind === "number") {
            assert.equal(actual.type, "Double");
            numbers++;
        }
        if (kind === "blank") {
            assert.equal(actual.type, "Empty");
            blanks++;
        }
        if (cell.isPValue) {
            assert.equal(actual.format, plan.pvalueNumberFormat);
            pValues++;
        }
        if (textValue) text.push(textValue);
    }
    assert.ok(numbers > 48 && blanks > 0 && pValues >= 4);
    assert.ok(text.some(label => /conditional count.rate/i.test(label)));
    assert.ok(text.some(label => /structural.zero/i.test(label) && /odds/i.test(label)));
}

function assertImages(book, plots) {
    assert.equal(book.images.length, plots.length);
    for (const [index, image] of book.images.entries()) {
        const plot = plots[index];
        const { columnWidth, rowHeight } = book.state;
        assert.equal(image.png, pixel);
        assert.equal(image.altTextTitle, plot.caption);
        assert.equal(image.altTextDescription, plot.description);
        assert.equal(image.left, (plot.bounds.startColumn - 1) * columnWidth);
        assert.equal(image.top, (plot.bounds.startRow - 1) * rowHeight);
        assert.ok(image.width > 0 && image.width <= (plot.bounds.endColumn - plot.bounds.startColumn + 1) * columnWidth + .01);
        assert.ok(image.height > 0 && image.height <= (plot.bounds.endRow - plot.bounds.startRow + 1) * rowHeight + .01);
        assert.ok(Math.abs(image.width / image.height - plot.width / plot.height) < 1e-10);
    }
}

for (const name of captures ? ["zip-prepared", "zip-range"] : []) {
    const example = JSON.parse(readFileSync(join(captures, name + ".json"), "utf8"));
    const scenarios = name === "zip-range" ? ["approve"] :
        ["approve", ...Object.keys(refusals), ...Object.keys(inspectionFailures), "native-write-error", "image-readback"];
    for (const scenario of scenarios) {
        test(`regression ${name} combined writer ${scenario}`, async () => {
            const book = pilotWorkbook();
            const { state, cells, images } = book;
            const { source, prediction, plan, intent, plots } = structuredClone(example);
            const artifacts = readDocument(example.document);
            assert.equal(artifacts.filter(item => item.kind === "plot" && item.reference.data.available).length, plots.length);
            assert.equal(plots.length, 2);
            cells.clear();
            place(book, prediction);
            place(book, source);
            state.selected = { row: source.startRow, col: source.startColumn, rows: source.rowCount, cols: source.columnCount };
            const requestedPlots = [];
            const writer = createProductionWriter(book.scope, { renderPlot: async (_scope, plot) => {
                if (scenario === "render-error") throw new Error("Injected rendering failure");
                if (scenario === "cancel-render") writer.invalidate();
                requestedPlots.push(plot);
                return pixel;
            } });

            try {
                const pin = await writer.pinRegressionSources([{ snapshot: source }, { snapshot: prediction }]);
                assert.equal(pin.code, "workbook.ok");
                intent.workbookIdentity = pin.sessionIdentity;
                const { startRow, startColumn } = plan.tables[0].bounds;
                state.setCell(startRow, startColumn, "existing output");
                if (scenario.endsWith("-overlap")) {
                    const input = scenario.startsWith("training") ? source : prediction;
                    translate(plan, intent, plots, input.startRow - startRow, input.startColumn - startColumn);
                }
                const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
                assert.equal(state.mutations, 0);
                if (scenario in inspectionFailures) {
                    assert.equal(inspection.code, inspectionFailures[scenario]);
                    assert.equal(images.length, 0);
                    return;
                }
                assert.equal(inspection.code, "workbook.ok");
                assert.equal(inspection.state, 1);
                assert.deepEqual(requestedPlots, plots);
                if (scenario === "changed-content") state.setCell(startRow, startColumn, "changed output");
                if (scenario === "changed-target") translate(plan, intent, plots, 0, 1);
                if (scenario === "changed-geometry") state.columnWidth = 45;
                if (scenario === "changed-training") state.setCell(source.startRow + 1, source.startColumn + 2, 99);
                if (scenario === "changed-prediction") state.setCell(prediction.startRow + 1, prediction.startColumn + 1, 99);
                if (scenario === "image-readback") state.plotReadbackMismatch = true;
                if (scenario === "native-write-error") state.rejectCommit = true;
                const result = await writer.execute(plan, intent, { inspection, approved: scenario !== "decline" });

                if (scenario === "image-readback" || scenario === "native-write-error") {
                    assert.equal(result.code, "output.mutation-uncertain");
                    assert.equal(result.mutationMayHaveOccurred, true);
                    if (scenario === "image-readback") {
                        assert.deepEqual(result.confirmedWrittenIds, plan.tables.map(table => table.artifactId));
                        assertCells(book, plan, intent);
                        assertImages(book, plots);
                    } else {
                        assert.deepEqual(result.confirmedWrittenIds, []);
                        assert.equal(state.mutations, 0);
                        assert.equal(images.length, 0);
                    }
                    return;
                }
                if (scenario in refusals) {
                    assert.equal(result.code, refusals[scenario]);
                    assert.equal(state.mutations, 0);
                    assert.equal(images.length, 0);
                    return;
                }
                assert.equal(result.code, "output.completed");
                assert.deepEqual(result.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
                assertCells(book, plan, intent);
                assertImages(book, plots);
                assert.equal(state.mutations, plan.tables.length + plots.length);
            } finally {
                await writer.dispose();
            }
        });
    }
}
