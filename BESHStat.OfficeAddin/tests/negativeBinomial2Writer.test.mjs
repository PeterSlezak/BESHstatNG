import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { readDocument } from "../../BESHStat.WasmSmoke/wwwroot/js/portableOutputContracts.mjs";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const captures = process.env.BESHSTAT_NEGATIVE_BINOMIAL_2_CAPTURES;
const pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRr8AAAAASUVORK5CYII=";
const scenarios = [
    "approve", "decline", "training-overlap", "changed-target", "changed-content",
    "changed-training", "changed-prediction", "changed-geometry", "render-error",
    "cancel-render", "native-write-error", "image-readback"
];

function place(book, snapshot) {
    const { state, sheets } = book;
    state.sheetId = snapshot.worksheetId;
    sheets.set(snapshot.worksheetId, { id: snapshot.worksheetId, name: snapshot.worksheetName });
    for (const [r, row] of snapshot.rows.entries()) for (const [c, cell] of row.entries()) {
        cell.numberFormat = "General";
        if (cell.kind === 0) continue;
        state.setCell(snapshot.startRow + r, snapshot.startColumn + c,
            cell.kind === 1 ? cell.numberValue : cell.textValue, cell.kind === 1 ? "Double" : "String");
    }
}

function translateDestination(plan, intent, plots, rowDelta, columnDelta) {
    for (const target of [plan.target, intent]) {
        target.startRow += rowDelta;
        target.startColumn += columnDelta;
    }
    const bounds = [
        ...plan.tables.map(table => table.bounds), ...intent.regions.map(region => region.bounds),
        ...intent.guards, ...plots.map(plot => plot.bounds)
    ];
    for (const box of bounds) {
        box.startRow += rowDelta;
        box.endRow += rowDelta;
        box.startColumn += columnDelta;
        box.endColumn += columnDelta;
    }
}

function assertCells(book, plan, intent, weighted) {
    let numbers = 0, blanks = 0, protectedTexts = 0;
    for (const table of plan.tables) for (const cell of table.cells) {
        const key = `${intent.worksheetIdentity}:${table.bounds.startRow + cell.row}:${table.bounds.startColumn + cell.column}`;
        const actual = book.cells.get(key);
        const { numberValue, booleanValue, textValue } = cell.value;
        assert.equal(actual?.value ?? "", numberValue ?? booleanValue ?? textValue ?? "", key);
        assert.equal(actual?.hasFormula ?? false, false, key);
        if (cell.value.kind === "number") {
            assert.equal(actual.type, "Double");
            numbers++;
        }
        if (cell.value.kind === "blank") {
            assert.equal(actual.type, "Empty");
            blanks++;
        }
        if (textValue?.startsWith("=")) protectedTexts++;
        if (cell.isPValue) assert.equal(actual.format, plan.pvalueNumberFormat);
    }
    assert.ok(numbers > 0 && blanks > 0);
    if (weighted) {
        assert.ok(protectedTexts > 0);
        const warning = plan.tables.find(table => table.artifactId === "table-regression-warnings");
        assert.ok(warning?.cells.some(cell => cell.role === "TopColumnHeader" && cell.value.textValue === "Warning"));
        assert.ok(warning.cells.some(cell => cell.value.textValue === "negative-binomial-2.prior-weight-summary"));
    }
}

function assertImages(book, plots) {
    assert.equal(book.images.length, plots.length);
    for (const [i, image] of book.images.entries()) {
        const plot = plots[i];
        const { columnWidth, rowHeight } = book.state;
        const anchorWidth = (plot.bounds.endColumn - plot.bounds.startColumn + 1) * columnWidth;
        const anchorHeight = (plot.bounds.endRow - plot.bounds.startRow + 1) * rowHeight;
        assert.equal(image.png, pixel);
        assert.equal(image.altTextTitle, plot.caption);
        assert.equal(image.altTextDescription, plot.description);
        assert.equal(image.left, (plot.bounds.startColumn - 1) * columnWidth);
        assert.equal(image.top, (plot.bounds.startRow - 1) * rowHeight);
        assert.ok(image.width > 0 && image.width <= anchorWidth + .01);
        assert.ok(image.height > 0 && image.height <= anchorHeight + .01);
        assert.ok(Math.abs(image.width / image.height - plot.width / plot.height) < 1e-10);
    }
}

for (const name of captures ? ["nb2-interior", "nb2-weighted"] : []) {
    const example = JSON.parse(readFileSync(join(captures, name + ".json"), "utf8"));
    for (const scenario of name === "nb2-interior" ? scenarios : ["approve"]) {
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
                if (scenario === "render-error") throw new Error("Injected image rendering failure");
                if (scenario === "cancel-render") writer.invalidate();
                requestedPlots.push(plot);
                return pixel;
            } });

            try {
                const pin = await writer.pinRegressionSources([{ snapshot: source }, { snapshot: prediction }]);
                assert.equal(pin.code, "workbook.ok");
                intent.workbookIdentity = pin.sessionIdentity;
                const bounds = plan.tables[0].bounds;
                state.setCell(bounds.startRow, bounds.startColumn, "existing output");
                if (scenario === "training-overlap")
                    translateDestination(plan, intent, plots, source.startRow - bounds.startRow, source.startColumn - bounds.startColumn);
                const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
                assert.equal(state.mutations, 0);
                const refusal = {
                    "training-overlap": "output.target-invalid", "render-error": "output.rejected", "cancel-render": "user.cancelled"
                }[scenario];
                if (refusal) {
                    assert.equal(inspection.code, refusal);
                    assert.equal(images.length, 0);
                    return;
                }
                assert.equal(inspection.code, "workbook.ok");
                assert.equal(inspection.state, 1);
                assert.deepEqual(requestedPlots, plots);
                if (scenario === "changed-target") translateDestination(plan, intent, plots, 0, 1);
                if (scenario === "changed-content") state.setCell(bounds.startRow, bounds.startColumn, "new asterisk");
                if (scenario === "changed-training") state.setCell(source.startRow + 1, source.startColumn, 1234);
                if (scenario === "changed-prediction") {
                    state.sheetId = prediction.worksheetId;
                    state.setCell(prediction.startRow + 1, prediction.startColumn, 1234);
                    state.sheetId = source.worksheetId;
                }
                if (scenario === "changed-geometry") state.columnWidth = 45;
                if (scenario === "image-readback") state.plotReadbackMismatch = true;
                if (scenario === "native-write-error") state.rejectCommit = true;
                const result = await writer.execute(plan, intent, { inspection, approved: scenario !== "decline" });

                if (scenario === "image-readback" || scenario === "native-write-error") {
                    assert.equal(result.code, "output.mutation-uncertain");
                    assert.equal(result.mutationMayHaveOccurred, true);
                    if (scenario === "image-readback") {
                        assert.deepEqual(result.confirmedWrittenIds, plan.tables.map(table => table.artifactId));
                        assertImages(book, plots);
                    } else {
                        assert.deepEqual(result.confirmedWrittenIds, []);
                        assert.equal(state.mutations, 0);
                        assert.equal(images.length, 0);
                    }
                    return;
                }
                if (scenario !== "approve") {
                    const expectedCode = {
                        "decline": "output.cancelled",
                        "changed-target": "output.rejected"
                    }[scenario] ?? "output.consent-stale";
                    assert.equal(result.code, expectedCode);
                    assert.equal(state.mutations, 0);
                    assert.equal(images.length, 0);
                    return;
                }
                assert.equal(result.code, "output.completed");
                assert.deepEqual(result.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
                assertCells(book, plan, intent, name === "nb2-weighted");
                assertImages(book, plots);
                assert.equal(state.mutations, plan.tables.length + plots.length);
            } finally {
                await writer.dispose();
            }
        });
    }
}
