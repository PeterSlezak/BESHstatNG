import test from "node:test";
import assert from "node:assert/strict";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRr8AAAAASUVORK5CYII=";
const pointSeries = { name: "Subject values", x: [1, 2, 7], y: [3, 5, 6], color: "#25486E", markers: true, connect: false, dashed: false };
const referenceSeries = { name: "Reference line", x: [0, 9], y: [2, 2], color: "#52647A", markers: false, connect: true, dashed: true };
const scatter = { xTitle: "Elapsed time", yTitle: "Value", xMinimum: 0, xMaximum: 9, yMinimum: 0, yMaximum: 10,
    series: [pointSeries, referenceSeries] };
const bounds = (startRow, startColumn, endRow, endColumn) => ({ startRow, startColumn, endRow, endColumn });
const cell = { row: 0, column: 0, role: "Body", strongEmphasis: false, isPValue: false, isSignificant: false,
    numberFormat: "General", value: { kind: "number", numberValue: 12, textValue: null, booleanValue: null } };

async function setup({ destination = 0, startRow = 6, startColumn = 2, placement = 0, native = false, viewport = null } = {}) {
    const fake = pilotWorkbook();
    fake.state.nativeCharts = native;
    fake.sheets.set("existing", { id: "existing", name: "Existing" });
    const renderCalls = [];
    const writer = createProductionWriter(fake.scope, {
        getWorksheetViewport: viewport ? () => viewport : null,
        renderPlot: async (_, plot) => { renderCalls.push(plot.artifactId); return pixel; }
    });
    const pin = await writer.pinSource(fake.state.snapshot());
    const plan = { schemaVersion: 1, tableCount: 1,
        target: { destination, worksheetName: destination ? "Results" : "Existing", startRow, startColumn },
        tables: [{ artifactId: "table", bounds: bounds(startRow, startColumn, startRow, startColumn + 1), rowCount: 1, columnCount: 2,
            autoFit: false, cells: [cell, { ...cell, column: 1 }] }] };
    const plots = [
        { artifactId: "scatter", scatter, caption: "Observed", description: "Numeric positions",
            width: 720, height: 432, placement, bounds: bounds(startRow + 2, startColumn, startRow + 23, startColumn + 15) },
        { artifactId: "box", caption: "Subject spread", description: "Custom quartiles",
            width: 560, height: 350, placement, bounds: bounds(startRow + 25, startColumn, startRow + 45, startColumn + 15) }
    ].map(plot => ({ ...plot, svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${plot.width} ${plot.height}"><rect width="1" height="1" fill="#ffffff"/></svg>` }));
    const intent = { ...plan.target, planIdentity: "plan", targetIdentity: "target", workbookIdentity: pin.sessionIdentity,
        worksheetIdentity: destination ? null : "existing", reservations: [], guards: plots.map(plot => plot.bounds),
        regions: [...plan.tables, ...plots].map(item => ({ artifactId: item.artifactId, bounds: item.bounds, mayMutate: true })) };
    return { ...fake, plan, intent, writer, plots, pin, renderCalls, inspect: () => writer.prepareOutput(plan, intent, pin.sourceToken, plots) };
}

for (const [label, row, column, destination] of [["A1", 1, 1, 1], ["B3", 3, 2, 0], ["J1", 1, 10, 0]]) {
    test(`Auto without a reliable worksheet viewport stacks plots below ${label}`, async () => {
        const x = await setup({ destination, startRow: row, startColumn: column });
        const inspected = await x.inspect();
        assert.equal(inspected.code, "workbook.ok");
        assert.ok(inspected.plotBounds.every(plot => plot.startColumn === column));
        assert.equal(inspected.plotBounds[0].startRow, row + 1);
        assert.equal(x.state.mutations, 0);
        assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
        assert.equal(x.images.length, 2);
        assert.equal(x.images[0].left, (column - 1) * 60);
        assert.equal(x.images[0].top, row * 15 + 12);
        assert.equal(x.images[0].left, x.images[1].left);
        assert.ok(x.images[1].top > x.images[0].top + x.images[0].height);
        await x.writer.dispose();
    });
}

test("Auto uses measured right lane or falls below occupied or narrow viewports", async () => {
    for (const [right, blocked, expectedColumn] of [[1000, false, 4], [470, false, 2], [1000, true, 2]]) {
        const x = await setup({ viewport: { left: 0, right } });
        if (blocked) {
            x.state.sheetId = "existing";
            x.state.setCell(6, 5, "unrelated");
            x.state.sheetId = "sheet-1";
        }
        const inspection = await x.inspect();
        assert.equal(inspection.code, "workbook.ok");
        assert.ok(inspection.plotBounds.every(plot => plot.startColumn === expectedColumn));
        assert.equal(x.state.mutations, 0);
        await x.writer.dispose();
    }
});

test("large chart-bearing output checks a changed value in the final retained tile before any mutation", async () => {
    const x = await setup({ placement: 2 });
    const table = x.plan.tables[0], rowCount = 5001;
    table.rowCount = rowCount;
    table.bounds.endRow = table.bounds.startRow + rowCount - 1;
    table.cells = Array.from({ length: rowCount * 2 }, (_, index) =>
        ({ ...cell, row: Math.floor(index / 2), column: index % 2, value: { ...cell.value, numberValue: index + 1 } }));
    for (const plot of x.plots) {
        plot.bounds.startRow += rowCount - 1;
        plot.bounds.endRow += rowCount - 1;
    }
    const inspected = await x.inspect();
    assert.equal(inspected.code, "workbook.ok");
    assert.equal(inspected.plotBounds.length, 2);
    x.state.sheetId = "existing";
    x.state.setCell(table.bounds.endRow, table.bounds.endColumn, 999999, "Double", "=999999");
    x.state.sheetId = "sheet-1";
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    await x.writer.dispose();
});

test("Right measures variable and hidden cells and rejects changed geometry before output", async () => {
    const x = await setup({ placement: 1 });
    x.state.columnWidths.set(2, 144);
    x.state.columnWidths.set(4, 0);
    x.state.rowHeights.set(7, 28);
    const inspection = await x.inspect();
    assert.equal(inspection.code, "workbook.ok");
    assert.ok(inspection.plotBounds.every(plot => plot.startColumn === 5));
    assert.equal(inspection.plotBounds[0].startRow, 6);
    x.state.columnWidths.set(2, 100);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    assert.equal((await x.inspect()).code, "workbook.ok");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    assert.equal(x.images[0].left, 60 + 100 + 60 + 12);
    assert.equal(x.images[0].top, 75);
    await x.writer.dispose();
});

for (const destination of [0, 1]) test(`mixed native XY and PNG on destination ${destination}`, async () => {
    const x = await setup({ native: true, destination });
    const inspected = await x.inspect();
    assert.equal(inspected.code, "workbook.ok");
    const [backing] = inspected.chartDataBounds;
    assert.deepEqual(x.renderCalls, ["box"]);
    assert.ok(backing.startRow > inspected.plotBounds.at(-1).endRow);
    assert.equal(x.state.mutations, 0);
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.completed");
    assert.deepEqual(result.confirmedWrittenIds, ["table", "scatter", "box"]);
    assert.equal(x.charts.length, 1);
    assert.equal(x.images.length, 1);
    const [chart] = x.charts;
    assert.equal(chart.axes.categoryAxis.title.text, scatter.xTitle);
    assert.equal(chart.axes.valueAxis.title.text, scatter.yTitle);
    assert.equal(chart.axes.categoryAxis.maximum, 9);
    assert.deepEqual(chart.series.items.map(series => series.chartType), ["XYScatter", "XYScatterLinesNoMarkers"]);
    assert.equal(chart.series.items[0].xRange.rowCount, 3);
    assert.equal(chart.series.items[1].xRange.rowCount, 2);
    assert.equal(x.cells.get(`${chart.sheetId}:${backing.startRow + 3}:${backing.startColumn}`).value, 7);
    assert.equal(x.cells.get(`${chart.sheetId}:${backing.startRow + 3}:${backing.startColumn + 2}`).value, "");
    await x.writer.dispose();
});

test("backing collision invalidates the first intent and reinspection chooses PNG before mutation", async () => {
    const x = await setup({ native: true });
    const inspected = await x.inspect();
    const [backing] = inspected.chartDataBounds;
    x.state.sheetId = "existing";
    x.state.setCell(backing.startRow, backing.startColumn, "keep");
    x.state.sheetId = "sheet-1";
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    assert.deepEqual((await x.inspect()).chartDataBounds, []);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    assert.equal(x.charts.length, 0);
    assert.equal(x.images.length, 2);
    assert.equal(x.cells.get(`existing:${backing.startRow}:${backing.startColumn}`).value, "keep");
    await x.writer.dispose();
});

test("wrong native X values leave verified tables and an uncertain worksheet, with no PNG retry", async () => {
    const x = await setup({ native: true, destination: 1 });
    assert.equal((await x.inspect()).code, "workbook.ok");
    x.state.chartReadbackMismatch = true;
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.mutation-uncertain");
    assert.deepEqual(result.confirmedWrittenIds, ["table"]);
    assert.equal(x.charts.length, 1);
    assert.equal(x.images.length, 1);
    assert.deepEqual(x.renderCalls, ["box"]);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).mutationMayHaveOccurred, false);
    await x.writer.dispose();
});

test("observed versus fitted uses the verified diagnostic table ranges", async () => {
    const x = await setup({ native: true });
    const artifactId = "table-regression-diagnostic-rows";
    const columns = ["Fitted response", "Observed response"];
    const vectors = [pointSeries.x, pointSeries.y];
    const table = x.plan.tables[0];
    table.artifactId = artifactId;
    table.rowCount = 4;
    table.bounds.endRow += 3;
    table.cells = Array.from({ length: table.rowCount }, (_, row) => columns.map((header, column) => ({
        ...cell, row, column, role: row ? "Body" : "TopColumnHeader", value: row
            ? { ...cell.value, numberValue: vectors[column][row - 1] }
            : { ...cell.value, kind: "text", textValue: header, numberValue: null }
    }))).flat();
    Object.assign(x.intent.regions[0], { artifactId, bounds: table.bounds });
    x.plots[0].artifactId = "plot-regression-observed-fitted";
    x.intent.regions[1].artifactId = x.plots[0].artifactId;
    const proposal = bounds(11, 2, 29, 17);
    x.plots[0].bounds = proposal;
    x.intent.regions[1].bounds = proposal;
    x.intent.guards[0] = proposal;
    x.plots[0].scatter = { ...scatter, series: [pointSeries] };
    const inspected = await x.inspect();
    assert.equal(inspected.code, "workbook.ok");
    assert.deepEqual(inspected.chartDataBounds, []);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    assert.equal(x.charts[0].series.items[0].xRange.address, "'Existing'!B7:B9");
    assert.equal(x.charts[0].series.items[0].yRange.address, "'Existing'!C7:C9");
    assert.deepEqual(x.renderCalls, ["box"]);
    await x.writer.dispose();
});

test("geometry changed by table formatting prevents a drawing after the table mutation", async () => {
    const x = await setup({ native: true, destination: 1 });
    assert.equal((await x.inspect()).code, "workbook.ok");
    const writerSyncStart = x.state.syncs;
    x.state.hook = async count => { if (count === writerSyncStart + 4) x.state.rowHeights.set(5, 50); };
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.mutation-uncertain");
    assert.ok(x.state.mutations > 0);
    assert.equal(x.charts.length, 0);
    assert.equal(x.images.length, 0);
    await x.writer.dispose();
});
