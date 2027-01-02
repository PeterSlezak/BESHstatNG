import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { gunzipSync } from "node:zlib";
import { createProductionWriter, enableWriterTrace, getWriterTrace, validateProductionPlan } from "../wwwroot/js/productionWriter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";
import { chartCanvas } from "./helpers/chartCanvas.mjs";
import { makeChartFile } from "../wwwroot/js/chartExport.mjs";

const pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRr8AAAAASUVORK5CYII=";
const pointSeries = { name: "Subject values", x: [1, 2, 7], y: [3, 5, 6], color: "#25486E", markers: true, connect: false, dashed: false };
const referenceSeries = { name: "Reference line", x: [0, 9], y: [2, 2], color: "#52647A", markers: false, connect: true, dashed: true };
const scatter = { xTitle: "Elapsed time", yTitle: "Value", xMinimum: 0, xMaximum: 9, yMinimum: 0, yMaximum: 10,
    series: [pointSeries, referenceSeries] };
const bounds = (startRow, startColumn, endRow, endColumn) => ({ startRow, startColumn, endRow, endColumn });
const cell = { row: 0, column: 0, role: "Body", strongEmphasis: false, isPValue: false, isSignificant: false,
    numberFormat: "General", value: { kind: "number", numberValue: 12, textValue: null, booleanValue: null } };

async function setup({ destination = 0, startRow = 6, startColumn = 2, placement = 0, native = false, viewport = null, rasterize = () => pixel } = {}) {
    const fake = pilotWorkbook();
    fake.state.nativeCharts = native;
    fake.sheets.set("existing", { id: "existing", name: "Existing" });
    const renderCalls = [];
    const writer = createProductionWriter(fake.scope, {
        getWorksheetViewport: viewport ? () => viewport : null,
        renderPlot: async (_, plot) => { renderCalls.push(plot.artifactId); return rasterize(plot); }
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
    Object.assign(x.scope, { DOMParser: class {}, Image: class {},
        document: { createElement: () => ({ getContext: () => ({}) }) } });
    for (const plot of x.plots) Object.assign(plot, { reviewRoute: true, allowStaticImage: true });
    x.plots[1].legacyImageOnly = true;
    const inspected = await x.inspect();
    assert.equal(inspected.code, "workbook.ok");
    assert.deepEqual(inspected.chartDataBounds, []);
    assert.deepEqual(inspected.chartRoutes, { "plot-regression-observed-fitted": "office.xy", box: "office.png" });
    assert.deepEqual(inspected.chartSeriesSources, {
        "plot-regression-observed-fitted": { kind: "report", helperBounds: null, tableArtifactId: artifactId,
            series: [{ x: bounds(7, 2, 9, 2), y: bounds(7, 3, 9, 3), tableArtifactId: artifactId }] }
    });
    assert.equal(x.state.mutations, 0);
    x.plots[0].scatter = { ...scatter, series: [pointSeries, referenceSeries] };
    const mixed = await x.inspect();
    const backing = mixed.chartDataBounds[0];
    const linked = { x: bounds(7, 2, 9, 2), y: bounds(7, 3, 9, 3), tableArtifactId: artifactId };
    assert.deepEqual(backing, bounds(53, 2, 55, 3));
    assert.deepEqual(mixed.chartSeriesSources[x.plots[0].artifactId], {
        kind: "report-and-helpers", helperBounds: backing, tableArtifactId: artifactId,
        series: [linked, { x: bounds(54, 2, 55, 2), y: bounds(54, 3, 55, 3) }]
    });
    x.state.sheetId = "existing";
    x.state.setCell(53, 2, "edited-helper");
    x.state.setCell(100, 8, "unrelated");
    x.state.sheetId = "sheet-1";
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    assert.equal(x.cells.get("existing:53:2").value, "edited-helper");
    assert.equal(x.cells.get("existing:100:8").value, "unrelated");
    x.state.sheetId = "existing";
    x.state.setCell(53, 2, "", "Empty");
    x.state.sheetId = "sheet-1";
    assert.equal((await x.inspect()).code, "workbook.ok");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    assert.equal(x.charts[0].series.items[0].xRange.address, "'Existing'!B7:B9");
    assert.equal(x.charts[0].series.items[0].yRange.address, "'Existing'!C7:C9");
    assert.equal(x.charts[0].series.items[1].xRange.address, "'Existing'!B54:B55");
    assert.equal(x.charts[0].series.items[1].yRange.address, "'Existing'!C54:C55");
    assert.equal(x.cells.get("existing:100:8").value, "unrelated");
    assert.deepEqual(x.renderCalls, ["box", "box", "box"]);
    await x.writer.dispose();
});

test("reviewed weighted regression uses the weighted residual column among four native plots", async () => {
    const x = await setup({ destination: 1, native: true });
    const reportId = "table-regression-diagnostic-rows";
    const headers = ["Fitted response", "Observed response", "Response residual",
        "Weighted residual (√weight × response residual)", "Leverage", "Cook distance"];
    const values = [pointSeries.x, pointSeries.y, [1, 0, 3], [2, 0, 4], [1, 3, 5], [2, 1, 8]];
    const table = x.plan.tables[0];
    Object.assign(table, { artifactId: reportId, bounds: bounds(6, 2, 9, 7), rowCount: 4, columnCount: headers.length,
        cells: Array.from({ length: 4 }, (_, row) => headers.map((header, column) => ({
            ...cell, row, column, role: row ? "Body" : "TopColumnHeader", value: row
                ? { ...cell.value, numberValue: values[column][row - 1] }
                : { ...cell.value, kind: "text", textValue: header, numberValue: null }
        }))).flat() });
    const reference = { ...referenceSeries, y: [0, 0] };
    const design = [["observed-fitted", 0, 1], ["residual-fitted", 0, 2],
        ["weighted-residual-fitted", 0, 3], ["influence", 4, 5]];
    const original = x.plots[0];
    x.plots.splice(0, x.plots.length, ...design.map(([id, xc, yc], index) => {
        const markers = { ...pointSeries, name: headers[yc], x: values[xc], y: values[yc] };
        return { ...original, artifactId: "plot-regression-" + id, reviewRoute: true, allowStaticImage: false,
            bounds: bounds(11 + 28 * index, 2, 37 + 28 * index, 17),
            scatter: { ...scatter, series: xc === 0 && yc !== 1 ? [markers, reference] : [markers] } };
    }));
    x.intent.regions = [table, ...x.plots].map(({ artifactId, bounds }) => ({ artifactId, bounds, mayMutate: true }));
    x.intent.guards = x.plots.map(plot => plot.bounds);
    const prepared = await x.inspect();
    assert.equal(prepared.code, "workbook.ok");
    assert.deepEqual(Object.values(prepared.chartRoutes), Array(4).fill("office.xy"));
    assert.deepEqual(prepared.chartDataBounds, [bounds(107, 2, 109, 3), bounds(111, 2, 113, 3)]);
    const weighted = prepared.chartSeriesSources["plot-regression-weighted-residual-fitted"];
    assert.deepEqual(weighted, { kind: "report-and-helpers", tableArtifactId: reportId, helperBounds: bounds(111, 2, 113, 3),
        series: [
            { x: bounds(7, 2, 9, 2), y: bounds(7, 5, 9, 5), tableArtifactId: reportId },
            { x: bounds(112, 2, 113, 2), y: bounds(112, 3, 113, 3) }
        ] });
    assert.equal(x.state.mutations, 0);
    assert.deepEqual((await x.writer.execute(x.plan, x.intent, null)).confirmedWrittenIds,
        [reportId, ...x.plots.map(plot => plot.artifactId)]);
    assert.equal(x.charts[2].series.items[0].xRange.address, "'Results'!B7:B9");
    assert.equal(x.charts[2].series.items[0].yRange.address, "'Results'!E7:E9");
    assert.equal(x.charts[2].series.items[1].yRange.address, "'Results'!C112:C113");
    assert.deepEqual(x.renderCalls, []);
    await x.writer.dispose();
});

test("reviewed legacy plots require picture permission and bind actual chart and picture routes", async t => {
    let imageFails = false;
    const x = await setup({ native: true, rasterize: () => {
        if (imageFails) throw new Error("local rasterizer failure");
        return pixel;
    } });
    for (const plot of x.plots) Object.assign(plot, { reviewRoute: true, allowStaticImage: false });
    x.plots[1].legacyImageOnly = false;
    assert.deepEqual(await x.inspect(), { code: "output.chart-image-disabled", chartArtifactId: "box" });
    assert.equal(x.state.mutations, 0);
    assert.deepEqual(x.renderCalls, []);

    x.plots[1].legacyImageOnly = true;
    for (const plot of x.plots) plot.allowStaticImage = true;
    assert.deepEqual(await x.inspect(), { code: "output.chart-image-unsupported", chartArtifactId: "box" });
    x.scope.DOMParser = class {};
    x.scope.Image = class {};
    x.scope.document = { createElement: () => ({ getContext: () => ({}) }) };
    imageFails = true;
    assert.deepEqual(await x.inspect(), { code: "output.chart-image-unavailable", chartArtifactId: "box" });
    assert.equal(x.state.mutations, 0);

    imageFails = false;
    const first = await x.inspect();
    assert.equal(first.code, "workbook.ok");
    assert.deepEqual(first.chartRoutes, { scatter: "office.xy", box: "office.png" });
    assert.deepEqual(first.chartSeriesSources, { scatter: { kind: "helpers", helperBounds: bounds(50, 2, 53, 5), tableArtifactId: null,
        series: [
            { x: bounds(51, 2, 53, 2), y: bounds(51, 3, 53, 3) },
            { x: bounds(51, 4, 52, 4), y: bounds(51, 5, 52, 5) }
        ] } });
    assert.equal(x.state.mutations, 0);
    x.state.nativeCharts = false;
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    x.state.nativeCharts = true;
    const box = x.plots[1];
    Object.assign(box, { width: 800, height: 480, exactSize: true,
        svg: box.svg.replace("0 0 560 350", "0 0 800 480") });
    const final = await x.inspect();
    assert.notEqual(final.observationIdentity, first.observationIdentity);
    assert.deepEqual(final.chartRoutes, first.chartRoutes);
    const written = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(written.code, "output.completed");
    assert.equal(x.charts.length, 1);
    assert.equal(x.images.length, 1);
    assert.deepEqual(written.confirmedWrittenIds, ["table", "scatter", "box"]);
    assert.deepEqual(final.plotDimensions, [{ width: 540, height: 324 }, { width: 600, height: 360 }]);
    const picture = x.images[0];
    assert.deepEqual([picture.left, picture.top, picture.width, picture.height], [60, 447, 600, 360]);
    t.diagnostic(JSON.stringify({ routes: final.chartRoutes, sources: final.chartSeriesSources, before: 0,
        written: written.confirmedWrittenIds, mutations: x.state.mutations }));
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

async function portableScatter(options = {}) {
    const x = await setup({ native: true, startRow: 9, startColumn: 7, ...options });
    const [plot] = x.plots;
    const name = "M\u00e1ria's \u017e";
    x.sheets.get("existing").name = name;
    if (!options.destination) x.plan.target.worksheetName = x.intent.worksheetName = name;
    const report = await x.writer.probeCharts(x.pin.sourceToken, x.intent.destination, "existing");
    assert.equal(report.native, true);
    plot.renderer = "office.xy";
    plot.chartProbe = report;
    plot.svg = "";
    plot.scatter = { ...scatter, displayTitle: false, showLegend: true, helperPositions: 20,
        series: [
            { ...pointSeries, legend: true, role: 5, seriesId: "group-0" },
            { ...referenceSeries, legend: false, role: 8, seriesId: "group-0.lower", weight: 1 }
        ] };
    x.state.expectChartSeed = true;
    return x;
}

test("MANOVA verifies four scoped plots and refuses unbound or partial helper plans", async () => {
    const x = await portableScatter({ destination: 1 });
    const reportIds = ["table-manova-primary", "table-manova-model", "table-manova-counts"];
    const expected = ["manova-means-0", "manova-means-1", "manova-canonical", "manova-hypothesis-error"];
    const first = x.plan.tables[0], template = x.plots[0];
    x.plan.tables = reportIds.map((artifactId, i) => ({
        ...first, artifactId, bounds: bounds(9 + 2 * i, 7, 9 + 2 * i, 8)
    }));
    x.plan.tableCount = reportIds.length;
    x.plots.splice(0, x.plots.length, ...expected.map((artifactId, i) => ({
        ...template, artifactId, manovaReport: true, artifactScoped: true, allowStaticImage: false,
        bounds: bounds(15+i*29, 7, 38+i*29, 22), helperAllowance: 1000
    })));
    x.intent.regions = [...x.plan.tables, ...x.plots].map(({ artifactId, bounds }) => ({ artifactId, bounds, mayMutate: true }));
    x.intent.guards = x.plots.map(plot => plot.bounds);
    assert.doesNotThrow(() => validateProductionPlan(x.plan, x.intent, x.plots));
    const reject = (plan, intent, plots) =>
        assert.throws(() => validateProductionPlan(plan, intent, plots), error => error.safeCode === "output.rejected");
    reject(x.plan, x.intent, x.plots.map(plot => ({ ...plot, manovaReport: false })));
    const wrongReport = structuredClone(x.plan), wrongIntent = structuredClone(x.intent);
    wrongReport.tables[2].artifactId = wrongIntent.regions[2].artifactId = "unrelated-report";
    reject(wrongReport, wrongIntent, x.plots);
    const wrongRange = structuredClone(x.intent);
    wrongRange.guards[3].endRow++;
    reject(x.plan, wrongRange, x.plots);
    x.plots.forEach(plot => { plot.helperAllowance = 1; });
    const short = await x.inspect();
    assert.equal(short.code, "output.chart-helper-budget");
    assert.equal(short.chartArtifactId, expected[0]);
    assert.equal(x.state.mutations, 0);
    x.plots.forEach(plot => { plot.helperAllowance = 1000; });
    const checked = await x.inspect();
    assert.equal(checked.code, "workbook.ok");
    assert.deepEqual(Object.keys(checked.chartRoutes), expected);
    assert.equal(x.state.mutations, 0);
    x.writer.clearOutput();
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    assert.equal((await x.inspect()).code, "workbook.ok");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    assert.equal(x.charts.length, 4);
    assert.ok(x.charts.every(chart => chart.series.items.every(series => series.xRange && series.yRange)));
    await x.writer.dispose();
});

for (const variant of ["retry", "source", "helper", "destination", "note", "cancel", "late"]) test(
    variant === "retry" ? "MANOVA verifies tiled tables before linked drawings and retries after a second helper failure" :
        `MANOVA reconciles only the settled worksheet attempt: ${variant}`, async () => {
    const x = await portableScatter({ placement: 2 });
    const main = x.plan.tables[0], rowCount = 1100;
    main.artifactId = "table-manova-primary";
    main.bounds.endRow = main.bounds.startRow + rowCount - 1;
    main.rowCount = rowCount;
    main.cells = Array.from({ length: rowCount * 2 }, (_, index) =>
        ({ ...cell, row: Math.floor(index / 2), column: index % 2, value: { ...cell.value, numberValue: index + 1 } }));
    const end = main.bounds.endRow;
    for (const [i, artifactId] of ["table-manova-model", "table-manova-counts"].entries())
        x.plan.tables.push({ ...main, artifactId, rowCount: 1, cells: main.cells.slice(0, 2), bounds: bounds(end + i + 1, 7, end + i + 1, 8) });
    x.plan.tableCount = 3;
    const template = x.plots[0];
    x.plots.splice(0, x.plots.length, ...["manova-means-0", "manova-means-1"].map((artifactId, i) => ({
        ...template, artifactId, artifactScoped: true, manovaReport: true, allowStaticImage: false,
        bounds: bounds(end + 4 + 30 * i, 7, end + 27 + 30 * i, 22)
    })));
    x.intent.regions = [...x.plan.tables, ...x.plots].map(({ artifactId, bounds }) => ({ artifactId, bounds, mayMutate: true }));
    x.intent.guards = x.plots.map(plot => plot.bounds);
    x.state.worksheetNotes = variant === "note";
    const checked = variant === "note" ? await x.writer.prepareOutput(x.plan,x.intent,x.pin.sourceToken,x.plots,"MANOVA reduced input") :
        await x.inspect();
    assert.equal(checked.code, "workbook.ok");
    assert.equal(x.state.mutations, 0);
    const initialAddress = "existing:9:7", finalAddress = "existing:" + end + ":8";
    const [first, second] = checked.chartDataBounds;
    const helperAddress = bounds => "existing:" + bounds.startRow + ":" + bounds.startColumn;
    let injected = false;
    let entered, finish;
    const secondHelper = new Promise(resolve => { entered = resolve; });
    const resume = new Promise(resolve => { finish = resolve; });
    enableWriterTrace();
    x.state.hookAfter = async () => {
        if (!injected && x.charts.length === 1 && getWriterTrace().at(-1)?.stage === "chart-helper.sync.start") {
            injected = true;
            entered();
            if (variant === "late") await resume;
            if (variant === "cancel") x.writer.cancelManovaWrite(x.intent.planIdentity);
            else throw new Error("Injected second helper failure");
        }
    };
    try {
        const writing = x.writer.execute(x.plan, x.intent, null);
        if (variant === "late") {
            await secondHelper;
            assert.equal((await x.writer.reconcileManovaWrite(x.intent.planIdentity, x.pin.sourceToken)).code, "host.busy");
            finish();
        }
        const failed = await writing;
        assert.equal(injected, true);
        assert.equal(failed.code, "output.mutation-uncertain");
        assert.equal(x.cells.get(initialAddress).value, 1);
        assert.equal(x.cells.get(finalAddress).value, rowCount * 2);
        assert.equal(x.charts.length, 0);
        for (const block of [first, second]) assert.equal(x.cells.get(helperAddress(block)), undefined);
        assert.ok(getWriterTrace().filter(entry => entry.stage === "table-tile.sync.start").length >= 5);
        x.state.hookAfter = async () => {};
        assert.equal((await x.inspect()).code, "output.mutation-uncertain");
        assert.equal(failed.recoveryAttempt, x.intent.planIdentity);
        if (variant === "source") x.state.setCell(2, 1, 1234);
        if (variant === "helper") x.cells.set(helperAddress(first), {value:"user edit", type:"String", formula:"user edit", format:"General"});
        if (variant === "destination") x.sheets.get("existing").name = "Edited";
        if (variant === "note") {
            assert.equal(x.notes.get(initialAddress),"MANOVA reduced input");
            x.notes.set(initialAddress,"User has changed the worksheet note");
        }
        const mutationCount = x.state.mutations;
        const reconcile = () => x.writer.reconcileManovaWrite(failed.recoveryAttempt, x.pin.sourceToken);
        assert.equal((await x.writer.reconcileManovaWrite("another-attempt", x.pin.sourceToken)).code, "output.manova-recovery-conflict");
        const checkedAgain = await reconcile();
        if (["source", "helper", "destination", "note"].includes(variant)) {
            assert.ok(["output.manova-recovery-conflict", "input.preview-stale", "user.document-changed"].includes(checkedAgain.code), checkedAgain.code);
            assert.equal((await x.inspect()).code, "output.mutation-uncertain");
            assert.equal(x.state.mutations, mutationCount);
            return;
        }
        assert.equal(checkedAgain.code, "output.manova-recovery-verified");
        assert.equal(x.state.mutations, mutationCount);
        assert.equal((await reconcile()).code, "output.manova-recovery-conflict");
        assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
        const retry = await x.inspect();
        assert.equal(retry.code, "workbook.ok");
        assert.equal(retry.state, 1);
        assert.equal((await x.writer.execute(x.plan, x.intent, { inspection: retry, approved: false })).code, "output.cancelled");
        assert.equal(x.state.mutations, mutationCount);
        const accepted = await x.inspect();
        assert.notEqual(accepted.observationIdentity, retry.observationIdentity);
        if (variant === "retry") {
            // A second failed write owns a new plan and must pass a new check.
            x.intent.planIdentity = "retry-plan";
            const reissued = await x.inspect();
            injected = false;
            x.state.hookAfter = async () => {
                if (!injected && x.charts.length === 1 && getWriterTrace().at(-1)?.stage === "chart-helper.sync.start") {
                    injected = true;
                    throw new Error("Injected second write failure");
                }
            };
            const failedAgain = await x.writer.execute(x.plan,x.intent,{inspection:reissued,approved:true});
            assert.equal(failedAgain.recoveryAttempt,"retry-plan");
            assert.equal(x.charts.length,0);
            assert.equal((await reconcile()).code,"output.manova-recovery-conflict");
            assert.equal((await x.writer.reconcileManovaWrite("retry-plan", x.pin.sourceToken)).code,"output.manova-recovery-verified");
            x.state.hookAfter = async () => {};
        }
        const final = await x.inspect();
        assert.equal((await x.writer.execute(x.plan, x.intent, { inspection: final, approved: true })).code, "output.completed");
        assert.equal(x.charts.length, 2);
        assert.ok(x.charts.every(chart => chart.series.items.every(series => series.xRange && series.yRange)));
    } finally { enableWriterTrace(false); await x.writer.dispose(); }
});

for (const [id, counts, helperPositions] of [
    ["mca-map", [200], 1616], ["ca-map", [250, 2000], 9036]
]) test(`large retained ${id} links complete editable worksheet ranges within its helper budget`, async () => {
    const x = await portableScatter({ destination: 1 });
    const [plot] = x.plots;
    x.plots.pop(); x.intent.regions.pop(); x.intent.guards.pop();
    plot.artifactId = x.intent.regions[1].artifactId = id;
    plot.artifactScoped = true;
    plot.allowStaticImage = false;
    plot.provenanceTitle = "Point label";
    const pointSets = counts.map((count, set) => ({
        ...pointSeries, legend: true, role: 5, seriesId: `group-${set}`, name: `Group ${set}`,
        x: Array.from({ length: count }, (_, i) => 1 + i % 8), y: Array.from({ length: count }, (_, i) => 3 + i % 4),
        provenance: Array.from({ length: count }, (_, i) => `Point ${i}`),
        pointKeys: Array.from({ length: count }, (_, i) => `group-${set}-${i}`)
    }));
    plot.scatter = { ...plot.scatter, helperPositions, series: [...pointSets,
        { ...referenceSeries, legend: false, role: 8, seriesId: "y-zero", weight: 1 },
        { ...referenceSeries, legend: false, role: 8, seriesId: "x-zero", weight: 1 }] };

    plot.helperAllowance = helperPositions - 1;
    const short = await x.inspect();
    assert.equal(short.code, "output.chart-helper-budget");
    assert.equal(short.chartArtifactId, id);
    assert.equal(x.state.mutations, 0);

    plot.helperAllowance = helperPositions;
    const checked = await x.inspect();
    assert.equal(checked.code, "workbook.ok");
    assert.equal(checked.chartRoutes[id], "office.xy");
    const [helper] = checked.chartDataBounds;
    assert.equal((helper.endRow - helper.startRow + 1) * (helper.endColumn - helper.startColumn + 1), helperPositions);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    const [chart] = x.charts;
    assert.equal(x.state.storedPositions(chart.sheetId), helperPositions + x.plan.tables[0].cells.length);
    assert.deepEqual(chart.series.items.map(series => series.xRange.rowCount), [...counts, 2, 2]);
    assert.deepEqual(chart.series.items.map(series => series.yRange.rowCount), [...counts, 2, 2]);
    const reviewed = checked.chartSeriesSources[id].series;
    assert.deepEqual(reviewed.map(source => source.x.endRow - source.x.startRow + 1), [...counts, 2, 2]);
    assert.deepEqual(reviewed.map(source => source.label ? source.label.endRow - source.label.startRow + 1 : 0), [...counts, 0, 0]);
    assert.equal(reviewed[0].label.startColumn, reviewed[0].x.startColumn + 2);
    const [first] = chart.series.items;
    const address = first.xRange.address.split("!").at(-1).split(":")[0];
    async function readLinkedFirst() {
        return x.scope.Excel.run(async context => {
            const sheet = context.workbook.worksheets.getItem(chart.sheetId);
            sheet.charts.load("items"); await context.sync();
            const series = sheet.charts.items[0].series.items[0];
            const range = series.getDimensionDataSourceString("XValues"), linked = series.getDimensionValues("XValues");
            await context.sync();
            assert.equal(range.value, first.xRange.address);
            return Number(linked.value[0]);
        });
    }
    async function changeLinkedFirst(value) {
        await x.scope.Excel.run(async context => {
            context.workbook.worksheets.getItem(chart.sheetId).getRange(address).values = [[value]];
            await context.sync();
        });
    }
    assert.equal(await readLinkedFirst(), 1);
    await changeLinkedFirst(1.25);
    assert.equal(await readLinkedFirst(), 1.25);
    await changeLinkedFirst(1);
    assert.equal(await readLinkedFirst(), 1);
    assert.equal(x.images.length, 0);
    await x.writer.dispose();
});

test("Factor loading publication links complete coordinates and duplicate variable labels", async () => {
    const x = await portableScatter();
    const [plot] = x.plots;
    x.plots.pop();
    x.intent.regions.pop();
    x.intent.guards.pop();
    plot.artifactId = x.intent.regions[1].artifactId = "factor-loadings";
    plot.provenanceTitle = "Variable label";
    const positions = { x: [.8, .8, 0, 0], y: [0, 0, -.7, .7] };
    const labels = ["Same", "Same", "=Variable", "Žilina"];
    const keys = ["column-2", "column-1", "column-3", "column-4"];
    plot.scatter = {
        ...plot.scatter, xTitle: "Factor 1", yTitle: "Factor 2", xMinimum: -1, xMaximum: 1,
        yMinimum: -1, yMaximum: 1, showLegend: false, helperPositions: 24,
        series: [{ ...pointSeries, ...positions, provenance: labels, pointKeys: keys, role: 2, seriesId: "pattern" }]
    };
    x.state.chartPlotArea = true;
    const checked = await x.inspect();
    assert.equal(checked.code, "workbook.ok");
    assert.equal(x.state.mutations, 0);
    enableWriterTrace();
    try {
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.deepEqual(result.confirmedWrittenIds, ["table", "factor-loadings"]);
        assert.equal(getWriterTrace().find(step => step.stage === "chart-factor-loading-layout")?.detail, "applied");
    } finally { enableWriterTrace(false); }
    const [chart] = x.charts;
    const [series] = chart.series.items;
    const [helper] = checked.chartDataBounds;
    assert.equal(helper.endColumn - helper.startColumn + 1, 4);
    assert.equal(helper.endRow - helper.startRow + 1, 6);
    assert.notEqual(series.xRange.address, series.yRange.address);
    assert.match(series.xRange.address, /^'Mária''s ž'!/);
    const labelColumn = series.points.getItemAt(0).dataLabel.formula.match(/!\$([A-Z]+)\$/)[1];
    for (let i = 0; i < labels.length; i++) {
        const row = helper.startRow + i + 1;
        const values = [positions.x[i], positions.y[i], labels[i], keys[i]];
        values.forEach((value, j) => assert.equal(x.cells.get(`${chart.sheetId}:${row}:${helper.startColumn + j}`).value, value));
        assert.equal(series.points.getItemAt(i).dataLabel.formula, `='Mária''s ž'!$${labelColumn}$${row}`);
    }
    assert.deepEqual(x.renderCalls, []);
    await x.writer.dispose();
});

for (const [mode, reverse, explicit, trace] of [
    ["wide", false, false, "applied"],
    ["tall", true, false, "applied"],
    ["explicit", false, true, "applied"],
    ["clamped", true, true, "clamped"],
    ["inward", false, false, "axis-clamped"],
    ["unavailable", false, false, "unavailable"]
]) test(`PCA native score axes preserve bindings with ${mode} layout`, async t => {
    const x = await portableScatter();
    const [plot] = x.plots;
    plot.artifactId = x.intent.regions[1].artifactId = "pca-scores";
    plot.width = reverse ? 360 : 820;
    plot.height = reverse ? 640 : 437;
    const wider = [-100, -100, 100, 100], shorter = [-1, 1, -1, 1];
    const xSpan = reverse ? 2 : 200, ySpan = reverse ? 200 : 2;
    const values = { x: reverse ? shorter : wider, y: reverse ? wider : shorter };
    plot.provenanceTitle = "Source row";
    plot.scatter = {
        ...plot.scatter, xTitle: "PC X", yTitle: "PC Y", xMinimum: -xSpan / 2, xMaximum: xSpan / 2,
        yMinimum: -ySpan / 2, yMaximum: ySpan / 2, showLegend: false, helperPositions: 18,
        automaticXRange: !(reverse && explicit), automaticYRange: !(!reverse && explicit),
        ...(explicit && (reverse ? { xMajor: 1 } : { yMajor: 1 })),
        series: [{ ...pointSeries, ...values, provenance: ["2", "3", "4", "5"] }]
    };
    x.state.chartPlotArea = mode !== "unavailable";
    x.state.plotAreaClamp = mode === "clamped";
    let inwardClamped = false;
    if (mode === "inward") x.state.hookAfter = () => {
        const axis = x.charts[0]?.axes.valueAxis;
        if (!inwardClamped && axis?.maximum > 1) {
            inwardClamped = true;
            axis.minimum = -.5;
            axis.maximum = .5;
        }
    };
    const checked = await x.inspect();
    assert.equal(checked.code, "workbook.ok");
    assert.equal(x.state.mutations, 0);
    enableWriterTrace();
    try {
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.deepEqual(result.confirmedWrittenIds, ["table", "pca-scores", "box"]);
        assert.equal(getWriterTrace().find(step => step.stage === "chart-pca-plot-layout")?.detail, trace);
    } finally { enableWriterTrace(false); }

    const [chart] = x.charts;
    const axisX = chart.axes.categoryAxis, axisY = chart.axes.valueAxis;
    const { xRange, yRange } = chart.series.items[0];
    assert.match(xRange.address, /^'Mária''s ž'!/);
    assert.match(yRange.address, /^'Mária''s ž'!/);
    assert.notEqual(xRange.address, yRange.address);
    const helper = checked.chartDataBounds[0];
    assert.equal((helper.endRow - helper.startRow + 1) * (helper.endColumn - helper.startColumn + 1), 18);
    for (const [index, rawX] of values.x.entries()) {
        assert.equal(x.cells.get(`${chart.sheetId}:${helper.startRow + index + 1}:${helper.startColumn}`).value, rawX);
        assert.equal(x.cells.get(`${chart.sheetId}:${helper.startRow + index + 1}:${helper.startColumn + 1}`).value, values.y[index]);
    }

    const short = reverse ? axisX : axisY, long = reverse ? axisY : axisX;
    assert.equal(long.minimum, -100);
    assert.equal(long.maximum, 100);
    if (explicit || mode === "unavailable" || mode === "inward") {
        assert.equal(short.minimum, -1);
        assert.equal(short.maximum, 1);
        if (explicit) assert.equal(short.majorUnit, 1);
        if (mode === "inward") assert.ok(inwardClamped);
    } else {
        const first = x.state.plotAreaReads[0];
        const expected = 200 * (reverse ? first.insideWidth / first.insideHeight : first.insideHeight / first.insideWidth);
        assert.equal(short.minimum, -expected / 2);
        assert.equal(short.maximum, expected / 2);
        assert.ok(short.majorUnit > 0);
    }
    if (trace === "applied") {
        const inside = x.state.plotAreaReads.at(-1);
        const xScale = inside.insideWidth / (axisX.maximum - axisX.minimum);
        const yScale = inside.insideHeight / (axisY.maximum - axisY.minimum);
        assert.ok(Math.abs(xScale - yScale) < 1e-12);
    }
    t.diagnostic(JSON.stringify({ trace, x: [axisX.minimum, axisX.maximum, axisX.majorUnit ?? null],
        y: [axisY.minimum, axisY.maximum, axisY.majorUnit ?? null],
        inner: x.state.plotAreaReads.at(-1) ?? null }));
    await x.writer.dispose();
});

for (const destination of [0, 1]) test("portable chart binds actual XY ranges before readback, destination " + destination, async () => {
    const x = await portableScatter({ destination });
    const observed = await x.inspect();
    assert.equal(observed.code, "workbook.ok");
    assert.equal(x.state.mutations, 0);
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.deepEqual(result.confirmedWrittenIds, ["table", "scatter", "box"]);
    assert.equal(x.charts.length, 1);
    const chart = x.charts[0];
    assert.equal(chart.title.visible, false);
    assert.equal(chart.legend.visible, true);
    assert.deepEqual([...chart.legends.values()].map(entry => entry.visible), [true, false]);
    assert.deepEqual(chart.series.items.map(series => series.xRange.columnIndex), [6, 8]);
    assert.ok(chart.series.items[0].xRange.address.startsWith(destination ? "'Results'!" : "'M\u00e1ria''s \u017e'!"));
    assert.deepEqual(x.state.chartOps.map(entry => entry[0]),
        ["chart.add", "seed.delete", "setXAxisValues", "setValues", "setXAxisValues", "setValues"]);
    assert.ok(x.state.chartOps[0][1] <= x.state.chartOps[2][1]);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.charts.length, 1);
    await x.writer.dispose();
});

test("portable chart cannot switch to PNG when capability changes after preflight", async () => {
    const x = await portableScatter();
    assert.equal((await x.inspect()).code, "workbook.ok");
    x.state.nativeCharts = false;
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    assert.deepEqual(x.renderCalls, ["box"]);
    await x.writer.dispose();
});

for (const [id, mode, status] of [
    ["ca-map", "rounded", "applied"], ["mca-map", "rounded", "applied"],
    ["mca-map", "missing", "unavailable"], ["ca-map", "rejected", "unavailable"],
    ["mca-map", "clamped", "clamped"]
]) test(`editable ${id} measures its inner layout with ${mode} support and retains the linked points`, async () => {
    const x = await portableScatter();
    const plot = x.plots[0];
    plot.artifactId = x.intent.regions[1].artifactId = id;
    plot.provenanceTitle = "Point label";
    plot.scatter.helperPositions = 30;
    Object.assign(plot.scatter.series[0], {
        provenance: ["Žilina", "Žilina", "Košice"], pointKeys: ["v1", "v2", "v3"]
    });
    x.state.chartPlotArea = mode !== "missing";
    x.state.plotAreaRounded = mode === "rounded";
    x.state.plotAreaClamp = mode === "clamped";
    x.state.plotAreaWriteFault = mode === "rejected" ? "NotImplemented" : null;
    assert.equal((await x.inspect()).code, "workbook.ok");
    enableWriterTrace();
    try {
        assert.deepEqual((await x.writer.execute(x.plan, x.intent, null)).confirmedWrittenIds, ["table", id, "box"]);
        assert.equal(getWriterTrace().find(entry => entry.stage === "chart-correspondence-map-layout")?.detail, status);
    } finally { enableWriterTrace(false); }

    const chart = x.charts[0];
    assert.equal(chart.chartType, "XYScatter");
    const series = chart.series.items[0];
    const label = series.labels.get(0).formula, links = [series.xRange.address, series.yRange.address, label];
    assert.ok(links.slice(0, 2).every(link => link.startsWith("'M\u00e1ria''s \u017e'!")));
    assert.ok(label.startsWith("='M\u00e1ria''s \u017e'!"));
    assert.notEqual(links[0], links[1]);
    const [before, after] = x.state.plotAreaReads;
    const error = area => Math.abs(area.insideWidth - area.insideHeight * 9 / 10);
    const requestedWidth = x.state.plotAreaWrites.find(entry => entry.member === "insideWidth")?.value;
    if (mode === "rounded") {
        assert.ok(error(before) > 10, "The original inner rectangle fails the equal-unit criterion.");
        assert.ok(error(after) <= 1, "The actual rounded readback is within one plot-area point.");
        assert.equal(after.insideWidth, Math.round(requestedWidth));
        assert.equal(x.state.plotAreaWrites.find(entry => entry.member === "position").value, "Custom");
        assert.equal(chart.axes.categoryAxis.maximum, 9);
        assert.equal(chart.axes.valueAxis.maximum, 10);
        chart.left += 35;
        assert.ok(error(chart.plotArea.snapshot()) <= 1);
        chart.width += 150;
        assert.ok(error(chart.plotArea.snapshot()) > 1, "A user resize can change the physical scale.");
        assert.deepEqual([series.xRange.address, series.yRange.address, series.labels.get(0).formula], links);
    }
    if (mode === "clamped") {
        assert.equal(after.insideWidth, before.insideWidth);
        assert.notEqual(after.insideWidth, requestedWidth);
        assert.ok(error(after) > 1);
    }
    assert.deepEqual(x.renderCalls, ["box"]);
    await x.writer.dispose();
});

async function retainedBiplot({ current = false } = {}) {
    const fixturePath = process.env.BESH_CF_BIPLOT_FIXTURE ?? new URL("./biplot-writer-fixture.json", import.meta.url);
    const { plan, plot, dependencies } = JSON.parse(readFileSync(fixturePath, "utf8"));
    if (current) plan.target.destination = 0;
    const x = await portableScatter({ destination: plan.target.destination });
    if (plan.target.destination) x.sheets.get("existing").name = "Existing";
    Object.assign(x.plan, plan);
    const chartProbe = x.plots[0].chartProbe;
    x.plots.splice(0, x.plots.length, { ...plot, chartProbe });
    Object.assign(x.intent, plan.target, {
        regions: [...plan.tables, plot].map(item => ({ artifactId: item.artifactId, bounds: item.bounds, mayMutate: true })),
        guards: [plot.bounds]
    });
    assert.deepEqual(dependencies, ["pca-score-table", "pca-loading-table"]);
    assert.ok(dependencies.every(id => plan.tables.some(table => table.artifactId === id)));
    x.state.chartPlotArea = true;
    x.state.plotAreaRounded = false;
    return x;
}

async function boundValues(workbook, series, dimension) {
    return workbook.scope.Excel.run(async context => {
        const name = workbook.plan.target.worksheetName;
        const address = series[dimension + "Range"].address.split("!").at(-1);
        const range = context.workbook.worksheets.getItem(name).getRange(address);
        range.load("values");
        await context.sync();
        return range.values.map(row => row[0]);
    });
}

for (const [width, height] of [[420, 224], [720, 440]])
test("resized PCA biplot preserves units and endpoint links at " + width + " by " + height + " points", async t => {
    const x = await retainedBiplot();
    Object.assign(x.plots[0], { width, height, sizeInPoints: true });
    const { scatter } = x.plots[0];
    assert.equal(scatter.automaticXRange, true);
    assert.equal(scatter.automaticYRange, true);
    const inspected = await x.inspect();
    assert.equal(inspected.code, "workbook.ok");
    assert.equal(x.state.mutations, 0);
    const [backing] = inspected.chartDataBounds;
    assert.equal((backing.endRow - backing.startRow + 1) * (backing.endColumn - backing.startColumn + 1), 76);
    assert.deepEqual(scatter.series.slice(0, 4).map(group => group.provenance), [["Worksheet row 12", "Worksheet row 14"], ["Worksheet row 13", "Worksheet row 15"],
        ["Worksheet row 16", "Worksheet row 18"], ["Worksheet row 17", "Worksheet row 19"]]);
    assert.deepEqual(scatter.series[6].provenance, ["X · Worksheet column A", "Y · Worksheet column B"]);
    enableWriterTrace();
    let result, layout;
    try {
        result = await x.writer.execute(x.plan, x.intent, null);
        layout = getWriterTrace().find(entry => entry.stage === "chart-pca-plot-layout")?.detail;
    } finally { enableWriterTrace(false); }
    assert.deepEqual(result.confirmedWrittenIds, [...x.plan.tables.map(table => table.artifactId), "pca-biplot"]);
    assert.equal(layout, "applied");
    const chart = x.charts[0], series = chart.series.items;
    assert.deepEqual(inspected.plotDimensions, [{ width, height }]);
    assert.deepEqual([chart.width, chart.height], [width, height]);
    assert.equal(series.length, 7);
    assert.deepEqual(series.slice(0, 4).map(item => item.name), ["A", "a", "1", "1"]);
    assert.deepEqual([...chart.legends.values()].map(entry => entry.visible), [true, true, true, true, false, false, true]);
    assert.deepEqual(series.slice(4).map(item => item.markerStyle), ["None", "None", "Plus"]);
    const inner = x.state.plotAreaReads.at(-1);
    const { categoryAxis: a, valueAxis: b } = chart.axes;
    assert.ok(a.maximum > scatter.xMaximum);
    assert.ok(Math.abs(inner.insideWidth / (a.maximum - a.minimum) - inner.insideHeight / (b.maximum - b.minimum)) < 1e-10);
    const tips = series[6], rays = series.slice(4, 6);
    const allValues = () => Promise.all(series.map(async item => ({
        x: await boundValues(x, item, "x"), y: await boundValues(x, item, "y")
    })));
    const starting = await allValues();
    assert.deepEqual(starting.slice(4), [
        { x: [0, 0], y: [0, 1] }, { x: [0, 1], y: [0, 0] }, { x: [0, 1], y: [1, 0] }
    ]);
    x.state.sheetId = chart.sheetId;
    const letter = range => /!([A-Z]+)\d+:/.exec(range.address)[1];
    for (const [index, ray] of rays.entries()) for (const dim of ["x", "y"]) {
        const range = ray[dim + "Range"], tipRange = tips[dim + "Range"];
        const formulaCell = x.cells.get(`${chart.sheetId}:${tipRange.rowIndex + 1 + index}:${tipRange.columnIndex + 1}`);
        assert.equal(formulaCell.formula, `=$${letter(range)}$${range.rowIndex + 2}`);
    }
    const ray = rays[0], expected = structuredClone(starting);
    for (const [dim, edited] of [["x", .125], ["y", .75]]) {
        const range = ray[dim + "Range"];
        x.state.setCell(range.rowIndex + 2, range.columnIndex + 1, edited, "Double");
        expected[4][dim][1] = expected[6][dim][0] = edited;
        assert.deepEqual(await allValues(), expected);
    }
    t.diagnostic(JSON.stringify({ layout, rayX: ray.xRange.address, rayY: ray.yRange.address,
        tipX: tips.xRange.address, tipY: tips.yRange.address, afterBothEdits: expected.slice(4),
        inner: [inner.insideWidth, inner.insideHeight],
        unitsPerPoint: [(a.maximum - a.minimum) / inner.insideWidth, (b.maximum - b.minimum) / inner.insideHeight] }));
    for (const dim of ["x", "y"]) {
        const range = ray[dim + "Range"];
        x.state.setCell(range.rowIndex + 2, range.columnIndex + 1, starting[4][dim][1], "Double");
        expected[4][dim][1] = expected[6][dim][0] = starting[4][dim][1];
        assert.deepEqual(await allValues(), expected);
    }
    await x.writer.dispose();
});

test("retained PCA biplot recovers the original axis after an inward clamp", async t => {
    const x = await retainedBiplot();
    const [plot] = x.plots;
    plot.width = 420;
    plot.height = 224;
    let clamped = false;
    x.state.hookAfter = () => {
        const axis = x.charts[0]?.axes.categoryAxis;
        if (!clamped && axis?.maximum > plot.scatter.xMaximum) {
            clamped = true;
            axis.minimum = -.5;
            axis.maximum = .5;
        }
    };
    assert.equal((await x.inspect()).code, "workbook.ok");
    enableWriterTrace();
    try {
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.ok(result.confirmedWrittenIds.includes("pca-biplot"));
        const layout = getWriterTrace().find(entry => entry.stage === "chart-pca-plot-layout")?.detail;
        assert.equal(layout, "axis-clamped");
        assert.ok(clamped);
        const { categoryAxis: a, valueAxis: b } = x.charts[0].axes;
        assert.deepEqual([a.minimum, a.maximum, b.minimum, b.maximum],
            [plot.scatter.xMinimum, plot.scatter.xMaximum, plot.scatter.yMinimum, plot.scatter.yMaximum]);
        assert.deepEqual(await boundValues(x, x.charts[0].series.items[6], "x"), [0, 1]);
        t.diagnostic(JSON.stringify({ layout, bounds: [a.minimum, a.maximum, b.minimum, b.maximum] }));
    } finally { enableWriterTrace(false); await x.writer.dispose(); }
});

test("retained PCA biplot rejects insufficient backing and an occupied helper", async () => {
    const x = await retainedBiplot({ current: true });
    const [plot] = x.plots;
    Object.assign(plot, { width: 960, height: 600, exactSize: true });
    plot.helperAllowance = 75;
    assert.deepEqual(await x.inspect(), { code: "output.chart-helper-budget", chartArtifactId: "pca-biplot" });
    assert.equal(x.state.mutations, 0);
    plot.helperAllowance = 76;
    const [backing] = (await x.inspect()).chartDataBounds;
    const occupied = `existing:${backing.startRow}:${backing.startColumn}`;
    x.cells.set(occupied, { value: "private", type: "String", formula: "private", format: "General" });
    assert.equal((await x.inspect()).code, "output.chart-backing-unavailable");
    assert.equal(x.state.mutations, 0);
    assert.equal(x.cells.get(occupied).value, "private");
    x.cells.remove("existing", backing.startRow, backing.startColumn);
    assert.equal((await x.inspect()).code, "workbook.ok");
    x.cells.set(occupied, { value: "after inspection", type: "String", formula: "after inspection", format: "General" });
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    assert.equal(x.cells.get(occupied).value, "after inspection");
    x.cells.remove("existing", backing.startRow, backing.startColumn);
    assert.equal((await x.inspect()).code, "workbook.ok");
    x.state.setCell(2, 1, -1, "Double");
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    assert.equal(x.state.mutations, 0);
    await x.writer.dispose();
});

test("retained PCA biplot rollback recognizes owned formulas and preserves edited backing", async () => {
    for (const edited of [false, true]) {
        const x = await retainedBiplot({ current: true });
        const [backing] = (await x.inspect()).chartDataBounds;
        const endpoint = `existing:${backing.startRow + 2}:${backing.startColumn + 12}`;
        const calculated = `existing:${backing.startRow + 1}:${backing.startColumn + 16}`;
        x.state.chartReadbackMismatch = true;
        let injected = false;
        if (edited) x.state.hook = async () => {
            if (!injected && x.state.chartOps.some(entry => entry[0] === "setValues") && x.cells.get(calculated)?.hasFormula) {
                // A user could replace the formula with the mathematically identical literal.
                // Comparing only the grid's values would clear that user edit.
                x.cells.set(calculated, { value: 0, formula: 0, hasFormula: false, type: "Double", format: "General" });
                injected = true;
            }
        };
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.equal(result.code, "output.mutation-uncertain");
        assert.deepEqual(result.confirmedWrittenIds, x.plan.tables.map(table => table.artifactId));
        assert.equal(x.charts.length, 0);
        assert.equal(injected, edited);
        assert.equal(x.cells.get(endpoint)?.value, edited ? 0 : undefined);
        assert.equal(x.cells.get(calculated)?.value, edited ? 0 : undefined);
        await x.writer.dispose();
    }
});

test("portable chart backing collision reports replan without rasterizing the chart", async () => {
    const x = await portableScatter();
    const [backing] = (await x.inspect()).chartDataBounds;
    x.cells.set("existing:" + backing.startRow + ":" + backing.startColumn,
        { value: "private", type: "String", formula: "private", format: "General" });
    assert.equal((await x.inspect()).code, "output.chart-backing-unavailable");
    assert.equal(x.state.mutations, 0);
    assert.deepEqual(x.renderCalls, ["box"]);
    await x.writer.dispose();
});

for (const conflict of [false, true]) test("portable chart cleans only owned geometry and intact helpers, edited=" + conflict, async () => {
    const x = await portableScatter();
    const [backing] = (await x.inspect()).chartDataBounds;
    x.state.chartReadbackMismatch = true;
    if (conflict) {
        x.state.hook = async () => {
            if (x.state.chartOps.some(entry => entry[0] === "setValues"))
                x.cells.get("existing:" + backing.startRow + ":" + backing.startColumn).value = "user edit";
        };
    }
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.mutation-uncertain");
    assert.deepEqual(result.confirmedWrittenIds, ["table"]);
    assert.equal(x.charts.length, 0);
    const address = "existing:" + backing.startRow + ":" + backing.startColumn;
    assert.equal(x.cells.get(address)?.value, conflict ? "user edit" : undefined);
    assert.equal(x.cells.get("existing:9:7").value, 12);
    assert.deepEqual(x.renderCalls, ["box"]);
    await x.writer.dispose();
});

for (const stage of ["chart-helper", "mutation", "native-charts", "chart-legend", "readback"]) {
    for (const timing of ["before", "after"]) test("portable chart " + timing + " " + stage + " failure stays isolated", async () => {
        const x = await portableScatter();
        const [backing] = (await x.inspect()).chartDataBounds;
        const sheet = "existing";
        x.charts.push({ id: "existing-chart", name: "Keep chart", sheetId: sheet, left: 0, top: 0, width: 10, height: 10 });
        // Refresh preflight after the unrelated object is added, so this test isolates a native sync failure.
        assert.equal((await x.inspect()).code, "workbook.ok");
        enableWriterTrace();
        let injected = false;
        x.state[timing === "before" ? "hook" : "hookAfter"] = async () => {
            if (!injected && getWriterTrace().at(-1)?.stage === stage + ".sync.start") {
                injected = true;
                throw new Error("recording adapter failure");
            }
        };
        try {
            const result = await x.writer.execute(x.plan, x.intent, null);
            assert.equal(injected, true);
            assert.equal(result.code, "output.mutation-uncertain");
            assert.ok(x.charts.some(chart => chart.id === "existing-chart"));
            const chartMayExist = !["chart-helper", "readback"].includes(stage) && !(stage === "mutation" && timing === "before");
            assert.equal(x.charts.filter(chart => chart.name.startsWith("BESHStat")).length, Number(chartMayExist));
            assert.deepEqual(x.renderCalls, ["box", "box"]);
            assert.equal(x.cells.get("existing:9:7").value, 12);
            const first = x.cells.get("existing:" + backing.startRow + ":" + backing.startColumn);
            // After allocation is queued, a missing ID or incomplete drawing observation
            // leaves both the drawing and its backing for recovery.
            if (!["chart-helper", "readback"].includes(stage)) assert.ok(first);
            else assert.equal(first, undefined);
            assert.equal((await x.writer.execute(x.plan, x.intent, null)).mutationMayHaveOccurred, false);
        } finally { enableWriterTrace(false); await x.writer.dispose(); }
    });
}

test("cancellation after the helper sync leaves the table and removes the chart data block", async () => {
    const x = await portableScatter();
    const [backing] = (await x.inspect()).chartDataBounds;
    enableWriterTrace();
    x.state.hookAfter = async () => {
        if (getWriterTrace().at(-1)?.stage === "chart-helper.sync.start") x.writer.invalidate();
    };
    try {
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.equal(result.code, "output.mutation-uncertain");
        assert.equal(x.charts.length, 0);
        assert.equal(x.cells.get("existing:9:7").value, 12);
        assert.equal(x.cells.get("existing:" + backing.startRow + ":" + backing.startColumn), undefined);
        assert.deepEqual(x.renderCalls, ["box"]);
    } finally { enableWriterTrace(false); await x.writer.dispose(); }
});

test("an edit between cleanup syncs preserves helper contents", async () => {
    const x = await portableScatter();
    const [backing] = (await x.inspect()).chartDataBounds;
    const address = "existing:" + backing.startRow + ":" + backing.startColumn;
    x.state.chartReadbackMismatch = true;
    enableWriterTrace();
    x.state.hook = async () => {
        if (getWriterTrace().at(-1)?.stage === "owned-plot-cleanup.sync.start")
            x.cells.get(address).value = "edit during cleanup";
    };
    try {
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.equal(result.code, "output.mutation-uncertain");
        assert.equal(x.charts.length, 0);
        assert.equal(x.cells.get(address).value, "edit during cleanup");
    } finally { enableWriterTrace(false); await x.writer.dispose(); }
});

for (const move of [false, true]) test("NC1 preserves helper links after chart rename, moved=" + move, async () => {
    const x = await portableScatter();
    const [backing] = (await x.inspect()).chartDataBounds;
    const coordinates = [];
    for (let r = backing.startRow; r <= backing.endRow; r++)
        for (let c = backing.startColumn; c <= backing.endColumn; c++) coordinates.push("existing:" + r + ":" + c);
    let before;
    enableWriterTrace();
    x.state.hook = async () => {
        if (getWriterTrace().at(-1)?.stage !== "readback.sync.start") return;
        const chart = x.charts[0];
        chart.name = "Renamed during write";
        if (move) chart.left += 12;
        before = { id: chart.id, left: chart.left, top: chart.top, width: chart.width, height: chart.height,
            helpers: coordinates.map(key => ({ ...x.cells.get(key) })),
            table: { ...x.cells.get("existing:9:7") } };
    };
    try {
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.equal(result.code, "output.mutation-uncertain");
        assert.ok(before);
        const chart = x.charts[0];
        const after = { id: chart.id, left: chart.left, top: chart.top, width: chart.width, height: chart.height,
            helpers: coordinates.map(key => ({ ...x.cells.get(key) })),
            table: { ...x.cells.get("existing:9:7") } };
        if (process.env.BESH_NC_WITNESS) console.log(JSON.stringify({ move, before, after, mutations: x.state.chartOps }));
        assert.equal(chart.name, "Renamed during write");
        assert.deepEqual(after, before);
        assert.ok(x.state.chartOps.every(entry => !["chart.delete", "range.clear"].includes(entry[0])));
    } finally { enableWriterTrace(false); await x.writer.dispose(); }
});

function chartData(x, rectangle, sheet = "existing") {
    const saved = [];
    for (let r = rectangle.startRow; r <= rectangle.endRow; r++)
        for (let c = rectangle.startColumn; c <= rectangle.endColumn; c++)
            saved.push([r, c, { ...x.cells.get(sheet + ":" + r + ":" + c) }]);
    return saved;
}

for (const [change, modify] of [
    ["move", chart => { chart.top += 1; }],
    ["resize", chart => { chart.height += 1; }],
    ["replacement", chart => { chart.id = "different-id"; }],
    ["duplicate expected name", (chart, x) => { x.charts.push({ ...chart, id: "another-id" }); }],
    ["visible title edit", chart => { chart.title.visible = true; chart.title.text = "User title"; }],
    ["series style edit", chart => { chart.series.items[0].markerStyle = "Star"; }]
]) test("NC1 preserves chart and backing on " + change, async () => {
    const x = await portableScatter();
    const [bounds] = (await x.inspect()).chartDataBounds;
    const tableAddress = "existing:9:7";
    let before, drawing;
    enableWriterTrace();
    x.state.hook = async () => {
        if (getWriterTrace().at(-1)?.stage !== "readback.sync.start") return;
        drawing = x.charts[0];
        modify(drawing, x);
        before = chartData(x, bounds);
        x.state.chartReadbackMismatch = true;
    };
    try {
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.equal(result.code, "output.mutation-uncertain");
        assert.deepEqual(result.confirmedWrittenIds, ["table"]);
        assert.ok(x.charts.includes(drawing));
        assert.deepEqual(chartData(x, bounds), before);
        assert.equal(x.cells.get(tableAddress).value, 12);
        assert.ok(x.state.chartOps.every(entry => !["chart.delete", "range.clear"].includes(entry[0])));
        if (process.env.BESH_NC_WITNESS) console.log(JSON.stringify({ change, id: drawing.id, before, after: chartData(x, bounds),
            trace: getWriterTrace(), operations: x.state.chartOps }));
    } finally { enableWriterTrace(false); await x.writer.dispose(); }
});

test("NC1 never clears a formula returning the original helper value", async () => {
    const x = await portableScatter();
    const [b] = (await x.inspect()).chartDataBounds;
    const address = "existing:" + (b.startRow + 1) + ":" + b.startColumn;
    enableWriterTrace();
    x.state.chartReadbackMismatch = true;
    x.state.hook = async () => {
        if (getWriterTrace().at(-1)?.stage === "owned-plot-cleanup.sync.start") {
            const cell = x.cells.get(address);
            cell.formula = "=SUM(1)";
            cell.hasFormula = true;
        }
    };
    try {
        assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.mutation-uncertain");
        assert.equal(x.charts.length, 0);
        assert.equal(x.cells.get(address).value, 1);
        assert.equal(x.cells.get(address).formula, "=SUM(1)");
        assert.ok(!x.state.chartOps.some(entry => entry[0] === "range.clear"));
    } finally { enableWriterTrace(false); await x.writer.dispose(); }
});

for (const after of [false, true]) test("NC1 retains backing when deletion sync fails, applied=" + after, async () => {
    const x = await portableScatter();
    const [b] = (await x.inspect()).chartDataBounds;
    let before;
    enableWriterTrace();
    x.state.chartReadbackMismatch = true;
    x.state[after ? "hookAfter" : "hook"] = async () => {
        if (getWriterTrace().at(-1)?.stage === "owned-plot-cleanup.sync.start") {
            before = chartData(x, b);
            throw new Error("Missing deletion confirmation");
        }
    };
    try {
        assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.mutation-uncertain");
        assert.equal(x.charts.length, Number(!after));
        assert.deepEqual(chartData(x, b), before);
        assert.ok(!x.state.chartOps.some(entry => entry[0] === "range.clear"));
    } finally { enableWriterTrace(false); await x.writer.dispose(); }
});

async function twoScopedCharts(options = {}) {
    const x = await portableScatter({ placement: 2, ...options });
    const [first, second] = x.plots;
    Object.assign(second, { renderer: first.renderer, chartProbe: first.chartProbe, svg: "", scatter: {
        ...first.scatter, series: first.scatter.series.map((series, i) => ({ ...series, name: "Other group " + i }))
    }});
    for (const plot of x.plots) Object.assign(plot, { artifactScoped: true, allowStaticImage: false, helperAllowance: 40 });
    return x;
}

test("NC1 a second write failure preserves first chart, backing, tables and disclosure", async () => {
    const x = await twoScopedCharts();
    x.state.worksheetNotes = true;
    const inspect = await x.writer.prepareOutput(x.plan, x.intent, x.pin.sourceToken, x.plots, "Synthetic note");
    const [first, second] = inspect.chartDataBounds;
    assert.equal(inspect.canSaveDisclosure, true);
    assert.deepEqual(x.charts, []);
    assert.deepEqual(x.images, []);
    enableWriterTrace();
    let before;
    x.state.hook = async () => {
        if (x.charts.length !== 2 || getWriterTrace().at(-1)?.stage !== "readback.sync.start") return;
        before = chartData(x, first);
        x.state.chartReadbackMismatch = true;
    };
    try {
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.equal(result.code, "output.mutation-uncertain");
        assert.deepEqual(result.confirmedWrittenIds, ["table", "scatter"]);
        assert.equal(x.charts.length, 1);
        assert.equal(x.charts[0].series.items[0].xRange.rowIndex, first.startRow);
        assert.equal(x.charts[0].series.items[0].yRange.columnIndex, first.startColumn);
        assert.deepEqual(chartData(x, first), before);
        assert.ok(chartData(x, second).every(([, , cell]) => !Object.hasOwn(cell, "value")));
        assert.equal(x.cells.get("existing:9:7").value, 12);
        assert.equal([...x.notes.values()][0], "Synthetic note");
        assert.deepEqual(x.renderCalls, []);
        assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.rejected");
        if (process.env.BESH_NC_WITNESS) console.log(JSON.stringify({ scenario: "second write", before, result,
            after: chartData(x, first), second: chartData(x, second), note: [...x.notes.values()], trace: getWriterTrace(),
            operations: x.state.chartOps }));
    } finally { enableWriterTrace(false); await x.writer.dispose(); }
});

for (const destination of [0, 1]) test("NC2 writer uses one budget and returns only the later failing artifact at " + destination, async () => {
    const x = await twoScopedCharts({ destination });
    const [first, second] = x.plots;
    if (destination) x.plan.target.worksheetName = x.intent.worksheetName = "V\u00fdsledky '10";
    const exact = await x.inspect();
    assert.equal(exact.code, "workbook.ok");
    assert.deepEqual(exact.chartRoutes, { scatter: "office.xy", box: "office.xy" });
    assert.equal(exact.chartDataBounds.length, 2);
    const positions = b => (b.endColumn - b.startColumn + 1) * (b.endRow - b.startRow + 1);
    assert.equal(exact.chartDataBounds.map(positions).reduce((a, b) => a + b), 40);
    assert.ok(exact.chartDataBounds[0].endRow < exact.chartDataBounds[1].startRow);
    assert.ok(exact.plotBounds[1].endRow < exact.chartDataBounds[0].startRow);
    first.helperAllowance = second.helperAllowance = 39;
    assert.deepEqual(await x.inspect(), { code: "output.chart-helper-budget", chartArtifactId: "box" });
    first.helperAllowance = second.helperAllowance = 0;
    assert.deepEqual(await x.inspect(), { code: "output.chart-helper-budget", chartArtifactId: "scatter" });
    assert.equal(x.state.mutations, 0);
    first.helperAllowance = second.helperAllowance = 40;
    const again = await x.inspect();
    assert.notEqual(again.observationIdentity, exact.observationIdentity);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.completed");
    assert.equal(x.charts.length, 2);
    await x.writer.dispose();
});

test("NC2 remeasures and reinspects when a later local chart collision excludes only that item", async () => {
    const x = await twoScopedCharts();
    const proposed = await x.inspect();
    const [, later] = proposed.plotBounds;
    x.cells.set("existing:" + later.startRow + ":" + later.startColumn, { value: "kept cell", formula: "kept cell",
        type: "String", format: "General" });
    assert.deepEqual(await x.inspect(), { code: "output.chart-placement-unavailable", chartArtifactId: "box" });
    assert.equal(x.state.mutations, 0);
    const [first] = x.plots;
    const revised = { ...x.intent, targetIdentity: "revised-target", guards: [first.bounds], regions: x.intent.regions.slice(0, 2) };
    const accepted = await x.writer.prepareOutput(x.plan, revised, x.pin.sourceToken, [first]);
    assert.deepEqual(accepted.chartRoutes, { scatter: "office.xy" });
    assert.notEqual(accepted.observationIdentity, proposed.observationIdentity);
    assert.equal((await x.writer.execute(x.plan, revised, null)).code, "output.completed");
    assert.equal(x.charts.length, 1);
    assert.equal(x.cells.get("existing:" + later.startRow + ":" + later.startColumn).value, "kept cell");
    await x.writer.dispose();
});

async function portableColumns({ destination = 0, allowance = 15 } = {}) {
    const x = await setup({ destination, native: true, startRow: 9, startColumn: 7 });
    x.plots.splice(1);
    x.intent.guards.splice(1);
    x.intent.regions.splice(2);
    x.state.columnCharts = true;
    x.state.expectChartSeed = true;
    const plot = x.plots[0];
    const name = "Mária's ž";
    x.sheets.get("existing").name = name;
    if (!destination) x.plan.target.worksheetName = x.intent.worksheetName = name;
    const chartProbe = await x.writer.probeCharts(x.pin.sourceToken, destination, "existing");
    assert.equal(chartProbe.columns, true);
    const series = [
        { name: "Prvá", x: [1, 2, 3], y: [50, 0, 50], color: "#1E5D91" },
        { name: "Druhá", x: [1, 2, 3], y: [-25, -25, -50], color: "#A33536" }
    ].map(s => ({ ...s, markers: false, connect: false, dashed: false, legend: true }));
    Object.assign(plot, { artifactScoped: true, renderer: "office.columns", chartProbe, svg: "",
        allowStaticImage: false, helperAllowance: allowance, scatter: { xTitle: "Measurement", yTitle: "Percent",
            xMinimum: .5, xMaximum: 3.5, yMinimum: -50, yMaximum: 50, yMajor: 10,
            displayTitle: true, showLegend: true, helperPositions: 15, series,
            columns: { type: "ColumnClustered", labels: ["=Ž", "1", "1"], gapWidth: 30, overlap: 100, mirror: true } } });
    return x;
}

test("reviewed categorical chart exposes the serialized bindings used by the native writer", async t => {
    const { plan, intent, plots } = JSON.parse(readFileSync(new URL("./categorical-review-writer-request.json", import.meta.url), "utf8"));
    const fake = pilotWorkbook();
    fake.state.nativeCharts = fake.state.columnCharts = fake.state.expectChartSeed = true;
    const writer = createProductionWriter(fake.scope);
    const pin = await writer.pinSource(fake.state.snapshot());
    intent.workbookIdentity = pin.sessionIdentity;
    const id = "plot-category-frequencies";
    fake.state.columnCharts = false;
    assert.deepEqual(await writer.prepareOutput(plan, intent, pin.sourceToken, plots),
        { code: "output.chart-columns-unavailable", chartArtifactId: id });
    assert.equal(fake.state.mutations, 0);
    fake.state.columnCharts = true;
    const initial = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
    assert.equal(initial.code, "workbook.ok");
    fake.state.columnCharts = false;
    assert.equal((await writer.execute(plan, intent, null)).code, "output.consent-stale");
    assert.equal(fake.state.mutations, 0);
    fake.state.columnCharts = true;
    const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
    assert.equal(inspection.code, "workbook.ok");
    assert.notEqual(inspection.observationIdentity, initial.observationIdentity);
    assert.equal(fake.state.mutations, 0);
    assert.deepEqual(inspection.chartInspection, { planIdentity: "category-plan", targetIdentity: "category-target",
        workbookIdentity: pin.sessionIdentity, worksheetIdentity: null, worksheetName: "Categories",
        observationIdentity: inspection.observationIdentity, plotIds: [id] });
    assert.deepEqual(inspection.plotBounds, [bounds(13, 7, 35, 19)]);
    assert.deepEqual(inspection.chartRoutes, { [id]: "office.columns" });
    assert.deepEqual(inspection.chartDataBounds, [bounds(37, 7, 40, 8)]);
    assert.deepEqual(inspection.chartSeriesSources, { [id]: { kind: "helpers", helperBounds: bounds(37, 7, 40, 8),
        tableArtifactId: null, series: [{ x: bounds(38, 7, 39, 7), y: bounds(38, 8, 39, 8) }] } });
    assert.equal((await writer.execute(plan, intent, null)).code, "output.completed");
    const chart = fake.charts[0];
    const native = chart.series.items[0];
    assert.equal(native.xRange.address, "'Categories'!G38:G39");
    assert.equal(native.yRange.address, "'Categories'!H38:H39");
    assert.equal(chart.axes.categoryAxis.source, native.xRange.address);
    assert.deepEqual([38, 39].map(row => fake.cells.get(chart.sheetId + ":" + row + ":7").value), ["Red", "Blue"]);
    t.diagnostic(JSON.stringify({ ranges: [native.xRange.address, native.yRange.address], mutations: fake.state.mutations }));

    const { intent: _, ...reply } = inspection;
    reply.observationIdentity = reply.chartInspection.observationIdentity = "fixture-observation";
    reply.chartInspection.workbookIdentity = "fixture-session";
    const canonical = JSON.stringify(reply, null, 2) + "\n";
    const expected = new URL("./categorical-review-writer-reply.json", import.meta.url);
    if (process.env.BESH_RC_REPLY_CAPTURE)
        writeFileSync(process.env.BESH_RC_REPLY_CAPTURE, canonical);
    else {
        const accepted = JSON.parse(readFileSync(expected, "utf8"));
        assert.deepEqual(inspection.plotDimensions, [{ width: 540, height: 540 * 440 / 780 }]);
        assert.deepEqual(JSON.parse(canonical), { ...accepted, plotDimensions: inspection.plotDimensions });
    }
    await writer.dispose();
});

for (const destination of [0, 1]) test("prepared column links and literal categories survive first publication on destination " + destination, async () => {
    const x = await portableColumns({ destination });
    const inspected = await x.inspect();
    assert.equal(inspected.code, "workbook.ok");
    assert.equal(inspected.chartRoutes.scatter, "office.columns");
    const seriesSources = inspected.chartSeriesSources.scatter;
    assert.equal(seriesSources.kind, "helpers");
    assert.deepEqual(seriesSources.helperBounds, inspected.chartDataBounds[0]);
    assert.equal(seriesSources.tableArtifactId, null);
    assert.deepEqual(seriesSources.series.map(source => source.x), [seriesSources.series[0].x, seriesSources.series[0].x]);
    assert.equal(x.state.mutations, 0);
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.deepEqual(result.confirmedWrittenIds, ["table", "scatter"]);
    const chart = x.charts[0];
    assert.equal(chart.chartType, "ColumnClustered");
    assert.deepEqual(chart.series.items.map(s => s.name), ["Prvá", "Druhá"]);
    assert.equal(chart.series.items[0].xRange.address, chart.series.items[1].xRange.address);
    assert.equal(chart.axes.categoryAxis.source, chart.series.items[0].xRange.address);
    assert.match(chart.axes.categoryAxis.source, destination ? /^'Results'!/ : /^'Mária''s ž'!/);
    assert.equal(chart.axes.valueAxis.positionAt, 0);
    assert.equal(chart.axes.valueAxis.numberFormat, "0.##;0.##;0");
    assert.deepEqual(chart.series.items.map(s => [s.gapWidth, s.overlap]), [[30, 100], [30, 100]]);
    const { startRow, startColumn, endRow, endColumn } = inspected.chartDataBounds[0];
    assert.equal((endRow - startRow + 1) * (endColumn - startColumn + 1), 15);
    const label = x.cells.get(chart.sheetId + ":" + (startRow + 1) + ":" + startColumn);
    assert.equal(label.value, "=Ž");
    assert.equal(label.hasFormula, false);
    assert.deepEqual(x.renderCalls, []);
    const link = chart.series.items[0].xRange.address;
    chart.left += 35;
    chart.width += 150;
    assert.equal(chart.series.items[0].xRange.address, link);
    assert.equal((await x.writer.execute(x.plan, x.intent, null)).code, "output.consent-stale");
    await x.writer.dispose();
});

for (const id of ["ca-row-contribution-1", "ca-column-contribution-2", "mca-category-contribution-1"])
    test(`editable ${id} uses the category axis and disables floating labels`, async () => {
        const x = await portableColumns();
        x.state.initialDataLabels = true;
        const plot = x.plots[0];
        plot.artifactId = x.intent.regions[1].artifactId = id;
        const labels = ["Žilina — veľmi dlhá kategória", "Žilina — veľmi dlhá kategória", "=Košice"];
        const pointKeys = ["v1", "v2", "v3"];
        Object.assign(plot.scatter, { yMinimum: 0, yMaximum: 1, yMajor: .25, showLegend: false,
            series: [{ ...plot.scatter.series[0], y: [.75, 0, .25], legend: false }],
            columns: { ...plot.scatter.columns, labels, pointKeys, mirror: false, overlap: 0 } });
        const { chartDataBounds } = await x.inspect();
        const result = await x.writer.execute(x.plan, x.intent, null);
        assert.deepEqual(result.confirmedWrittenIds, ["table", id]);
        const chart = x.charts[0], [series] = chart.series.items;
        assert.equal(series.hasDataLabels, false);
        assert.equal(series.labels.size, 0);
        assert.equal(chart.axes.categoryAxis.source, series.xRange.address);
        assert.equal(chart.axes.categoryAxis.categoryType, "TextAxis");
        assert.equal(chart.axes.valueAxis.minimum, 0);
        assert.equal(chart.axes.valueAxis.maximum, 1);
        const { startRow, startColumn } = chartDataBounds[0];
        assert.deepEqual(labels.map((label, i) => [0, 1, 2].map(j =>
            x.cells.get(`existing:${startRow + 1 + i}:${startColumn + j}`).value)),
        labels.map((label, i) => [label, plot.scatter.series[0].y[i], pointKeys[i]]));
        assert.deepEqual(x.renderCalls, []);
        await x.writer.dispose();
    });

for (const allowance of [0, 14]) test("prepared column budget rejects " + allowance + " before writing", async () => {
    const x = await portableColumns({ allowance });
    const inspected = await x.inspect();
    assert.equal(inspected.code, "output.chart-helper-budget");
    assert.equal(inspected.chartArtifactId, "scatter");
    assert.equal(x.state.mutations, 0);
    assert.deepEqual(x.renderCalls, []);
    await x.writer.dispose();
});

test("prepared category link readback failure preserves an uncertain chart and its helpers", async () => {
    const x = await portableColumns();
    assert.equal((await x.inspect()).code, "workbook.ok");
    x.state.chartReadbackMismatch = true;
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.mutation-uncertain");
    assert.deepEqual(result.confirmedWrittenIds, ["table"]);
    assert.equal(x.charts.length, 1);
    assert.equal(x.cells.get("existing:" + x.charts[0].series.items[0].xRange.rowIndex + ":7")?.value, "Measurement");
    assert.deepEqual(x.renderCalls, []);
    await x.writer.dispose();
});

test("resized category writer moves the backing and publishes the inspected dimensions", async t => {
    const evidence = process.env.BESH_1008_EVIDENCE;
    const fixture = evidence ? evidence + "/resized-category-request.json" : new URL("./resized-category-request.json", import.meta.url);
    const { plan, intent, plots } = JSON.parse(readFileSync(fixture, "utf8"));
    const fake = pilotWorkbook();
    fake.state.nativeCharts = fake.state.columnCharts = fake.state.expectChartSeed = true;
    const writer = createProductionWriter(fake.scope);
    try {
        const pin = await writer.pinSource(fake.state.snapshot());
        intent.workbookIdentity = pin.sessionIdentity;
        const id = "plot-category-frequencies";
        const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(inspection.code, "workbook.ok");
        assert.deepEqual(inspection.plotDimensions, [{ width: 480, height: 270 }]);
        assert.deepEqual(inspection.plotBounds, [bounds(13, 7, 33, 18)]);
        assert.deepEqual(inspection.chartDataBounds, [bounds(35, 7, 38, 8)]);
        assert.deepEqual(inspection.chartSeriesSources[id].series, [{ x: bounds(36, 7, 37, 7), y: bounds(36, 8, 37, 8) }]);
        assert.equal(fake.state.mutations, 0);
        const written = await writer.execute(plan, intent, null);
        assert.equal(written.code, "output.completed");
        const chart = fake.charts[0];
        assert.deepEqual([chart.left, chart.top, chart.width, chart.height], [360, 192, 480, 270]);
        assert.equal(chart.axes.categoryAxis.source, "'Categories'!G36:G37");
        assert.equal(chart.series.items[0].yRange.address, "'Categories'!H36:H37");
        if (evidence) writeFileSync(evidence + "/resized-category-reply.json", JSON.stringify(inspection, null, 2));
        t.diagnostic(JSON.stringify({ dims: inspection.plotDimensions, plot: inspection.plotBounds, anchors: [chart.left, chart.top],
            ranges: inspection.chartSeriesSources[id] }));
    } finally { await writer.dispose(); }
});

test("managed Polar worksheet picture requires consent and a fresh exact-size review", { skip: !process.env.BESH_1010_EVIDENCE }, async t => {
    const evidence = process.env.BESH_1010_EVIDENCE;
    assert.ok(evidence, "The focused managed Polar test supplies the production payloads.");
    const original = JSON.parse(readFileSync(evidence + "/worksheet-default.json", "utf8"));
    const { plan, intent, plots, export: retained } = JSON.parse(readFileSync(evidence + "/worksheet-resized.json", "utf8"));
    const [plot] = plots;
    assert.equal(plot.renderer, "office.png");
    assert.equal(plot.svg, retained.svg);
    assert.equal(plot.scatter, null);
    const fake = pilotWorkbook();
    const browser = chartCanvas(true);
    Object.assign(fake.scope, browser.scope);
    fake.state.nativeCharts = true;
    const writer = createProductionWriter(fake.scope);
    try {
        const sample = [["Radius", "Angle", "Group"], [2, 0, 1], [1, 90, "1"], [2, 180, 1],
            [1, 270, "1"], [2, 45, 1], [0, 123, "1"], [2, 360, 1]];
        const parts = [];
        for (let column = 1; column <= 3; column++) {
            const letter = String.fromCharCode(64 + column);
            const snapshot = { address: letter + "1:" + letter + "8", worksheetId: "sheet-1", worksheetName: "Input",
                addressDialect: 1, startRow: 1, startColumn: column, rowCount: 8, columnCount: 1,
                rows: sample.map((row, i) => {
                    const value = row[column - 1];
                    fake.state.setCell(i + 1, column, value);
                    return [typeof value === "number" ?
                        { kind: 1, numberValue: value, textValue: "", booleanValue: false, numberFormat: "General" } :
                        { kind: 2, numberValue: 0, textValue: value, booleanValue: false, numberFormat: "General" }];
                }) };
            const lease = await writer.resolveReference(snapshot, null);
            assert.equal(lease.code, "workbook.ok");
            parts.push({ snapshot, handle: lease.handle });
        }
        const pin = await writer.pinWorksheetPrefixes(parts);
        assert.equal(pin.code, "workbook.ok");
        intent.workbookIdentity = original.intent.workbookIdentity = pin.sessionIdentity;
        const denied = [{ ...plot, allowStaticImage: false }];
        const refusal = await writer.prepareOutput(plan, plotIntent(intent, plan, denied, "pictures-off"), pin.sourceToken, denied);
        assert.equal(refusal.code, "output.rejected");
        assert.equal(browser.encodes, 0);
        const tables = await writer.prepareOutput(plan, plotIntent(intent, plan, [], "tables-only"), pin.sourceToken, []);
        assert.equal(tables.code, "workbook.ok");
        assert.equal(tables.chartRoutes, undefined);

        const before = await writer.prepareOutput(original.plan, original.intent, pin.sourceToken, original.plots);
        assert.equal(before.code, "workbook.ok");
        assert.deepEqual(before.plotDimensions, [{ width: 420, height: 420 }]);
        const resized = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(resized.code, "workbook.ok");
        assert.deepEqual(resized.plotDimensions, [{ width: 699, height: 327.75 }]);
        assert.deepEqual(resized.chartRoutes, { [plot.artifactId]: "office.png" });
        assert.deepEqual(resized.chartSeriesSources ?? {}, {});
        assert.equal((await writer.execute(original.plan, original.intent, null)).code, "output.consent-stale");
        assert.equal(fake.state.mutations, 0);
        const fresh = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(fresh.code, "workbook.ok");
        assert.notEqual(fresh.observationIdentity, resized.observationIdentity);
        assert.equal((await writer.execute(plan, intent, null)).code, "output.completed");
        assert.equal(fake.images.length, 1);
        assert.deepEqual([fake.images[0].width, fake.images[0].height], [699, 327.75]);
        assert.deepEqual([browser.worksheetPng.readUInt32BE(16), browser.worksheetPng.readUInt32BE(20)], [1398, 656]);
        assert.match(browser.last.svg, /polar-rings/);
        assert.match(browser.last.svg, />1 \(number\)<\/text>/);
        assert.match(browser.last.svg, />1 \(text\)<\/text>/);
        writeFileSync(evidence + "/worksheet-reply.json", JSON.stringify(fresh, null, 2));
        fake.sheets.set("occupied-polar", { id: "occupied-polar", name: "Polar occupied" });
        const first = plan.tables[0].bounds;
        const key = "occupied-polar:" + first.startRow + ":" + first.startColumn;
        fake.cells.set(key, { value: "Keep me", type: "String", formula: "Keep me", format: "General" });
        const target = { ...plan.target, destination: 0, worksheetName: "Polar occupied" };
        const occupiedPlan = { ...plan, target };
        const occupiedIntent = { ...intent, ...target, worksheetIdentity: "occupied-polar", targetIdentity: "occupied-polar" };
        const occupied = await writer.prepareOutput(occupiedPlan, occupiedIntent, pin.sourceToken, plots);
        assert.equal(occupied.code, "workbook.ok");
        assert.equal(occupied.state, 1);
        const beforeOverwrite = fake.state.mutations;
        assert.equal((await writer.execute(occupiedPlan, occupiedIntent, null)).code, "output.consent-stale");
        assert.equal(fake.state.mutations, beforeOverwrite);
        assert.equal(fake.cells.get(key).value, "Keep me");

        fake.state.setCell(4, 1, 50);
        assert.equal((await writer.checkSource(pin.sourceToken)).code, "user.document-changed");
        const mutations = fake.state.mutations;
        assert.equal((await writer.execute(plan, intent, null)).code, "output.consent-stale");
        assert.equal(fake.state.mutations, mutations);
        t.diagnostic(JSON.stringify({ refusal: refusal.code, before: before.plotDimensions, after: fresh.plotDimensions,
            tableOnly: tables.code, worksheetRasterMock: [1398, 656], simulatedMutations: mutations }));
    } finally { writer.dispose(); }
});

const exEvidence = process.env.BESH_1008_EX_EVIDENCE;
const sankeyEvidence = process.env.BESH_1009_EVIDENCE;

test("managed Sankey worksheet picture needs consent and fresh measured dimensions", { skip: !sankeyEvidence }, async t => {
    const prefix = process.env.BESH_1009_SK_EVIDENCE ? "/sk-" : "/";
    const original = JSON.parse(readFileSync(sankeyEvidence + prefix + "worksheet-default.json", "utf8"));
    const current = JSON.parse(readFileSync(sankeyEvidence + prefix + "worksheet-resized.json", "utf8"));
    const { plan, intent, plots, export: retained } = current;
    assert.equal(plots.length, 1);
    const plot = plots[0];
    assert.equal(retained.svg, plot.svg);
    assert.equal(plot.renderer, "office.png");
    const fake = pilotWorkbook();
    const browser = chartCanvas(true);
    Object.assign(fake.scope, browser.scope);
    fake.state.nativeCharts = true;
    const writer = createProductionWriter(fake.scope);
    try {
        const parts = [];
        for (let column = 1; column <= 5; column++) {
            const letter = String.fromCharCode(64 + column);
            const snapshot = { address: `${letter}7:${letter}8`, worksheetId: "sheet-1", worksheetName: "Input",
                addressDialect: 1, startRow: 7, startColumn: column, rowCount: 2, columnCount: 1,
                rows: [7, 8].map(row => {
                    fake.state.setCell(row, column, row + column);
                    return [{ kind: 1, numberValue: row + column, textValue: "", booleanValue: false, numberFormat: "General" }];
                }) };
            const lease = await writer.resolveReference(snapshot, null);
            assert.equal(lease.code, "workbook.ok");
            parts.push({ snapshot, handle: lease.handle });
        }
        fake.state.setCell(9, 5, 14);
        const shifted = { ...parts[4].snapshot, address: "E8:E9", startRow: 8,
            rows: [parts[4].snapshot.rows[1], [{ ...parts[4].snapshot.rows[1][0], numberValue: 14 }]] };
        const shiftedLease = await writer.resolveReference(shifted, null);
        assert.equal(shiftedLease.code, "workbook.ok");
        const trainingAreas = [...parts.slice(0, 4), { snapshot: shifted, handle: shiftedLease.handle }];
        assert.equal((await writer.pinLinearTrainingAreas(trainingAreas)).code, "workbook.ok");
        assert.equal((await writer.pinWorksheetPrefixes(trainingAreas)).code, "input.long-alignment");
        const pin = await writer.pinWorksheetPrefixes(parts);
        assert.equal(pin.code, "workbook.ok");
        assert.equal((await writer.checkSource(pin.sourceToken)).code, "workbook.ok");
        intent.workbookIdentity = original.intent.workbookIdentity = pin.sessionIdentity;
        const denied = [{ ...plot, allowStaticImage: false }];
        const refusal = await writer.prepareOutput(plan, plotIntent(intent, plan, denied, "pictures-off"), pin.sourceToken, denied);
        assert.equal(refusal.code, "output.rejected");
        assert.equal(browser.encodes, 0);
        const tableIntent = plotIntent(intent, plan, [], "tables-only");
        const tables = await writer.prepareOutput(plan, tableIntent, pin.sourceToken, []);
        assert.equal(tables.code, "workbook.ok");
        assert.equal(tables.chartRoutes, undefined);
        assert.equal(fake.state.mutations, 0);
        const before = await writer.prepareOutput(original.plan, original.intent, pin.sourceToken, original.plots);
        assert.equal(before.code, "workbook.ok");
        assert.deepEqual(before.plotDimensions, [{ width: 759.75, height: 459.75 }]);
        const resized = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(resized.code, "workbook.ok");
        assert.deepEqual(resized.plotDimensions, [{ width: 699, height: 327.75 }]);
        assert.deepEqual(resized.chartRoutes, { [plot.artifactId]: "office.png" });
        assert.deepEqual(resized.chartSeriesSources ?? {}, {});
        assert.equal((await writer.execute(original.plan, original.intent, null)).code, "output.consent-stale");
        assert.equal(fake.state.mutations, 0);
        const fresh = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(fresh.code, "workbook.ok");
        assert.notEqual(fresh.observationIdentity, resized.observationIdentity);
        assert.equal(fake.state.mutations, 0);
        assert.equal((await writer.execute(plan, intent, null)).code, "output.completed");
        assert.equal(fake.images.length, 1);
        assert.deepEqual([fake.images[0].width, fake.images[0].height], [699, 327.75]);
        assert.deepEqual([browser.worksheetPng.readUInt32BE(16), browser.worksheetPng.readUInt32BE(20)], [1398, 656]);
        assert.match(browser.last.svg, /sankey-ribbon/);
        if (prefix === "/sk-") {
            const band = /data-value="8" d="([^"]+)"/.exec(browser.last.svg)[1];
            assert.equal(band.split(" ").filter(t => t === "C").length, 6);
        }
        t.diagnostic(JSON.stringify({ refusal: refusal.code, before: before.plotDimensions, after: fresh.plotDimensions,
            tableOnly: tables.code, worksheetRaster: [1398, 656], simulatedMutations: fake.state.mutations }));
        writeFileSync(sankeyEvidence + "/worksheet-reply.json", JSON.stringify(fresh, null, 2));
        writeFileSync(sankeyEvidence + "/worksheet-canvas-mock.png", browser.worksheetPng);
        const nextTarget = { ...plan, target: { ...plan.target, worksheetName: "Sankey tables only" } };
        const nextIntent = { ...tableIntent, worksheetName: nextTarget.target.worksheetName };
        const tablesOnly = await writer.prepareOutput(nextTarget, nextIntent, pin.sourceToken, []);
        assert.equal(tablesOnly.code, "workbook.ok");
        assert.equal((await writer.execute(nextTarget, nextIntent, null)).code, "output.completed");
        assert.equal(fake.images.length, 1);
        if (prefix === "/sk-") {
            fake.sheets.set("overwrite", { id: "overwrite", name: "Overwrite" });
            const first = plan.tables[0].bounds;
            const key = "overwrite:" + first.startRow + ":" + first.startColumn;
            fake.cells.set(key, { value: "Keep me", type: "String", formula: "Keep me", format: "General" });
            const existing = { ...plan, target: { ...plan.target, destination: 0, worksheetName: "Overwrite" } };
            const target = { ...intent, ...existing.target, worksheetIdentity: "overwrite", targetIdentity: "occupied-sankey" };
            const mutations = fake.state.mutations;
            const occupied = await writer.prepareOutput(existing, target, pin.sourceToken, plots);
            assert.equal(occupied.code, "workbook.ok");
            assert.equal(occupied.state, 1);
            assert.equal((await makeChartFile(browser.scope, retained, "svg", 1, new AbortController().signal)).blob.type, "image/svg+xml");
            assert.equal((await writer.execute(existing, target, null)).code, "output.consent-stale");
            assert.equal(fake.state.mutations, mutations);
            assert.equal(fake.cells.get(key).value, "Keep me");
        }
        fake.state.setCell(8, 5, 999);
        assert.equal((await writer.checkSource(pin.sourceToken)).code, "user.document-changed");
    } finally { await writer.dispose(); }
});

function reviewedRequest(name) {
    const bytes = exEvidence ? readFileSync(exEvidence + "/" + name + ".json")
        : gunzipSync(readFileSync(new URL("./" + name + ".json.gz", import.meta.url)));
    return JSON.parse(bytes.toString("utf8"));
}

function plotIntent(intent, plan, plots, id) {
    return { ...intent, targetIdentity: id,
        regions: [...plan.tables, ...plots].map(item => ({ artifactId: item.artifactId, bounds: item.bounds, mayMutate: true })),
        guards: plots.map(plot => plot.bounds) };
}

test("production writer prepares the retained Love picture only with consent", async t => {
    const { plan, intent, plots, export: retained } = reviewedRequest("love-request");
    const a = plots.find(plot => plot.artifactId === "psm-love");
    const b = plots.find(plot => plot.artifactId === "psm-score-distribution");
    assert.equal(a.svg, retained.svg);
    const fake = pilotWorkbook();
    const browser = chartCanvas(true);
    Object.assign(fake.scope, browser.scope);
    fake.state.nativeCharts = true;
    const writer = createProductionWriter(fake.scope);
    try {
        const pin = await writer.pinSource(fake.state.snapshot());
        intent.workbookIdentity = pin.sessionIdentity;
        // A download can proceed without changing the refusal or workbook state.
        const denied = [{ ...a, allowStaticImage: false }, { ...b, allowStaticImage: false }];
        const refusal = await writer.prepareOutput(plan, plotIntent(intent, plan, denied, "pictures-off"), pin.sourceToken, denied);
        assert.equal(refusal.code, "output.rejected");
        assert.equal(refusal.chartArtifactId, undefined);
        assert.equal(browser.encodes, 0);
        const nativeOnly = [denied[1]];
        const nativeIntent = plotIntent(intent, plan, nativeOnly, "editable-only");
        const editable = await writer.prepareOutput(plan, nativeIntent, pin.sourceToken, nativeOnly);
        assert.equal(editable.code, "workbook.ok");
        assert.deepEqual(editable.chartRoutes, { [b.artifactId]: "office.xy" });
        assert.equal(browser.encodes, 0);
        const firstDownload = await Promise.allSettled([makeChartFile(browser.scope, retained, "svg", 1, new AbortController().signal)]);
        assert.equal(fake.state.mutations, 0);
        const tableIntent = plotIntent(intent, plan, [], "tables-only");
        const tables = await writer.prepareOutput(plan, tableIntent, pin.sourceToken, []);
        assert.equal(tables.code, "workbook.ok");
        assert.equal(tables.chartRoutes, undefined);
        assert.equal(fake.state.mutations, 0);
        const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        t.diagnostic(JSON.stringify({ refusal, tables: tables.code, permitted: inspection.code, download: firstDownload[0].status }));
        assert.equal(inspection.code, "workbook.ok");
        assert.equal(firstDownload[0].status, "fulfilled");
        assert.deepEqual(inspection.chartRoutes, { [a.artifactId]: "office.png", [b.artifactId]: "office.xy" });
        const picture = inspection.plotDimensions[plots.indexOf(a)];
        assert.deepEqual(picture, { width: 675, height: 390 });
        assert.deepEqual([browser.last.width, browser.last.height], [1350, 780]);
        assert.match(browser.last.svg, /data-row="1"/);
        assert.deepEqual([browser.worksheetPng.readUInt32BE(16), browser.worksheetPng.readUInt32BE(20)], [1350, 780]);
        assert.equal(fake.state.mutations, 0);
        assert.equal((await writer.execute(plan, tableIntent, null)).code, "output.consent-stale");
        assert.equal(fake.state.mutations, 0);
        const fresh = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(fresh.code, "workbook.ok");
        assert.notEqual(fresh.observationIdentity, inspection.observationIdentity);
        assert.equal((await writer.execute(plan, intent, null)).code, "output.completed");
        assert.equal(fake.images.length, 1);
        assert.deepEqual([fake.images[0].width, fake.images[0].height], [675, 390]);
        const chart = fake.charts[0];
        const series = inspection.chartSeriesSources[b.artifactId].series;
        assert.equal(chart.series.items.length, series.length);
        for (const [index, actual] of chart.series.items.entries()) {
            const { x, y } = series[index];
            assert.match(actual.xRange.address, new RegExp("[A-Z]+" + x.startRow + ":[A-Z]+" + x.endRow + "$"));
            assert.match(actual.yRange.address, new RegExp("[A-Z]+" + y.startRow + ":[A-Z]+" + y.endRow + "$"));
        }
        t.diagnostic(JSON.stringify({ worksheetRaster: [1350, 780], picture, routes: inspection.chartRoutes, series, mutations: fake.state.mutations }));
        if (exEvidence) {
            writeFileSync(exEvidence + "/love-worksheet-reply.json", JSON.stringify(inspection, null, 2));
            writeFileSync(exEvidence + "/love-worksheet-canvas-mock.png", browser.worksheetPng);
        }

        // Set up an existing sheet with a deliberately occupied report cell. Preparing a download
        // does not satisfy the overwrite confirmation even when worksheet pictures are permitted.
        fake.sheets.set("overwrite", { id: "overwrite", name: "Overwrite" });
        const firstCell = plan.tables[0].bounds;
        fake.cells.set("overwrite:" + firstCell.startRow + ":" + firstCell.startColumn,
            { value: "Keep me", type: "String", formula: "Keep me", format: "General" });
        const existing = { ...plan, target: { ...plan.target, destination: 0, worksheetName: "Overwrite" } };
        const target = { ...intent, ...existing.target, worksheetIdentity: "overwrite", targetIdentity: "occupied" };
        const mutations = fake.state.mutations;
        const occupied = await writer.prepareOutput(existing, target, pin.sourceToken, plots);
        assert.equal(occupied.code, "workbook.ok");
        assert.equal(occupied.state, 1);
        assert.equal((await makeChartFile(browser.scope, retained, "svg", 1, new AbortController().signal)).blob.type, "image/svg+xml");
        assert.equal((await writer.execute(existing, target, null)).code, "output.consent-stale");
        assert.equal(fake.state.mutations, mutations);
        assert.equal(fake.cells.get("overwrite:" + firstCell.startRow + ":" + firstCell.startColumn).value, "Keep me");
    } finally { await writer.dispose(); }
});

test("Below identifies the oversized artifact in either order and preserves the smaller chart", async t => {
    const { plan, intent, plots } = reviewedRequest("placement-request");
    const a = plots.find(plot => plot.artifactId === "psm-love");
    const b = plots.find(plot => plot.artifactId === "psm-score-distribution");
    assert.deepEqual([a.width, a.height, b.width, b.height], [4000, 600, 640, 360]);
    assert.ok(plots.every(plot => plot.exactSize && plot.placement === 2));
    assert.ok(plan.tables.length >= 2);
    const fake = pilotWorkbook();
    fake.state.columnWidth = 42;
    fake.state.rowHeight = 14;
    fake.state.nativeCharts = true;
    Object.assign(fake.scope, chartCanvas().scope);
    const writer = createProductionWriter(fake.scope);
    try {
        const pin = await writer.pinSource(fake.state.snapshot());
        intent.workbookIdentity = pin.sessionIdentity;
        const inspect = (selected, id) => writer.prepareOutput(plan, plotIntent(intent, plan, selected, id), pin.sourceToken, selected);
        const onlyA = await inspect([a], "only-a");
        const onlyB = await inspect([b], "only-b");
        const oversizedFirst = await inspect([a, b], "oversized-first");
        const stale = await writer.execute(plan, plotIntent(intent, plan, [b], "only-b"), null);
        const oversizedLast = await inspect([b, a], "oversized-last");
        const survivor = await inspect([b], "survivor");
        const transcript = { onlyA, onlyB, oversizedFirst, oversizedLast, survivor };
        if (exEvidence) writeFileSync(exEvidence + "/placement-replies.json", JSON.stringify(transcript, null, 2));
        t.diagnostic(JSON.stringify({ onlyA, onlyB: onlyB.code, oversizedFirst, oversizedLast, stale: stale.code }));
        for (const refusal of [onlyA, oversizedFirst, oversizedLast])
            assert.deepEqual(refusal, { code: "output.chart-placement-unavailable", chartArtifactId: a.artifactId });
        assert.equal(stale.code, "output.consent-stale");
        assert.equal(fake.state.mutations, 0);
        assert.deepEqual(onlyB.plotDimensions, [{ width: 480, height: 270 }]);
        const firstRow = Math.max(...plan.tables.map(table => table.bounds.endRow)) + 1;
        const lastRow = firstRow + 20;
        const firstColumn = plan.target.startColumn;
        assert.deepEqual(survivor.plotBounds, [bounds(firstRow, firstColumn, lastRow, firstColumn + 11)]);
        assert.equal(survivor.code, "workbook.ok");
        assert.deepEqual(survivor.chartRoutes, { [b.artifactId]: "office.xy" });
        assert.deepEqual(survivor.plotDimensions, [{ width: 480, height: 270 }]);
        const series = survivor.chartSeriesSources[b.artifactId].series;
        const count = b.scatter.series[0].x.length;
        assert.deepEqual(series[0].x, bounds(lastRow + 3, 10, lastRow + 2 + count, 10));
        assert.deepEqual(series[0].y, bounds(lastRow + 3, 11, lastRow + 2 + count, 11));
        const done = await writer.execute(plan, plotIntent(intent, plan, [b], "survivor"), null);
        assert.equal(done.code, "output.completed");
        assert.deepEqual(done.confirmedWrittenIds, [...plan.tables.map(table => table.artifactId), b.artifactId]);
        assert.equal(fake.images.length, 0);
        assert.equal(fake.charts.length, 1);
        const chart = fake.charts[0];
        assert.deepEqual([chart.left, chart.top, chart.width, chart.height], [378, (firstRow - 1) * 14 + 12, 480, 270]);
        assert.equal(chart.series.items[0].xRange.address, "'Input'!J" + (lastRow + 3) + ":J" + (lastRow + 2 + count));
        assert.equal(chart.series.items[0].yRange.address, "'Input'!K" + (lastRow + 3) + ":K" + (lastRow + 2 + count));
        t.diagnostic(JSON.stringify({ widthLimit: 2688, anchors: [chart.left, chart.top, chart.width, chart.height],
            written: done.confirmedWrittenIds, series, mutations: fake.state.mutations }));
    } finally { await writer.dispose(); }
});

test("Auto tries both measured lanes before omission and whole lane failure has no artifact", async () => {
    const x = await setup({ viewport: { left: 0, right: 700 }, native: true });
    const [first, second] = x.plots;
    const size = (plot, width, height) => {
        plot.svg = plot.svg.replace("0 0 " + plot.width + " " + plot.height, "0 0 " + width + " " + height);
        Object.assign(plot, { width, height, exactSize: true, reviewRoute: true, allowStaticImage: true });
    };
    try {
        // Right starts at 192pt and can fit the first 480pt chart but not the second at 600pt.
        size(first, 640, 360);
        size(second, 800, 360);
        x.scope.DOMParser = class {};
        x.scope.Image = class {};
        x.scope.document = { createElement: () => ({ getContext: () => ({}) }) };
        const alternate = await x.inspect();
        assert.equal(alternate.code, "workbook.ok");
        assert.ok(alternate.plotBounds.every(plot => plot.startColumn === 2));
        assert.deepEqual(alternate.plotDimensions, [{ width: 480, height: 270 }, { width: 600, height: 270 }]);

        // Below now collides on the first chart; Right has the longer safe prefix.
        x.state.sheetId = "existing";
        x.state.setCell(7, 2, "Unrelated");
        x.state.sheetId = "sheet-1";
        assert.deepEqual(await x.inspect(), { code: "output.chart-placement-unavailable", chartArtifactId: second.artifactId });
        x.cells.remove("existing", 7, 2);

        for (const plot of x.plots) plot.placement = 2;
        for (let row = 7; row < 7 + 168; row++) x.state.rowHeights.set(row, 0);
        assert.deepEqual(await x.inspect(), { code: "output.chart-placement-unavailable" });
        x.state.rowHeights.clear();
        // Keep 40 visible rows (600pt). The second drawing exhausts them after the first.
        for (let row = 47; row < 7 + 168; row++) x.state.rowHeights.set(row, 0);
        size(second, 800, 600);
        assert.deepEqual(await x.inspect(), { code: "output.chart-placement-unavailable", chartArtifactId: second.artifactId });
        assert.equal(x.state.mutations, 0);
    } finally { await x.writer.dispose(); }
});

test("managed Dumbbell worksheet series remain range linked through helper edits",
    { skip: !process.env.BESH_1012_EVIDENCE }, async t => {
    const evidence = process.env.BESH_1012_EVIDENCE;
    const { plan, intent, plots } = JSON.parse(readFileSync(evidence + "/dumbbell-native-worksheet.json", "utf8"));
    const [plot] = plots;
    const id = "plot-dumbbell-plot";
    assert.equal(plot.artifactId, id);
    assert.equal(plot.renderer, "office.xy");
    assert.equal(plot.scatter.hideY, true);
    assert.equal(plot.allowStaticImage, false);
    const fake = pilotWorkbook();
    fake.state.nativeCharts = true;
    const writer = createProductionWriter(fake.scope);
    try {
        const pin = await writer.pinSource(fake.state.snapshot());
        intent.workbookIdentity = pin.sessionIdentity;
        const misaligned = structuredClone(plots);
        misaligned[0].scatter.series.find(series => series.seriesId === "connector-12").x[0] = 2;
        const refusal = await writer.prepareOutput(plan, plotIntent(intent, plan, misaligned, "mismatched-endpoint"),
            pin.sourceToken, misaligned);
        assert.equal(refusal.code, "output.chart-backing-unavailable");
        assert.equal(refusal.chartArtifactId, id);
        assert.equal(fake.state.mutations, 0);

        const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(inspection.code, "workbook.ok");
        assert.deepEqual(inspection.chartRoutes, { [id]: "office.xy" });
        assert.deepEqual(inspection.plotDimensions, [{ width: 699, height: 327.75 }]);
        const proposed = inspection.chartSeriesSources[id];
        assert.equal(proposed.kind, "helpers");
        assert.equal(proposed.series.length, 5);
        assert.equal(fake.state.mutations, 0);
        const written = await writer.execute(plan, intent, null);
        assert.equal(written.code, "output.completed");
        assert.deepEqual(written.confirmedWrittenIds, [...plan.tables.map(table => table.artifactId), id]);
        assert.equal(fake.images.length, 0);
        assert.equal(fake.charts.length, 1);
        const [chart] = fake.charts;
        const chartSeries = chart.series.items;
        assert.equal(chart.axes.valueAxis.visible, false);
        assert.equal(chart.axes.categoryAxis.majorGridlines.visible, true);
        assert.equal(chart.axes.valueAxis.majorGridlines.visible, false);
        assert.deepEqual(chartSeries.map(series => series.chartType),
            ["XYScatterLinesNoMarkers", "XYScatterLinesNoMarkers", "XYScatter", "XYScatter", "XYScatter"]);
        const workbook = { ...fake, plan };
        const read = () => Promise.all(chartSeries.map(async series => ({
            x: await boundValues(workbook, series, "x"), y: await boundValues(workbook, series, "y")
        })));
        const expected = [
            { x: [2, 5], y: [2, 2] }, { x: [5, 2], y: [1, 1] }, { x: [2.5, 3, 4], y: [2, 1, 2] },
            { x: [2, 5], y: [2, 1] }, { x: [5, 2], y: [2, 1] }
        ];
        const initial = await read();
        assert.deepEqual(initial, expected);
        const canonical = chartSeries[3].xRange;
        const connector = chartSeries[1].xRange;
        const canonicalRow = canonical.rowIndex + 2;
        const canonicalColumn = canonical.columnIndex + 1;
        const letter = /!([A-Z]+)\d+:/.exec(canonical.address)[1];
        const connectorCell = fake.cells.get(chart.sheetId + ":" + (connector.rowIndex + 1) + ":" + (connector.columnIndex + 1));
        assert.equal(connectorCell.formula, "=$" + letter + "$" + canonicalRow);
        fake.state.sheetId = chart.sheetId;
        fake.state.setCell(canonicalRow, canonicalColumn, 4.25, "Double");
        const changed = await read();
        const expectedEdit = structuredClone(expected);
        expectedEdit[1].x[0] = expectedEdit[3].x[1] = 4.25;
        assert.deepEqual(changed, expectedEdit);
        fake.state.setCell(canonicalRow, canonicalColumn, 5, "Double");
        const restored = await read();
        assert.deepEqual(restored, expected);
        const linkEvidence = { chartSeriesSources: proposed, dimensionsPt: inspection.plotDimensions,
            badConnectorRefusal: refusal.code, markerX: canonical.address, connectorX: connector.address,
            formula: connectorCell.formula, initial, changed, restored };
        writeFileSync(evidence + "/dumbbell-native-binding-readback.json", JSON.stringify(linkEvidence, null, 2));
        t.diagnostic(JSON.stringify(linkEvidence));
    } finally { await writer.dispose(); }
});

test("managed Jitter keeps editable scatter coordinates and a keyed legend without text labels", async t => {
    const evidence = process.env.BESH_JITTER_EVIDENCE;
    assert.ok(evidence, "The focused managed Debug test supplies this payload.");
    const { plan, intent, plots } = JSON.parse(readFileSync(evidence + "/jitter-native-worksheet.json", "utf8"));
    const [plot] = plots;
    const fake = pilotWorkbook();
    fake.state.nativeCharts = true;
    fake.state.chartTextLabels = false;
    fake.state.expectChartSeed = true;
    fake.state.setCell(2, 1, 123, "Double");
    const writer = createProductionWriter(fake.scope);
    try {
        const pin = await writer.pinSource(fake.state.snapshot());
        intent.workbookIdentity = pin.sessionIdentity;
        assert.equal(plot.scatter.helperPositions, 0);
        plot.helperAllowance = 0;
        const mismatch = structuredClone(plots);
        mismatch[0].scatter.series[1].y[0] = 10.1;
        const before = fake.state.mutations;
        const refused = await writer.prepareOutput(plan, plotIntent(intent, plan, mismatch, "jitter-wrong-cell"), pin.sourceToken, mismatch);
        assert.equal(refused.code, "output.chart-backing-unavailable");
        assert.equal(fake.state.mutations, before);
        const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(inspection.code, "workbook.ok");
        assert.deepEqual(inspection.chartRoutes, { [plot.artifactId]: "office.xy" });
        assert.deepEqual(inspection.plotDimensions, [{ width: 540, height: 330 }]);
        const links = inspection.chartSeriesSources[plot.artifactId];
        const audit = plan.tables.find(table => table.artifactId === "jitter-plot-points").bounds;
        assert.equal(links.kind, "report");
        assert.equal(links.helperBounds, null);
        const first = audit.startRow + 1, x = audit.startColumn + 4, y = x + 1;
        assert.deepEqual(links.series, [
            { x: bounds(first, x, first + 3, x), y: bounds(first, y, first + 3, y), tableArtifactId: "jitter-plot-points" },
            { x: bounds(first + 4, x, first + 4, x), y: bounds(first + 4, y, first + 4, y), tableArtifactId: "jitter-plot-points" }
        ]);
        assert.equal(fake.state.mutations, before);
        const written = await writer.execute(plan, intent, null);
        assert.equal(written.code, "output.completed");
        const [chart] = fake.charts;
        assert.equal(fake.charts.length, 1);
        assert.equal(fake.images.length, 0);
        assert.equal(chart.chartType, "XYScatter");
        assert.equal(chart.legend.visible, true);
        const axis = chart.axes.categoryAxis;
        assert.deepEqual([axis.minimum, axis.maximum, axis.majorUnit, axis.tickLabelPosition, axis.numberFormat],
            [0, 3, 1, "Low", '[<1]"";[>2]"";0']);
        assert.deepEqual(chart.series.items.map(series => series.name), ["1 | First", "2 | =SUM(1,2)"]);
        assert.ok(chart.series.items.every(series => series.chartType === "XYScatter" && series.markerStyle === "Circle" &&
            series.markerSize === 7 && series.markerForegroundColor === "#242424" && series.format.line.lineStyle === "None" &&
            series.smooth === false && !series.hasDataLabels && series.labels.size === 0));
        const read = () => Promise.all(chart.series.items.map(async series => ({
            x: await boundValues({ ...fake, plan }, series, "x"), y: await boundValues({ ...fake, plan }, series, "y")
        })));
        const expected = [{ x: [.7, 1.3, 1, 1], y: [10, 10, 20, 30] }, { x: [2], y: [10] }];
        assert.deepEqual(await read(), expected);
        fake.state.sheetId = chart.sheetId;
        fake.state.setCell(first + 4, y, 11, "Double");
        const edited = await read();
        assert.deepEqual(edited, [expected[0], { x: [2], y: [11] }]);
        fake.state.setCell(first + 4, y, 10, "Double");
        assert.deepEqual(await read(), expected);
        assert.equal(fake.cells.get("sheet-1:2:1").value, 123);
        const types = chart.series.items.map(series => ({
            kind: series.chartType, x: series.xRange.address, y: series.yRange.address, name: series.name
        }));
        const proof = { dimensions: inspection.plotDimensions, links, series: types, expected, edited, restored: await read(),
            refused: refused.code };
        writeFileSync(evidence + "/office-native-ranges.json", JSON.stringify(proof, null, 2));
        t.diagnostic(JSON.stringify(proof));
    } finally { await writer.dispose(); }
});

test("managed Jitter refuses denied destination and stale source confirmations before writing", async t => {
    const evidence = process.env.BESH_JITTER_EVIDENCE;
    assert.ok(evidence, "The focused managed Debug test supplies this payload.");
    const fixture = JSON.parse(readFileSync(evidence + "/jitter-native-worksheet.json", "utf8"));
    const codes = {};
    for (const change of ["denied", "stale"]) {
        const { plan, intent, plots } = structuredClone(fixture);
        const fake = pilotWorkbook();
        fake.state.nativeCharts = true;
        const writer = createProductionWriter(fake.scope);
        try {
            const pin = await writer.pinSource(fake.state.snapshot());
            intent.workbookIdentity = pin.sessionIdentity;
            const occupied = "occupied-jitter";
            if (change === "denied") {
                fake.sheets.set(occupied, { id: occupied, name: "Jitter output" });
                const first = plan.tables[0].bounds;
                fake.cells.set(`${occupied}:${first.startRow}:${first.startColumn}`,
                    { value: "Keep me", formula: "Keep me", format: "General", type: "String" });
                plan.target = { ...plan.target, destination: 0, worksheetName: "Jitter output" };
                Object.assign(intent, plan.target, { worksheetIdentity: occupied });
            }
            const inspected = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
            assert.equal(inspected.code, "workbook.ok");
            assert.equal(inspected.state, change === "denied" ? 1 : 0);
            let result;
            if (change === "denied") {
                result = await writer.execute(plan, intent, { inspection: inspected, approved: false });
                assert.equal(result.state, 1);
            } else {
                fake.state.setCell(2, 1, 123, "Double");
                result = await writer.execute(plan, intent, null);
                assert.equal(result.code, "output.consent-stale");
            }
            assert.equal(fake.state.mutations, 0);
            assert.equal(fake.state.added, 0);
            assert.equal(fake.charts.length, 0);
            assert.equal(fake.images.length, 0);
            codes[change] = result.code;
        } finally { await writer.dispose(); }
    }
    writeFileSync(evidence + "/office-native-refusals.json", JSON.stringify(codes, null, 2));
    t.diagnostic(JSON.stringify(codes));
});

test("JP2 Jitter publishes the native group map when its picture cannot fit", async t => {
    const directory = process.env.BESH_JITTER_EVIDENCE;
    assert.ok(directory, "Use current managed Debug evidence from the refused preview.");
    const { plan, intent, plots } = JSON.parse(readFileSync(directory + "/jp2-small-native.json", "utf8"));
    const [plot] = plots;
    assert.equal(plot.renderer, "office.xy");
    assert.equal(plot.svg, "");
    assert.equal(plot.allowStaticImage, false);
    assert.deepEqual([plot.width, plot.height], [420, 224]);
    const fake = pilotWorkbook();
    fake.state.nativeCharts = true;
    fake.state.chartTextLabels = false;
    const writer = createProductionWriter(fake.scope);
    try {
        const pin = await writer.pinSource(fake.state.snapshot());
        intent.workbookIdentity = pin.sessionIdentity;
        const prepared = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(prepared.code, "workbook.ok");
        assert.deepEqual(prepared.plotDimensions, [{ width: 315, height: 168 }]);
        const links = prepared.chartSeriesSources[plot.artifactId];
        assert.equal(links.kind, "report");
        assert.equal(links.helperBounds, null);
        assert.equal(links.series.length, 20);
        assert.equal(fake.state.mutations, 0);
        const written = await writer.execute(plan, intent, null);
        assert.equal(written.code, "output.completed");
        const [chart] = fake.charts;
        assert.equal(fake.charts.length, 1);
        assert.equal(fake.images.length, 0);
        assert.equal(chart.chartType, "XYScatter");
        assert.equal(chart.legend.visible, true);
        const yAxis = chart.axes.valueAxis;
        assert.deepEqual([yAxis.minimum, yAxis.maximum, yAxis.majorUnit, yAxis.numberFormat], [0, 21, 1, '[<1]"";[>20]"";0']);
        const series = [];
        for (const [index, item] of chart.series.items.entries()) {
            const group = index + 1;
            assert.equal(item.name, `${group} | Treatment group ${String(group).padStart(2, "0")}`);
            assert.equal(item.markerSize, 12);
            assert.equal(item.markerStyle, "Circle");
            assert.equal(item.chartType, "XYScatter");
            assert.deepEqual(await boundValues({ ...fake, plan }, item, "x"), [group]);
            assert.deepEqual(await boundValues({ ...fake, plan }, item, "y"), [group]);
            series.push({ group, name: item.name, markerPoints: item.markerSize, x: item.xRange.address, y: item.yRange.address });
        }
        assert.equal(series.length, 20);
        writeFileSync(directory + "/jp2-native-worksheet-readback.json", JSON.stringify({
            dimensions: prepared.plotDimensions, links, series
        }, null, 2));
        t.diagnostic("Verified 20 singleton report links and 12 pt native markers from a retained fit refusal.");
    } finally { await writer.dispose(); }
});

test("PC8 native Shepard publication verifies the complete large pair table and compact backing", async () => {
    const x = await setup({ destination: 1, native: true });
    const table = x.plan.tables[0];
    table.artifactId = "pcoa-summary";
    const pairs = 4950, pairTable = { ...table, artifactId: "pcoa-pairs", bounds: bounds(11, 2, 4962, 7),
        rowCount: pairs + 2, columnCount: 6, tableOrdinal: 1, documentIndex: 1,
        cells: Array.from({ length: pairs + 2 }, (_, row) => Array.from({ length: 6 }, (_, column) => ({
            ...cell, row, column, value: { ...cell.value, numberValue: (row + column) % 70 }
        }))).flat() };
    x.plan.tables.push(pairTable);
    x.plan.artifactCount = x.plan.sourceTableCount = x.plan.tableCount = 2;
    x.plan.usedBounds = bounds(6, 2, 4962, 7);
    const effective = Array.from({ length: pairs }, (_, i) => (i + 5) % 70);
    const fitted = Array.from({ length: pairs }, (_, i) => (i + 6) % 70);
    const plot = Object.assign(x.plots[0], {
        artifactId: "pcoa-shepard", placement: 2, artifactScoped: true, reviewRoute: true, allowStaticImage: false,
        bounds: bounds(4966, 2, 4992, 17), helperAllowance: 9909,
        scatter: { ...scatter, xMinimum: 0, xMaximum: 70, yMinimum: 0, yMaximum: 70, helperPositions: 9910,
            series: [{ ...pointSeries, x: effective, y: fitted }, { ...referenceSeries, x: [0, 70], y: [0, 70] }] }
    });
    x.plots.splice(1);
    x.intent.regions = [...x.plan.tables, plot].map(({ artifactId, bounds }) => ({ artifactId, bounds, mayMutate: true }));
    x.intent.guards = [plot.bounds];
    const short = await x.inspect();
    assert.equal(short.code, "output.chart-helper-budget");
    assert.equal(x.state.mutations, 0);
    plot.helperAllowance = 9910;
    const ready = await x.inspect();
    assert.equal(ready.code, "workbook.ok");
    assert.equal(ready.chartRoutes[plot.artifactId], "office.xy");
    const backing = ready.chartDataBounds[0];
    assert.equal((backing.endRow - backing.startRow + 1) * (backing.endColumn - backing.startColumn + 1), 9910);
    const sources = ready.chartSeriesSources[plot.artifactId].series;
    assert.equal(sources[0].x.endRow - sources[0].x.startRow + 1, pairs);
    assert.equal(sources[1].y.endRow - sources[1].y.startRow + 1, 2);
    const result = await x.writer.execute(x.plan, x.intent, null);
    assert.equal(result.code, "output.completed");
    assert.deepEqual(result.confirmedWrittenIds, ["pcoa-summary", "pcoa-pairs", "pcoa-shepard"]);
    assert.equal(x.charts.length, 1);
    assert.equal(x.charts[0].series.items.length, 2);
    await x.writer.dispose();
});
