import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import { inflateSync } from "node:zlib";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { readStaticPlotSvg } from "../wwwroot/js/worksheetPlotImages.mjs";
import { makeChartFile } from "../wwwroot/js/chartExport.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";
import { chartCanvas } from "./helpers/chartCanvas.mjs";

const evidence = process.env.BESH_1011_1015_EVIDENCE;
const fixture = file => JSON.parse(readFileSync(join(evidence, file), "utf8"));
const save = (file, value) => writeFileSync(join(evidence, file), JSON.stringify(value, null, 2));

const requestFor = (intent, plan, plots, id) => ({
    ...intent, planIdentity: id, regions: [...plan.tables, ...plots].map(item => ({
        artifactId: item.artifactId, bounds: item.bounds, mayMutate: true
    })), guards: plots.map(plot => plot.bounds)
});

function range(startColumn, columns, rows, values) {
    const letter = column => String.fromCharCode(64 + column);
    return {
        address: letter(startColumn) + "1:" + letter(startColumn + columns - 1) + rows,
        worksheetId: "sheet-1", worksheetName: "Input", addressDialect: 1,
        startRow: 1, startColumn, rowCount: rows, columnCount: columns,
        rows: values.slice(0, rows).map(row => row.slice(startColumn - 1, startColumn - 1 + columns).map(value =>
            typeof value === "number"
                ? { kind: 1, numberValue: value, textValue: "", booleanValue: false, numberFormat: "General" }
                : { kind: 2, numberValue: 0, textValue: value, booleanValue: false, numberFormat: "General" }))
    };
}

test("managed XYZ picture respects source tiles, exact consent and stale source", { skip: !evidence }, async t => {
    const initial = fixture("xyz-default-worksheet.json");
    const { plan, intent, plots, export: retained, source } = fixture("xyz-rotated-worksheet.json");
    const [plot] = plots;
    const fake = pilotWorkbook();
    const browser = chartCanvas(true);
    Object.assign(fake.scope, browser.scope);
    fake.state.nativeCharts = true;
    const writer = createProductionWriter(fake.scope);
    source.forEach((row, i) => row.forEach((value, j) => fake.state.setCell(i + 1, j + 1, value)));
    const parts = async (secondColumn, secondWidth) => {
        const first = await writer.resolveReference(range(1, 2, 5, source), null);
        const second = await writer.resolveReference(range(2, 2, 5, source), null);
        assert.equal(first.code, "workbook.ok");
        assert.equal(second.code, "workbook.ok");
        return [{ snapshot: range(1, 2, 5, source), handle: first.handle },
            { snapshot: range(secondColumn, secondWidth, 5, source), handle: second.handle }];
    };
    try {
        assert.equal((await writer.pinGraphicsSources(await parts(2, 2))).code, "input.invalid-reference");
        const pin = await writer.pinGraphicsSources(await parts(3, 1));
        assert.equal(pin.code, "workbook.ok");
        intent.workbookIdentity = initial.intent.workbookIdentity = pin.sessionIdentity;
        assert.equal(plot.renderer, "office.png");
        assert.equal(plot.scatter, null);
        assert.equal(plot.svg, retained.svg);
        const denied = [{ ...plot, allowStaticImage: false }];
        assert.equal((await writer.prepareOutput(plan, requestFor(intent, plan, denied, "pictures-off"),
            pin.sourceToken, denied)).code, "output.rejected");
        assert.equal(browser.encodes, 0);
        const tables = await writer.prepareOutput(plan, requestFor(intent, plan, [], "tables-only"), pin.sourceToken, []);
        assert.equal(tables.code, "workbook.ok");
        assert.equal(tables.chartRoutes, undefined);

        const prior = await writer.prepareOutput(initial.plan, initial.intent, pin.sourceToken, initial.plots);
        assert.equal(prior.code, "workbook.ok");
        const inspection = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(inspection.code, "workbook.ok");
        assert.deepEqual(inspection.plotDimensions, [{ width: 699, height: 327.75 }]);
        assert.deepEqual(inspection.chartRoutes, { [plot.artifactId]: "office.png" });
        assert.equal((await writer.execute(initial.plan, initial.intent, null)).code, "output.consent-stale");
        assert.equal(fake.state.mutations, 0);
        const fresh = await writer.prepareOutput(plan, intent, pin.sourceToken, plots);
        assert.equal(fresh.code, "workbook.ok");
        assert.equal((await writer.execute(plan, intent, null)).code, "output.completed");
        assert.deepEqual(fake.images.map(image => [image.width, image.height]), [[699, 327.75]]);
        assert.match(browser.last.svg, /xyz-view-state/);
        assert.doesNotMatch(browser.last.svg, /data-role="xyz-tick(?:-label)?-x"/);
        assert.match(browser.last.svg, /data-role="xyz-tick-label-y"/);
        assert.match(browser.last.svg, /data-role="xyz-tick-label-z"/);
        const mutations = fake.state.mutations;
        fake.state.setCell(3, 3, 87);
        assert.equal((await writer.checkSource(pin.sourceToken)).code, "user.document-changed");
        assert.equal((await writer.execute(plan, intent, null)).code, "output.consent-stale");
        assert.equal(fake.state.mutations, mutations);
        save("xyz-worksheet-reply.json", fresh);
        t.diagnostic(JSON.stringify({ worksheetPt: inspection.plotDimensions, nominalRaster: [1398, 656], staleMutations: 0 }));
    } finally { await writer.dispose(); }
});

test("managed XYZ view exports SVG, 2x PNG and margin-preserving raster PDF", { skip: !evidence }, async t => {
    const { export: plot } = fixture("xyz-rotated-worksheet.json");
    const paint = (svg, width, height) => {
        const { status, stderr, stdout, error } = spawnSync("powershell.exe",
            ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", join(evidence, "graphics-gdi-raster.ps1"), width, height],
            { input: Buffer.from(svg).toString("base64"), maxBuffer: width * height * 4 + 65536, timeout: 20000 });
        if (error) throw error;
        assert.equal(status, 0, stderr.toString());
        assert.equal(stdout.length, width * height * 4);
        for (let i = 0; i < stdout.length; i += 4) {
            const blue = stdout[i];
            stdout[i] = stdout[i + 2];
            stdout[i + 2] = blue;
        }
        return stdout;
    };
    const browser = chartCanvas(false, paint);
    const signal = new AbortController().signal;
    const file = (format, density, scene = plot) => makeChartFile(browser.scope, scene, format, density, signal);
    const root = readStaticPlotSvg(browser.scope, plot);
    assert.equal(root.getAttribute("viewBox"), "0 0 932 437");
    assert.ok(root.querySelectorAll("*").some(node => node.getAttribute("data-role") === "xyz-view-state"));
    for (const unsafe of [
        plot.svg.replace("<line ", '<line onclick="run()" '),
        plot.svg.replace(/ x1="[^"]+"/, ' x1="NaN"')
    ]) await assert.rejects(file("svg", 1, { ...plot, svg: unsafe }), /unsupported content/);

    const svg = await (await file("svg", 1)).blob.text();
    assert.match(svg, /viewBox="0 0 932 437"[^>]+width="932" height="437"/);
    const png = Buffer.from(await (await file("png", 2)).blob.arrayBuffer());
    assert.deepEqual([png.readUInt32BE(16), png.readUInt32BE(20)], [1864, 874]);
    const pdf = Buffer.from(await (await file("pdf", 1)).blob.arrayBuffer());
    const ascii = pdf.toString("latin1");
    assert.match(ascii, /\/MediaBox \[0 0 735 363\.75\]/);
    assert.match(ascii, /699 0 0 327\.75 18 18 cm\n\/Chart Do/);
    const image = /\/Subtype \/Image [^>]+\/Width 932 \/Height 437 \/Length (\d+) >>\nstream\n/.exec(ascii);
    assert.ok(image);
    const start = image.index + image[0].length;
    const pixels = inflateSync(pdf.subarray(start, start + Number(image[1])));
    assert.equal(pixels.length, 932 * 437 * 3);
    assert.deepEqual([...pixels.subarray(0, 3)], [255, 255, 255]);
    let colored = 0;
    for (let i = 0; i < pixels.length; i += 3)
        if (Math.max(pixels[i], pixels[i + 1], pixels[i + 2]) - Math.min(pixels[i], pixels[i + 1], pixels[i + 2]) > 50) colored++;
    assert.ok(colored > 10, "Colored marks survived raster export.");
    const receipt = { adapter: "DOM and Canvas mocks with GDI+ geometry and raster", png: [1864, 874],
        pdf: [735, 363.75], image: [18, 18, 699, 327.75], coloredPixels: colored };
    save("xyz-raster-landmarks.json", receipt);
    writeFileSync(join(evidence, "xyz-selected.svg"), svg);
    writeFileSync(join(evidence, "xyz-selected-2x.png"), png);
    writeFileSync(join(evidence, "xyz-selected-raster.pdf"), pdf);
    t.diagnostic(JSON.stringify(receipt));
});


test("each Phase 10 graphics SVG uses the shared portable export grammar", { skip: !evidence }, async t => {
    const scenes = [
        ["scatter-plot-matrix", "10.11/matrix-932x437.svg"],
        ["xyz-3d-scatterplot", "10.11/xyz-932x437.svg"],
        ["dumbbell-plot", "10.12/dumbbell-resized.svg", 1000, 500],
        ["ladder-plot", "10.12/ladder-resized.svg", 1000, 500],
        ["bullet-chart", "10.13/control-932x437.svg"],
        ["convex-hull-plot", "10.14/hull-932x437.svg"],
        ["kite-chart", "10.15/control-932x437.svg"]
    ];
    const browser = chartCanvas(false);
    const signal = new AbortController().signal;
    const checks = [];
    for (const [slug, path, width = 932, height = 437] of scenes) {
        const svg = readFileSync(join(evidence, path), "utf8");
        const plot = { artifactId: "plot-" + slug, caption: slug, description: "Retained production graphics scene",
            svg, width, height, sizeInPoints: false };
        const root = readStaticPlotSvg(browser.scope, plot);
        assert.equal(root.getAttribute("viewBox"), "0 0 " + width + " " + height, slug);
        const file = await makeChartFile(browser.scope, plot, "svg", 1, signal);
        const output = await file.blob.text();
        assert.ok(output.includes('width="' + width + '" height="' + height + '"'), slug);
        checks.push({ slug, source: path, bytes: Buffer.byteLength(output), elements: root.querySelectorAll("*").length });
    }
    assert.equal(browser.canvases, 0);
    save("seven-svg-exports.json", checks);
    t.diagnostic(JSON.stringify(checks));
});
