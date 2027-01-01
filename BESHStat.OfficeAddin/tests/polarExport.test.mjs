import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { spawnSync } from "node:child_process";
import { inflateSync } from "node:zlib";
import { chartCanvas } from "./helpers/chartCanvas.mjs";
import { makeChartFile } from "../wwwroot/js/chartExport.mjs";
import { readStaticPlotSvg } from "../wwwroot/js/worksheetPlotImages.mjs";

test("managed Polar circle survives SVG validation and PNG and PDF export", { skip: !process.env.BESH_1010_EVIDENCE }, async t => {
    const evidence = process.env.BESH_1010_EVIDENCE;
    assert.ok(evidence, "The focused managed Polar test supplies the retained scene.");
    const { export: plot } = JSON.parse(readFileSync(evidence + "/worksheet-resized.json", "utf8"));
    const { resizedMeasurement: { cx, cy, radius, legend } } = JSON.parse(readFileSync(evidence + "/measured-geometry.json", "utf8"));
    const paint = (svg, width, height) => {
        const { status, stderr, stdout, error } = spawnSync("powershell.exe",
            ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", evidence + "/polar-gdi-raster.ps1", width, height],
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
    assert.equal(root.querySelectorAll("*").filter(node => node.getAttribute("data-source") !== null).length, 7);
    for (const unsafe of [
        plot.svg.replace("<circle ", "<ellipse "),
        plot.svg.replace("<circle ", '<circle onclick="run()" '),
        plot.svg.replace(/ r="[^"]+"/, ' r="NaN"')
    ]) await assert.rejects(file("svg", 1, { ...plot, svg: unsafe }), /unsupported content/);
    assert.equal(browser.canvases, 0);

    const svg = await (await file("svg", 1)).blob.text();
    assert.match(svg, /viewBox="0 0 932 437"[^>]+width="932" height="437"/);
    assert.deepEqual(legend.map(label => label.value), ["1 (number)", "1 (text)"]);
    for (const label of legend) assert.ok(svg.includes(">" + label.value + "</text>"));
    const png = Buffer.from(await (await file("png", 2)).blob.arrayBuffer());
    assert.deepEqual([png.readUInt32BE(16), png.readUInt32BE(20)], [1864, 874]);
    const scan = inflateSync(png.subarray(41, 41 + png.readUInt32BE(33)));
    const pngPixel = (x, y) => [...scan.subarray(y * (1864 * 3 + 1) + 1 + x * 3, y * (1864 * 3 + 1) + 4 + x * 3)];

    const pdf = Buffer.from(await (await file("pdf", 1)).blob.arrayBuffer());
    const ascii = pdf.toString("latin1");
    assert.match(ascii, /\/MediaBox \[0 0 735 363\.75\]/);
    assert.match(ascii, /699 0 0 327\.75 18 18 cm\n\/Chart Do/);
    const image = /\/Subtype \/Image [^>]+\/Width 932 \/Height 437 \/Length (\d+) >>\nstream\n/.exec(ascii);
    assert.ok(image);
    const start = image.index + image[0].length;
    const rgb = inflateSync(pdf.subarray(start, start + Number(image[1])));
    assert.equal(rgb.length, 932 * 437 * 3);
    const pdfPixel = (x, y) => [...rgb.subarray((y * 932 + x) * 3, (y * 932 + x) * 3 + 3)];

    const checks = [], legendWitnesses = [];
    for (const [density, pixel] of [[2, pngPixel], [1, pdfPixel]]) {
        const sample = (x, y) => pixel(Math.round(x * density), Math.round(y * density));
        assert.deepEqual(sample(0, 0), [255, 255, 255]);
        assert.deepEqual(sample(cx + radius, cy), [31, 119, 180]);
        assert.deepEqual(sample(cx, cy - radius / 2), [255, 127, 14]);
        assert.deepEqual(sample(cx, cy), [255, 127, 14]);
        for (const [i, label] of legend.entries()) {
            const rgb = i === 0 ? [31, 119, 180] : [255, 127, 14];
            assert.deepEqual(sample(label.x - 11, label.y - 4), rgb);
            let ink = 0;
            for (let y = Math.floor(density * (label.y - 12)); y <= density * (label.y + 2); y++)
                for (let x = Math.floor(density * label.x); x < density * (label.x + label.estimatedWidth); x++) {
                    const [r, g, b] = pixel(x, y);
                    if (r === g && g === b && r < 160) ink++;
                }
            assert.ok(ink > 12 * density, "raster contains ink across the legend caption region");
            legendWitnesses.push({ density, caption: label.value, markerRgb: rgb, ink });
        }
        // Four independent diagonal landmarks sample the outer ellipse away from spokes and marks.
        for (let i = 0; i < 4; i++) {
            const theta = Math.PI / 8 + i * Math.PI / 2;
            const x = Math.round(density * (cx + radius * Math.cos(theta)));
            const y = Math.round(density * (cy - radius * Math.sin(theta)));
            let ring;
            for (let j = -2; j <= 2 && !ring; j++)
                for (let k = -2; k <= 2 && !ring; k++) {
                    const p = pixel(x + k, y + j);
                    if (p[0] === p[1] && p[1] === p[2] && p[0] >= 215 && p[0] < 249) ring = [x + k, y + j, ...p];
                }
            assert.ok(ring, "ring must fall within two pixels per axis");
            checks.push({ density, predicted: [x, y], ring });
        }
    }
    const result = { adapter: "DOM and Canvas mocks backed by GDI+ geometry and raster", png: [1864, 874],
        pdf: [735, 363.75], image: [18, 18, 699, 327.75], centre: [cx, cy], radius, checks, legendWitnesses };
    t.diagnostic(JSON.stringify(result));
    writeFileSync(evidence + "/raster-landmarks.json", JSON.stringify(result, null, 2));
    writeFileSync(evidence + "/polar.svg", svg);
    writeFileSync(evidence + "/polar-2x.png", png);
    writeFileSync(evidence + "/polar-raster.pdf", pdf);
});
