import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { gunzipSync, inflateSync } from "node:zlib";
import { chartCanvas } from "./helpers/chartCanvas.mjs";
import { sankeyPainter } from "./helpers/sankeyRaster.mjs";
import { readStaticPlotSvg, renderWorksheetPlot } from "../wwwroot/js/worksheetPlotImages.mjs";
import { createChartDownloads, makeChartFile } from "../wwwroot/js/chartExport.mjs";

const evidence = process.env.BESH_1008_EVIDENCE;
const correctionEvidence = process.env.BESH_1008_EX_EVIDENCE;
const sankeyEvidence = process.env.BESH_1009_EVIDENCE;
const sankeyCorrection = process.env.BESH_1009_SK_EVIDENCE;

test("managed Sankey ribbons survive validation and retained file export", { skip: !sankeyEvidence }, async t => {
    const { export: plot } = JSON.parse(readFileSync(sankeyEvidence + (sankeyCorrection ? "/sk-worksheet-resized.json" : "/worksheet-resized.json"), "utf8"));
    const paint = sankeyPainter();
    const edge = chartCanvas(false, paint);
    const file = (format, density, scene = plot) => makeChartFile(edge.scope, scene, format, density, new AbortController().signal);
    const root = readStaticPlotSvg(edge.scope, plot);
    const paths = root.querySelectorAll("*").filter(node => node.getAttribute("data-role") === "sankey-ribbon");
    assert.equal(paths.length, sankeyCorrection ? 3 : 7);
    const band = paths.find(path => path.getAttribute("data-value") === (sankeyCorrection ? "8" : "4")).getAttribute("d");
    const tokens = band.split(" ");
    assert.equal(tokens.filter(t => t === "C").length, sankeyCorrection ? 6 : 2);
    await assert.rejects(file("svg", 1, { ...plot, svg: plot.svg.replace(band, band.slice(0, -2)) }),
        /unsupported content/);
    await assert.rejects(file("svg", 1, { ...plot, svg: plot.svg.replace(band,
        band.replace(/^M \S+/, "M 99999")) }), /unsupported content/);
    if (sankeyCorrection) {
        const wrongJoin = [...tokens];
        wrongJoin[12] = String(Number(wrongJoin[12]) + 0.1);
        await assert.rejects(file("svg", 1, { ...plot, svg: plot.svg.replace(band, wrongJoin.join(" ")) }),
            /unsupported content/);
        const straight = readFileSync(sankeyCorrection + "/sk-managed-straight-resized.svg", "utf8");
        const vector = await (await file("svg", 1, { ...plot, svg: straight })).blob.text();
        const lineBand = /data-value="8" d="([^"]+)"/.exec(vector)[1].split(" ");
        assert.equal(lineBand.filter(t => t === "L").length, 7);
        assert.equal(lineBand.filter(t => t === "C").length, 0);
    }
    await assert.rejects(file("png", 2, { ...plot, height: 1900 }), /limit/);
    assert.equal(edge.canvases, 0);

    const svg = await (await file("svg", 1)).blob.text();
    assert.match(svg, /viewBox="0 0 932 437"[^>]+width="932" height="437"/);
    assert.match(svg, /Žilina &amp; &lt;Sever&gt;/);
    assert.equal([...svg.matchAll(/data-role="sankey-ribbon"/g)].length, sankeyCorrection ? 3 : 7);
    const png = Buffer.from(await (await file("png", 2)).blob.arrayBuffer());
    assert.deepEqual([png.readUInt32BE(16), png.readUInt32BE(20)], [1864, 874]);
    const rows = inflateSync(png.subarray(41, 41 + png.readUInt32BE(33)));
    const pngPixel = (x, y) => [...rows.subarray(y * (1864 * 3 + 1) + 1 + x * 3, y * (1864 * 3 + 1) + 4 + x * 3)];
    assert.deepEqual(pngPixel(0, 0), [255, 255, 255]);
    const mark = edge.last.mark;
    const nodePoint = [Math.floor((mark.x + mark.width / 2) / 2), Math.floor((mark.y + mark.height / 2) / 2)];
    assert.deepEqual(pngPixel(nodePoint[0] * 2, nodePoint[1] * 2), mark.rgb);
    const cubic = (a, b, c, d) => .9 ** 3 * a + 3 * .9 ** 2 * .1 * b + 3 * .9 * .1 ** 2 * c + .1 ** 3 * d;
    const n = i => Number(tokens[i]);
    const depth = n(tokens.length - 2) - n(2);
    const ribbonPoint = sankeyCorrection ? [Math.round((n(8) + n(15)) / 2), Math.floor(n(9) + depth / 2)] :
        [Math.round(cubic(...[1, 4, 6, 8].map(n))), Math.floor(cubic(...[2, 5, 7, 9].map(n)) + depth / 2)];
    if (paint) {
        const rgb = pngPixel(ribbonPoint[0] * 2, ribbonPoint[1] * 2);
        assert.ok(rgb[0] < rgb[1] && rgb[1] < rgb[2] && rgb[0] > 45, String(rgb));
    }

    const pdf = Buffer.from(await (await file("pdf", 1)).blob.arrayBuffer());
    const ascii = pdf.toString("latin1");
    assert.match(ascii, /\/MediaBox \[0 0 735 363\.75\]/);
    assert.match(ascii, /699 0 0 327\.75 18 18 cm\n\/Chart Do/);
    const image = /\/Subtype \/Image [^>]+\/Width 932 \/Height 437 \/Length (\d+) >>\nstream\n/.exec(ascii);
    assert.ok(image);
    const start = image.index + image[0].length;
    const rgb = inflateSync(pdf.subarray(start, start + Number(image[1])));
    assert.equal(rgb.length, 932 * 437 * 3);
    const pdfPixel = ([x, y]) => [...rgb.subarray((y * 932 + x) * 3, (y * 932 + x) * 3 + 3)];
    assert.deepEqual(pdfPixel(nodePoint), mark.rgb);
    assert.deepEqual(pdfPixel([0, 0]), [255, 255, 255]);
    if (sankeyCorrection) {
        assert.ok(paint, "The routed release evidence must use the local GDI+ raster adapter.");
        const b = root.querySelectorAll("*").find(node => node.localName === "rect" &&
            node.getAttribute("data-value") === "2" &&
            Math.abs(Number(node.getAttribute("x")) + Number(node.getAttribute("width")) / 2 - ribbonPoint[0]) < 2);
        const gap = [ribbonPoint[0], Math.floor((n(9) + depth + Number(b.getAttribute("y"))) / 2)];
        assert.deepEqual(pdfPixel(gap), [255, 255, 255]);
        assert.deepEqual(pngPixel(gap[0] * 2, gap[1] * 2), [255, 255, 255]);
        assert.deepEqual(pdfPixel(ribbonPoint), pngPixel(ribbonPoint[0] * 2, ribbonPoint[1] * 2));
    }
    t.diagnostic(JSON.stringify({ raster: paint ? "GDI+" : "single-mark simulation", png: [1864, 874],
        pagePt: [735, 363.75], imagePt: [18, 18, 699, 327.75], nodePoint, ribbonPoint, ribbonRgb: pdfPixel(ribbonPoint) }));
    writeFileSync(sankeyEvidence + "/sankey.svg", svg);
    writeFileSync(sankeyEvidence + "/sankey-2x.png", png);
    writeFileSync(sankeyEvidence + "/sankey-raster.pdf", pdf);
});

function retained() {
    return JSON.parse(readFileSync(evidence ? evidence + "/retained-chart.json"
        : new URL("./retained-chart-export.json", import.meta.url), "utf8"));
}

test("retained chart SVG PNG and local PDF share the approved dimensions and geometry", async t => {
    const edge = chartCanvas();
    const plot = retained();
    const signal = new AbortController().signal;
    const svg = await makeChartFile(edge.scope, plot, "svg", 1, signal);
    const xml = await svg.blob.text();
    assert.match(xml, /<svg [^>]+viewBox="0 0 640 360"[^>]+width="640" height="360"/);
    assert.ok(xml.includes("Žilina &amp; &lt;Sever&gt;"));
    assert.equal(svg.blob.type, "image/svg+xml");
    assert.equal(edge.canvases, 0);
    const png = await makeChartFile(edge.scope, plot, "png", 2, signal);
    assert.equal(png.blob.type, "image/png");
    const buffer = Buffer.from(await png.blob.arrayBuffer());
    assert.equal(buffer.subarray(0, 8).toString("hex"), "89504e470d0a1a0a");
    assert.deepEqual([buffer.readUInt32BE(16), buffer.readUInt32BE(20)], [1280, 720]);
    const pngRows = inflateSync(buffer.subarray(41, 41 + buffer.readUInt32BE(33)));
    const pngOffset = (x, y) => y * (1280 * 3 + 1) + 1 + x * 3;
    const pixel = (x, y) => [...pngRows.subarray(pngOffset(x, y), pngOffset(x, y) + 3)];
    assert.deepEqual(pixel(0, 0), [255, 255, 255]);
    assert.notDeepEqual(pixel(460, 430), [255, 255, 255]); // independently chosen interior of the first bar
    assert.deepEqual(pixel(730, 190), [255, 255, 255]);

    const pdf = await makeChartFile(edge.scope, plot, "pdf", 1, signal);
    assert.equal(pdf.blob.type, "application/pdf");
    const bytes = Buffer.from(await pdf.blob.arrayBuffer());
    const ascii = bytes.toString("latin1");
    assert.match(ascii, /^%PDF-1\.4\n/);
    assert.match(ascii, /\/MediaBox \[0 0 516 306\]/);
    assert.match(ascii, /480 0 0 270 18 18 cm\n\/Chart Do/);
    const image = /\/Subtype \/Image [^>]+\/Width 640 \/Height 360 \/Length (\d+) >>\nstream\n/.exec(ascii);
    const start = image.index + image[0].length;
    const rgb = inflateSync(bytes.subarray(start, start + Number(image[1])));
    assert.equal(rgb.length, 640 * 360 * 3);
    const pdfPixel = (x, y) => [...rgb.subarray((y * 640 + x) * 3, (y * 640 + x) * 3 + 3)];
    assert.deepEqual(pdfPixel(0, 0), [255, 255, 255]);
    assert.deepEqual(pdfPixel(230, 215), pixel(460, 430));
    const xref = Number(/startxref\n(\d+)/.exec(ascii)[1]);
    const offsets = ascii.slice(xref).split("\n").slice(3, 8).map(line => Number(line.slice(0, 10)));
    assert.equal(offsets.length, 5);
    for (const [index, offset] of offsets.entries()) assert.equal(ascii.slice(offset, offset + 7), (index + 1) + " 0 obj");
    assert.equal(edge.encodes, 1);
    t.diagnostic(JSON.stringify({ png: [1280, 720], page: [516, 306], content: [18, 18, 480, 270], mark: edge.last.mark }));
    for (const [name, blob] of [["retained.svg", svg.blob], ["retained-canvas-mock.png", png.blob], ["retained-local-provider.pdf", pdf.blob]])
        if (evidence) writeFileSync(evidence + "/" + name, Buffer.from(await blob.arrayBuffer()));
});

test("chart exports refuse oversize unsafe unavailable and failed requests and allow retry", async () => {
    const edge = chartCanvas();
    const plot = { ...retained(), caption: "C:O*N" };
    const exportWith = (format, density, request = plot, scope = edge.scope, signal = new AbortController().signal) =>
        makeChartFile(scope, request, format, density, signal);
    const tall = { ...plot, height: 1723, width: 640, svg: plot.svg.replace("0 0 640 360", "0 0 640 1723") };
    await assert.rejects(exportWith("png", 2, tall), /limit/); // 1280 × 3446 exceeds the area bound.
    await assert.rejects(exportWith("svg", 1, { ...plot, svg: plot.svg.replace("</svg>", "<script>unsafe</script></svg>") }), /unsupported content/);
    await assert.rejects(exportWith("pdf", 1, plot, { ...edge.scope, CompressionStream: undefined }), /unavailable/);
    assert.equal(edge.canvases, 0);
    edge.suspendDecode();
    const abort = new AbortController();
    const cancelled = exportWith("png", 1, plot, edge.scope, abort.signal);
    abort.abort();
    await assert.rejects(cancelled, { name: "AbortError" });
    edge.resumeDecode();
    edge.failNext();
    await assert.rejects(exportWith("png", 1), /failed/);

    const points = { ...plot, sizeInPoints: true };
    const svg = await exportWith("svg", 1, points);
    assert.equal(svg.name, "BESHStat-chart.svg");
    assert.match(await svg.blob.text(), /width="640pt" height="360pt"/);
    const retry = await exportWith("png", 1, points);
    assert.equal(retry.name, "BESHStat-chart.png");
    assert.deepEqual([edge.last.width, edge.last.height], [853, 480]);
    // The just-inside area and edge are admitted. Suspend before painting this larger surface.
    edge.suspendDecode();
    const boundary = { ...plot, width: 1050, height: 1050, svg: plot.svg.replace("0 0 640 360", "0 0 1050 1050") };
    const limit = new AbortController();
    const before = edge.canvases;
    const admitted = exportWith("png", 2, boundary, edge.scope, limit.signal);
    assert.equal(edge.canvases, before + 1);
    limit.abort();
    await assert.rejects(admitted, { name: "AbortError" });

    const revoked = [];
    let urls = 0;
    edge.scope.URL = { createObjectURL: () => "blob:test/" + ++urls, revokeObjectURL: url => revoked.push(url) };
    edge.scope.frameElement = { hasAttribute: () => true, sandbox: { contains: () => false } };
    const download = createChartDownloads(edge.scope);
    assert.deepEqual(await download.prepare("plot", plot, "svg", 1), { status: "blocked" });
    assert.equal(urls, 0);
    edge.scope.frameElement = null;
    const pending = download.prepare("plot", plot, "png", 1);
    download.release("plot");
    assert.deepEqual(await pending, { status: "cancelled" });
    assert.equal(urls, 0);
    assert.deepEqual(await download.prepare("plot", plot, "svg", 1),
        { status: "ready", url: "blob:test/1", filename: "BESHStat-chart.svg" });
    await download.prepare("plot", plot, "svg", 1);
    download.release("plot");
    assert.deepEqual(revoked, ["blob:test/1", "blob:test/2"]);
});

test("Love plot exports through the shared static validator", async t => {
    const source = correctionEvidence ? readFileSync(correctionEvidence + "/love-request.json")
        : gunzipSync(readFileSync(new URL("./love-request.json.gz", import.meta.url)));
    const { export: plot } = JSON.parse(source.toString("utf8"));
    const edge = chartCanvas();
    const signal = new AbortController().signal;
    const alwaysValid = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 900 520"><g data-role="covariate-label"><text>Label</text></g></svg>';
    assert.ok(readStaticPlotSvg(edge.scope, { ...plot, svg: alwaysValid }));
    const minimal = alwaysValid.replace('data-role="covariate-label"', 'data-role="covariate-label" data-row="1"');
    // Capture every production route before making the expected-success assertion.
    const probes = await Promise.allSettled(["svg", "png", "pdf"].map(format => makeChartFile(edge.scope, plot, format, 1, signal)));
    t.diagnostic(JSON.stringify(probes.map((result, index) => ({ format: ["svg", "png", "pdf"][index],
        outcome: result.status, detail: result.reason?.message }))));
    assert.ok(readStaticPlotSvg(edge.scope, { ...plot, svg: minimal }));
    for (const value of ["+2.0", "1e1"]) assert.ok(readStaticPlotSvg(edge.scope, { ...plot, svg: minimal.replace('data-row="1"', 'data-row="' + value + '"') }));
    for (const value of ["", "NaN", "Infinity", "1e999", "1,2", "1px"])
        assert.throws(() => readStaticPlotSvg(edge.scope, { ...plot, svg: minimal.replace('data-row="1"', 'data-row="' + value + '"') }), /unsupported content/);
    for (const unsafe of [minimal.replace("covariate-label", "other"), minimal.replace("data-row", "data-arbitrary"),
        minimal.replace("<text", '<text onload="bad()"'), minimal.replace("<text", '<text href="https://invalid.example"'),
        minimal.replace("</svg>", "<script>unsafe</script></svg>")])
        assert.throws(() => readStaticPlotSvg(edge.scope, { ...plot, svg: unsafe }), /unsupported content/);
    assert.ok(probes.every(result => result.status === "fulfilled"), probes.map(result => result.reason?.message).join(", "));
    const [svg, png, pdf] = probes.map(result => result.value.blob);
    const xml = await svg.text();
    assert.match(xml, /viewBox="0 0 900 520"[^>]+width="900" height="520"/);
    assert.deepEqual([...xml.matchAll(/data-role="covariate-label" data-row="(\d+)"/g)].map(match => Number(match[1])), [1, 2, 3]);
    assert.match(xml, /Žilina &amp; &lt;Sever&gt;/);
    assert.equal(svg.type, "image/svg+xml");
    assert.equal(png.type, "image/png");
    const buffer = Buffer.from(await png.arrayBuffer());
    assert.equal(buffer.subarray(0, 8).toString("hex"), "89504e470d0a1a0a");
    assert.deepEqual([buffer.readUInt32BE(16), buffer.readUInt32BE(20)], [900, 520]);
    const pngRows = inflateSync(buffer.subarray(41, 41 + buffer.readUInt32BE(33)));
    const pngOffset = (x, y) => y * (900 * 3 + 1) + 1 + x * 3;
    const at = (data, offset) => [...data.subarray(offset, offset + 3)];
    assert.deepEqual(at(pngRows, pngOffset(0, 0)), [255, 255, 255]);
    const mark = edge.last.mark;
    // The resized fixture places the first X-channel circle at (777, 103).
    const x = 777, y = 103;
    assert.deepEqual([mark.x + mark.width / 2, mark.y + mark.height / 2], [x, y]);
    assert.deepEqual(at(pngRows, pngOffset(x, y)), [30, 93, 145]);
    assert.equal(pdf.type, "application/pdf");
    const bytes = Buffer.from(await pdf.arrayBuffer());
    const ascii = bytes.toString("latin1");
    assert.match(ascii, /^%PDF-1\.4\n/);
    assert.match(ascii, /\/MediaBox \[0 0 711 426\]/);
    assert.match(ascii, /675 0 0 390 18 18 cm\n\/Chart Do/);
    const image = /\/Subtype \/Image [^>]+\/Width 900 \/Height 520 \/Length (\d+) >>\nstream\n/.exec(ascii);
    const start = image.index + image[0].length;
    const rgb = inflateSync(bytes.subarray(start, start + Number(image[1])));
    assert.equal(rgb.length, 900 * 520 * 3);
    assert.deepEqual(at(rgb, 0), [255, 255, 255]);
    assert.deepEqual(at(rgb, (y * 900 + x) * 3), at(pngRows, pngOffset(x, y)));
    t.diagnostic(JSON.stringify({ png: [900, 520], pdf: [711, 426], content: [18, 18, 675, 390], mark }));
    if (correctionEvidence) {
        writeFileSync(correctionEvidence + "/love.svg", xml);
        writeFileSync(correctionEvidence + "/love-canvas-mock.png", buffer);
        writeFileSync(correctionEvidence + "/love-local-provider.pdf", bytes);
    }
});

test("managed Jitter exports the same horizontal and vertical scenes as SVG PNG and raster PDF", async () => {
    const directory = process.env.BESH_JITTER_EVIDENCE;
    assert.ok(directory, "The focused managed Debug test supplies these production scenes.");
    const textTags = svg => [...svg.matchAll(/<text\b[^>]*>[^<]*<\/text>/g)].map(match => match[0]);
    for (const [name, observations] of [["tutorial-horizontal", 7], ["comparison-vertical", 10]]) {
        const plot = JSON.parse(readFileSync(directory + "/" + name + "-export.json", "utf8"));
        const canvas = chartCanvas();
        const signal = new AbortController().signal;
        const vector = await makeChartFile(canvas.scope, plot, "svg", 1, signal);
        const svg = await vector.blob.text();
        assert.match(svg, /viewBox="0 0 720 440"/);
        assert.equal([...svg.matchAll(/data-role="observation"/g)].length, observations);
        assert.deepEqual(textTags(svg), textTags(plot.svg));
        const centered = textTags(svg).filter(tag => tag.includes('text-anchor="middle"'));
        assert.ok(centered.some(tag => /\bx="360"[^>]+data-role="plot-title"/.test(tag)));
        const role = name === "tutorial-horizontal" ? "measurement-tick" : "group-label";
        const centeredRole = centered.filter(tag => tag.includes(`data-role="${role}"`));
        assert.ok(centeredRole.length > 0);
        assert.deepEqual(centeredRole, textTags(svg).filter(tag => tag.includes(`data-role="${role}"`)));
        assert.equal([...plot.svg.matchAll(/<circle[^>]*>/g)].map(match => match[0]).join(""),
            [...svg.matchAll(/<circle[^>]*>/g)].map(match => match[0]).join(""));
        const png = Buffer.from(await (await makeChartFile(canvas.scope, plot, "png", 2, signal)).blob.arrayBuffer());
        assert.deepEqual([png.readUInt32BE(16), png.readUInt32BE(20)], [1440, 880]);
        assert.deepEqual(textTags(canvas.last.svg), textTags(plot.svg));
        const pdf = Buffer.from(await (await makeChartFile(canvas.scope, plot, "pdf", 1, signal)).blob.arrayBuffer());
        assert.deepEqual(textTags(canvas.last.svg), textTags(plot.svg));
        const ascii = pdf.toString("latin1");
        assert.match(ascii, /\/MediaBox \[0 0 576 366\]/);
        assert.match(ascii, /\/Subtype \/Image [^>]+\/Width 720 \/Height 440 /);
        writeFileSync(directory + "/" + name + "-mock.png", png);
        writeFileSync(directory + "/" + name + "-mock.pdf", pdf);
    }
    const picture = JSON.parse(readFileSync(directory + "/alignment-sk-worksheet-picture.json", "utf8"));
    assert.equal(picture.renderer, "office.png");
    const canvas = chartCanvas(true);
    const image = await renderWorksheetPlot(canvas.scope, picture);
    assert.equal(image, canvas.worksheetPng.toString("base64"));
    const titles = textTags(canvas.last.svg).filter(tag => tag.includes('data-role="plot-title"'));
    assert.equal(titles.length, 3);
    assert.ok(titles.every(tag => /\bx="360"[^>]+text-anchor="middle"/.test(tag)));
    assert.deepEqual(textTags(canvas.last.svg), textTags(picture.svg));
});

test("JP3 Jitter keeps marker diameter through SVG and 2x PNG and PDF boundaries", async t => {
    const directory = process.env.BESH_JITTER_EVIDENCE;
    assert.ok(directory, "Use current managed Debug evidence.");
    const results = [];
    for (const [points, diameter] of [[2, 8 / 3], [5, 20 / 3], [12, 16]]) {
        for (const orientation of ["horizontal", "vertical"]) {
            const file = `jp3-${points}-${orientation}`;
            const plot = JSON.parse(readFileSync(directory + "/" + file + "-export.json", "utf8"));
            const canvas = chartCanvas();
            const signal = new AbortController().signal;
            const vector = await (await makeChartFile(canvas.scope, plot, "svg", 1, signal)).blob.text();
            const circles = [...vector.matchAll(/<circle\b[^>]*data-role="observation"[^>]*>/g)];
            assert.equal(circles.length, 4);
            for (const [circle] of circles) {
                const radius = Number(/\br="([^"]+)"/.exec(circle)[1]);
                assert.ok(Math.abs(2 * radius - diameter) < 1e-10);
                assert.equal(Number(/stroke-width="([^"]+)"/.exec(circle)[1]), .85);
            }
            const png = Buffer.from(await (await makeChartFile(canvas.scope, plot, "png", 2, signal)).blob.arrayBuffer());
            const pngSize = [png.readUInt32BE(16), png.readUInt32BE(20)];
            assert.deepEqual(pngSize, [1440, 880]);
            assert.ok(Math.abs(canvas.last.mark.width - 2 * diameter) < 1e-10);
            const pdf = Buffer.from(await (await makeChartFile(canvas.scope, plot, "pdf", 2, signal)).blob.arrayBuffer());
            const ascii = pdf.toString("latin1");
            assert.match(ascii, /\/MediaBox \[0 0 576 366\]/);
            assert.match(ascii, /540 0 0 330 18 18 cm\n\/Chart Do/);
            assert.match(ascii, /\/Subtype \/Image [^>]+\/Width 1440 \/Height 880 /);
            assert.ok(Math.abs(canvas.last.mark.width - 2 * diameter) < 1e-10);
            assert.ok(Math.abs(canvas.last.mark.width * 540 / 1440 - points) < 1e-10);
            results.push({ points, orientation, svgDiameter: diameter, pngSize, canvasDiameter: canvas.last.mark.width,
                pdfImagePoints: [540, 330], pdfPagePoints: [576, 366] });
            if (points === 12 && orientation === "horizontal") {
                writeFileSync(directory + "/" + file + ".svg", vector);
                writeFileSync(directory + "/" + file + "-2x-mock.png", png);
                writeFileSync(directory + "/" + file + "-2x-mock.pdf", pdf);
            }
        }
    }
    writeFileSync(directory + "/jp3-export-boundaries.json", JSON.stringify(results, null, 2));
    t.diagnostic("Canvas mock measured the circle command's extent and encoding dimensions.");
});
