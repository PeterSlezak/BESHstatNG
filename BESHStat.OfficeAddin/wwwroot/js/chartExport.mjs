import { isWorksheetPlot, rasterizeStaticPlot, readStaticPlotSvg } from "./worksheetPlotImages.mjs";
import { canvasPdf } from "./chartPdf.mjs";
import { maximumChartDownloadBytes, pointsPerCssPixel } from "./chartDimensions.mjs";

const maxRasterEdge = 4096;
const maxRasterArea = 4_410_000;
const mediaTypes = { svg: "image/svg+xml", png: "image/png", pdf: "application/pdf" };

function filename(title, format) {
    const safeTitle = title.normalize("NFC").replace(/[^\p{L}\p{N} _-]/gu, "").trim();
    let name = Array.from(safeTitle).slice(0, 80).join("").trim();
    if (!name || /^(con|prn|aux|nul|com[0-9]|lpt[0-9])$/i.test(name)) name = "BESHStat-chart";
    return name + "." + format;
}

function pngBlob(canvas, signal) {
    return new Promise((resolve, reject) => {
        if (typeof canvas.toBlob !== "function") return reject(new Error("unavailable"));
        const cancelled = () => reject(signal.reason);
        signal.addEventListener("abort", cancelled, { once: true });
        canvas.toBlob(blob => {
            signal.removeEventListener("abort", cancelled);
            if (!blob || blob.type !== mediaTypes.png) reject(new Error("failed"));
            else resolve(blob);
        }, mediaTypes.png);
    });
}

async function verifyPng(blob, width, height) {
    if (blob.size < 33 || blob.size > maximumChartDownloadBytes) throw new Error(blob.size > maximumChartDownloadBytes ? "limit" : "failed");
    const header = new DataView(await blob.slice(0, 24).arrayBuffer());
    if (header.getUint32(0) !== 0x89504e47 || header.getUint32(4) !== 0x0d0a1a0a ||
        header.getUint32(8) !== 13 || header.getUint32(12) !== 0x49484452 ||
        header.getUint32(16) !== width || header.getUint32(20) !== height)
        throw new Error("failed");
}

export async function makeChartFile(scope, plot, format, density, signal) {
    if (!Object.hasOwn(mediaTypes, format) || !scope.Blob || !scope.DOMParser || !scope.XMLSerializer ||
        format === "pdf" && !scope.CompressionStream || format !== "svg" && (!scope.Image || !scope.document?.createElement))
        throw new Error("unavailable");

    signal.throwIfAborted();
    if (!isWorksheetPlot(plot)) throw new Error("limit");
    const factor = plot.sizeInPoints ? pointsPerCssPixel : 1;
    const width = Math.round(plot.width * density / factor);
    const height = Math.round(plot.height * density / factor);
    if (format !== "svg" && (![1, 2].includes(density) || width < 1 || height < 1 || width > maxRasterEdge ||
        height > maxRasterEdge || width * height > maxRasterArea)) throw new Error("limit");

    const root = readStaticPlotSvg(scope, plot);
    const name = filename(plot.caption, format);
    let blob;
    if (format === "svg") {
        const unit = plot.sizeInPoints ? "pt" : "";
        root.setAttribute("width", plot.width + unit);
        root.setAttribute("height", plot.height + unit);
        blob = new scope.Blob([new scope.XMLSerializer().serializeToString(root)], { type: mediaTypes.svg });
    } else {
        const points = plot.sizeInPoints ? 1 : pointsPerCssPixel;
        // For the image decoder use the bounded output size as the intrinsic size. The viewBox remains the scene.
        root.setAttribute("width", String(width));
        root.setAttribute("height", String(height));
        const canvas = await rasterizeStaticPlot(scope, new scope.XMLSerializer().serializeToString(root), width, height, signal);
        try {
            if (format === "png") {
                blob = await pngBlob(canvas, signal);
                await verifyPng(blob, width, height);
            } else blob = await canvasPdf(scope, canvas, plot.width * points, plot.height * points, signal);
        } finally {
            canvas.width = canvas.height = 0;
        }
    }
    signal.throwIfAborted();
    if (!blob.size || blob.size > maximumChartDownloadBytes) throw new Error("limit");
    return { blob, name };
}

export function createChartDownloads(scope) {
    const pending = new Map();

    function release(id) {
        const entry = pending.get(id);
        if (!entry) return;
        pending.delete(id);
        entry.abort.abort();
        if (entry.url) scope.URL.revokeObjectURL(entry.url);
    }

    async function prepare(id, plot, format, density) {
        release(id);
        if (typeof scope.URL?.createObjectURL !== "function" || typeof scope.URL?.revokeObjectURL !== "function")
            return { status: "unavailable" };
        // Same-origin frames expose their sandbox tokens. Cross-origin Office frames may hide them.
        const frame = scope.frameElement;
        if (frame?.hasAttribute("sandbox") && !frame.sandbox.contains("allow-downloads"))
            return { status: "blocked" };
        const abort = new AbortController();
        const entry = { abort, url: null };
        pending.set(id, entry);
        try {
            const { blob, name } = await makeChartFile(scope, plot, format, density, abort.signal);
            abort.signal.throwIfAborted();
            entry.url = scope.URL.createObjectURL(blob);
            return { status: "ready", url: entry.url, filename: name };
        } catch (error) {
            const status = error.name === "AbortError" ? "cancelled" : error.message;
            if (pending.get(id) === entry) release(id);
            return { status: ["limit", "unavailable", "cancelled"].includes(status) ? status : "failed" };
        }
    }

    return { prepare, release };
}

const downloads = createChartDownloads(globalThis);
export const prepareChartDownload = downloads.prepare;
export const releaseChartDownload = downloads.release;
