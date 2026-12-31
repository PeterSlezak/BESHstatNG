import { maximumChartDownloadBytes } from "./chartDimensions.mjs";

// Local single-page PDF provider. Embed the opaque Canvas pixels as a Flate RGB image.
const margin = 18;

async function compressRgb(scope, canvas, signal) {
    const { width, height } = canvas;
    const context = canvas.getContext("2d");
    let row = 0;
    const stripes = new ReadableStream({
        pull(controller) {
            signal.throwIfAborted();
            const count = Math.min(32, height - row);
            const rgba = context.getImageData(0, row, width, count).data;
            const rgb = new Uint8Array(width * count * 3);
            for (let source = 0, dest = 0; dest < rgb.length; source += 4, dest += 3) {
                rgb[dest] = rgba[source];
                rgb[dest + 1] = rgba[source + 1];
                rgb[dest + 2] = rgba[source + 2];
            }
            controller.enqueue(rgb);
            row += count;
            if (row === height) controller.close();
        }
    });
    const reader = stripes.pipeThrough(new scope.CompressionStream("deflate"), { signal }).getReader();
    const chunks = [];
    let length = 0;
    try {
        for (;;) {
            const { done, value } = await reader.read();
            if (done) return { chunks, length };
            length += value.byteLength;
            if (length > maximumChartDownloadBytes - 1024) throw new Error("limit");
            chunks.push(value);
        }
    } finally {
        await reader.cancel();
        reader.releaseLock();
    }
}

export async function canvasPdf(scope, canvas, widthPt, heightPt, signal) {
    const { chunks, length } = await compressRgb(scope, canvas, signal);
    const number = value => String(Math.round(value * 1000) / 1000);
    const page = [0, 0, number(widthPt + 2 * margin), number(heightPt + 2 * margin)].join(" ");
    const content = "q\n" + [number(widthPt), 0, 0, number(heightPt), margin, margin].join(" ") + " cm\n/Chart Do\nQ\n";
    const parts = [];
    const offsets = [0];
    let offset = 0;
    function append(part) {
        parts.push(part);
        offset += typeof part === "string" ? part.length : part.byteLength;
    }
    function object(...body) {
        const id = offsets.length;
        offsets.push(offset);
        append(id + " 0 obj\n");
        for (const part of body) append(part);
        append("\nendobj\n");
    }
    append("%PDF-1.4\n");
    append(new Uint8Array([37, 226, 227, 207, 211, 10]));
    object("<< /Type /Catalog /Pages 2 0 R >>");
    object("<< /Type /Pages /Kids [3 0 R] /Count 1 >>");
    object("<< /Type /Page /Parent 2 0 R /MediaBox [" + page +
        "] /Resources << /XObject << /Chart 5 0 R >> >> /Contents 4 0 R >>");
    object("<< /Length " + content.length + " >>\nstream\n" + content + "endstream");
    object("<< /Type /XObject /Subtype /Image /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Width " +
        canvas.width + " /Height " + canvas.height + " /Length " + length + " >>\nstream\n", ...chunks, "\nendstream");
    const xref = offset;
    append("xref\n0 " + offsets.length + "\n0000000000 65535 f \n");
    for (const objectOffset of offsets.slice(1)) append(String(objectOffset).padStart(10, "0") + " 00000 n \n");
    append("trailer\n<< /Size " + offsets.length + " /Root 1 0 R >>\nstartxref\n" + xref + "\n%%EOF\n");
    return new scope.Blob(parts, { type: "application/pdf" });
}
