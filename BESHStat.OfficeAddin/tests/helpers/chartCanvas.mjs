import assert from "node:assert/strict";
import { crc32, deflateSync } from "node:zlib";

const ns = "http://www.w3.org/2000/svg";

// A DOM/Canvas mock for the two browser boundaries. It records the actual SVG handed to the
// decoder and paints one filled chart mark over the white background to exercise file transport.
export function chartCanvas(worksheet = false, paint = null) {
    let encodes = 0, canvases = 0, last, worksheetPng;
    let fail = false, finishImage = true;
    const elements = source => Array.from(source.matchAll(/<([\w:]+)\b([^<>]*)>/g), ([, localName, raw]) => {
        const attrs = Object.fromEntries(Array.from(raw.matchAll(/([\w:-]+)="([^"]*)"/g), ([, key, value]) => [key, value]));
        return { localName, namespaceURI: attrs.xmlns ?? ns, id: attrs.id, getAttribute: name => attrs[name] ?? null,
            setAttribute: (name, value) => { attrs[name] = value; }, values: attrs, raw,
            get attributes() { return Object.entries(attrs).map(([name, value]) => ({ name, value })); } };
    });
    const state = {
        get canvases() { return canvases; }, get encodes() { return encodes; }, get last() { return last; },
        get worksheetPng() { return worksheetPng; },
        failNext() { fail = true; }, suspendDecode() { finishImage = false; }, resumeDecode() { finishImage = true; },
        scope: {
            Blob, CompressionStream,
            DOMParser: class {
                parseFromString(source) {
                    const [root, ...descendants] = elements(source);
                    let defs;
                    for (const node of descendants) {
                        if (node.localName === "defs") defs = node;
                        if (node.localName === "clipPath") node.parentElement = defs;
                    }
                    root.querySelectorAll = () => descendants;
                    root.source = source;
                    return { documentElement: root };
                }
            },
            XMLSerializer: class {
                serializeToString(root) {
                    const attrs = Object.entries(root.values).map(([name, value]) => name + '="' + value + '"').join(" ");
                    return root.source.replace(/<svg\b[^>]*>/, "<svg " + attrs + ">");
                }
            },
            Image: class {
                set src(source) {
                    this.markup = decodeURIComponent(source.split(",").slice(1).join(","));
                    if (finishImage) queueMicrotask(() => this.onload?.());
                }
            },
            document: {
                createElement(kind) {
                    assert.equal(kind, "canvas");
                    canvases++;
                    let mark, background, pixels;
                    const canvas = {
                        width: 0, height: 0,
                        getContext: type => { assert.equal(type, "2d"); return ctx; },
                        toBlob(callback, type) {
                            encodes++;
                            assert.equal(type, "image/png");
                            if (fail) { fail = false; queueMicrotask(() => callback(null)); return; }
                            queueMicrotask(() => callback(new Blob([png()], { type })));
                        },
                        toDataURL(type) {
                            encodes++;
                            assert.equal(type, "image/png");
                            worksheetPng = png();
                            return "data:image/png;base64," + worksheetPng.toString("base64");
                        }
                    };
                    function png() {
                        const { width, height } = canvas;
                        const header = Buffer.alloc(13);
                        header.writeUInt32BE(width); header.writeUInt32BE(height, 4);
                        header[8] = 8; header[9] = 2; // 8 bits per RGB channel
                        const filterRows = Buffer.alloc((width * 3 + 1) * height);
                        for (let y = 0; y < height; y++) {
                            const rgba = ctx.getImageData(0, y, width, 1).data;
                            for (let x = 0; x < width; x++)
                                for (let c = 0; c < 3; c++) filterRows[y * (width * 3 + 1) + 1 + x * 3 + c] = rgba[x * 4 + c];
                        }
                        return Buffer.concat([Buffer.from("89504e470d0a1a0a", "hex"), chunk("IHDR", header),
                            chunk("IDAT", deflateSync(filterRows)), chunk("IEND", Buffer.alloc(0))]);
                    }
                    const ctx = {
                        fillStyle: null,
                        fillRect(x, y, width, height) {
                            assert.deepEqual([x, y, width, height], [0, 0, canvas.width, canvas.height]);
                            background = this.fillStyle;
                        },
                        drawImage(image, x, y, width, height) {
                            assert.deepEqual([x, y, width, height], [0, 0, canvas.width, canvas.height]);
                            const [root, ...nodes] = elements(image.markup);
                            const [, , sceneWidth, sceneHeight] = root.getAttribute("viewBox").split(" ").map(Number);
                            assert.equal(root.getAttribute("width"), String(worksheet ? sceneWidth : width));
                            assert.equal(root.getAttribute("height"), String(worksheet ? sceneHeight : height));
                            const translation = /translate\(([^ ]+) ([^)]+)\)/.exec(image.markup)?.slice(1).map(Number) ?? [0, 0];
                            const scale = Number(/scale\(([^)]+)\)/.exec(image.markup)?.[1] ?? 1);
                            const dot = nodes.find(node => node.localName === "circle");
                            const shape = dot ?? nodes.find(node => node.localName === "rect" && /^#[0-9a-f]{6}$/i.test(node.values.fill) &&
                                node.values.fill !== "#ffffff");
                            assert.ok(shape, "the rendered SVG contains a mark");
                            const [left, top, w, h] = dot
                                ? [+dot.values.cx - +dot.values.r, +dot.values.cy - +dot.values.r, 2 * +dot.values.r, 2 * +dot.values.r]
                                : ["x", "y", "width", "height"].map(name => Number(shape.values[name]));
                            const [r, g, b] = Buffer.from(shape.values.fill.slice(1), "hex");
                            mark = { x: (left * scale + translation[0]) * width / sceneWidth,
                                y: (top * scale + translation[1]) * height / sceneHeight,
                                width: w * scale * width / sceneWidth, height: h * scale * height / sceneHeight, rgb: [r, g, b] };
                            last = { width, height, background, mark, svg: image.markup };
                            pixels = paint?.(image.markup, width, height);
                        },
                        getImageData(left, top, width, height) {
                            assert.equal(background, "#ffffff");
                            const data = new Uint8ClampedArray(width * height * 4).fill(255);
                            if (pixels) {
                                for (let y = 0; y < height; y++) {
                                    const start = ((y + top) * canvas.width + left) * 4;
                                    data.set(pixels.subarray(start, start + width * 4), y * width * 4);
                                }
                                return { data };
                            }
                            for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) {
                                if (x + left >= mark.x && x + left < mark.x + mark.width &&
                                    y + top >= mark.y && y + top < mark.y + mark.height)
                                    data.set(mark.rgb, (y * width + x) * 4);
                            }
                            return { data };
                        }
                    };
                    return canvas;
                }
            }
        }
    };
    return state;
}

function chunk(name, data) {
    const contents = Buffer.concat([Buffer.from(name), data]);
    const length = Buffer.alloc(4), check = Buffer.alloc(4);
    length.writeUInt32BE(data.length);
    check.writeUInt32BE(crc32(contents));
    return Buffer.concat([length, contents, check]);
}
