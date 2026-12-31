import { maxSceneDimension } from "./chartDimensions.mjs";

const svgNamespace = "http://www.w3.org/2000/svg";
const tags = new Set(["svg", "title", "desc", "text", "tspan", "line", "rect", "circle", "polygon", "g", "path", "defs", "clipPath"]);
const numeric = new Set(["x", "y", "dy", "x1", "y1", "x2", "y2", "width", "height", "cx", "cy", "r", "font-size", "stroke-width", "textLength", "data-value", "data-variance"]);
const plain = new Set(["id", "data-id", "data-source", "data-spec-version", "data-style", "data-role", "data-native", "data-endpoint", "aria-label", "role"]);
const numberText = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
const number = value => numberText.test(value) && Number.isFinite(Number(value));
const numericList = value => value.trim().split(/[ ,]+/).every(number);
function drawingPath(value) {
    const tokens = value.trim().split(/\s+/);
    // A connector admits one explicit cubic. Prepared data strokes stay in the linear vocabulary.
    if (tokens.length === 10 && tokens[0] === "M" && tokens[3] === "C")
        return tokens.slice(1, 3).every(number) && tokens.slice(4).every(number);
    if (tokens.at(-1) === "Z") tokens.pop();
    if (tokens.length < 3 || tokens.length % 3 || tokens[0] !== "M") return false;
    for (let k = 0; k < tokens.length; k += 3)
        if ((k && tokens[k] !== "L") || !number(tokens[k + 1]) || !number(tokens[k + 2])) return false;
    return true;
}
function ribbonPath(value, width, height) {
    const tokens = value.trim().split(/\s+/);
    const curved = tokens[3] === "C";
    const stride = curved ? 7 : 3;
    const count = (tokens.length - 7) / (2 * stride);
    if (!Number.isInteger(count) || count < 1 || count > 255 || count % 2 !== 1 ||
        tokens[0] !== "M" || tokens[3 + count * stride] !== "L" || tokens.at(-1) !== "Z") return false;
    const point = index => {
        if (!number(tokens[index]) || !number(tokens[index + 1])) return null;
        const x = Number(tokens[index]), y = Number(tokens[index + 1]);
        return x >= 0 && x <= width && y >= 0 && y <= height ? [x, y] : null;
    };
    const close = (a, b) => Math.abs(a - b) <= 1e-9;
    let a = point(1), d = point(tokens.length - 3);
    if (!a || !d) return false;
    const thickness = d[1] - a[1];
    if (thickness <= 0) return false;
    for (let i = 0; i < count; i++) {
        const forward = 3 + i * stride;
        const backward = tokens.length - 1 - (i + 1) * stride;
        const command = curved ? "C" : "L";
        if (tokens[forward] !== command || tokens[backward] !== command) return false;
        const b = point(forward + stride - 2);
        const c = point(backward - 2);
        if (!b || !c || a[0] !== d[0] || b[0] !== c[0] || a[0] >= b[0] || c[1] <= b[1] ||
            !close(d[1] - a[1], thickness) || !close(c[1] - b[1], thickness) ||
            (i % 2 === 1 && (a[1] !== b[1] || d[1] !== c[1]))) return false;
        if (curved) {
            const p = point(forward + 1), q = point(forward + 3);
            const r = point(backward + 1), s = point(backward + 3);
            if (!p || !q || !r || !s || p[0] !== s[0] || q[0] !== r[0] ||
                p[1] !== a[1] || q[1] !== b[1] || r[1] !== c[1] || s[1] !== d[1] ||
                p[0] < a[0] || p[0] > b[0] || q[0] < a[0] || q[0] > b[0] ||
                !close(p[0] + q[0], a[0] + b[0])) return false;
        }
        a = b;
        d = c;
    }
    return true;
}
const isRibbon = element => element.getAttribute("data-role") === "sankey-ribbon";
const isAllowedAttribute = (element, { name, value }, geometry) =>
    name === "data-row" ? element.localName === "g" && element.getAttribute("data-role") === "covariate-label" && number(value) :
    numeric.has(name) ? number(value) :
    name === "fill-opacity" ? number(value) && Number(value) >= 0 && Number(value) <= 1 :
    plain.has(name) ? value.length <= 2048 :
    name === "xmlns" ? value === svgNamespace :
    name === "xml:space" ? value === "preserve" :
    name === "fill-rule" ? value === "nonzero" :
    name === "viewBox" || name === "points" ? numericList(value) :
    name === "stroke-dasharray" ? value === "none" || numericList(value) :
    name === "data-maximum" || name === "data-flagged" ? value === "true" || value === "false" :
    name === "fill" || name === "stroke" ? /^(?:none|white|#[a-f\d]{3}|#[a-f\d]{6})$/i.test(value) :
    name === "font-family" ? /^[a-z\d ,'-]+$/i.test(value) :
    name === "font-weight" ? /^(?:normal|bold)$/.test(value) :
    name === "text-anchor" ? /^(?:start|middle|end)$/.test(value) :
    name === "lengthAdjust" ? value === "spacingAndGlyphs" :
    name === "clip-path" ? /^url\(#chart-clip-[A-F0-9]{16}\)$/.test(value) :
    name === "d" ? isRibbon(element) ? ribbonPath(value, geometry[2], geometry[3]) : drawingPath(value) :
    name === "transform" ? /^(rotate|translate)\([^)]+\)$/.test(value) && numericList(value.slice(value.indexOf("(") + 1, -1)) ||
        /^scale\(\d+(?:\.\d+)?\)$/.test(value) && Number(value.slice(6, -1)) > 0 && Number(value.slice(6, -1)) <= 1000 :
    name === "style" && value === "background:#ffffff";

export function isWorksheetPlot(value) {
    const text = (s, max) => typeof s === "string" && s.length > 0 && s.length <= max;
    return value !== null && typeof value === "object" &&
        text(value.artifactId, 256) && text(value.caption, 256) && text(value.description, 2048) &&
        (value.sizeInPoints == null || typeof value.sizeInPoints === "boolean") &&
        (value.exactSize == null || typeof value.exactSize === "boolean") &&
        (!value.exactSize || !value.sizeInPoints && Number.isInteger(value.width) && Number.isInteger(value.height) &&
            value.width >= 420 && value.height >= 224) &&
        (["office.xy", "office.columns"].includes(value.renderer) ? value.svg === "" && value.scatter != null :
            text(value.svg, 2000000)) && [value.width, value.height].every(n => Number.isFinite(n) && n > 0 && n <= maxSceneDimension);
}

export function isPngImage(base64) {
    return typeof base64 === "string" && base64.length <= 4000000 && base64.length % 4 === 0 &&
        base64.startsWith("iVBORw0KGgo") && /^[A-Za-z0-9+/]+={0,2}$/.test(base64);
}

// Managed renderers share this static drawing vocabulary for insertion and retained export.
export function readStaticPlotSvg(scope, plot) {
    if (!isWorksheetPlot(plot) || !scope.DOMParser || !scope.XMLSerializer)
        throw new TypeError("Chart rendering is unavailable.");
    const document = new scope.DOMParser().parseFromString(plot.svg, "image/svg+xml");
    const root = document.documentElement;
    const geometry = root?.getAttribute("viewBox")?.trim().split(/\s+/).map(Number);
    if (document.doctype || root?.localName !== "svg" || root?.namespaceURI !== svgNamespace ||
        geometry?.length !== 4 || geometry[0] !== 0 || geometry[1] !== 0 || geometry[2] !== plot.width || geometry[3] !== plot.height)
        throw new TypeError("Worksheet plot geometry is invalid.");
    const descendants = root.querySelectorAll("*");
    if (descendants.length >= 20000) throw new TypeError("Chart drawing is too complex.");
    const elements = [root, ...descendants];
    if (elements.length > 20000 || elements.some(element => element.namespaceURI !== svgNamespace ||
        !tags.has(element.localName) || (element !== root && element.localName === "svg") ||
        (isRibbon(element) && (element.localName !== "path" || element.getAttribute("d") === null ||
            !/^#[a-f\d]{6}$/i.test(element.getAttribute("fill") ?? ""))) ||
        [...(element.childNodes ?? [])].some(node => node.nodeType === 7) ||
        [...element.attributes].some(attribute => !isAllowedAttribute(element, attribute, geometry))))
        throw new TypeError("Worksheet plot contains unsupported content.");
    const clips = elements.filter(element => element.localName === "clipPath");
    if (clips.length > 1 || clips.some(element => element.parentElement?.localName !== "defs" ||
        !/^chart-clip-[A-F0-9]{16}$/.test(element.id)) || elements.some(element => {
        const clip = element.getAttribute("clip-path");
        return clip !== null && (clips.length !== 1 || clip !== "url(#" + clips[0].id + ")");
    })) throw new TypeError("Worksheet plot clip is invalid.");
    return root;
}

export async function rasterizeStaticPlot(scope, svg, width, height, signal) {
    if (!scope.Image || typeof scope.document?.createElement !== "function")
        throw new TypeError("Chart rasterization is unavailable.");
    signal?.throwIfAborted();
    const image = new scope.Image();
    const canvas = scope.document.createElement("canvas");
    try {
        await new Promise((resolve, reject) => {
            const abort = () => reject(signal.reason);
            const finish = callback => () => {
                signal?.removeEventListener("abort", abort);
                callback();
            };
            image.onload = finish(resolve);
            image.onerror = finish(() => reject(new TypeError("Chart could not be decoded.")));
            signal?.addEventListener("abort", abort, { once: true });
            image.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
        });
        signal?.throwIfAborted();
        canvas.width = width;
        canvas.height = height;
        const context = canvas.getContext("2d");
        if (!context) throw new TypeError("Chart canvas is unavailable.");
        context.fillStyle = "#ffffff";
        context.fillRect(0, 0, width, height);
        context.drawImage(image, 0, 0, width, height);
        return canvas;
    } catch (error) {
        canvas.width = canvas.height = 0;
        throw error;
    } finally {
        image.onload = image.onerror = null;
        if (typeof image.removeAttribute === "function") image.removeAttribute("src");
    }
}

export async function renderWorksheetPlot(scope, plot) {
    const root = readStaticPlotSvg(scope, plot);
    root.setAttribute("width", plot.width.toString());
    root.setAttribute("height", plot.height.toString());
    const svg = new scope.XMLSerializer().serializeToString(root);
    const scale = Math.min(1.5, 2100 / Math.max(plot.width, plot.height));
    const canvas = await rasterizeStaticPlot(scope, svg, Math.max(1, Math.round(plot.width * scale)),
        Math.max(1, Math.round(plot.height * scale)));
    try {
        const imageData = canvas.toDataURL("image/png");
        const prefix = "data:image/png;base64,";
        if (!imageData.startsWith(prefix) || !isPngImage(imageData.slice(prefix.length)))
            throw new TypeError("Worksheet plot could not be encoded.");
        return imageData.slice(prefix.length);
    } finally {
        canvas.width = canvas.height = 0;
    }
}
