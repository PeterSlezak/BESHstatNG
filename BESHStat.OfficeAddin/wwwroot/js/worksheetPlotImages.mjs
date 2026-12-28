const svgNamespace = "http://www.w3.org/2000/svg";
const tags = new Set(["svg", "title", "desc", "text", "tspan", "line", "rect", "circle", "polygon", "g", "path", "defs", "clipPath"]);
const numeric = new Set(["x", "y", "dy", "x1", "y1", "x2", "y2", "width", "height", "cx", "cy", "r", "font-size", "stroke-width", "textLength", "data-value", "data-variance"]);
const plain = new Set(["id", "data-id", "data-source", "data-spec-version", "data-style", "data-role", "data-native", "aria-label", "role"]);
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
const isAllowedAttribute = (name, value) =>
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
    name === "d" ? drawingPath(value) :
    name === "transform" ? /^(rotate|translate)\([^)]+\)$/.test(value) && numericList(value.slice(value.indexOf("(") + 1, -1)) ||
        /^scale\(\d+(?:\.\d+)?\)$/.test(value) && Number(value.slice(6, -1)) > 0 && Number(value.slice(6, -1)) <= 1000 :
    name === "style" && value === "background:#ffffff";

export function isWorksheetPlot(value) {
    const text = (s, max) => typeof s === "string" && s.length > 0 && s.length <= max;
    return value !== null && typeof value === "object" &&
        text(value.artifactId, 256) && text(value.caption, 256) && text(value.description, 2048) &&
        (value.sizeInPoints == null || typeof value.sizeInPoints === "boolean") &&
        (["office.xy", "office.columns"].includes(value.renderer) ? value.svg === "" && value.scatter != null :
            text(value.svg, 2000000)) && [value.width, value.height].every(n => Number.isFinite(n) && n > 0 && n <= 6000);
}

export function isPngImage(base64) {
    return typeof base64 === "string" && base64.length <= 4000000 && base64.length % 4 === 0 &&
        base64.startsWith("iVBORw0KGgo") && /^[A-Za-z0-9+/]+={0,2}$/.test(base64);
}

// SVG input is produced by managed chart renderers. Only the local, static drawing vocabulary is admitted.
export async function renderWorksheetPlot(scope, plot) {
    if (!isWorksheetPlot(plot) || !scope.DOMParser || !scope.Image || typeof scope.document?.createElement !== "function")
        throw new TypeError("Worksheet plot rendering is unavailable.");
    const document = new scope.DOMParser().parseFromString(plot.svg, "image/svg+xml");
    const root = document.documentElement;
    const geometry = root?.getAttribute("viewBox")?.trim().split(/\s+/).map(Number);
    if (document.doctype || root?.localName !== "svg" || root?.namespaceURI !== svgNamespace ||
        geometry?.length !== 4 || geometry[0] !== 0 || geometry[1] !== 0 || geometry[2] !== plot.width || geometry[3] !== plot.height)
        throw new TypeError("Worksheet plot geometry is invalid.");
    const elements = [root, ...root.querySelectorAll("*")];
    if (elements.length > 20000 || elements.some(element => element.namespaceURI !== svgNamespace ||
        !tags.has(element.localName) || (element !== root && element.localName === "svg") ||
        [...element.attributes].some(attribute => !isAllowedAttribute(attribute.name, attribute.value))))
        throw new TypeError("Worksheet plot contains unsupported content.");
    const clips = elements.filter(element => element.localName === "clipPath");
    if (clips.length > 1 || clips.some(element => element.parentElement?.localName !== "defs" ||
        !/^chart-clip-[A-F0-9]{16}$/.test(element.id)) || elements.some(element => {
        const clip = element.getAttribute("clip-path");
        return clip !== null && (clips.length !== 1 || clip !== "url(#" + clips[0].id + ")");
    })) throw new TypeError("Worksheet plot clip is invalid.");
    const image = new scope.Image();
    const scale = Math.min(1.5, 2100 / Math.max(plot.width, plot.height));
    const canvas = scope.document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(plot.width * scale));
    canvas.height = Math.max(1, Math.round(plot.height * scale));
    const context = canvas.getContext("2d");
    if (!context) throw new TypeError("Worksheet canvas is unavailable.");
    // Explicit intrinsic size prevents browsers from applying a default replaced-element size to a viewBox-only SVG.
    root.setAttribute("width", plot.width.toString());
    root.setAttribute("height", plot.height.toString());
    const svg = new scope.XMLSerializer().serializeToString(root);
    await new Promise((resolve, reject) => {
        image.onload = resolve;
        image.onerror = () => reject(new TypeError("Worksheet plot could not be decoded."));
        image.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
    });
    context.fillStyle = "#ffffff";
    context.fillRect(0, 0, canvas.width, canvas.height);
    context.drawImage(image, 0, 0, canvas.width, canvas.height);
    const imageData = canvas.toDataURL("image/png");
    const prefix = "data:image/png;base64,";
    if (!imageData.startsWith(prefix) || !isPngImage(imageData.slice(prefix.length)))
        throw new TypeError("Worksheet plot could not be encoded.");
    return imageData.slice(prefix.length);
}
